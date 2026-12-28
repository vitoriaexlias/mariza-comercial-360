"""Private online storage for the imported pending order book and priorities."""
import json
import os
import subprocess
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urlsplit
from urllib.request import Request, urlopen


WINDOWS_REQUEST = r"""
$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$request = [Console]::In.ReadToEnd() | ConvertFrom-Json
$options = @{
    Uri = $request.url
    Method = $request.method
    Headers = @{apikey = $env:COMERCIAL360_SUPABASE_SECRET_KEY; Accept = 'application/json'; Prefer = 'return=representation'}
    UserAgent = 'MarizaComercial360-Server/1.0'
    ContentType = 'application/json'
    TimeoutSec = $request.timeout
    UseBasicParsing = $true
    MaximumRedirection = 0
}
if ($null -ne $request.body) { $options.Body = [Text.Encoding]::UTF8.GetBytes($request.body) }
try {
    $response = Invoke-WebRequest @options
    @{status = [int]$response.StatusCode; data = [string]$response.Content} | ConvertTo-Json -Compress
} catch {
    $response = $_.Exception.Response
    if ($null -eq $response) { exit 1 }
    @{status = [int]$response.StatusCode; data = ''} | ConvertTo-Json -Compress
}
"""


class PendingConflict(ValueError):
    def __init__(self):
        super().__init__("Os dados mudaram em outro acesso. Atualize a página e tente novamente.")


class PendingStore:
    table = "comercial360_pending_state"
    metadata = "revision,workbook_revision,filename,imported_at,priorities"
    label = "da carteira"
    timeout = 90

    @classmethod
    def from_environment(cls):
        url = os.environ.get("COMERCIAL360_SUPABASE_URL", "").rstrip("/")
        key = os.environ.get("COMERCIAL360_SUPABASE_SECRET_KEY", "")
        if not url and not key:
            return None
        parsed = urlsplit(url)
        if (parsed.scheme != "https" or not parsed.hostname
                or not parsed.hostname.endswith(".supabase.co")
                or parsed.netloc != parsed.hostname or parsed.path or parsed.query
                or parsed.fragment or not key.startswith("sb_secret_")):
            raise ValueError("Configure o endereço HTTPS e a chave secreta do Supabase no servidor.")
        return cls(url, key)

    def __init__(self, url, key):
        self.endpoint = f"{url}/rest/v1/{self.table}"
        self.key = key

    def request(self, method, filters, value=None):
        url = f"{self.endpoint}?{urlencode(filters)}"
        if os.name == "nt" and os.environ.get("COMERCIAL360_SUPABASE_TRANSPORT") == "windows":
            return self.request_windows(method, url, value)
        data = json.dumps(value, separators=(",", ":")).encode() if value is not None else None
        headers = {"apikey": self.key, "Accept": "application/json",
                   "Content-Type": "application/json", "Prefer": "return=representation"}
        request = Request(url, data=data,
                          headers=headers, method=method)
        try:
            with urlopen(request, timeout=self.timeout) as response:
                return json.load(response)
        except HTTPError as error:
            if error.code == 409:
                raise PendingConflict() from None
            raise ValueError(f"Falha no armazenamento {self.label} (Supabase HTTP {error.code}).") from None
        except (URLError, TimeoutError):
            raise ValueError(f"O armazenamento {self.label} está indisponível. Tente novamente.") from None

    def request_windows(self, method, url, value):
        body = json.dumps(value, separators=(",", ":")) if value is not None else None
        try:
            output = subprocess.run(
                ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", WINDOWS_REQUEST],
                input=json.dumps({"url": url, "method": method, "body": body, "timeout": self.timeout}),
                encoding="utf-8", capture_output=True, timeout=self.timeout + 8, check=True,
                env={**os.environ, "COMERCIAL360_SUPABASE_SECRET_KEY": self.key},
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
            response = json.loads(output.stdout)
        except (OSError, ValueError, subprocess.SubprocessError):
            raise ValueError(f"O armazenamento {self.label} está indisponível. Tente novamente.") from None
        status = response["status"]
        if status == 409:
            raise PendingConflict()
        if not 200 <= status < 300:
            raise ValueError(f"Falha no armazenamento {self.label} (Supabase HTTP {status}).")
        return json.loads(response["data"])

    def fetch(self, cached_revision=None, workbook_revision=None):
        filters = {"id": "eq.1", "select": self.metadata}
        records = self.request("GET", filters)
        if not records:
            return None
        record = records[0]
        if record["revision"] == cached_revision or record["workbook_revision"] == workbook_revision:
            return record
        copies = self.request("GET", {
            "id": "eq.1", "workbook_revision": f'eq.{record["workbook_revision"]}',
            "select": "workbook",
        })
        if copies:
            record["workbook"] = copies[0]["workbook"]
            return record
        # A new upload won the race. The caller will reload on its next refresh.
        raise PendingConflict()

    def save(self, expected, values):
        filters = {"select": self.metadata}
        if expected is None:
            rows = self.request("POST", filters, {"id": 1, **values})
        else:
            rows = self.request("PATCH", {**filters, "id": "eq.1", "revision": f"eq.{expected}"}, values)
        if not rows:
            raise PendingConflict()
        return rows[0]


class SnapshotStore(PendingStore):
    metadata = "revision,snapshot"

    def fetch(self):
        records = self.request("GET", {"id": "eq.1", "select": self.metadata})
        return records[0] if records else None


class StockStore(SnapshotStore):
    table = "comercial360_stock_state"
    label = "do estoque"


class AdministrationStore(SnapshotStore):
    table = "comercial360_administration_state"
    label = "da administração"

    def fetch_since(self, cached_revision):
        if cached_revision is None:
            return self.fetch()
        head = self.request("GET", {"id": "eq.1", "select": "revision"})
        if not head or head[0]["revision"] == cached_revision:
            return head[0] if head else None
        return self.fetch()


class TransfersStore(SnapshotStore):
    table = "comercial360_transfers_state"
    label = "das transferências"

    def fields(self, *names):
        query = ",".join(f"{name}:snapshot->{name}" for name in names)
        records = self.request("GET", {"id": "eq.1", "select": query})
        return records[0] if records else {}
