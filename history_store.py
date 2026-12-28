"""Private XLSX storage and versioned publication of the commercial history."""
import json
import os
import re
import subprocess
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.error import HTTPError
from urllib.parse import parse_qs, quote, urlencode, urlsplit
from urllib.request import Request, urlopen
from uuid import UUID, uuid4

from pending_store import PendingConflict, PendingStore

BUCKET = "comercial360-historico"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_UPLOAD = 30 * 1024 * 1024
MAX_HISTORY = 50 * 1024 * 1024
TUS_CHUNK = 6 * 1024 * 1024
HISTORY_KEYS = {
    "Faturado": "sales", "Bonificação": "bonuses", "Ruptura": "shortages",
    "Transferência": "transfers", "Pendente": "pending-reference",
    "Carteira regional": "regional-reference",
}

WINDOWS_STORAGE = r"""
$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$request = [Console]::In.ReadToEnd() | ConvertFrom-Json
$headers = @{}
if ($env:COMERCIAL360_SUPABASE_SECRET_KEY) { $headers.apikey = $env:COMERCIAL360_SUPABASE_SECRET_KEY }
$options = @{Uri=$request.url; Method=$request.method; Headers=$headers;
    UserAgent='MarizaComercial360-Server/1.0'; UseBasicParsing=$true;
    TimeoutSec=240; MaximumRedirection=0; OutFile=$request.output; PassThru=$true}
if ($request.input) {
    $options.InFile = $request.input
    $options.ContentType = $request.content_type
}
try { $result = Invoke-WebRequest @options; [Console]::WriteLine([int]$result.StatusCode) }
catch { if ($_.Exception.Response) { [Console]::WriteLine([int]$_.Exception.Response.StatusCode) } else { exit 1 } }
"""


class HistoryStore(PendingStore):
    table = "comercial360_history_state"
    label = "do histórico comercial"
    metadata = "kind,revision,object_path,filename,file_size"

    def __init__(self, url, key, bucket=BUCKET):
        super().__init__(url, key)
        self.url = url
        self.bucket = bucket

    def versions(self):
        return {row["kind"]: row for row in self.request("GET", {"select": self.metadata})}

    def ensure_bucket(self):
        buckets = json.loads(self.storage("GET", "bucket"))
        current = next((row for row in buckets if row.get("id") == self.bucket), None)
        if current is not None:
            if current.get("public") is not False:
                raise ValueError("O histórico precisa de um armazenamento privado.")
            return
        settings = {"id": self.bucket, "name": self.bucket, "public": False,
                    "file_size_limit": MAX_HISTORY, "allowed_mime_types": [XLSX]}
        self.storage("POST", "bucket", content=json.dumps(settings).encode())

    def storage(self, method, resource, *, content=None, content_type="application/json", anonymous=False):
        url = self.url + "/storage/v1/" + resource
        status = None
        try:
            if os.name == "nt" and os.environ.get("COMERCIAL360_SUPABASE_TRANSPORT") == "windows":
                with TemporaryDirectory() as temporary:
                    source = Path(temporary) / "request"
                    target = Path(temporary) / "response"
                    if content is not None:
                        source.write_bytes(content)
                    settings = dict(url=url, method=method, output=str(target),
                                    input=str(source) if content is not None else None,
                                    content_type=content_type)
                    result = subprocess.run(
                        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", WINDOWS_STORAGE],
                        input=json.dumps(settings), encoding="utf-8", capture_output=True, check=True,
                        timeout=250, creationflags=subprocess.CREATE_NO_WINDOW,
                        env={**os.environ, "COMERCIAL360_SUPABASE_SECRET_KEY": "" if anonymous else self.key},
                    )
                    status = int(result.stdout.strip())
                    if 200 <= status < 300:
                        return target.read_bytes()
            else:
                headers = {} if anonymous else {"apikey": self.key}
                if content is not None:
                    headers["Content-Type"] = content_type
                request = Request(url, data=content, headers=headers, method=method)
                with urlopen(request, timeout=110) as response:
                    return response.read(MAX_HISTORY + 1)
        except HTTPError as error:
            status = error.code
        except (OSError, ValueError, subprocess.SubprocessError):
            raise ValueError("O armazenamento de arquivos do histórico está indisponível.") from None
        raise ValueError(f"O Supabase não confirmou a operação no histórico (HTTP {status}).")

    def object_resource(self, path, operation=""):
        return f"object/{operation}{self.bucket}/{quote(path, safe='/')}"

    def create_upload(self, kind, size):
        if kind not in HISTORY_KEYS or kind in {"Pendente", "Carteira regional"}:
            raise ValueError("Selecione o tipo de espelho comercial.")
        if type(size) is not int or not 0 < size <= MAX_UPLOAD:
            raise ValueError("Selecione um arquivo de até 30 MB.")
        upload_id = uuid4().hex
        path = self.upload_path(kind, upload_id)
        resource = self.object_resource(path, "upload/sign/")
        response = json.loads(self.storage("POST", resource, content=b"{}"))
        token = response.get("token") or parse_qs(urlsplit(response.get("url", "")).query).get("token", [None])[0]
        if not isinstance(token, str) or not re.fullmatch(r"[A-Za-z0-9_.-]+", token):
            raise ValueError("O Supabase não retornou um endereço de envio válido.")
        if size > TUS_CHUNK:
            project = urlsplit(self.url).hostname.removesuffix(".supabase.co")
            return {
                "id": upload_id, "token": token, "bucket": self.bucket, "path": path,
                "resumable": f"https://{project}.storage.supabase.co/storage/v1/upload/resumable/sign",
            }
        return {"id": upload_id, "url": self.url + "/storage/v1/" + resource + "?" + urlencode({"token": token})}

    @staticmethod
    def upload_path(kind, upload_id):
        if kind not in HISTORY_KEYS or not isinstance(upload_id, str) or not re.fullmatch(r"[0-9a-f]{32}", upload_id):
            raise ValueError("Identificador do upload inválido.")
        return f"incoming/{HISTORY_KEYS[kind]}/{upload_id}.xlsx"

    def read_upload(self, kind, upload_id):
        path = self.upload_path(kind, upload_id)
        raw = self.storage("GET", self.object_resource(path, "authenticated/"))
        if not raw or len(raw) > MAX_UPLOAD:
            raise ValueError("O arquivo recebido deve ter até 30 MB.")
        return path, raw

    def delete_unpublished(self, path):
        try:
            self.storage("DELETE", f"object/{self.bucket}", content=json.dumps({"prefixes": [path]}).encode())
        except ValueError:
            # A falha na limpeza não invalida uma versão já publicada.
            pass

    def materialize(self, record, directory):
        filename = Path(record["filename"]).name
        version = str(UUID(record["revision"]))
        folder = Path(directory) / version
        folder.mkdir(exist_ok=True)
        target = folder / filename
        raw = self.storage("GET", self.object_resource(record["object_path"], "authenticated/"))
        if len(raw) != record["file_size"] or not 0 < len(raw) <= MAX_HISTORY:
            raise ValueError("O tamanho do espelho armazenado diverge da versão publicada.")
        target.write_bytes(raw)
        return target

    def publish(self, kind, filename, content, previous=None):
        if not 0 < len(content) <= MAX_HISTORY:
            raise ValueError("O espelho consolidado excede o limite de 50 MB do armazenamento.")
        slug = HISTORY_KEYS[kind]
        revision = str(uuid4())
        path = f"history/{slug}/{revision}.xlsx"
        self.storage("POST", self.object_resource(path), content=content, content_type=XLSX)
        row = dict(kind=slug, revision=revision, object_path=path,
                   filename=Path(filename).name, file_size=len(content))
        try:
            if previous is None:
                updated = self.request("POST", {"select": self.metadata}, row)
            else:
                updated = self.request("PATCH", {
                    "kind": f"eq.{slug}", "revision": f'eq.{previous["revision"]}',
                    "select": self.metadata,
                }, row)
        except PendingConflict:
            self.delete_unpublished(path)
            raise
        if not updated:
            self.delete_unpublished(path)
            raise PendingConflict()
        return updated[0]
