"""Conexão manual com a planilha de transferências via Apps Script."""
import base64
import json
import re
import secrets
import threading
import time
from io import BytesIO
from urllib.request import Request, urlopen
from urllib.error import URLError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

import transferencias as t
import sincronizar_transferencias as s


CONFIG = t.HERE / "transferencias_google_conexao.json"
LOCK = threading.RLock()
PLANS = {}
URL_PATTERN = re.compile(r"https://script\.google\.com/macros/s/[A-Za-z0-9_-]+/exec")


def config():
    store = t.online_transfers_store()
    if store is not None:
        return store.fields("config").get("config") or {}
    if CONFIG.exists():
        return json.loads(CONFIG.read_text(encoding="utf-8"))
    return {}


def save_config(value):
    store = t.online_transfers_store()
    if store is not None:
        t.update_online_transfers(store, lambda snapshot: snapshot.update(config=value))
        return
    temporary = CONFIG.with_suffix(".tmp")
    temporary.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")
    temporary.replace(CONFIG)


def status():
    current = config()
    return {"connected": bool(current.get("url") and current.get("token")), "transport": current.get("transport", "server")}


def connection_key():
    with LOCK:
        store = t.online_transfers_store()
        if store is not None:
            settings = store.fields("config").get("config") or {}
            if settings.get("token"):
                return settings["token"]
            def ensure_token(snapshot):
                current = snapshot.setdefault("config", {})
                if not current.get("token"):
                    current["token"] = secrets.token_urlsafe(32)
                return current["token"]
            return t.update_online_transfers(store, ensure_token)
        current = config()
        if not current.get("token"):
            current["token"] = secrets.token_urlsafe(32)
            save_config(current)
        return current["token"]


def request(action, settings=None, **values):
    current = settings or config()
    if not current.get("url") or not current.get("token"):
        raise ValueError("Conecte a planilha Google uma vez para realizar esta atualização.")
    if not URL_PATTERN.fullmatch(current["url"]):
        raise ValueError("Endereço da conexão Google inválido.")
    body = json.dumps({"action": action, "token": current["token"], **values}, ensure_ascii=False).encode("utf-8")
    try:
        with urlopen(Request(current["url"], data=body, headers={"Content-Type": "application/json"}), timeout=25 if action=="read" else 90) as response:
            content = response.read()
        result = json.loads(content)
    except (URLError, TimeoutError, UnicodeError, json.JSONDecodeError) as error:
        raise ValueError("Não foi possível acessar a conexão da planilha Google. Confira a implantação e a internet.") from error
    if not result.get("ok"):
        raise ValueError(result.get("error", "O Google não confirmou a atualização."))
    return result


def validate_read(result):
    if result.get("ok") is not True or not result.get("revision"):
        raise ValueError(result.get("error", "O Google não confirmou a leitura da planilha."))
    if result.get("spreadsheet_id") != s.SHEET_ID:
        raise ValueError("A conexão não corresponde à planilha de transferências.")
    matrices = result.get("matrices", {})
    if set(matrices) != set(t.TABS):
        raise ValueError("A planilha não contém as três abas de transferências.")
    records = {kind: t.parse_sheet(kind, matrices[kind]) for kind in t.TABS}
    if any(t.destination_scope(row) is not True for rows in records.values() for row in rows):
        raise ValueError("Há um destino fora do Sul e Sudeste ou sem identificação na planilha. Confira antes de sincronizar.")
    return {"matrices": matrices}, {kind: len(rows) for kind, rows in records.items()}


def connect(url):
    url = str(url).strip()
    if not URL_PATTERN.fullmatch(url):
        raise ValueError("Informe o endereço /exec da implantação do Apps Script.")
    with LOCK:
        settings = {"url": url, "token": connection_key()}
        validate_read(request("read", settings))
        save_config(settings)
    return status()


def browser_context(url=None, token=None):
    """Return the credentials solely to the local, same-origin user interface."""
    with LOCK:
        current = config()
        target = str(url or current.get("url", "")).strip()
        if not URL_PATTERN.fullmatch(target):
            raise ValueError("Informe o endereço /exec da implantação do Apps Script.")
        if token is not None and (not isinstance(token, str) or not re.fullmatch(r"[A-Za-z0-9_-]{43,128}", token)):
            raise ValueError("Chave privada de conexão inválida.")
        return {"url": target, "token": token or connection_key()}


def browser_connect(url, remote, token=None):
    with LOCK:
        current = browser_context(url, token)
        validate_read(remote)
        save_config({**current, "transport": "browser"})
        return status()


def browser_plan(remote):
    with LOCK:
        data, _ = validate_read(remote)
        plan = s.prepare(data)
        operation = secrets.token_urlsafe(18)
        store = t.online_transfers_store()
        if store is None:
            PLANS[operation] = plan
        else:
            now = time.time()
            def record(snapshot):
                active = {key: value for key, value in snapshot.get("plans", {}).items()
                          if value["expires"] > now}
                active[operation] = {"expires": now + 1800, "plan": {
                    key: value for key, value in plan.items() if key != "requests"
                }}
                snapshot["plans"] = active
            t.update_online_transfers(store, record)
        return {"operation": operation, "requests": plan["requests"]}


def browser_confirm(operation, remote):
    with LOCK:
        store = t.online_transfers_store()
        if store is None:
            plan = PLANS.pop(operation, None)
        else:
            entry = t.read_online_transfers(store)[1].get("plans", {}).get(operation, {})
            plan = entry.get("plan") if entry.get("expires", 0) > time.time() else None
        if plan is None:
            raise ValueError("A conferência expirou; sincronize novamente.")
        data, counts = validate_read(remote)
        if counts != plan["expected_counts"]:
            raise ValueError("A contagem da planilha diverge da importação; os arquivos foram mantidos para conferência.")
        if plan["queue"] or plan.get("deferred"):
            s.confirm_sheet(data, plan)
        snapshot = t.save_sync(data["matrices"], s.SHEET_URL)
        if store is not None:
            t.update_online_transfers(store, lambda current: current.get("plans", {}).pop(operation, None))
        return {"counts": counts, "checked_at": snapshot["checked_at"], "scope": plan.get("regional_scope", {}),
                "deferred": len(plan.get("deferred", [])), "queued": len(t.stored_transfer_batches())}


def synchronize():
    """Read live data, process waiting BI batches, and publish only after verification."""
    with LOCK:
        remote = request("read")
        data, counts = validate_read(remote)
        plan = s.prepare(data)
        if plan["requests"]:
            remote = request("apply", revision=remote["revision"], requests=plan["requests"])
            data, counts = validate_read(remote)
        if counts != plan["expected_counts"]:
            raise ValueError("A contagem da planilha diverge da importação; os arquivos foram mantidos para conferência.")
        if plan["queue"] or plan.get("deferred"):
            s.confirm_sheet(data, plan)
        snapshot = t.save_sync(data["matrices"], s.SHEET_URL)
        return {"counts": counts, "checked_at": snapshot["checked_at"], "scope": plan.get("regional_scope", {}),
                "deferred": len(plan.get("deferred", [])), "queued": len(t.stored_transfer_batches())}


def import_sheet_snapshot(data, *, publish=None):
    """Fallback read of the complete Google spreadsheet exported as XLSX.

    It refreshes the local snapshot without altering the Google spreadsheet or
    acknowledging any BI files still waiting to be uploaded.
    """
    raw=base64.b64decode(data["content"],validate=True)
    if len(raw)>30*1024*1024:
        raise ValueError("Arquivo maior que 30 MB.")
    try:
        workbook=load_workbook(BytesIO(raw),read_only=True,data_only=True)
    except (BadZipFile, InvalidFileException, KeyError, OSError) as error:
        raise ValueError("Selecione o Excel baixado da planilha Google de transferências. O nome pode ser qualquer um.") from error
    try:
        if set(workbook.sheetnames)!=set(t.TABS):
            raise ValueError("O arquivo precisa conter as três abas Pendentes, Faturadas e Rupturas da planilha Google.")
        matrices={}
        for kind in t.TABS:
            width=len(t.movement_layout(kind)[0])
            sheet=workbook[kind]
            if sheet.max_row is not None and sheet.max_row>50005:
                raise ValueError(f"A aba {kind} excede o limite de linhas da conexão.")
            matrix=[list(row) for row in sheet.iter_rows(min_row=5,min_col=2,max_col=width+1,values_only=True)]
            while matrix and not any(value not in (None,"") for value in matrix[-1]):
                matrix.pop()
            matrices[kind]=matrix
        records={kind:t.parse_sheet(kind,matrices[kind]) for kind in t.TABS}
        if any(t.destination_scope(row) is not True for rows in records.values() for row in rows):
            raise ValueError("Há destinos fora do Sul e Sudeste ou sem identificação no arquivo.")
        if not any(records.values()):
            raise ValueError("A planilha exportada não contém transferências.")
        if any(row.get("pending_qty") is None for row in records["Pendentes"]):
            raise ValueError("O arquivo contém saldos pendentes sem valores calculados. Baixe um Excel novo diretamente da planilha Google.")
        if any(row.get("invoiced_qty") is None and row.get("general_qty") is None and row.get("confirmed_qty") is None for row in records["Faturadas"]):
            raise ValueError("O arquivo contém quantidades faturadas não confirmadas. Confira a planilha Google.")
        if any(row.get("rupture_qty") is None for row in records["Rupturas"]):
            raise ValueError("O arquivo contém quantidades de ruptura sem valores calculados.")
    finally:
        workbook.close()
    with LOCK:
        if publish is not None:
            return publish(records)
        snapshot=t.save_sync(matrices,s.SHEET_URL,source="excel")
        queued=len(t.stored_transfer_batches())
        return {"counts":{kind:len(rows) for kind,rows in snapshot["tabs"].items()},"checked_at":snapshot["checked_at"],"queued":queued,"source":"excel"}


def import_bi(data):
    with LOCK:
        staged = t.stage_import(data)
        if not status()["connected"]:
            return {**staged, "synchronized": False, "message": "Arquivo preservado. Conecte a planilha Google para processá-lo."}
        if status()["transport"] == "browser":
            return {**staged, "synchronized": False, "browser_required": True}
        try:
            return {**staged, "synchronized": True, **synchronize()}
        except (ValueError, OSError) as error:
            return {**staged, "synchronized": False, "message": str(error)}
