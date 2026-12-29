"""Controle de transferências a partir dos espelhos BI e da planilha Google."""
import base64
import json
import math
import os
import re
import unicodedata
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
from uuid import uuid4

from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from pending_store import TransfersStore


HERE = Path(__file__).resolve().parent
SYNC = HERE / "transferencias_sync.json"
QUEUE = HERE / "transferencias_importacoes"
TABS = ("Pendentes", "Faturadas", "Rupturas")
HEADERS = ("Empresa", "Filial origem", "Destino", "Nº Pedido", "Data pedido", "SKU", "Produto", "Categoria",
           "Cliente / destinatário", "NF", "Data NF", "Qtd. pendente BI", "Qtd. geral NF BI", "Qtd. faturada BI",
           "Qtd. ruptura BI", "Situação BI", "Status logística", "Manifesto", "Data manifesto", "Previsão de chegada",
           "Data recebimento", "Qtd. recebida", "Qtd. NF confirmada", "Atenção / observações")
FIELDS = ("company", "origin", "destination", "order", "order_date", "sku", "product", "category", "customer", "invoice",
          "invoice_date", "pending_qty", "general_qty", "invoiced_qty", "rupture_qty", "erp_status", "status", "manifest",
          "manifest_date", "eta", "receipt_date", "received_qty", "confirmed_qty", "notes")
MANUAL = FIELDS[16:]
STATES = {"Pendentes": ("Digitada", "Aguardando carga", "Faturada", "Encerrada no BI", "Cancelada"),
          "Faturadas": ("Faturada", "Em trânsito", "Recebimento parcial", "Entregue", "Cancelada"),
          "Rupturas": ("Ruptura", "Resolvida", "Cancelada")}
DEFAULT = {k: v[0] for k, v in STATES.items()}
DATES = {"order_date", "invoice_date", "manifest_date", "eta", "receipt_date"}
QUANTITIES = {"pending_qty", "general_qty", "invoiced_qty", "rupture_qty", "received_qty", "confirmed_qty"}


def text(value):
    return str(value).strip() if value is not None else ""


def norm(value):
    return " ".join(unicodedata.normalize("NFKD", text(value)).encode("ascii", "ignore").decode().upper().split())


def as_date(value):
    if value in (None, ""):
        return ""
    if isinstance(value, (datetime, date)):
        return value.isoformat()[:10]
    if isinstance(value, (int, float)) and 20000 < value < 100000:
        return (datetime(1899, 12, 30) + timedelta(days=value)).date().isoformat()
    for pattern in ("%Y-%m-%d", "%d/%m/%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(text(value), pattern).date().isoformat()
        except ValueError:
            pass
    raise ValueError(f"Data inválida: {value}")


def as_number(value):
    if value in (None, ""):
        return None
    raw = text(value)
    if "," in raw:
        raw = raw.replace(".", "").replace(",", ".")
    result = float(raw)
    if not math.isfinite(result) or result < 0:
        raise ValueError("Quantidade inválida")
    return result


def destination(label):
    raw = norm(label)
    for name in ("Guarulhos", "Castanhal", "Contagem", "Juquiá", "Pelotas", "Itajaí", "Fruta Sul"):
        if norm(name).replace(" ", "") in raw.replace(" ", ""):
            return name
    return text(label)


REGIONAL_UFS = {"PR", "SC", "RS", "SP", "RJ", "MG", "ES"}
OTHER_UFS = {"AC", "AL", "AP", "AM", "BA", "CE", "DF", "GO", "MA", "MT", "MS", "PA", "PB", "PE", "PI", "RN", "RO", "RR", "SE", "TO"}
DESTINATION_UFS = {"GUARULHOS": "SP", "JUQUIA": "SP", "CONTAGEM": "MG", "PELOTAS": "RS", "ITAJAI": "SC", "CASTANHAL": "PA", "JOAO PESSOA": "PB"}
STATE_UFS = {"PARANA": "PR", "SANTA CATARINA": "SC", "RIO GRANDE DO SUL": "RS", "SAO PAULO": "SP", "RIO DE JANEIRO": "RJ", "MINAS GERAIS": "MG", "ESPIRITO SANTO": "ES"}


def destination_scope(row):
    """Use the recipient's UF, with known destinations as a fallback for older exports."""
    uf = norm(row.get("destination_uf"))
    uf = STATE_UFS.get(uf, uf)
    if uf in REGIONAL_UFS | OTHER_UFS:
        return uf in REGIONAL_UFS
    label = norm(row.get("destination"))
    if label == "FRUTA SUL":
        return True
    if label in REGIONAL_UFS | OTHER_UFS:
        return label in REGIONAL_UFS
    uf = DESTINATION_UFS.get(label) or STATE_UFS.get(label)
    if uf:
        return uf in REGIONAL_UFS
    # Some older exports use a city/UF or city - UF label instead of a dedicated UF.
    match = re.search(r"(?:/| - |\()\s*([A-Z]{2})\)?$", label)
    if match and match.group(1) in REGIONAL_UFS | OTHER_UFS:
        return match.group(1) in REGIONAL_UFS
    return None


TRANSFER_ROUTES = {("Castanhal", "Guarulhos"), ("Castanhal", "Pelotas"), ("Guarulhos", "Pelotas")}
TRANSFER_SELLER = "999999"


def transfer_scope(row):
    seller = row.get("seller")
    if seller is not None:
        code = re.split(r"\s*[-|]\s*", text(seller), maxsplit=1)[0]
        if code != TRANSFER_SELLER and not re.fullmatch(TRANSFER_SELLER + r"\.0+", code):
            return False
    origin = destination(row.get("origin"))
    recipient = destination(row.get("destination"))
    if origin and origin not in {"Castanhal", "Guarulhos"}:
        return False
    if not origin or not recipient:
        return None
    return (origin, recipient) in TRANSFER_ROUTES and destination_scope(row) is not False


def archived_destination_evidence(batches, archive=None):
    """Find recipient evidence from earlier applied BI exports for unresolved order keys."""
    wanted={item_id("Pendentes",row)[:4] for batch in batches for row in batch["rows"] if transfer_scope(row) is None}
    evidence=defaultdict(list)
    if not wanted:
        return evidence
    records = stored_transfer_batches(archive or QUEUE/"aplicadas")
    for batch in records.values():
        if batch.get("type") not in {"Pendentes","Faturadas"}:
            continue
        for row in batch.get("rows",[]):
            if transfer_scope(row) is not None:
                identity=item_id("Pendentes",row)[:4]
                if identity in wanted:
                    evidence[identity].append(row)
    return evidence


def regional_batches(current, batches, archived_evidence=None):
    """Match the allowed routes and reuse order evidence for rupture reports."""
    evidence = defaultdict(list)
    for kind in TABS:
        for row in current.get(kind, []):
            if transfer_scope(row) is not None:
                evidence[item_id("Pendentes", row)[:4]].append(row)
    for batch in batches:
        for row in batch["rows"]:
            if transfer_scope(row) is not None:
                evidence[item_id("Pendentes", row)[:4]].append(row)

    preserved = [item_id("Pendentes", row) for row in current.get("Pendentes", [])
                 if transfer_scope(row) is not True]
    result = []
    for batch in batches:
        eligible, outside, unresolved = [], [], []
        for raw in batch["rows"]:
            row = dict(raw)
            scope = transfer_scope(row)
            if scope is None:
                identity=item_id("Pendentes", row)[:4]
                options = evidence[identity] or (archived_evidence or {}).get(identity,[])
                exact = [entry for entry in options if entry["sku"] == row["sku"]]
                options = exact or options
                scopes = {transfer_scope(entry) for entry in options}
                if len(scopes) == 1:
                    scope = scopes.pop()
                    labels = {entry["destination"] for entry in options if entry.get("destination")}
                    if not row.get("destination") and len(labels) == 1:
                        row["destination"] = labels.pop()
            if scope is True:
                eligible.append(row)
            elif scope is False:
                outside.append(row)
            else:
                unresolved.append(row)
        result.append({**batch, "rows": eligible, "outside_count": len(outside), "unresolved_count": len(unresolved),
                       "snapshot_origins": sorted({norm(row["origin"]) for row in batch["rows"]}),
                       "protected_ids": preserved + [item_id("Pendentes", row) for row in unresolved]})
    return result


def item_id(kind, row):
    base = (norm(row["company"]).replace(" ",""), norm(row["origin"]), text(row["order"]), row["order_date"], text(row["sku"]))
    return base + ((text(row.get("invoice")),) if kind == "Faturadas" else ())


def raw_rows(kind, filename, company="Mariza"):
    if kind not in TABS:
        raise ValueError("Tipo de espelho inválido.")
    book = load_workbook(filename, read_only=True, data_only=True)
    try:
        source = iter(book.active.values)
        header = next(source, ())
        expected = {
            "Pendentes": {0:"Filial",1:"Data Pedido",4:"Nº Pedido",6:"Data NF",7:"Situação Pedido",
                          8:"Nota Fiscal",9:"Grupo Produto",10:"Produto",21:"Qt. Pend.",29:"Cliente",30:"Nome Fantasia"},
            "Faturadas": {0:"Filial",1:"Data Pedido",2:"Nº Pedido",3:"Data NF",4:"Nota Fiscal",
                          6:"Grupo Produto",7:"Produto",9:"Qt. Faturada",10:"Qt. Ruptura",20:"Cliente",21:"Fantasia"},
            "Rupturas": {0:"Empresa",1:"Filial",2:"Data Pedido",3:"Nº Pedido",4:"Grupo Produto",5:"Produto",
                         6:"Qt. Ruptura",11:"Motivo",12:"Observação"},
        }[kind]
        normalized = [norm(label) for label in header]
        if any(normalized.count(norm(label)) != 1 for label in expected.values()):
            raise ValueError("O arquivo não tem o layout do espelho de transferência selecionado.")
        columns = {index: normalized.index(norm(label)) for index,label in expected.items()}
        if kind == "Faturadas":
            columns[15] = normalized.index("QT. GERAL") if normalized.count("QT. GERAL") == 1 else None
        uf_index = next((i for i, label in enumerate(normalized) if label in {"UF DESTINO", "UF CLIENTE", "UF"}), None)
        city_index = next((i for i, label in enumerate(normalized) if label in {"CIDADE DESTINO", "CIDADE CLIENTE", "CIDADE"}), None)
        seller_index = next((i for i, label in enumerate(normalized)
                             if label in {"VENDEDOR PEDIDO", "VENDEDOR", "CODIGO VENDEDOR", "CODIGO DO VENDEDOR"}), None)
        if kind in {"Pendentes", "Faturadas"} and seller_index is None:
            raise ValueError("Inclua a coluna Vendedor no espelho para confirmar o código 999999 da transferência.")
        result=[]
        for raw_line in source:
            line = {field: raw_line[index] if index is not None and index < len(raw_line) else None
                    for field,index in columns.items()}
            index=1 if kind!="Rupturas" else 2
            if not isinstance(line[index],(datetime,date)):
                continue
            row={field: None if field in QUANTITIES else "" for field in FIELDS}
            if kind=="Pendentes":
                row.update(company=company,origin=text(line[0]),destination=destination(line[30]),order=text(line[4]),order_date=as_date(line[1]),
                           product=text(line[10]),category=text(line[9]),customer=text(line[29])+" | "+text(line[30]),pending_qty=as_number(line[21]),
                           invoice=text(line[8]).strip("- "),invoice_date=as_date(line[6]),erp_status=text(line[7]),status="Digitada")
                if row["pending_qty"] is None or row["pending_qty"]<=0:
                    continue
            elif kind=="Faturadas":
                if not isinstance(line[3],(datetime,date)) or not text(line[4]).strip("- "):
                    continue
                row.update(company=company,origin=text(line[0]),destination=destination(line[21]),order=text(line[2]),order_date=as_date(line[1]),
                           product=text(line[7]),category=text(line[6]),customer=text(line[20])+" | "+text(line[21]),invoice=text(line[4]),invoice_date=as_date(line[3]),
                           invoiced_qty=as_number(line[9]),general_qty=as_number(line[15]),rupture_qty=as_number(line[10]),erp_status="NF informada no BI",status="Faturada")
                if row["invoiced_qty"] is None:
                    row["notes"]=("Qt. Faturada vazia no BI. Conferir Qt. Geral antes de confirmar a expedição." if row["general_qty"] is not None else "Confirme a quantidade da NF antes de registrar a expedição.")
            else:
                row.update(company=text(line[0]),origin=text(line[1]),order=text(line[3]),order_date=as_date(line[2]),product=text(line[5]),category=text(line[4]),
                           rupture_qty=as_number(line[6]),erp_status=text(line[11]) or "Ruptura registrada no BI",status="Ruptura",notes=text(line[12]))
            if seller_index is not None:
                row["seller"] = text(raw_line[seller_index]) if seller_index < len(raw_line) else ""
            if uf_index is not None and uf_index < len(raw_line):
                row["destination_uf"] = text(raw_line[uf_index])
            if city_index is not None and city_index < len(raw_line) and raw_line[city_index]:
                city = destination(raw_line[city_index])
                if city in {recipient for _, recipient in TRANSFER_ROUTES} or norm(row["destination"]) not in DESTINATION_UFS:
                    row["destination"] = city
            uf = norm(row.get("destination_uf"))
            uf = STATE_UFS.get(uf, uf)
            if uf in REGIONAL_UFS and destination_scope({"destination": row["destination"]}) is None:
                row["destination"] = f"{row['destination']} / {uf}" if row["destination"] else uf
            row["sku"]=row["product"].split(" - ",1)[0].strip()
            if not row["order"] or not row["sku"]:
                raise ValueError("Linha sem número do pedido ou SKU.")
            result.append(row)
        if not result:
            raise ValueError("Nenhum item de transferência válido no arquivo.")
        unique={}
        for row in result:
            identity=item_id(kind,row)
            if identity in unique and unique[identity]!=row:
                raise ValueError("Há itens repetidos com valores divergentes. Confira pedido, SKU e nota fiscal no BI.")
            unique[identity]=row
        return list(unique.values())
    finally:
        book.close()


def resolve_destinations(tabs):
    lookup=defaultdict(set)
    for kind in ("Pendentes","Faturadas"):
        for r in tabs.get(kind,[]):
            if r.get("destination"):
                lookup[(norm(r["company"]),norm(r["origin"]),r["order"])].add(r["destination"])
    for row in tabs.get("Rupturas",[]):
        if not row.get("destination"):
            options=lookup[(norm(row["company"]),norm(row["origin"]),row["order"])]
            if len(options)==1:
                row["destination"]=next(iter(options))
    return tabs


def sheet_matrix(records):
    return [list(HEADERS)]+[[row.get(field) for field in FIELDS] for row in records]


def parse_sheet(kind, matrix):
    if matrix and tuple(matrix[0]) != HEADERS:
        return parse_movement_sheet(kind, matrix)
    if not matrix or tuple(matrix[0]) != HEADERS:
        raise ValueError(f"Cabeçalho da aba {kind} divergente.")
    records={}
    for number,line in enumerate(matrix[1:],6):
        if not any(value not in (None,"") for value in line):
            continue
        row={field:line[i] if i<len(line) else None for i,field in enumerate(FIELDS)}
        for field in FIELDS:
            row[field]=as_date(row[field]) if field in DATES else as_number(row[field]) if field in QUANTITIES else text(row[field])
        row["status"]=row["status"] or DEFAULT[kind]
        if not all(row[f] for f in ("company","origin","order","order_date","sku")) or (kind=="Faturadas" and not row["invoice"]):
            raise ValueError(f"{kind}, linha {number}: identificação incompleta.")
        if row["status"] not in STATES[kind]:
            raise ValueError(f"{kind}, linha {number}: status inválido {row['status']}.")
        identity=item_id(kind,row)
        old=records.get(identity)
        if old and old!=row:
            raise ValueError(f"{kind}, linha {number}: item repetido com dados diferentes.")
        records[identity]=row
    return list(records.values())


def movement_layout(kind):
    common = HEADERS[:9]
    mapping = {
        "Pendentes": (("Qtd. referência", "Qtd. faturada", "Qtd. ruptura", "Saldo pendente", "Faturar agora", "Ruptura agora", "Ação", "Situação", "Observações", "ID item", "ID operação"),
                      ("reference_qty", "allocated_invoiced", "allocated_rupture", "pending_qty", None, None, "action", "erp_status", "notes", "source_id", None)),
        "Faturadas": (("NF", "Data NF", "Qtd. faturada", "Qtd. NF confirmada", "Status logística", "Manifesto", "Data manifesto", "Previsão de chegada", "Data recebimento", "Qtd. recebida", "Saldo a receber", "Atenção", "Observações", "ID item", "ID movimento", "Fonte quantidade"),
                     ("invoice", "invoice_date", "invoiced_qty", "confirmed_qty", "status", "manifest", "manifest_date", "eta", "receipt_date", "received_qty", None, "attention", "notes", "source_id", "movement_id", "quantity_source")),
        "Rupturas": (("NF relacionada", "Qtd. ruptura", "Motivo", "Status", "Observações", "ID item", "ID movimento"),
                    ("invoice", "rupture_qty", "reason", "status", "notes", "source_id", "movement_id")),
    }
    titles, fields = mapping[kind]
    return common + titles, FIELDS[:9] + fields


def parse_movement_sheet(kind, matrix):
    titles, fields = movement_layout(kind)
    header = list(matrix[0])
    if len(header) != len(titles) or set(header) != set(titles):
        raise ValueError(f"Cabeçalho da aba {kind} divergente.")
    layout = [fields[titles.index(title)] for title in header]
    confirmed_by_invoice = kind == "Faturadas" and header[5] == "Categoria"
    records = {}
    for number, line in enumerate(matrix[1:], 6):
        if not any(v not in (None, "") for v in line):
            continue
        row = {field: None if field in QUANTITIES else "" for field in FIELDS}
        for field, value in zip(layout, line):
            if field:
                row[field] = as_date(value) if field in DATES else as_number(value) if field in QUANTITIES or field in {"reference_qty", "allocated_invoiced", "allocated_rupture"} else text(value)
        if not all(row.get(f) for f in ("company", "origin", "order", "order_date", "sku", "source_id")):
            raise ValueError(f"{kind}, linha {number}: identificação incompleta.")
        if kind == "Pendentes":
            row["status"] = "Encerrada no BI" if not row["pending_qty"] else "Aguardando carga" if row.get("action") == "Aguardando carga" else "Digitada"
        elif not row.get("movement_id"):
            raise ValueError(f"{kind}, linha {number}: ID do movimento ausente.")
        if confirmed_by_invoice:
            row["legacy_confirmed_qty"] = row["confirmed_qty"]
            row["confirmed_qty"] = row["invoiced_qty"]
        if kind == "Faturadas" and row.get("quantity_source") == "Qt. Geral BI":
            row["general_qty"], row["invoiced_qty"] = row["invoiced_qty"], None
        if row["status"] not in STATES[kind]:
            raise ValueError(f"{kind}, linha {number}: situação inválida.")
        identity = row.get("movement_id") or row["source_id"]
        if identity in records:
            raise ValueError(f"{kind}, linha {number}: movimento duplicado.")
        records[identity] = row
    return list(records.values())


def merge_bi(kind, current, imported, replace_pending=False, company=None, snapshot_origins=None, protected_ids=()):
    rows={item_id(kind,row):dict(row) for row in current}
    incoming={item_id(kind,row) for row in imported}
    if kind=="Pendentes" and replace_pending:
        for identity,row in rows.items():
            if norm(row["company"]).replace(" ","")==norm(company).replace(" ","") and identity not in incoming and identity not in protected_ids and row["status"] in STATES[kind][:2] and (snapshot_origins is None or (norm(row["origin"]) in snapshot_origins and transfer_scope(row) is True)):
                row["status"]="Encerrada no BI"
    for row in imported:
        identity=item_id(kind,row)
        old=rows.get(identity)
        # Campos de logística já informados na planilha prevalecem sobre a nova extração do BI.
        rows[identity]={**row,**{key:old[key] for key in MANUAL if key in old}} if old else dict(row)
        if rows[identity]["status"]=="Encerrada no BI":
            rows[identity]["status"]=DEFAULT[kind]
    return list(rows.values())


def online_transfers_store():
    if os.environ.get("COMERCIAL360_TRANSFERS_ONLINE") != "1":
        return None
    store = TransfersStore.from_environment()
    if store is None:
        raise ValueError("Configure o Supabase para ativar as transferências online.")
    return store


def empty_transfer_snapshot():
    return {"tabs": {kind: [] for kind in TABS}, "checked_at": "", "sheet_url": ""}


def read_online_transfers(store):
    record = store.fetch()
    return (record["revision"], record["snapshot"]) if record else (None, empty_transfer_snapshot())


def update_online_transfers(store, update):
    revision, snapshot = read_online_transfers(store)
    result = update(snapshot)
    store.save(revision, {"revision": str(uuid4()), "snapshot": snapshot})
    return result


def stored_transfer_batches(directory=None):
    directory = directory or QUEUE
    store = online_transfers_store()
    if store is not None and directory in (QUEUE, QUEUE/"aplicadas"):
        field = "archive" if directory != QUEUE else "queue"
        records = store.fields(field).get(field) or {}
        return dict(sorted(records.items()))
    return {path.name: json.loads(path.read_text(encoding="utf-8"))
            for path in sorted(directory.glob("*.json"))}


def archive_transfer_batches(names):
    if any(Path(name).name != name for name in names):
        raise ValueError("Nome de lote inválido")
    store = online_transfers_store()
    if store is not None:
        def archive(snapshot):
            queue = snapshot.setdefault("queue", {})
            archived = snapshot.setdefault("archive", {})
            for name in names:
                if name in queue:
                    archived[name] = queue.pop(name)
        update_online_transfers(store, archive)
        return
    archive = QUEUE/"aplicadas"
    archive.mkdir(exist_ok=True, parents=True)
    for name in names:
        path = QUEUE/name
        if path.exists():
            path.replace(archive/name)


def load_sync(path=SYNC):
    store = online_transfers_store() if path == SYNC else None
    if store is not None:
        return store.fields("tabs", "sheet_url", "checked_at", "source") or empty_transfer_snapshot()
    if not path.exists():
        return empty_transfer_snapshot()
    return json.loads(path.read_text(encoding="utf-8"))


def save_sync(matrices, url, path=SYNC, source="google"):
    tabs=resolve_destinations({kind:parse_sheet(kind,matrices[kind]) for kind in TABS})
    result={"tabs":tabs,"sheet_url":url,"checked_at":datetime.now(timezone.utc).isoformat(),"source":source}
    store = online_transfers_store() if path == SYNC else None
    if store is not None:
        update_online_transfers(store, lambda snapshot: snapshot.update(result))
        return result
    temporary=path.with_suffix(".tmp")
    temporary.write_text(json.dumps(result,ensure_ascii=False),encoding="utf-8")
    temporary.replace(path)
    return result


def stage_import(data):
    filename=text(data.get("name"));kind=data.get("type");company=text(data.get("company"))
    if company not in {"Mariza","Fruta Sul"}:
        raise ValueError("Selecione a empresa de origem da transferência.")
    binary=base64.b64decode(data["content"],validate=True)
    if len(binary)>30*1024*1024:
        raise ValueError("Arquivo maior que 30 MB.")
    try:
        rows=raw_rows(kind,BytesIO(binary),company)
    except (BadZipFile, InvalidFileException, KeyError, OSError) as error:
        raise ValueError("Selecione uma planilha Excel do espelho de transferência. O nome pode ser qualquer um.") from error
    name = datetime.now().strftime("%Y%m%d-%H%M%S-") + uuid4().hex + ".json"
    batch = {"type":kind,"source":Path(filename).name,"company":company,
             "replace_pending":bool(data.get("replace_pending")) if kind=="Pendentes" else False,"rows":rows}
    store = online_transfers_store()
    earlier = list(stored_transfer_batches().values())
    if store is None:
        QUEUE.mkdir(parents=True,exist_ok=True)
        path = QUEUE/name
        temporary = path.with_suffix(".tmp")
        temporary.write_text(json.dumps(batch,ensure_ascii=False),encoding="utf-8")
        temporary.replace(path)
    else:
        update_online_transfers(store, lambda snapshot: snapshot.setdefault("queue", {}).update({name: batch}))
    batches=earlier + [{"type": kind, "rows": rows}]
    preview = regional_batches(load_sync()["tabs"],batches,archived_destination_evidence(batches))[-1]
    return {"type":kind,"count":len(rows),"eligible":len(preview["rows"]),"outside":preview["outside_count"],"unresolved":preview["unresolved_count"],"queued":True}


def logistic_rows(snapshot):
    """Quantidades separadas por situação, sem contar recebimentos como trânsito."""
    rows=[]
    for kind in TABS:
        for r in snapshot["tabs"].get(kind,[]):
            row=dict(r); row["kind"]=kind; row["stage"]=""; row["available_qty"]=0; issue=[]
            row["route_allowed"] = transfer_scope(row)
            if kind=="Pendentes" and row["status"] in STATES[kind][:2]:
                row.update(stage="digitada",available_qty=row.get("pending_qty") or 0)
            elif kind=="Faturadas":
                amount=row.get("confirmed_qty")
                if amount is None:amount=row.get("invoiced_qty")
                if amount is None:amount=row.get("general_qty")
                received=row.get("received_qty")
                row["nf_qty"]=amount
                if row["status"]=="Entregue":
                    if amount is not None and received is not None and received!=amount:
                        issue.append("Recebimento informado diverge da quantidade da NF")
                    row["received_total"]=amount if received is None else received
                    if received is None and amount is not None:
                        issue.append("Recebimento considerado pela quantidade da NF (status Entregue)")
                    if not row.get("receipt_date"):issue.append("Informar data do recebimento")
                elif row["status"]!="Cancelada":
                    if amount is None or (received is not None and received>amount):
                        issue.append("Conferir quantidade da NF e recebida")
                    else:
                        open_qty=max(0,amount-(received or 0))
                        if row["status"] in {"Em trânsito","Recebimento parcial"}:
                            if not row.get("manifest") or not row.get("manifest_date"):
                                issue.append("Informar manifesto e data para confirmar trânsito")
                            elif row.get("invoiced_qty") is None and row.get("confirmed_qty") is None:
                                issue.append("Confirmar a quantidade da NF para considerar no trânsito")
                            elif row["status"]=="Recebimento parcial" and received is None:
                                issue.append("Informar quantidade recebida")
                            else:
                                row.update(stage="transito",available_qty=open_qty)
                        else:
                            row.update(stage="faturada",available_qty=open_qty)
                            issue.append("Expedição não confirmada")
                if row.get("invoiced_qty") is None and row.get("confirmed_qty") is None:
                    issue.append("Quantidade da NF baseada em Qt. Geral BI")
            row["attention"]=". ".join(issue)
            rows.append(row)
    return rows
