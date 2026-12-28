"""Prepara atualizações incrementais da planilha e aplica a leitura verificada."""
import argparse
import json
import re
from datetime import date
from pathlib import Path

import transferencias as t


SHEET_ID = "1VruTOXXS2iIpMqZOZdYFX-XvMdo8DEPiphSi5FK3Tjk"
SHEET_URL = "https://docs.google.com/spreadsheets/d/" + SHEET_ID
SHEETS = {"Pendentes": (254420005, "377551701"), "Faturadas": (2037004671, "1641890776"), "Rupturas": (526056938, "1198230925")}
PLAN = t.HERE / "transferencias_google_plano.json"
INPUT = t.HERE / "transferencias_google_lote.json"


def google_cell(field, value):
    if value in ("", None):
        return {}
    if field in t.DATES:
        serial=(date.fromisoformat(value)-date(1899,12,30)).days
        return {"userEnteredValue":{"numberValue":serial}}
    if field in t.QUANTITIES:
        return {"userEnteredValue":{"numberValue":value}}
    return {"userEnteredValue":{"stringValue":str(value)}}


def source_id(row):
    return "|".join(t.item_id("Pendentes", row))


def quantity(row):
    return row.get("invoiced_qty") if row.get("invoiced_qty") is not None else row.get("general_qty")


def movement_formulas(kind, r, new_layout=False):
    if kind == "Pendentes":
        formulas = {
            10: f'=IF(T{r}="";"";SUMIFS(Faturadas!M$6:M;Faturadas!X$6:X;T{r};Faturadas!O$6:O;"<>Cancelada"))',
            11: f'=IF(T{r}="";"";SUMIFS(Rupturas!L$6:L;Rupturas!P$6:P;T{r};Rupturas!N$6:N;"<>Cancelada"))',
            12: f'=IF(T{r}="";"";IF(Q{r}="Encerrada no BI";0;MAX(0;K{r}-L{r}-M{r})))',
            16: f'=IF(T{r}="";"";IFS(Q{r}="Encerrada no BI";"Encerrada no BI";L{r}+M{r}>K{r};"Atenção: excedeu referência";AND(N{r}>0;L{r}+M{r}>0);"Parcial";N{r}>0;IF(Q{r}="Aguardando carga";"Aguardando carga";"Digitada");AND(L{r}>0;M{r}>0);"Faturada e ruptura";L{r}>0;"Faturada";M{r}>0;"Ruptura";TRUE;"Concluída"))',
        }
        if new_layout:
            moves = dict(zip("JKLM NOPQRS".replace(" ", ""), "SJKLMNOPQR"))
            pattern = re.compile(r"\b([J-S])" + str(r) + r"\b")
            formulas = {i: pattern.sub(lambda m: moves[m.group(1)] + str(r), formula) for i, formula in formulas.items()}
        return formulas
    if kind == "Faturadas":
        if new_layout:
            return {
                19: f'=IF(X{r}="";"";IF(OR(O{r}="Entregue";O{r}="Cancelada");0;MAX(0;M{r}-IF(T{r}="";0;T{r}))))',
                20: f'=IF(X{r}="";"";IFS(O{r}="Cancelada";"";AND(O{r}="Entregue";S{r}="");"Informar data de recebimento";AND(T{r}<>"";T{r}>M{r});"Quantidade recebida excede NF";K{r}="";"Informar NF";AND(OR(O{r}="Em trânsito";O{r}="Recebimento parcial");OR(P{r}="";Q{r}=""));"Informar manifesto e data";AND(O{r}="Recebimento parcial";T{r}="");"Informar quantidade recebida";O{r}="Faturada";"Aguardando expedição";TRUE;""))',
            }
        return {
            19: f'=IF(X{r}="";"";IF(OR(O{r}="Entregue";O{r}="Cancelada");0;MAX(0;IF(N{r}="";M{r};N{r})-IF(T{r}="";0;T{r}))))',
            20: f'=IF(X{r}="";"";IFS(O{r}="Cancelada";"";AND(O{r}="Entregue";S{r}="");"Informar data de recebimento";AND(T{r}<>"";T{r}>IF(N{r}="";M{r};N{r}));"Quantidade recebida excede NF";K{r}="";"Informar NF";AND(OR(O{r}="Em trânsito";O{r}="Recebimento parcial");OR(P{r}="";Q{r}=""));"Informar manifesto e data";AND(OR(O{r}="Em trânsito";O{r}="Recebimento parcial");N{r}="";Z{r}="Qt. Geral BI");"Confirmar quantidade da NF";AND(O{r}="Recebimento parcial";T{r}="");"Informar quantidade recebida";O{r}="Faturada";"Aguardando expedição";TRUE;""))',
        }
    return {9: f'=IF(P{r}="";"";IFERROR(TEXTJOIN(" / ";TRUE;UNIQUE(FILTER(Faturadas!K$6:K;Faturadas!B$6:B=B{r};Faturadas!C$6:C=C{r};Faturadas!E$6:E=E{r};Faturadas!F$6:F=F{r};Faturadas!K$6:K<>"";Faturadas!O$6:O<>"Cancelada")));""))'}


def prepare_movements(matrices, batches):
    """Generate a cell-level plan without replacing logistics fields or old rows."""
    records = {kind: [] for kind in t.TABS}
    for kind in t.TABS:
        for index, line in enumerate(matrices[kind][1:], 6):
            if not any(value not in (None, "") for value in line):
                continue
            records[kind].append({"row": index, "data": t.parse_sheet(kind, [matrices[kind][0], line])[0]})
    requests = []
    next_row = {kind: max((entry["row"] for entry in records[kind]), default=5)+1 for kind in t.TABS}
    position = {kind: [matrices[kind][0].index(title) for title in t.movement_layout(kind)[0]] for kind in t.TABS}
    new_layout = {kind: matrices[kind][0][5] == "Categoria" for kind in t.TABS}

    def write(kind, row, index, value, field=""):
        cell = {"userEnteredValue": {"formulaValue": value}} if field == "formula" else google_cell(field, value)
        requests.append({"updateCells": {"start": {"sheetId": SHEETS[kind][0], "rowIndex": row-1, "columnIndex": position[kind][index]+1}, "rows": [{"values": [cell]}], "fields": "userEnteredValue"}})

    def append(kind, data, cells):
        r = next_row[kind]
        next_row[kind] += 1
        values = [google_cell(field, value) for field, value in cells]
        for index, formula in movement_formulas(kind, r, new_layout[kind]).items():
            values[index] = {"userEnteredValue": {"formulaValue": formula}}
        arranged = [{} for _ in values]
        for index, value in enumerate(values):
            arranged[position[kind][index]] = value
        requests.append({"updateCells": {"start": {"sheetId": SHEETS[kind][0], "rowIndex": r-1, "columnIndex": 1}, "rows": [{"values": arranged}], "fields": "userEnteredValue"}})
        entry = {"row": r, "data": data}
        records[kind].append(entry)
        return entry

    def modify(kind, entry, index, key, value, field=None):
        if entry["data"].get(key) != value:
            write(kind, entry["row"], index, value, field or key)
            entry["data"][key] = value

    def common(data):
        return [(field, data.get(field)) for field in t.FIELDS[:9]]

    def matching(kind, key):
        return [entry for entry in records[kind] if entry["data"]["source_id"] == key]

    # Import invoices/ruptures first, so a pending snapshot can use the new movement totals.
    ordered = [batch for batch in batches if batch["type"] != "Pendentes"] + [batch for batch in batches if batch["type"] == "Pendentes"]
    for batch in ordered:
        kind = batch["type"]
        incoming_ids = set()
        for raw in batch["rows"]:
            row = dict(raw, source_id=source_id(raw))
            key = row["source_id"]
            incoming_ids.add(key)
            candidates = matching(kind, key)
            if kind == "Faturadas":
                amount = quantity(row)
                if amount is None:
                    raise ValueError(f"NF {row['invoice']}: quantidade ausente no BI.")
                matches = [e for e in candidates if e["data"]["invoice"] == row["invoice"]]
                blanks = [e for e in candidates if not e["data"]["invoice"] and e["data"]["status"] != "Cancelada"]
                if not matches and blanks:
                    if len(blanks) != 1 or quantity(blanks[0]["data"]) != amount:
                        raise ValueError(f"Pedido {row['order']}, SKU {row['sku']}: confira o faturamento manual sem NF antes de importar.")
                    matches = blanks
                if len(matches) > 1:
                    raise ValueError(f"NF {row['invoice']}, SKU {row['sku']}: mais de um movimento correspondente.")
                origin = "Qt. Geral BI" if row.get("invoiced_qty") is None else "Qt. Faturada BI"
                if matches:
                    entry = matches[0]
                    # Preserve explicit confirmation, status, manifesto, receipts and observations.
                    modify(kind, entry, 9, "invoice", row["invoice"])
                    modify(kind, entry, 10, "invoice_date", row["invoice_date"])
                    if quantity(entry["data"]) != amount:
                        confirmed = entry["data"].get("legacy_confirmed_qty") if new_layout[kind] else entry["data"].get("confirmed_qty")
                        if confirmed is not None or entry["data"].get("received_qty") is not None:
                            raise ValueError(f"NF {row['invoice']}: quantidade do BI diverge da quantidade confirmada. Confira antes de importar.")
                        write(kind, entry["row"], 11, amount, "invoiced_qty")
                    entry["data"].update(invoiced_qty=row.get("invoiced_qty"), general_qty=row.get("general_qty"))
                    modify(kind, entry, 24, "quantity_source", origin)
                else:
                    row.update(movement_id=key+"|NF|"+row["invoice"], quantity_source=origin)
                    if new_layout[kind] and row.get("notes") == "Qt. Faturada vazia no BI. Conferir Qt. Geral antes de confirmar a expedição.":
                        row["notes"] = ""
                    append(kind, row, common(row)+[("invoice",row["invoice"]),("invoice_date",row["invoice_date"]),("invoiced_qty",amount),("confirmed_qty",None),("status","Faturada"),("",None),("",None),("",None),("",None),("",None),("",None),("",None),("notes",row.get("notes")),("source_id",key),("movement_id",row["movement_id"]),("quantity_source",origin)])
            elif kind == "Rupturas":
                amount = row.get("rupture_qty") or 0
                active = [e for e in candidates if e["data"]["status"] != "Cancelada"]
                existing = sum(e["data"].get("rupture_qty") or 0 for e in active)
                if existing > amount:
                    raise ValueError(f"Pedido {row['order']}, SKU {row['sku']}: ruptura do BI menor que a registrada. Confira antes de importar.")
                if existing < amount:
                    row.update(rupture_qty=amount-existing, movement_id=key+"|RUPTURA|BI|"+str(amount))
                    append(kind, row, common(row)+[("",None),("rupture_qty",amount-existing),("reason",row.get("erp_status")),("status","Ruptura"),("notes",row.get("notes")),("source_id",key),("movement_id",row["movement_id"])])
            else:
                if len(candidates) > 1:
                    raise ValueError(f"Pedido {row['order']}, SKU {row['sku']}: referência pendente duplicada.")
                allocated = sum(quantity(e["data"]) or 0 for e in matching("Faturadas",key) if e["data"]["status"] != "Cancelada")
                allocated += sum(e["data"].get("rupture_qty") or 0 for e in matching("Rupturas",key) if e["data"]["status"] != "Cancelada")
                reference = (row.get("pending_qty") or 0)+allocated
                if candidates:
                    entry=candidates[0]
                    modify(kind, entry, 9, "reference_qty", reference, "pending_qty")
                    if entry["data"].get("action") == "Encerrada no BI":
                        modify(kind, entry, 15, "action", "Digitada")
                else:
                    row.update(reference_qty=reference, action="Digitada")
                    append(kind,row,common(row)+[("pending_qty",reference),("",None),("",None),("",None),("",None),("",None),("action","Digitada"),("",None),("notes",row.get("erp_status")),("source_id",key),("",None)])
        if kind == "Pendentes" and batch.get("replace_pending"):
            origins = set(batch.get("snapshot_origins", [t.norm(row["origin"]) for row in batch["rows"]]))
            protected = {"|".join(key) for key in batch.get("protected_ids", [])}
            for entry in records[kind]:
                data = entry["data"]
                if t.norm(data["company"]) == t.norm(batch["company"]) and t.norm(data["origin"]) in origins and data["source_id"] not in incoming_ids and data["source_id"] not in protected and t.destination_scope(data) is True:
                    modify(kind, entry, 15, "action", "Encerrada no BI")
    for kind, r in next_row.items():
        original_end = max(200, 4+len(matrices[kind]))
        if r-1 > original_end:
            sheet_id, table_id = SHEETS[kind]
            if r-1 > 1000:
                requests.insert(0, {"appendDimension": {"sheetId": sheet_id, "dimension": "ROWS", "length": r-1000+500}})
            requests.append({"updateTable": {"table": {"tableId": table_id, "range": {"sheetId": sheet_id, "startRowIndex": 4, "endRowIndex": r-1, "startColumnIndex": 1, "endColumnIndex": 1+len(matrices[kind][0])}}, "fields": "range"}})
    return requests, {kind: len(entries) for kind, entries in records.items()}


def prepare(data):
    matrices=data["matrices"]
    current={kind:t.parse_sheet(kind,matrices[kind]) for kind in t.TABS}
    updated={kind:list(rows) for kind,rows in current.items()}
    files = t.stored_transfer_batches()
    raw_batches = list(files.values())
    batches = t.regional_batches(current,raw_batches,t.archived_destination_evidence(raw_batches))
    for batch in batches:
        if batch["unresolved_count"]:
            # A partially classified file may be retried once matching transfer exports arrive.
            # Its incomplete coverage must not close pending items during a later retry.
            batch["replace_pending"] = False
    queue = [name for name, batch in zip(files, batches) if not batch["unresolved_count"]]
    deferred = [name for name, batch in zip(files, batches) if batch["unresolved_count"]]
    scope_summary = {"eligible": sum(len(b["rows"]) for b in batches), "outside": sum(b["outside_count"] for b in batches), "unresolved": sum(b["unresolved_count"] for b in batches)}
    if any(tuple(matrices[kind][0]) != t.HEADERS for kind in t.TABS):
        requests, counts = prepare_movements(matrices, batches)
        return {"spreadsheet_id": SHEET_ID, "requests": requests, "queue": queue, "deferred": deferred, "regional_scope": scope_summary, "expected_counts": counts}
    for incoming in batches:
        kind=incoming["type"]
        updated[kind]=t.merge_bi(kind,updated[kind],incoming["rows"],incoming.get("replace_pending",False),incoming.get("company"),incoming["snapshot_origins"],incoming["protected_ids"])
    t.resolve_destinations(updated)
    requests=[]
    for kind in t.TABS:
        if not files:
            continue
        sheet_id,table_id=SHEETS[kind]
        originals={t.item_id(kind,r):r for r in current[kind]}
        positions={}
        for i,line in enumerate(matrices[kind][1:],5):
            if not any(v not in (None,"") for v in line):
                continue
            row=t.parse_sheet(kind,[list(t.HEADERS),line])[0]
            identity=t.item_id(kind,row)
            if identity in positions:
                raise ValueError(f"Aba {kind}: remova a linha duplicada antes de importar novos espelhos.")
            positions[identity]=i
        next_row=4+len(matrices[kind])
        for row in updated[kind]:
            identity=t.item_id(kind,row)
            if identity not in positions:
                requests.append({"updateCells":{"start":{"sheetId":sheet_id,"rowIndex":next_row,"columnIndex":1},
                    "rows":[{"values":[google_cell(field,row.get(field)) for field in t.FIELDS]}],"fields":"userEnteredValue"}})
                next_row+=1
            else:
                original=originals[identity]
                for i,field in enumerate(t.FIELDS):
                    if original.get(field)!=row.get(field):
                        # Atualiza apenas a célula modificada, preservando notas e campos manuais.
                        requests.append({"updateCells":{"start":{"sheetId":sheet_id,"rowIndex":positions[identity],"columnIndex":i+1},
                            "rows":[{"values":[google_cell(field,row.get(field))]}],"fields":"userEnteredValue"}})
        if next_row>4+len(matrices[kind]):
            if next_row>1000:
                requests.insert(0,{"updateSheetProperties":{"properties":{"sheetId":sheet_id,"gridProperties":{"rowCount":next_row+500}},"fields":"gridProperties.rowCount"}})
            requests.append({"updateTable":{"table":{"tableId":table_id,"range":{"sheetId":sheet_id,"startRowIndex":4,"endRowIndex":next_row,"startColumnIndex":1,"endColumnIndex":25}},"fields":"range"}})
    return {"spreadsheet_id":SHEET_ID,"requests":requests,"queue":queue,"deferred":deferred,"regional_scope":scope_summary,"expected_counts":{k:len(v) for k,v in updated.items()}}


def confirm_sheet(data, plan):
    """Archive BI files confirmed in Google Sheets, without updating the platform."""
    counts={k:len(t.parse_sheet(k,data["matrices"][k])) for k in t.TABS}
    if counts!=plan["expected_counts"]:
        raise ValueError("Contagens da planilha divergentes do plano. Fila preservada para conferência.")
    if prepare(data)["requests"]:
        raise ValueError("A planilha ainda apresenta alterações pendentes no lote. Fila preservada para conferência.")
    t.archive_transfer_batches(plan["queue"])
    return counts


def apply(data, plan=None):
    counts=confirm_sheet(data,plan) if plan else {k:len(t.parse_sheet(k,data["matrices"][k])) for k in t.TABS}
    t.save_sync(data["matrices"],SHEET_URL)
    return counts


if __name__=="__main__":
    parser=argparse.ArgumentParser()
    parser.add_argument("action",choices=["plan","confirm-sheet","apply"])
    parser.add_argument("--input",type=Path,default=INPUT)
    parser.add_argument("--confirmar-lotes",action="store_true")
    args=parser.parse_args()
    data=json.loads(args.input.read_text(encoding="utf-8"))
    if args.action=="plan":
        plan=prepare(data)
        PLAN.write_text(json.dumps(plan,ensure_ascii=False),encoding="utf-8")
        print(json.dumps({k:v for k,v in plan.items() if k!="requests"}|{"request_count":len(plan["requests"])},ensure_ascii=False))
    elif args.action=="confirm-sheet":
        plan=json.loads(PLAN.read_text(encoding="utf-8"))
        print(json.dumps(confirm_sheet(data,plan),ensure_ascii=False))
    else:
        plan=json.loads(PLAN.read_text(encoding="utf-8")) if args.confirmar_lotes else None
        print(json.dumps(apply(data,plan),ensure_ascii=False))
