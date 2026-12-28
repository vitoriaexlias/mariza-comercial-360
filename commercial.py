"""Importação e vinculação conservadora dos espelhos comerciais."""
from collections import defaultdict, Counter
from datetime import date, datetime
from pathlib import Path
from openpyxl import load_workbook
from commercial_import import source as commercial_source, REPORTS
import json
import re
import unicodedata

HERE = Path(__file__).resolve().parent
SOURCES = HERE.parent / "integracao_protheus" / "fontes_manuais"
PENDING = HERE.parent / "validacao_360" / "Carteira_Sul_Sudeste_20261217.xlsx"
REGIONS = {"PR", "SC", "RS", "SP", "RJ", "MG", "ES"}


def text(value):
    return str(value).strip() if value is not None else ""


def norm(value):
    return " ".join(unicodedata.normalize("NFKD", text(value)).encode("ascii", "ignore").decode().upper().split())


def code(value):
    return text(value).split(" - ", 1)[0].strip()


def name(value):
    return text(value).split(" - ", 1)[-1].strip()


def branch(value):
    # Códigos de filial podem ser reutilizados entre empresas e locais.
    return norm(value)


def order(value):
    raw = text(value)
    return str(int(raw)) if raw.isdigit() else raw


def day(value):
    return value.isoformat()[:10] if isinstance(value, (datetime, date)) else ""


def number(value):
    return float(value) if isinstance(value, (int, float)) else None


def records(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = iter(book.active.values)
        header = tuple(next(rows, ()))
        for index, row in enumerate(rows, 2):
            # A BI export or write-only workbook can omit trailing empty cells.
            # Optional fields must not cause an otherwise valid sale to disappear.
            yield index, tuple(row) + (None,) * max(0, len(header) - len(row))
    finally:
        book.close()


def base_row(kind, path, i, filial, pedido, data, product, category=""):
    return dict(id=kind+":"+str(i), source=path.name, source_row=i, type=kind,
                branch=text(filial), order=text(pedido), date=data, order_date=data,
                sku=code(product), product=text(product), category=text(category),
                customer="", seller="", uf="", quantity=None, weight=None, amount=None,
                discount=None, company="", link="Sem vínculo", status="", invoice="")


def pending_like(path, kind):
    for i, r in records(path):
        if len(r) < 34 or not day(r[1]) or not text(r[4]) or not text(r[10]):
            continue
        row = base_row(kind,path,i,r[0],r[4],day(r[1]),r[10],r[9])
        row.update(customer=text(r[29]), seller=text(r[33]), uf=text(r[25]), link="Informado na origem",
                   quantity=number(r[21]) if kind=="Pendente" else number(r[12]),
                   amount=number(r[23]) if kind=="Pendente" else number(r[15]), weight=number(r[18]),
                   discount=number(r[20]), status=text(r[7]), invoice=text(r[8]),
                   destination=text(r[30]), pending_qty=number(r[21]), pending_amount=number(r[23]),
                   invoiced_qty=number(r[13]), invoice_date=day(r[6]))
        yield row


def classify_returns(data):
    for row in data["rows"]:
        if row["type"]=="Faturado" and row.get("quantity")==0:
            row.update(type="Devolução",status="Devolução")
    counts=Counter((row["type"],row["scope"]) for row in data["rows"])
    data["coverage"]=[dict(type=k[0],scope=k[1],count=v) for k,v in sorted(counts.items())]
    return data


def build(files=None, regional_reference=PENDING):
    cache = None
    if files is None:
        files = {kind: commercial_source(kind) for kind in REPORTS}
        files["Pendente"] = SOURCES / "Espelho Pendente.xlsx"
        signature = {str(p):p.stat().st_mtime_ns for p in [*files.values(), regional_reference]}
        cache = HERE/"historico_cache.json"
    if cache is not None and cache.exists():
        try:
            previous = json.loads(cache.read_text(encoding="utf-8"))
            if previous["signature"] == signature and previous.get("schema")==5:
                return classify_returns(previous["data"])
        except (ValueError, KeyError):
            pass
    result = []
    anchors = defaultdict(list)
    by_invoice = defaultdict(list)
    by_customer = defaultdict(set)
    customer_regions = defaultdict(set)
    by_product = defaultdict(set)

    def anchor(r):
        if r["customer"] or r["seller"]:
            anchors[(branch(r["branch"]),order(r["order"]),r["order_date"])].append(r)
            if r["invoice"] and r.get("invoice_date"):
                by_invoice[(branch(r["branch"]),order(r["invoice"]),r["invoice_date"])].append(r)
            if r["customer"]:
                by_customer[norm(name(r["customer"]))].add(r["customer"])
                if r["uf"]:
                    customer_regions[r["customer"]].add(r["uf"])
        if r["sku"] and r["category"]:
            by_product[r["sku"]].add(r["category"])

    for i,r in records(files["Faturado"]):
        if len(r)<25 or not day(r[3]) or not text(r[2]) or not text(r[7]):
            continue
        row=base_row("Faturado",files["Faturado"],i,r[0],r[2],day(r[3]),r[7],r[6])
        row.update(order_date=day(r[1]),invoice_date=day(r[3]),invoice=text(r[4]),customer=text(r[20]),
                   seller=text(r[23]),uf=text(r[17]),quantity=number(r[9]),weight=number(r[13]),
                   amount=number(r[11]),discount=number(r[14]),price=number(r[8]),table=text(r[24]),
                   status="Faturado",link="Informado na origem")
        anchor(row)
        result.append(row)
    # A carteira regional é a posição utilizada no painel. O espelho anterior serve como
    # referência de vínculo, sem duplicar linhas de demanda.
    for r in pending_like(files["Pendente"],"Pendente"):
        anchor(r)
    for r in pending_like(regional_reference,"Pendente"):
        if r["uf"] in REGIONS and (r["pending_qty"] or 0)>0:
            anchor(r)
    transfers=list(pending_like(files["Transferência"],"Transferência"))
    # Uma transferência tem destinatário interno; preservamos seu cadastro da origem.
    result.extend(transfers)

    def unique_identity(candidates, row):
        if not candidates:
            return None
        same=[r for r in candidates if r["sku"]==row["sku"]]
        selected=same or candidates
        identities={(r["customer"],r["seller"],r["uf"]) for r in selected}
        return next(iter(identities)) if len(identities)==1 else None

    for i,r in records(files["Ruptura"]):
        if len(r)<13 or not day(r[2]) or not text(r[3]) or not text(r[5]):
            continue
        row=base_row("Ruptura",files["Ruptura"],i,r[1],r[3],day(r[2]),r[5],r[4])
        row.update(company=text(r[0]),quantity=number(r[6]),amount=number(r[7]),status=text(r[11]),
                   reason=text(r[11]),department=text(r[10]))
        ident=unique_identity(anchors.get((branch(r[1]),order(r[3]),day(r[2])),[]),row)
        if ident:
            row.update(customer=ident[0],seller=ident[1],uf=ident[2],link="Filial + pedido + data")
        result.append(row)

    for i,r in records(files["Bonificação"]):
        if len(r)<12 or not day(r[1]) or not text(r[3]) or not text(r[8]):
            continue
        row=base_row("Bonificação",files["Bonificação"],i,r[0],r[3],day(r[1]),r[8])
        row.update(invoice=text(r[2]),invoice_date=day(r[1]),customer=text(r[4]),seller=text(r[7]),
                   manager=text(r[5]),supervisor=text(r[6]),amount=number(r[9]),quantity=number(r[10]),
                   status=text(r[11]),link="Cliente e vendedor na origem")
        candidates=by_invoice.get((branch(r[0]),order(r[2]),day(r[1])),[])
        candidates=[a for a in candidates if order(a["order"])==order(r[3])]
        ident=unique_identity(candidates,row)
        if ident and norm(name(ident[0]))==norm(name(row["customer"])):
            row.update(customer=ident[0],uf=ident[2],link="Origem + NF vinculada")
        else:
            matches=by_customer.get(norm(name(row["customer"])),set())
            if len(matches)==1:
                row["customer"]=next(iter(matches))
                if len(customer_regions[row["customer"]])==1:
                    row["uf"]=next(iter(customer_regions[row["customer"]]))
                    row["link"]="Origem + cadastro único no histórico"
        result.append(row)

    for r in result:
        if not r["category"] and len(by_product[r["sku"]])==1:
            r["category"]=next(iter(by_product[r["sku"]]))
        r["scope"]="Sul/Sudeste" if r["uf"] in REGIONS else ("Outra região" if r["uf"] else "UF a conferir")
    counts=Counter((r["type"],r["scope"]) for r in result)
    data=dict(rows=result,coverage=[dict(type=k[0],scope=k[1],count=v) for k,v in sorted(counts.items())])
    if cache is not None:
        temporary=cache.with_suffix(".tmp")
        temporary.write_text(json.dumps(dict(schema=5,signature=signature,data=data),ensure_ascii=False),encoding="utf-8")
        temporary.replace(cache)
    return classify_returns(data)
