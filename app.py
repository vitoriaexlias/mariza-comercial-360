"""Carteira comercial local. Execute com Python e openpyxl."""
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from decimal import Decimal, InvalidOperation
from pathlib import Path
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlencode, parse_qs, urlsplit
from urllib.request import Request, urlopen
from datetime import date, datetime, timezone
from calendar import monthrange
from io import BytesIO
import base64
import json
import gzip
import hmac
import os
import re
import threading
import time
import unicodedata
from tempfile import TemporaryDirectory
import csv
from io import StringIO
from itertools import islice
from zipfile import BadZipFile, is_zipfile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from commercial import build as build_commercial
from commercial_import import REPORTS, import_report, import_request as import_commercial_report
from history_store import HISTORY_KEYS, MAX_UPLOAD, HistoryStore
import cadastros
import transferencias
import transferencias_google
from analytics import update as update_analytics
from sd2 import import_request as import_sd2, summary as sd2_summary
from uuid import uuid4
from pending_store import AdministrationStore, PendingConflict, PendingStore, StockStore

HERE = Path(__file__).resolve().parent
SOURCES = HERE.parent / "integracao_protheus" / "fontes_manuais"
PENDING = HERE.parent / "validacao_360" / "Carteira_Sul_Sudeste_20261217.xlsx"
IMPORTED_PENDING = HERE / "carteira_importada.xlsx"
CONNECTOR_FILE = HERE / "estoque_conector.json"
CONFIG = Path.home() / "Documents/Codex/2026-11-05/use-o-google-chrome-navegador-padr/work/previa-mariza/cloud-config.js"
BRANCHES = ("Castanhal", "Guarulhos")
MANUAL_STOCK_HEADERS = {
    "Castanhal": ("Saldo disponível", {"SALDO DISPONIVEL", "ESTOQUE DISPONIVEL", "DISPONIVEL", "QTD DISPONIVEL"}),
    "Guarulhos": ("Saldo físico", {"SALDO FISICO", "ESTOQUE FISICO", "QTD FISICA"}),
}
REGIONS = {"PR", "SC", "RS", "SP", "RJ", "MG", "ES"}
LOCK = threading.RLock()


def dec(value):
    return Decimal(str(value or 0))


def sku(value):
    return str(value or "").split(" - ", 1)[0].strip()


def workbook_rows(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        yield from book.active.values
    finally:
        book.close()


def read_pending(path=PENDING):
    lines = []
    rows = workbook_rows(path)
    header = [cadastros.norm(value) for value in next(rows, ())]
    required = ("Filial", "Data Pedido", "Nº Pedido", "Grupo Produto", "Produto",
                "Preço", "% Desc.", "Qt. Pend.", "Vl. Pend.", "UF", "Cliente", "Vendedor Pedido")
    if any(header.count(cadastros.norm(name)) != 1 for name in required):
        raise ValueError("O arquivo precisa ter o mesmo cabeçalho do Espelho Pendente do BI.")
    columns = {name: header.index(cadastros.norm(name)) for name in required}
    for name in ("Tabela de Preço", "Situação Pedido"):
        normalized = cadastros.norm(name)
        if header.count(normalized) == 1:
            columns[name] = header.index(normalized)
    for index, row in enumerate(rows, 2):
        def cell(name):
            column = columns.get(name)
            return row[column] if column is not None and column < len(row) else None

        uf, order = cell("UF"), cell("Nº Pedido")
        if uf not in REGIONS or not order or dec(cell("Qt. Pend.")) <= 0:
            continue
        seller = cell("Vendedor Pedido")
        if sku(seller) in {"110932", transferencias.TRANSFER_SELLER} or re.search(r"E[\s-]?COMM?ERCE|E[\s-]?COMMECE", str(seller), re.I):
            continue
        origin = str(cell("Filial"))
        product = cell("Produto")
        reported_price, reported_discount = cell("Preço"), cell("% Desc.")
        price = dec(reported_price) if isinstance(reported_price, (int, float)) else None
        discount = dec(reported_discount) if isinstance(reported_discount, (int, float)) else None
        reference = price / (1 - discount) if price is not None and discount is not None and -1 <= discount < 1 else None
        lines.append(dict(id=str(index), order=str(order), order_key=origin + "|" + str(order),
                          date=str(cell("Data Pedido"))[:10], origin=origin, base="Guarulhos", sku=sku(product),
                          product=str(product), category=str(cell("Grupo Produto") or ""),
                          demand=dec(cell("Qt. Pend.")), value=dec(cell("Vl. Pend.")),
                          price=price, reference_price=reference, uf=uf, customer=str(cell("Cliente")),
                          seller=str(seller), discount=discount, table=cell("Tabela de Preço"), status=cell("Situação Pedido")))
    return sorted(lines, key=lambda r: (r["date"], r["origin"], r["order"], int(r["id"])))


def stock_file_rows(raw, product_label=False):
    if is_zipfile(BytesIO(raw)):
        try:
            yield from workbook_rows(BytesIO(raw))
        except (BadZipFile, InvalidFileException, KeyError, OSError, ValueError) as error:
            raise ValueError("Não foi possível ler a planilha Excel. Exporte como XLSX ou CSV.") from error
        return
    if raw.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        try:
            import xlrd
        except ImportError as error:
            raise ValueError("Para importar Excel antigo neste ambiente, exporte o arquivo como XLSX ou CSV.") from error
        try:
            book = xlrd.open_workbook(file_contents=raw, on_demand=True)
            try:
                sheet = book.sheet_by_index(0)
                for number in range(sheet.nrows):
                    yield sheet.row_values(number)
            finally:
                book.release_resources()
        except (xlrd.XLRDError, OSError, IndexError) as error:
            raise ValueError("Não foi possível ler o arquivo XLS. Exporte como XLSX ou CSV.") from error
        return
    try:
        source = raw.decode("utf-16" if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig")
    except UnicodeDecodeError:
        source = raw.decode("cp1252", errors="replace")
    if "\0" in source or not source.strip():
        raise ValueError("Selecione uma planilha Excel ou um arquivo de texto com colunas separadas.")
    # The first lines can contain the report title before the real header.
    sku_headers = {"SKU", "CODIGO", "CODIGO DO PRODUTO"}
    if product_label:
        sku_headers.add("PRODUTO")
    for line in islice(StringIO(source), 20):
        for delimiter in (";", "\t", ",", "|"):
            header = next(csv.reader([line], delimiter=delimiter))
            if len(header) > 1 and any(cadastros.norm(value) in sku_headers for value in header):
                yield from csv.reader(StringIO(source), delimiter=delimiter)
                return
    raise ValueError("Formato de estoque não reconhecido. Use Excel, CSV, TSV ou TXT com colunas de SKU e saldo.")


def stock_unit(value, branch):
    unit = cadastros.norm(value)
    if unit == "A CONFERIR" or (branch == "Guarulhos" and unit == "MARIZA FOODS - GUARULHOS"):
        return ""
    return unit


def catalog_unit(candidates):
    return next(iter(candidates)) if len(candidates) == 1 else None


def stock_complete_branches(snapshot):
    if "complete_branches" in snapshot:
        return set(snapshot["complete_branches"])
    return {row[1] for row in snapshot["stocks"]} if snapshot.get("complete") else set()


def read_manual_stock(data, known_units=None, previous_stocks=()):
    branch = data.get("branch")
    if branch not in MANUAL_STOCK_HEADERS:
        raise ValueError("Escolha Castanhal ou Guarulhos.")
    filename = str(data.get("name", ""))
    raw = base64.b64decode(data.get("content", ""), validate=True)
    if not raw or len(raw) > 30 * 1024 * 1024:
        raise ValueError("Selecione um arquivo de estoque de até 30 MB.")
    quantity_label, quantity_headers = MANUAL_STOCK_HEADERS[branch]
    rows = stock_file_rows(raw, product_label=branch == "Castanhal")
    columns = {}
    report_branch = ""
    combined_product = False
    wms_report = False
    for row_number, row in enumerate(rows, 1):
        if row_number > 20:
            break
        header = {cadastros.norm(value): i for i, value in enumerate(row) if value is not None}
        columns = {
            "sku": next((i for label, i in header.items() if label in {"SKU", "CODIGO", "CODIGO DO PRODUTO"}), None),
            "unit": next((i for label, i in header.items() if label in {"UM", "U.M.", "UND", "UNIDADE", "UNIDADE DE MEDIDA"}), None),
            "quantity": next((i for label, i in header.items() if label in quantity_headers), None),
            "branch": header.get("FILIAL", header.get("BASE")),
        }
        combined_product = branch == "Castanhal" and columns["sku"] is None and "PRODUTO" in header
        if combined_product:
            columns["sku"] = header["PRODUTO"]
        wms_report = branch == "Guarulhos" and {
            "UNIDADE", "CODIGO DO PRODUTO", "SALDO FISICO", "SALDO RESERVADO", "SALDO DISPONIVEL"
        } <= header.keys()
        if wms_report:
            columns["branch"] = header["UNIDADE"]
            if columns["unit"] == header["UNIDADE"]:
                columns["unit"] = None
        if columns["sku"] is not None and columns["quantity"] is not None:
            break
        if len(row) >= 2 and cadastros.norm(row[0]) == "FILIAL":
            report_branch = cadastros.norm(row[1])
    else:
        columns = {}
    if columns.get("sku") is None or columns.get("quantity") is None:
        raise ValueError(f"O arquivo de {branch} precisa das colunas SKU e {quantity_label}.")
    default_unit = cadastros.norm(data.get("unit"))
    if combined_product and report_branch and not re.search(r"\bCASTANHAL\b", report_branch):
        raise ValueError("O relatório selecionado não corresponde à filial de Castanhal.")
    previous_units = {str(code): value for code, stock_branch, unit, _ in previous_stocks
                      if stock_branch == branch and (value := stock_unit(unit, branch))}
    known_units = known_units or {}
    catalog_stock = combined_product or wms_report
    if not catalog_stock and columns["unit"] is None and not default_unit:
        raise ValueError("Inclua a coluna UM ou informe a unidade se ela for a mesma para todo o arquivo.")
    stocks = []
    seen = set()
    for line_number, row in enumerate(rows, row_number + 1):
        def cell(name):
            index = columns[name]
            return row[index] if index is not None and index < len(row) else None
        if not any(value is not None and str(value).strip() for value in row):
            continue
        product = cadastros.text(cell("sku"))
        if combined_product:
            label = cadastros.norm(product)
            if label in {"TOTAL", "TOTAL GERAL"} or label.startswith("FILTROS APLICADOS"):
                continue
            if not re.fullmatch(r"[^\s]+ - .+", product):
                raise ValueError(f"Linha {line_number}: o campo Produto precisa conter o SKU e a descrição.")
        code = sku(product)
        unit = stock_unit(cell("unit"), branch) or default_unit
        if catalog_stock and not unit:
            candidates = known_units.get(code, set())
            unit = catalog_unit(candidates) if candidates else previous_units.get(code)
            unit = unit or "A CONFERIR"
        branch_label = cadastros.norm(cell("branch"))
        other_branch = next(name for name in BRANCHES if name != branch)
        if other_branch.upper() in branch_label:
            raise ValueError(f"Linha {line_number}: o arquivo contém estoque de {other_branch}.")
        if wms_report and not re.search(r"\bGUARULHOS\b", branch_label):
            raise ValueError(f"Linha {line_number}: a unidade do WMS precisa ser Guarulhos.")
        if not code or not unit or code in seen:
            raise ValueError(f"Linha {line_number}: SKU ou unidade ausente, ou SKU duplicado ({code}).")
        raw_balance = cadastros.text(cell("quantity"))
        if "," in raw_balance:
            raw_balance = raw_balance.replace(".", "").replace(",", ".")
        try:
            balance = Decimal(raw_balance)
        except InvalidOperation:
            raise ValueError(f"Linha {line_number}: {quantity_label.lower()} inválido.") from None
        if not balance.is_finite():
            raise ValueError(f"Linha {line_number}: {quantity_label.lower()} inválido.")
        stocks.append([code, branch, unit, str(balance)])
        seen.add(code)
    if not stocks:
        raise ValueError("O arquivo não contém linhas de estoque.")
    return branch, stocks, Path(filename).name


def read_prices():
    companies = {"Mariza", "Frutasul"}
    rows = workbook_rows(SOURCES / "PRODUTOS POR TABELA.xlsx")
    next(rows)
    prices = []
    for index, row in enumerate(rows, 2):
        if len(row) > 12 and row[1] in companies and row[5] and isinstance(row[6], (int, float)):
            prices.append(dict(id="price:"+str(index),company=row[1], item=sku(row[2]), sku=sku(row[3]), product=row[4],
                               table=row[5], price=row[6], group=row[7], factor=row[8],
                               unit=row[10], active=row[12],history=[]))
    return prices


def read_sellers():
    rows = workbook_rows(SOURCES / "lista de vendedores.xlsx")
    for row in rows:
        if row and row[0] == "Codigo" and row[1] == "Nome":
            break
    return [dict(id="seller:"+str(i),code=sku(r[0]), name=r[1], supervisor=r[19], manager=r[20],
                 commission=r[26], active=r[60], status=r[62],is_supervisor=r[57])
            for i,r in enumerate(rows,8) if len(r)>62 and r[0] and r[1] and str(r[0]).strip().isdigit()]


def commercial_history(path=None):
    totals = defaultdict(lambda: [Decimal(0), Decimal(0), Decimal(0), 0])
    rows = workbook_rows(path or SOURCES / "Espelho Faturado.xlsx")
    next(rows)
    for r in rows:
        if len(r) < 25 or r[17] not in REGIONS or not r[3] or not hasattr(r[3], "year"):
            continue
        period = str(r[3])[:7]
        key = (period, str(r[23]), str(r[20]), str(r[17]))
        item = totals[key]
        item[0] += dec(r[11])
        item[1] += dec(r[9])
        if isinstance(r[14], (int,float)):
            item[2] += dec(r[14])
            item[3] += 1
    return [dict(month=k[0], seller=k[1], customer=k[2], uf=k[3], invoiced=v[0],
                 quantity=v[1], discount_sum=v[2], discount_count=v[3]) for k,v in sorted(totals.items())]


def credentials():
    url, key = os.getenv("CATEGORY_URL"), os.getenv("CATEGORY_PUBLIC_KEY")
    if url and key:
        return url, key
    content = CONFIG.read_text(encoding="utf-8")
    return re.search(r'url:"([^"]+)"', content)[1], re.search(r'key:"([^"]+)"', content)[1]


def category_snapshot():
    url, key = credentials()
    def request(table, params):
        endpoint = url.rstrip("/") + "/rest/v1/" + table + "?" + urlencode(params)
        headers = {"apikey": key}
        if not key.startswith("sb_publishable_"):
            headers["Authorization"] = "Bearer " + key
        with urlopen(Request(endpoint, headers=headers), timeout=15) as response:
            return json.load(response)
    head = request("mariza_snapshot_heads", {"dataset_key": "eq.stock-orders", "select": "version"})[0]
    record = request("mariza_snapshots", {"dataset_key": "eq.stock-orders", "version": "eq."+str(head["version"]),
                       "select": "version,created_at,stocks:payload->stocks,orders:payload->orders,complete:payload->complete"})[0]
    return dict(version=record["version"], created_at=record["created_at"], complete=record["complete"],
                stocks=[[r["sku"],r["branch"],r["measure"],r["physical"]] for r in record["stocks"]
                        if r["branch"] in BRANCHES],
                castanhal_available=castanhal_supply(record["stocks"],record["orders"]))


def castanhal_supply(stocks, orders):
    """Saldo disponível da Gestão de Categoria: físico menos carteira destinada à base."""
    if not isinstance(orders, list):
        return None
    def norm(value):
        return re.sub(r"[^A-Z0-9]", "", unicodedata.normalize("NFD", str(value or "")).upper())
    regions = {"AMAPA":"AP", "CANALINDIRETO":"AC AM AP MA PA PI", "CENTROOESTE":"DF GO MS MT",
               "EXTERIOR":"EX", "NORDESTEIV":"MA PI", "NORTEIII":"PA", "NORTEII":"AC AM RO RR",
               "NORTEI":"AP PA TO", "PARAGRANDESCONTAS":"PA AP", "PARA":"PA", "NORTE":"AC AP AM PA RO RR TO"}
    demand = defaultdict(Decimal)
    for order in orders:
        if re.search(r"e[\s-]?comm?erce", " ".join(str(order.get(k) or "") for k in ("channel","region","sourceRegion")), re.I):
            continue
        uf = str(order.get("uf") or "").strip().upper()
        region = norm(order.get("region"))
        if uf == "CE":
            routed = bool(re.fullmatch(r"(?:(?:0?1)?(?:FILIAL)?CASTANHAL(?:PA)?(?:0?1)?|0?1)", norm(order.get("sourceBranch"))))
        else:
            prefix = next((r for r in ("NORDESTEIII","NORDESTEIV","NORDESTEII","NORDESTEI",*regions) if region.startswith(r)), "")
            routed = uf in regions.get(prefix, "").split()
        if routed:
            demand[str(order["sku"])] += dec(order["qty"])
    return {str(r["sku"]):float(dec(r["physical"])-demand[str(r["sku"])]) for r in stocks if r["branch"]=="Castanhal"}


def load_json(path, default):
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else default


def save_json(path, value):
    temporary = path.with_suffix(".tmp")
    temporary.write_text(json.dumps(value, ensure_ascii=False, default=str), encoding="utf-8")
    temporary.replace(path)


def allocate(lines, stocks, overrides, units, complete=False, logistics=(), castanhal_available=None, priority_orders=(),
             castanhal_units=None):
    available = {}
    for code, branch, unit, quantity in stocks:
        key = (str(code), branch)
        if key in available:
            raise ValueError("Saldo duplicado: "+str(key))
        candidates = castanhal_units if branch == "Castanhal" and castanhal_units is not None else units
        unit = stock_unit(unit, branch) or catalog_unit(candidates.get(str(code), set()))
        available[key] = (unit, dec(quantity))
    published_branches = {branch for _, branch in available}
    complete_branches = published_branches if complete is True else set(complete or ()) & published_branches
    def physical(code, branch):
        if (code,branch) in available:
            return available[(code,branch)][1]
        if branch in complete_branches:
            return Decimal(0)
        return None
    remaining = {k: max(Decimal(0), v[1]) for k,v in available.items() if k[1]!="Castanhal"}
    supply = castanhal_available or {}
    for code,branch in available:
        if branch=="Castanhal" and code in supply:
            remaining[(code,branch)]=max(Decimal(0),dec(supply[code]))
    def castanhal_balance(code):
        if code in supply:
            return dec(supply[code])
        return Decimal(0) if castanhal_available is not None and physical(code,"Castanhal")==0 else None
    priority_keys=set(priority_orders)
    # Stable partition: selected orders receive all coverage sources first,
    # preserving the original chronological order within each group.
    ordered_lines=sorted(lines,key=lambda line:line["order_key"] not in priority_keys)
    results = []
    for line in ordered_lines:
        row = dict(line)
        base = overrides.get(row["order_key"]) or row["base"]
        code = row["sku"]
        key = (code, base)
        unit = catalog_unit(units.get(code, set()))
        if key not in available and physical(code,base) is not None and unit:
            available[key]=(unit,Decimal(0))
            remaining[key]=Decimal(0)
        known = key in remaining and unit is not None and available[key][0] == unit and (base!="Castanhal" or castanhal_balance(code) is not None)
        row.update(base=base, unit=unit, physical=physical(code,base),priority=row["order_key"] in priority_keys,
                   stock_guarulhos=physical(code,"Guarulhos"), stock_castanhal=castanhal_balance(code),
                   before=None, served=None, shortage=None, after=None,
                   transfer=None, after_transfer=None,
                   stock_issue="" if known else ("UM a conferir" if unit is None else "UM divergente" if key in available else "Saldo não publicado"))
        if known:
            before = remaining[key]
            served = min(before, row["demand"])
            remaining[key] -= served
            row.update(before=before, served=served, shortage=row["demand"]-served, after=remaining[key])
        results.append(row)
    # Quantidades já digitadas ou faturadas ficam separadas do estoque físico.
    pools=defaultdict(list)
    ruptures=defaultdict(list)
    for movement in logistics:
        if transferencias.transfer_scope(movement) is not True:
            continue
        recipient = transferencias.destination(movement["destination"])
        if movement.get("kind")=="Rupturas" and movement.get("status")=="Ruptura":
            ruptures[(recipient,movement["sku"])].append(movement)
        stage=movement.get("stage")
        if not stage or not movement.get("available_qty"):
            continue
        quantity=dec(movement["available_qty"])
        pools[(recipient,movement["sku"],stage)].append([movement,quantity])
        if stage=="digitada" and "CASTANHAL" in movement["origin"].upper():
            key=(movement["sku"],"Castanhal")
            if key in remaining:
                remaining[key]=max(Decimal(0),remaining[key]-quantity)
    for movements in pools.values():
        movements.sort(key=lambda entry:(entry[0].get("eta") or "9999-12-31",entry[0].get("order_date",""),entry[0].get("invoice", "")))
    # O saldo disponível de Castanhal é consumido antes de sugerir novas transferências.
    for row in results:
        key = (row["sku"], "Castanhal")
        row.update(in_transit=None,entered_transfer=None,invoiced_transfer=None,after_transit=None,logistic_refs=[],transfer_ruptures=[])
        if row["base"] not in {"Guarulhos", "Pelotas"} or row["shortage"] is None:
            continue
        need=row["shortage"]
        row["transfer_ruptures"]=[{k:r.get(k) for k in ("order","rupture_qty","origin","destination","notes")} for r in ruptures.get((row["base"],row["sku"]),[])]
        for stage,field in (("transito","in_transit"),("faturada","invoiced_transfer"),("digitada","entered_transfer")):
            allocated=Decimal(0)
            for entry in pools[(row["base"],row["sku"],stage)]:
                used=min(need,entry[1])
                if used<=0:
                    continue
                allocated+=used;need-=used;entry[1]-=used
                ref={k:entry[0].get(k) for k in ("origin","destination","order","invoice","invoice_date","manifest","manifest_date","eta","status","attention","nf_qty","received_qty","received_total","available_qty")}
                ref["allocated_qty"]=used
                row["logistic_refs"].append(ref)
            row[field]=allocated
            if stage=="transito":row["after_transit"]=need
        if need == 0:
            row.update(transfer=Decimal(0),after_transfer=Decimal(0))
        elif row["base"] == "Guarulhos" and key in remaining and available[key][0] == row["unit"]:
            transfer = min(remaining[key], need)
            remaining[key] -= transfer
            row.update(transfer=transfer, after_transfer=need-transfer)
        elif row["base"] == "Guarulhos" and key not in available and castanhal_balance(row["sku"]) == 0:
            row.update(transfer=Decimal(0),after_transfer=need)
    return results


def json_default(value):
    if isinstance(value, Decimal):
        return float(value)
    raise TypeError(type(value).__name__)


COVERAGE_LABELS = {"local":"Completo com estoque local", "transit":"Completo com trânsito",
                   "planned":"Completo com transferências previstas", "additional":"Completo com transferência adicional",
                   "incomplete":"Ainda falta saldo", "unknown":"A conferir"}


def classify_order(rows):
    epsilon=Decimal("0.00000001")
    def covered(row, fields):
        return row["shortage"]-sum(dec(row.get(f)) for f in fields)<=epsilon
    if any(r["shortage"] is None for r in rows):
        return "unknown"
    for status, fields in (("local",()), ("transit",("in_transit",)),
                           ("planned",("in_transit","invoiced_transfer","entered_transfer"))):
        if all(covered(r,fields) for r in rows):
            return status
    if all(r["shortage"]<=epsilon or (r["after_transfer"] is not None and r["after_transfer"]<=epsilon) for r in rows):
        return "additional"
    return "unknown" if any(r["shortage"]>epsilon and r["after_transfer"] is None for r in rows) else "incomplete"


def complete_order_export(rows, keys):
    grouped=defaultdict(list)
    for row in rows:
        grouped[row["order_key"]].append(row)
    workbook=Workbook()
    summary=workbook.active
    summary.title="Pedidos completos"
    detail=workbook.create_sheet("Itens e cobertura")
    transfer=workbook.create_sheet("Transferir de Castanhal")
    summary.append(["Pedido","Filial","Cliente","Base","Cobertura","Itens","Valor pendente","Prioridade manual"])
    detail.append(["Pedido","Filial","Cliente","Base","Categoria","SKU","Produto","UM","Pendente","Atende na base","Guarulhos atende","Em trânsito","Faturada","Digitada","Transferir de Castanhal","Cobertura","Prioridade manual"])
    transfer.append(["Categoria","SKU","Produto","UM","Quantidade adicional a transferir"])
    totals=defaultdict(Decimal)
    for key, items in grouped.items():
        status=classify_order(items)
        if key not in keys or status in {"incomplete","unknown"}:
            continue
        first=items[0]
        summary.append([first["order"],first["origin"],first["customer"],first["base"],COVERAGE_LABELS[status],len(items),sum(r["value"] for r in items),"Sim" if first.get("priority") else "Não"])
        for r in items:
            detail.append([r["order"],r["origin"],r["customer"],r["base"],r["category"],r["sku"],r["product"],r["unit"],r["demand"],r["served"],r["served"] if r["base"]=="Guarulhos" else 0,dec(r["in_transit"]),dec(r["invoiced_transfer"]),dec(r["entered_transfer"]),dec(r["transfer"]),COVERAGE_LABELS[status],"Sim" if r.get("priority") else "Não"])
            if dec(r["transfer"])>0:
                totals[(r["category"],r["sku"],r["product"],r["unit"])]+=dec(r["transfer"])
    for fields, quantity in sorted(totals.items()):
        transfer.append([*fields,quantity])
    for sheet in workbook:
        sheet.freeze_panes="A2"
        sheet.auto_filter.ref=sheet.dimensions
        for cell in sheet[1]:
            cell.font=Font(bold=True,color="FFFFFF")
            cell.fill=PatternFill("solid",fgColor="741720")
        for column in sheet.columns:
            sheet.column_dimensions[column[0].column_letter].width=min(55,max(16,max(len(str(c.value or "")) for c in column)+3))
            for cell in column[1:]:
                if cell.data_type=="f":
                    cell.data_type="s"
                if cell.data_type=="n":
                    cell.number_format='#,##0.00' if sheet==summary and cell.column==7 else '#,##0'
    result=BytesIO()
    workbook.save(result)
    return result.getvalue()


def transfer_product_export(rows, selected_lines, priority_only=False):
    """Export new transfers allocated to the exact lines in the current chart."""
    def line_key(row):
        return (str(row["id"]),str(row["order_key"]),str(row["sku"]),str(row["unit"] or ""))

    grouped=defaultdict(list)
    for row in rows:
        grouped[row["order_key"]].append(row)
    selected=[r for r in rows if r["base"]=="Guarulhos" and dec(r["transfer"])>0 and line_key(r) in selected_lines]
    if priority_only:
        # A filter can identify an order through just one of its required SKUs.
        # Include all its additional transfers so the program actually covers it.
        priority_keys={r["order_key"] for r in selected if classify_order(grouped[r["order_key"]])=="additional"}
        if not priority_keys:
            raise ValueError("Nenhum pedido com cobertura completa por nova transferência neste recorte.")
        selected=[r for r in rows if r["order_key"] in priority_keys and r["base"]=="Guarulhos" and dec(r["transfer"])>0]
    selected_keys={line_key(r) for r in selected}
    affected=defaultdict(list)
    products=defaultdict(list)
    for row in selected:
        affected[row["order_key"]].append(row)
        products[(row["sku"],row["unit"])].append(row)

    workbook=Workbook()
    summary=workbook.active
    summary.title="Produtos a transferir"
    detail=workbook.create_sheet("Itens por pedido")
    orders=workbook.create_sheet("Pedidos beneficiados")
    summary.append(["Origem","Destino","Categoria","SKU","Descrição","UM","Quantidade a transferir","Pedidos cobertos por completo","Pedidos ainda condicionados"])
    detail.append(["Filial","Pedido","Cliente","SKU","Descrição","UM","Quantidade a transferir","Falta do item após previsão","Previsão geral do pedido","Cobertura com este arquivo","Prioridade manual"])
    orders.append(["Filial","Pedido","Cliente","Destino","Previsão geral do pedido","Cobertura com este arquivo","Data do pedido","Valor pendente do pedido","Itens com nova transferência","Prioridade manual"])
    outcomes={}
    for key, items in affected.items():
        status=classify_order(grouped[key])
        outside=any(dec(r["transfer"])>0 and line_key(r) not in selected_keys for r in grouped[key])
        complete=status in {"local","transit","planned","additional"} and not outside
        label="Completo com esta programação" if complete else ("Depende de transferências fora do recorte" if outside and status=="additional" else COVERAGE_LABELS[status])
        outcomes[key]=(complete,label,status)
        first=items[0]
        orders.append([first["origin"],first["order"],first["customer"],"Guarulhos",COVERAGE_LABELS[status],label,
                       first["date"],sum(dec(r["value"]) for r in grouped[key]),len(items),"Sim" if first.get("priority") else "Não"])
        for row in items:
            detail.append([row["origin"],row["order"],row["customer"],row["sku"],row["product"],row["unit"],row["transfer"],row["after_transfer"],COVERAGE_LABELS[status],label,"Sim" if row.get("priority") else "Não"])

    for (code,unit), items in sorted(products.items()):
        first=items[0]
        links={r["order_key"]:f'{r["origin"]} / {r["order"]}' for r in items}
        complete=[label for key,label in links.items() if outcomes[key][0]]
        conditional=[label for key,label in links.items() if not outcomes[key][0]]
        summary.append(["Castanhal","Guarulhos",first["category"],code,first["product"],unit,
                        sum(dec(r["transfer"]) for r in items),"\n".join(complete),"\n".join(conditional)])

    return format_coverage_workbook(workbook, {("Pedidos beneficiados",8)})


def format_coverage_workbook(workbook, currency_columns=()):
    for sheet in workbook:
        sheet.freeze_panes="A2"
        sheet.auto_filter.ref=sheet.dimensions
        for cell in sheet[1]:
            cell.font=Font(bold=True,color="FFFFFF")
            cell.fill=PatternFill("solid",fgColor="741720")
            cell.alignment=Alignment(wrap_text=True,vertical="center")
        sheet.row_dimensions[1].height=32
        for column in sheet.columns:
            width=min(58,max(15,max(max(map(len,str(c.value or "").split("\n"))) for c in column)+3))
            sheet.column_dimensions[column[0].column_letter].width=width
            for cell in column[1:]:
                if cell.data_type=="f":
                    cell.data_type="s"
                if cell.data_type=="n":
                    cell.number_format='"R$" #,##0.00' if (sheet.title,cell.column) in currency_columns else '#,##0.######'
                cell.alignment=Alignment(wrap_text=True,vertical="top")
        for row in sheet.iter_rows(min_row=2):
            sheet.row_dimensions[row[0].row].height=max(20,15*max(len(str(cell.value or "").split("\n")) for cell in row))
    result=BytesIO()
    workbook.save(result)
    return result.getvalue()


def priority_order_export(rows, keys):
    """Report every manually prioritised order, including shortages and unknown balances."""
    grouped=defaultdict(list)
    for row in rows:
        if row["order_key"] in keys:
            grouped[row["order_key"]].append(row)
    if not grouped:
        raise ValueError("Marque os pedidos e clique em Recalcular antes de exportar.")

    workbook=Workbook()
    summary=workbook.active
    summary.title="Pedidos priorizados"
    detail=workbook.create_sheet("Itens e cobertura")
    products=workbook.create_sheet("Faltas e transferências")
    summary.append(["Filial","Pedido","Cliente","Base de faturamento","Cobertura completa?","Previsão de atendimento","Itens pendentes","Itens com falta final","Itens a conferir","Valor pendente do pedido"])
    detail.append(["Filial","Pedido","Cliente","Base","Categoria","SKU","Descrição","UM","Quantidade pendente","Atende com estoque local","Falta local","Em trânsito","Faturada","Digitada","Nova transferência de Castanhal","Falta após previsão de cobertura","Falta a conferir","Situação do item","Cobertura do pedido"])
    products.append(["Base de faturamento","Categoria","SKU","Descrição","UM","Falta local conhecida","Em trânsito","Faturada","Digitada","Nova transferência de Castanhal","Falta final após previsão","Quantidade a conferir","Pedidos com necessidade de cobertura"])
    totals={}
    epsilon=Decimal("0.00000001")
    for key, items in grouped.items():
        status=classify_order(items)
        first=items[0]
        missing_items=unknown_items=0
        for row in items:
            shortage=row["shortage"]
            inbound=[dec(row.get(field)) for field in ("in_transit","invoiced_transfer","entered_transfer")]
            additional=dec(row.get("transfer"))
            remaining=None if shortage is None else max(Decimal(0),shortage-sum(inbound))
            if remaining is not None and remaining<=epsilon:
                final=Decimal(0)
            else:
                final=row.get("after_transfer")
            unknown=final is None
            unchecked=(row["demand"] if remaining is None else remaining) if unknown else Decimal(0)
            confirmed=max(Decimal(0),final) if final is not None else None
            missing_items+=int(confirmed is not None and confirmed>epsilon)
            unknown_items+=int(unknown)
            if unknown:
                item_status=row.get("stock_issue") or ("Disponível de Castanhal a conferir" if row["base"]=="Guarulhos" else "Previsão de cobertura da base a conferir")
            elif confirmed>epsilon:
                item_status="Ainda falta saldo"
            else:
                item_status="Atendido na previsão"
            detail.append([row["origin"],row["order"],row["customer"],row["base"],row["category"],row["sku"],row["product"],row["unit"],row["demand"],row["served"],shortage,*inbound,additional,confirmed,unchecked,item_status,COVERAGE_LABELS[status]])
            if unknown or (shortage is not None and shortage>epsilon):
                product_key=(row["base"],row["sku"],row["unit"] or "A conferir")
                entry=totals.setdefault(product_key,{"category":row["category"],"product":row["product"],"quantities":[Decimal(0)]*7,"orders":{}})
                values=[dec(shortage),*inbound,additional,dec(confirmed),unchecked]
                entry["quantities"]=[a+b for a,b in zip(entry["quantities"],values)]
                entry["orders"][key]=f'{row["origin"]} / {row["order"]}'
        complete="A conferir" if status=="unknown" else "Não" if status=="incomplete" else "Sim"
        summary.append([first["origin"],first["order"],first["customer"],first["base"],complete,COVERAGE_LABELS[status],len(items),missing_items,unknown_items,sum(dec(r["value"]) for r in items)])
    for (base,code,unit),entry in sorted(totals.items()):
        products.append([base,entry["category"],code,entry["product"],unit,*entry["quantities"],"\n".join(entry["orders"].values())])

    return format_coverage_workbook(workbook,{("Pedidos priorizados",10)})


class State:
    def __init__(self):
        self.pending_store = PendingStore.from_environment()
        self.pending_file = IMPORTED_PENDING if IMPORTED_PENDING.exists() else PENDING
        self.pending_revision = None
        self.pending_workbook_revision = None
        if self.pending_store is None or self.pending_file.exists():
            self.lines = read_pending(self.pending_file)
            self.pending_name = load_json(HERE/"carteira_importada_meta.json",{}).get("name",self.pending_file.name)
            self.pending_imported_at=datetime.fromtimestamp(self.pending_file.stat().st_mtime).isoformat(timespec="seconds")
        else:
            self.lines = []
            self.pending_name = "Aguardando importação da carteira"
            self.pending_imported_at = None
        self.admin = load_json(HERE/"administracao.json", {"prices":{},"sellers":{}})
        self.analytics = load_json(HERE/"analise_comercial.json", {"financial":{},"policy":{},"goals":{}})
        administration_online = os.environ.get("COMERCIAL360_ADMIN_ONLINE") == "1"
        try:
            self.price_source = read_prices()
        except FileNotFoundError:
            if not administration_online:
                raise
            self.price_source = []
        try:
            self.seller_source = read_sellers()
        except FileNotFoundError:
            if not administration_online:
                raise
            self.seller_source = []
        self.prices = self.merge_admin("prices",self.price_source)
        self.sellers = self.merge_admin("sellers",self.seller_source)
        self.update_units()
        self.history = None
        self.history_revision = None
        self.history_store = None
        if os.environ.get("COMERCIAL360_HISTORY_ONLINE") == "1":
            self.history_store = HistoryStore.from_environment()
            if self.history_store is None:
                raise ValueError("Configure o Supabase para ativar o histórico comercial online.")
        self.history_lock = threading.Lock()
        saved_stock = load_json(HERE/"estoque_manual.json", None)
        self.snapshot = saved_stock if saved_stock is not None else load_json(HERE/"estoque_publicado.json", {"stocks":[]})
        self.overrides = load_json(HERE/"bases.json", {})
        self.administration_store = None
        self.administration_revision = None
        if administration_online:
            self.administration_store = AdministrationStore.from_environment()
            if self.administration_store is None:
                raise ValueError("Configure o Supabase para ativar a administração online.")
            self.refresh_administration()
        current_orders={row["order_key"] for row in self.lines}
        self.priority_orders=set(load_json(HERE/"prioridades_pedidos.json",[])) & current_orders
        self.sync = "Estoque importado manualmente" if saved_stock is not None else "Última posição salva · importe os estoques para atualizar"
        self.mode = "manual"
        self.refresh_pending_store()
        self.stock_store = StockStore.from_environment() if os.environ.get("COMERCIAL360_STOCK_ONLINE") == "1" else None
        if os.environ.get("COMERCIAL360_STOCK_ONLINE") == "1" and self.stock_store is None:
            raise ValueError("Configure o Supabase para ativar o armazenamento online dos estoques.")
        self.stock_revision = None
        if self.stock_store is not None:
            self.snapshot = {"stocks": []}
            self.sync = "Aguardando a primeira importação de estoque"
            self.refresh_manual_stock()

    def apply_pending_record(self, record, lines=None):
        if lines is not None:
            self.lines = lines
        self.pending_name = record["filename"]
        self.pending_imported_at = record["imported_at"]
        self.priority_orders = set(record["priorities"]) & {row["order_key"] for row in self.lines}
        self.pending_revision = record["revision"]
        self.pending_workbook_revision = record["workbook_revision"]

    def refresh_pending_store(self):
        if self.pending_store is None:
            return
        record = self.pending_store.fetch(self.pending_revision, self.pending_workbook_revision)
        if record is None:
            if self.pending_revision is not None:
                raise ValueError("A carteira online não está disponível.")
            return
        if record["revision"] != self.pending_revision:
            lines = read_pending(BytesIO(base64.b64decode(record["workbook"], validate=True))) if "workbook" in record else None
            self.apply_pending_record(record, lines)

    def import_pending(self, data):
        filename=str(data.get("name",""))
        raw=base64.b64decode(data["content"],validate=True)
        if len(raw)>30*1024*1024:
            raise ValueError("Arquivo maior que 30 MB.")
        try:
            lines=read_pending(BytesIO(raw))
        except (BadZipFile, InvalidFileException, KeyError, OSError) as error:
            raise ValueError("Selecione uma planilha Excel do Espelho Pendente. O nome pode ser qualquer um.") from error
        with LOCK:
            if self.pending_store is not None:
                self.refresh_pending_store()
                revision = str(uuid4())
                current_orders = {row["order_key"] for row in lines}
                record = self.pending_store.save(self.pending_revision, {
                    "revision": revision, "workbook_revision": revision,
                    "workbook": base64.b64encode(raw).decode("ascii"),
                    "filename": Path(filename).name,
                    "imported_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
                    "priorities": sorted(self.priority_orders & current_orders),
                })
                self.apply_pending_record(record, lines)
                return
            temporary=IMPORTED_PENDING.with_suffix(".tmp")
            temporary.write_bytes(raw)
            temporary.replace(IMPORTED_PENDING)
            save_json(HERE/"carteira_importada_meta.json",{"name":Path(filename).name})
            self.lines=lines
            current_orders={row["order_key"] for row in lines}
            self.priority_orders.intersection_update(current_orders)
            save_json(HERE/"prioridades_pedidos.json",sorted(self.priority_orders))
            self.pending_name=Path(filename).name
            self.pending_imported_at=datetime.fromtimestamp(IMPORTED_PENDING.stat().st_mtime).isoformat(timespec="seconds")

    def set_priorities(self, keys):
        if not isinstance(keys,list) or any(not isinstance(key,str) for key in keys):
            raise ValueError("Seleção de prioridades inválida.")
        with LOCK:
            self.refresh_pending_store()
            requested=set(keys)
            current_orders={row["order_key"] for row in self.lines}
            if not requested<=current_orders:
                raise ValueError("A carteira mudou. Atualize a página e selecione os pedidos ainda pendentes.")
            if self.pending_store is not None:
                if self.pending_revision is None:
                    raise ValueError("Importe a carteira para iniciar o armazenamento online.")
                record = self.pending_store.save(self.pending_revision, {
                    "revision": str(uuid4()), "priorities": sorted(requested),
                })
                self.apply_pending_record(record)
                return
            save_json(HERE/"prioridades_pedidos.json",sorted(requested))
            self.priority_orders=requested

    def connector_stock(self):
        if not CONNECTOR_FILE.exists():
            return None
        record=load_json(CONNECTOR_FILE,{})
        snapshot=record.get("snapshot")
        checked=record.get("checked_at")
        if not snapshot or not checked:
            return None
        timestamp=datetime.fromisoformat(checked.replace("Z","+00:00"))
        if timestamp.tzinfo is None:
            timestamp=timestamp.replace(tzinfo=timezone.utc)
        age=(datetime.now(timezone.utc)-timestamp).total_seconds()
        if age<0 or age>2*60:
            return None
        if not isinstance(snapshot.get("version"),int) or not snapshot.get("stocks"):
            return None
        allocate([],snapshot["stocks"],{}, {})
        return snapshot,checked

    def merge_admin(self, kind, original):
        rows={r["id"]:r for r in original}
        rows.update(self.admin.get(kind,{}))
        return list(rows.values())

    def update_units(self):
        units_by_product = defaultdict(set)
        for price in self.prices:
            unit = cadastros.norm(price.get("unit"))
            if unit and unit != "A CONFERIR":
                units_by_product[price["company"], price["sku"]].add(unit)
        registered = defaultdict(set)
        confirmed = defaultdict(set)
        for product in self.admin.get("products", {}).values():
            key = product["company"], product["sku"]
            unit = cadastros.norm(product.get("unit"))
            if unit and unit != "A CONFERIR":
                registered[key].add(unit)
            if product.get("confirmed_unit"):
                confirmed[key].add(product["confirmed_unit"])
        units_by_product.update(registered)
        units_by_product.update(confirmed)
        self.units = defaultdict(set)
        self.castanhal_units = {}
        for (company, code), units in units_by_product.items():
            self.units[code].update(units)
            if company == "Mariza":
                self.castanhal_units[code] = units

    def apply_administration(self, snapshot):
        sources = snapshot.get("sources", {})
        prices = sources.get("prices", self.price_source)
        sellers = sources.get("sellers", self.seller_source)
        if snapshot["admin"] != self.admin or prices != self.price_source or sellers != self.seller_source:
            self.price_source = prices
            self.seller_source = sellers
            self.admin = snapshot["admin"]
            self.prices = self.merge_admin("prices", self.price_source)
            self.sellers = self.merge_admin("sellers", self.seller_source)
            self.update_units()
        self.analytics = snapshot["analytics"]
        self.overrides = snapshot["bases"]

    def refresh_administration(self):
        if self.administration_store is None:
            return
        record = self.administration_store.fetch_since(self.administration_revision)
        if record is None:
            if self.administration_revision is not None:
                raise ValueError("A configuração administrativa online não está disponível.")
            return
        if record["revision"] != self.administration_revision:
            self.apply_administration(record["snapshot"])
            self.administration_revision = record["revision"]

    def save_administration(self, section, updated):
        snapshot = {"admin": self.admin, "analytics": self.analytics, "bases": self.overrides}
        snapshot[section] = updated
        if self.administration_store is None:
            filename = {"admin": "administracao.json", "analytics": "analise_comercial.json", "bases": "bases.json"}[section]
            save_json(HERE / filename, updated)
        else:
            snapshot["sources"] = {"prices": self.price_source, "sellers": self.seller_source}
            record = self.administration_store.save(self.administration_revision, {
                "revision": str(uuid4()), "snapshot": snapshot,
            })
            self.administration_revision = record["revision"]
        self.apply_administration(snapshot)

    def registry(self, kind):
        if kind == "prices":
            return self.prices
        if kind == "sellers":
            return self.sellers
        if kind not in cadastros.TEMPLATES:
            raise ValueError("Cadastro inválido.")
        base = {
            "clients": lambda: [],
            "products": lambda: cadastros.derived_products(self.prices),
            "tables": lambda: cadastros.derived_tables(self.prices),
            "supervisors": lambda: cadastros.derived_hierarchy(self.sellers, "supervisor"),
            "managers": lambda: cadastros.derived_hierarchy(self.sellers, "manager"),
        }[kind]()
        result = {cadastros.row_key(kind, row): row for row in base}
        result.update({cadastros.row_key(kind, row): row for row in self.admin.get(kind, {}).values()})
        return list(result.values())

    def import_registry(self, data):
        kind, rows, repeated, ignored, filename = cadastros.request(data)
        with LOCK:
            self.refresh_administration()
            current = self.registry(kind)
            imported = rows
            if kind == "products":
                imported = [{**row, "confirmed_unit": stock_unit(row["unit"], "")} for row in rows]
            overrides, counts = cadastros.merge(kind, current, imported, self.admin.get(kind, {}), filename)
            updated = {**self.admin, kind: overrides}
            if kind == "prices" and (counts["new"] or counts["updated"]):
                price_records = {p["id"]: p for p in self.price_source}
                price_records.update(overrides)
                affected = {cadastros.row_key("products", row) for row in rows}
                current_products = self.registry("products")
                confirmed_units = {cadastros.row_key("products", product): product["confirmed_unit"]
                                   for product in current_products if product.get("confirmed_unit")}
                products = []
                for product in cadastros.derived_products(price_records.values()):
                    key = cadastros.row_key("products", product)
                    if key in affected:
                        product["unit"] = confirmed_units.get(key, product["unit"])
                        products.append(product)
                product_overrides, _ = cadastros.merge("products", current_products, products,
                                                       self.admin.get("products", {}), filename)
                updated["products"] = product_overrides
            if kind == "products":
                incoming = {cadastros.row_key(kind, row): row for row in rows}
                price_updates = dict(updated.get("prices", {}))
                for price in self.prices:
                    product = incoming.get(cadastros.row_key(kind, price))
                    if product:
                        revised = cadastros.audited(price, product, filename, "prices")
                        if revised is not price:
                            price_updates[revised["id"]] = revised
                updated["prices"] = price_updates
            if counts["new"] or counts["updated"] or updated != self.admin:
                self.save_administration("admin", updated)
            return {**counts, "repeated": repeated, "ignored": ignored, "total": len(self.registry(kind)), "type": kind}

    def edit(self, kind, data):
        with LOCK:
            self.refresh_administration()
            rows=self.prices if kind=="prices" else self.sellers
            old=next((r for r in rows if r["id"]==data.get("id")),None)
            if data.get("id") and not old:
                raise ValueError("Registro não encontrado")
            if kind=="prices":
                required=("company","sku","product","table","unit","active")
                if any(not str(data.get(k,"")).strip() for k in required):
                    raise ValueError("Preencha empresa, SKU, descrição, tabela, unidade e status")
                price=dec(data.get("price"))
                if data.get("price") in ("",None) or not price.is_finite() or price<0:
                    raise ValueError("Preço inválido")
                if data["company"] not in {"Mariza","Frutasul"} or data["active"] not in {"ATIVO","INATIVO"}:
                    raise ValueError("Empresa ou status inválido")
                record={k:str(data.get(k,"")).strip() for k in (*required,"item","group","factor")}
                if any(cadastros.row_key(kind,r)==cadastros.row_key(kind,record) and r["id"]!=data.get("id") for r in rows):
                    raise ValueError("Já existe preço para este SKU e tabela. Edite o registro existente.")
                record["price"]=float(price)
                record["history"]=list(old.get("history",[])) if old else []
                if old and dec(old["price"])!=price:
                    record["history"].append(dict(previous=old["price"],current=float(price),
                                                  date=time.strftime("%Y-%m-%d %H:%M:%S")))
            else:
                if not str(data.get("code","")).strip() or not str(data.get("name","")).strip():
                    raise ValueError("Informe código e nome")
                if data.get("status") not in {"Ativo","Inativo"}:
                    raise ValueError("Status inválido")
                record={k:str(data.get(k,"")).strip() for k in ("code","name","supervisor","manager","commission","status")}
                record["active"]=record["status"]
                if any(r["code"]==record["code"] and r["id"]!=data.get("id") for r in rows) and (not old or old["code"]!=record["code"]):
                    raise ValueError("Código de vendedor já cadastrado")
            record=cadastros.audited(old or {},{k:v for k,v in record.items() if k!="history"},"Edição manual",kind)
            updated={**self.admin,kind:{**self.admin.get(kind,{}),record["id"]:record}}
            self.save_administration("admin", updated)
            return record

    def seller_links(self, rows):
        lookup={cadastros.code(r["code"]):r for r in self.sellers}
        supervisors={cadastros.code(r["code"]):r for r in self.registry("supervisors")}
        managers={cadastros.code(r["code"]):r for r in self.registry("managers")}
        def hierarchy(value,registry):
            record=registry.get(cadastros.code(value)) or lookup.get(cadastros.code(value))
            return str(value or "") if not record else f'{record["code"]} - {record["name"]}'
        result=[]
        for row in rows:
            seller=lookup.get(cadastros.code(row["seller"]))
            result.append({**row,"seller_master":seller["code"] if seller else "",
                           "supervisor_master":hierarchy(seller.get("supervisor"),supervisors) if seller else "",
                           "manager_master":hierarchy(seller.get("manager"),managers) if seller else ""})
        return result

    @staticmethod
    def commercial_period(rows, selected):
        invoice_days = {row["date"] for row in rows if row["type"] == "Faturado" and row.get("date")}
        last = max(invoice_days, default="")
        start, end = selected
        end = end or last
        start = start or (end[:7] + "-01" if end else "")
        if start and end and start > end:
            raise ValueError("A data inicial precisa ser anterior à data final.")
        metadata = {"period_from": start, "period_to": end, "last_invoice_date": last,
                    "years": sorted({day[:4] for day in invoice_days}, reverse=True)}
        if not start or not end:
            return [], metadata

        def shift(day, years):
            original = date.fromisoformat(day)
            year = original.year - years
            return original.replace(year=year, day=min(original.day, monthrange(year, original.month)[1])).isoformat()

        windows = [(shift(start, years), shift(end, years)) for years in range(3)]
        filtered = [row for row in rows if row["type"] != "Transferência"
                    and any(first <= row["date"] <= last_day for first, last_day in windows)]
        return filtered, metadata

    def commercial(self, scope=None, offset=None, requested_version=None, period=None):
        with self.history_lock:
            if self.history_store is not None:
                versions = self.history_store.versions()
                revision = {key: row["revision"] for key, row in versions.items()}
                if self.history is None or self.history_revision != revision:
                    if not set(HISTORY_KEYS.values()) <= versions.keys():
                        raise ValueError("O histórico online ainda precisa receber os espelhos iniciais.")
                    with TemporaryDirectory() as directory, ThreadPoolExecutor(max_workers=3) as pool:
                        def download(kind):
                            return self.history_store.materialize(versions[HISTORY_KEYS[kind]], directory)
                        files = dict(zip(HISTORY_KEYS, pool.map(download, HISTORY_KEYS)))
                        self.history = build_commercial(files, files.pop("Carteira regional"))
                    self.history_revision = revision
            elif self.history is None:
                self.history=build_commercial()
            with LOCK:
                self.refresh_administration()
                rows=self.history["rows"]
                if scope:
                    rows=[row for row in rows if row.get("scope")==scope]
                metadata = {}
                if period is not None:
                    rows, metadata = self.commercial_period(rows, period)
                if offset is not None:
                    version = ",".join(sorted((self.history_revision or {}).values()))
                    version += ":" + (self.administration_revision or "")
                    if requested_version is not None and requested_version != version:
                        raise PendingConflict()
                    linked = self.seller_links(rows[offset:offset + 2500])
                    page = []
                    size = 0
                    for row in linked:
                        encoded = json.dumps(row, ensure_ascii=False, default=json_default).encode()
                        if page and size + len(encoded) > 2_500_000:
                            break
                        page.append(row)
                        size += len(encoded) + 1
                    next_offset = offset + len(page)
                    return {**self.history, **metadata, "rows": page, "version": version,
                            "next_offset": next_offset if next_offset < len(rows) else None}
                return {**self.history,**metadata,"rows":self.seller_links(rows)}

    def import_commercial(self, data):
        with self.history_lock:
            if self.history_store is None:
                counts = import_commercial_report(data)
            else:
                kind = data.get("type")
                if kind not in REPORTS:
                    raise ValueError("Selecione o tipo de espelho que deseja importar.")
                versions = self.history_store.versions()
                previous = versions.get(HISTORY_KEYS[kind])
                if previous is None:
                    raise ValueError("O espelho inicial precisa ser migrado antes da primeira atualização.")
                incoming_path = None
                if "upload_id" in data:
                    incoming_path, raw = self.history_store.read_upload(kind, data["upload_id"])
                else:
                    raw = base64.b64decode(data.get("content", ""), validate=True)
                    if not raw or len(raw) > MAX_UPLOAD:
                        raise ValueError("Selecione um arquivo de até 30 MB.")
                with TemporaryDirectory() as directory:
                    current = self.history_store.materialize(previous, directory)
                    counts = import_report(
                        kind, raw, current=current,
                        publish=lambda content: self.history_store.publish(kind, previous["filename"], content, previous),
                    )
                if incoming_path:
                    self.history_store.delete_unpublished(incoming_path)
            if counts["new"] or counts["updated"]:
                self.history=None
            return counts

    def import_manual_stock(self, data):
        with LOCK:
            self.refresh_manual_stock()
            self.refresh_administration()
            units = self.castanhal_units if data.get("branch") == "Castanhal" else self.units
            branch, stocks, filename = read_manual_stock(data, units, self.snapshot["stocks"])
            imported_at = datetime.now(timezone.utc).isoformat(timespec="seconds")
            other_stocks = [row for row in self.snapshot["stocks"] if row[1] != branch]
            import_history = dict(self.snapshot.get("manual_imports", {}))
            complete_branches = stock_complete_branches(self.snapshot)
            complete_branches.discard(branch)
            if data.get("complete") is True:
                complete_branches.add(branch)
            previous_codes = {str(row[0]) for row in self.snapshot["stocks"] if row[1] == branch}
            import_history[branch] = {
                "name": filename, "at": imported_at, "count": len(stocks),
                "missing_units": sum(unit == "A CONFERIR" and dec(balance) > 0 for _, _, unit, balance in stocks),
                "absent_skus": len(previous_codes - {row[0] for row in stocks}),
            }
            castanhal = self.snapshot.get("castanhal_available")
            if branch == "Castanhal":
                castanhal = {row[0]: row[3] for row in stocks}
            updated = {
                "stocks": other_stocks + stocks,
                "castanhal_available": castanhal,
                "manual_imports": import_history,
                "version": "manual",
                "created_at": imported_at,
                "complete_branches": sorted(complete_branches),
            }
            allocate([], updated["stocks"], {}, {})
            if self.stock_store is None:
                save_json(HERE/"estoque_manual.json", updated)
            else:
                record = self.stock_store.save(self.stock_revision, {
                    "revision": str(uuid4()), "snapshot": updated,
                })
                self.stock_revision = record["revision"]
            self.snapshot = updated
            self.sync = "Estoque importado manualmente"

    def refresh_manual_stock(self):
        if self.stock_store is None:
            return
        record = self.stock_store.fetch()
        if record is None:
            if self.stock_revision is not None:
                raise ValueError("A posição de estoque online não está disponível.")
            return
        if record["revision"] != self.stock_revision:
            self.snapshot = record["snapshot"]
            self.stock_revision = record["revision"]
            self.sync = "Estoque importado manualmente"

    def refresh(self):
        if self.mode != "automatico":
            return
        try:
            connector=self.connector_stock()
        except (OSError,ValueError,TypeError,KeyError):
            connector=None
        if connector and connector[0].get("castanhal_available") is not None:
            snapshot,checked=connector
            with LOCK:
                current_version=self.snapshot.get("version")
                if self.mode=="automatico" and (not isinstance(current_version,int) or snapshot["version"]>=current_version):
                    self.snapshot=snapshot
                    self.sync="Conector Gestão de Categoria · conferido "+checked[:16].replace("T"," ")
                    save_json(HERE/"estoque_publicado.json",snapshot)
            return
        try:
            updated = category_snapshot()
            with LOCK:
                if self.mode != "automatico":
                    return
                current_version=self.snapshot.get("version")
                if isinstance(current_version,int) and updated["version"]<current_version:
                    return
                self.snapshot = updated
                self.sync = "Sincronizado com Gestão de Categoria"
                save_json(HERE/"estoque_publicado.json", updated)
        except Exception as error:
            with LOCK:
                if self.mode == "automatico":
                    self.sync = "Fonte indisponível; usando última publicação ("+type(error).__name__+")"

    def receive_stock_sync(self, data):
        """Recebe a leitura da fonte compartilhada feita pelo navegador local."""
        with LOCK:
            if self.mode != "automatico":
                return
            version=data.get("version")
            if type(version) is not int or version < 1:
                raise ValueError("Versão de estoque inválida.")
            current=self.snapshot.get("version")
            if isinstance(current,int) and version < current:
                return
            if version == current and not data.get("snapshot"):
                snapshot=self.snapshot
            else:
                snapshot=data.get("snapshot")
                if not isinstance(snapshot,dict) or snapshot.get("version")!=version or type(snapshot.get("complete")) is not bool:
                    raise ValueError("Publicação de estoque inválida.")
                datetime.fromisoformat(snapshot["created_at"].replace("Z","+00:00"))
                stocks=snapshot.get("stocks",[])
                if not isinstance(stocks,list) or {row[1] for row in stocks if isinstance(row,list) and len(row)==4} != set(BRANCHES):
                    raise ValueError("A publicação não contém as duas bases.")
                for row in stocks:
                    if not isinstance(row,list) or len(row)!=4 or not str(row[0]).strip() or not str(row[2]).strip() or row[3] is None or not dec(row[3]).is_finite():
                        raise ValueError("Saldo ou unidade inválidos na publicação.")
                allocate([],stocks,{}, {})
                raw_orders=snapshot.pop("orders",None)
                snapshot["castanhal_available"]=castanhal_supply([dict(sku=r[0],branch=r[1],physical=r[3]) for r in stocks],raw_orders)
            checked=datetime.now(timezone.utc).isoformat()
            save_json(CONNECTOR_FILE,{"snapshot":snapshot,"checked_at":checked})
            if snapshot is not self.snapshot:
                save_json(HERE/"estoque_publicado.json",snapshot)
            self.snapshot=snapshot
            self.sync="Sincronizado com Gestão de Categoria · conferido "+checked[:16].replace("T"," ")+" UTC"

    def data(self):
        with LOCK:
            transfers=self.transfer_snapshot()
            return dict(rows=self.seller_links(allocate(self.lines,self.snapshot["stocks"],self.overrides,self.units,stock_complete_branches(self.snapshot),transferencias.logistic_rows(transfers),self.snapshot.get("castanhal_available"),self.priority_orders,self.castanhal_units)),
                        priority_orders=sorted(self.priority_orders),
                        castanhal_available=self.snapshot.get("castanhal_available") is not None,source=self.sync,version=self.snapshot.get("version"),date=self.snapshot.get("created_at"),
                        stock_branches={branch:sum(1 for _,b,_,_ in self.snapshot["stocks"] if b==branch) for branch in BRANCHES},
                        stock_complete_branches=sorted(stock_complete_branches(self.snapshot)),
                        manual_stock_imports=self.snapshot.get("manual_imports", {}),
                        transfer_checked_at=transfers.get("checked_at"),transfer_sheet_url=transfers.get("sheet_url"),transfer_source=transfers.get("source","google"),
                        prices=len(self.prices), tables=len({(r["company"],r["table"]) for r in self.prices}),
                        sellers=len(self.sellers),mode=self.mode,pending_name=self.pending_name,pending_imported_at=self.pending_imported_at)

    def transfer_snapshot(self):
        return transferencias.load_sync()

    def fresh_pending_data(self):
        with LOCK:
            self.refresh_pending_store()
            self.refresh_manual_stock()
            self.refresh_administration()
            return self.data()


PUBLIC_EXPORTS = frozenset({
    "/api/pending-complete-export",
    "/api/pending-transfer-export",
    "/api/pending-priority-export",
})
ADMIN_READS = frozenset({"/api/catalog", "/api/sellers", "/api/stock-source",
                         "/api/registry-templates", "/api/sd2"})


class Handler(BaseHTTPRequestHandler):
    def public_mode(self):
        return os.environ.get("COMERCIAL360_PUBLIC") == "1" or bool(os.environ.get("VERCEL"))

    def admin_allowed(self):
        if not self.public_mode():
            return True
        username = os.environ.get("COMERCIAL360_ADMIN_USER", "")
        password = os.environ.get("COMERCIAL360_ADMIN_PASSWORD", "")
        if not username or not password:
            return False
        authorization = self.headers.get("Authorization", "").encode("utf-8")
        expected = b"Basic " + base64.b64encode(f"{username}:{password}".encode())
        return hmac.compare_digest(authorization, expected)

    def require_admin(self):
        if self.admin_allowed():
            return True
        if self.command == "GET" and self.path == "/admin":
            self.send_response(401)
            self.send_header("WWW-Authenticate", 'Basic realm="Mariza Comercial 360", charset="UTF-8"')
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
        else:
            self.respond({"error": "Operação restrita à administração."}, 403)
        return False

    def respond(self, data, status=200):
        encoded = json.dumps(data,ensure_ascii=False,default=json_default,separators=(",",":")).encode()
        compressed=len(encoded)>32768 and "gzip" in self.headers.get("Accept-Encoding","").lower()
        if compressed:
            encoded=gzip.compress(encoded,compresslevel=1)
        self.send_response(status)
        self.send_header("Content-Type","application/json; charset=utf-8")
        self.send_header("Cache-Control","no-store")
        if compressed:
            self.send_header("Content-Encoding","gzip")
            self.send_header("Vary","Accept-Encoding")
        self.send_header("Content-Length",str(len(encoded)))
        self.end_headers()
        self.wfile.write(encoded)

    def do_GET(self):
        try:
            self.read_request()
        except ValueError as error:
            self.respond({"error": str(error)}, 503)

    def read_request(self):
        path = self.path.split("?",1)[0]
        if path in {"/", "/admin"}:
            if path == "/admin" and not self.require_admin():
                return
            html = (HERE/"index.html").read_bytes()
            if self.public_mode() and path == "/":
                html = html.replace(b"<body>", b'<body class="public-view">', 1)
            self.send_response(200)
            self.send_header("Content-Type","text/html; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(html)
        elif (path in ADMIN_READS or path.startswith(("/api/registry/", "/api/registry-template/"))) and not self.require_admin():
            return
        elif path == "/logo-mariza.png":
            self.send_response(200)
            self.send_header("Content-Type","image/png")
            self.end_headers()
            self.wfile.write((HERE/"logo-mariza.png").read_bytes())
        elif path in ("/logo-mariza.jpeg","/analytics.js"):
            name=path[1:]
            self.send_response(200)
            self.send_header("Content-Type","image/jpeg" if name.endswith(".jpeg") else "application/javascript; charset=utf-8")
            self.end_headers()
            self.wfile.write((HERE/name).read_bytes())
        elif path == "/api/analytics":
            with LOCK:
                STATE.refresh_administration()
                self.respond(STATE.analytics if self.admin_allowed() else {**STATE.analytics, "financial": {}})
        elif path == "/api/sd2":
            self.respond(sd2_summary(STATE.commercial()["rows"]))
        elif path == "/api/data":
            try:
                pending = STATE.fresh_pending_data()
            except ValueError as error:
                self.respond({"error": str(error)}, 503)
                return
            if not self.admin_allowed():
                pending.pop("transfer_sheet_url", None)
                pending.pop("manual_stock_imports", None)
            self.respond(pending)
        elif path == "/api/transfers":
            snapshot=transferencias.load_sync()
            self.respond({"rows":transferencias.logistic_rows(snapshot),"sheet_url":snapshot.get("sheet_url") if self.admin_allowed() else None,
                          "checked_at":snapshot.get("checked_at"),"sync_source":snapshot.get("source","google"),"queued":len(transferencias.stored_transfer_batches()),
                          **transferencias_google.status()})
        elif path == "/api/stock-source":
            try:
                url,key=credentials()
                if not key.startswith("sb_publishable_"):
                    raise ValueError("Chave pública não disponível para o navegador.")
                self.respond({"url":url,"key":key})
            except Exception as error:
                self.respond({"error":str(error)},400)
        elif path == "/api/catalog":
            with LOCK:
                STATE.refresh_administration()
                self.respond(STATE.prices)
        elif path == "/api/sellers":
            with LOCK:
                STATE.refresh_administration()
                self.respond(STATE.sellers)
        elif path == "/api/registry-templates":
            self.respond(cadastros.TEMPLATES)
        elif path.startswith("/api/registry-template/"):
            kind=path.rsplit("/",1)[-1]
            if kind not in cadastros.TEMPLATES:
                self.respond({"error":"Cadastro inválido"},404)
                return
            workbook=Workbook()
            sheet=workbook.active
            sheet.title="Cadastro"
            sheet.append(cadastros.TEMPLATES[kind])
            sheet.freeze_panes="A2"
            for column, title in enumerate(cadastros.TEMPLATES[kind],1):
                cell=sheet.cell(1,column)
                cell.font=Font(bold=True)
                dimension=sheet.column_dimensions[get_column_letter(column)]
                dimension.width=max(16,len(title)+4)
                if cadastros.norm(title) in {"CODIGO","ITEM","LOJA","SUPERVISOR","GERENTE","VENDEDOR","TABELA"}:
                    dimension.number_format="@"
            buffer=BytesIO()
            workbook.save(buffer)
            self.send_response(200)
            self.send_header("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition",f'attachment; filename="modelo-{kind}.xlsx"')
            self.end_headers()
            self.wfile.write(buffer.getvalue())
        elif path.startswith("/api/registry/"):
            kind=path.rsplit("/",1)[-1]
            if kind not in cadastros.TEMPLATES:
                self.respond({"error":"Cadastro inválido"},404)
            else:
                with LOCK:
                    STATE.refresh_administration()
                    self.respond(STATE.registry(kind))
        elif path == "/api/history":
            if STATE.history_store is None:
                self.respond(commercial_history())
            else:
                versions = STATE.history_store.versions()
                record = versions.get(HISTORY_KEYS["Faturado"])
                if record is None:
                    raise ValueError("O espelho faturado online ainda não foi migrado.")
                with TemporaryDirectory() as directory:
                    self.respond(commercial_history(STATE.history_store.materialize(record, directory)))
        elif path == "/api/commercial":
            query = parse_qs(urlsplit(self.path).query)
            scope = query.get("scope", [None])[0]
            if scope not in {None,"Sul/Sudeste","Outra região","UF a conferir"}:
                self.respond({"error":"Região inválida."},400)
            else:
                period = None
                if query.get("window") == ["period"]:
                    period = tuple(query.get(key, [""])[0] for key in ("from", "to"))
                    try:
                        if any(value and (date.fromisoformat(value).isoformat() != value or value < "1903-01-01")
                               for value in period):
                            raise ValueError()
                    except ValueError:
                        self.respond({"error": "Informe datas válidas para o período."}, 400)
                        return
                if os.environ.get("VERCEL") or "offset" in query or period is not None:
                    try:
                        offset = int(query.get("offset", ["0"])[0])
                        if offset < 0:
                            raise ValueError()
                    except ValueError:
                        self.respond({"error": "Posição do histórico inválida."}, 400)
                        return
                    try:
                        self.respond(STATE.commercial(scope, offset, query.get("version", [None])[0], period))
                    except PendingConflict as error:
                        self.respond({"error": str(error)}, 409)
                else:
                    self.respond(STATE.commercial(scope))
        else:
            self.respond({"error":"Não encontrado"},404)

    def write_origin(self):
        return os.environ.get("COMERCIAL360_ORIGIN", "").rstrip("/")

    def import_transfer_sheet(self, data):
        return transferencias_google.import_sheet_snapshot(data)

    def do_POST(self):
        if self.public_mode() and self.path not in PUBLIC_EXPORTS:
            if not self.require_admin():
                return
            origin = self.write_origin()
            content_type = self.headers.get_content_type()
            if not origin or self.headers.get("Origin") != origin or content_type != "application/json":
                self.respond({"error": "Origem ou formato da solicitação inválido."}, 403)
                return
        try:
            data = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            if self.path == "/api/base":
                base=str(data["base"]).strip()
                base=next((b for b in BRANCHES if b.casefold()==base.casefold()),base)
                if len(base)>80 or not any(r["order_key"]==data["order"] for r in STATE.lines):
                    raise ValueError("Base ou pedido inválido")
                with LOCK:
                    STATE.refresh_administration()
                    STATE.save_administration("bases", {**STATE.overrides, data["order"]: base})
            elif self.path == "/api/price":
                self.respond(STATE.edit("prices",data))
                return
            elif self.path == "/api/seller":
                self.respond(STATE.edit("sellers",data))
                return
            elif self.path == "/api/analytics":
                invoices=STATE.commercial()["rows"] if data.get("action")=="financial" else []
                with LOCK:
                    STATE.refresh_administration()
                    updated=update_analytics(STATE.analytics,data,invoices)
                    STATE.save_administration("analytics", updated)
                self.respond(updated)
                return
            elif self.path == "/api/sd2":
                counts=import_sd2(data)
                self.respond({"counts":counts, **sd2_summary(STATE.commercial()["rows"])})
                return
            elif self.path == "/api/commercial-upload":
                if STATE.history_store is None:
                    self.respond({"direct": False})
                else:
                    upload = STATE.history_store.create_upload(data.get("type"), data.get("size"))
                    self.respond({"direct": True, **upload})
                return
            elif self.path == "/api/commercial-import":
                self.respond(STATE.import_commercial(data))
                return
            elif self.path == "/api/registry-import":
                self.respond(STATE.import_registry(data))
                return
            elif self.path == "/api/transfers-import":
                self.respond(transferencias_google.import_bi(data))
                return
            elif self.path == "/api/transfers-sync":
                self.respond(transferencias_google.synchronize())
                return
            elif self.path == "/api/transfers-sheet-file":
                self.respond(self.import_transfer_sheet(data))
                return
            elif self.path in {"/api/transfers-connection-key", "/api/transfers-connection", "/api/transfers-context", "/api/transfers-browser-connect", "/api/transfers-browser-plan", "/api/transfers-browser-confirm"}:
                if self.public_mode():
                    allowed_origins = {self.write_origin()}
                else:
                    port = self.server.server_port
                    allowed_origins = {f"http://127.0.0.1:{port}", f"http://localhost:{port}"}
                if self.headers.get("Origin") not in allowed_origins:
                    self.respond({"error":"A conexão deve ser configurada na própria plataforma."},403)
                    return
                if self.path.endswith("-key"):
                    self.respond({"token":transferencias_google.connection_key()})
                elif self.path.endswith("-context"):
                    self.respond(transferencias_google.browser_context(data.get("url"), data.get("token")))
                elif self.path.endswith("-browser-connect"):
                    self.respond(transferencias_google.browser_connect(data.get("url", ""), data.get("remote", {}), data.get("token")))
                elif self.path.endswith("-browser-plan"):
                    self.respond(transferencias_google.browser_plan(data.get("remote", {})))
                elif self.path.endswith("-browser-confirm"):
                    self.respond(transferencias_google.browser_confirm(data.get("operation", ""), data.get("remote", {})))
                else:
                    self.respond(transferencias_google.connect(data.get("url", "")))
                return
            elif self.path == "/api/refresh":
                STATE.refresh()
            elif self.path == "/api/stock-sync":
                STATE.receive_stock_sync(data)
            elif self.path == "/api/pending-complete-export":
                content=complete_order_export(STATE.fresh_pending_data()["rows"],set(data["order_keys"]))
                self.send_response(200)
                self.send_header("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition",'attachment; filename="pedidos-cobertura-completa.xlsx"')
                self.end_headers()
                self.wfile.write(content)
                return
            elif self.path == "/api/pending-transfer-export":
                selected={tuple(map(str,line)) for line in data["lines"]}
                priority_only=data.get("priority_only") is True
                content=transfer_product_export(STATE.fresh_pending_data()["rows"],selected,priority_only)
                self.send_response(200)
                self.send_header("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                filename="transferencias-prioritarias-castanhal-guarulhos.xlsx" if priority_only else "transferencias-castanhal-guarulhos.xlsx"
                self.send_header("Content-Disposition",f'attachment; filename="{filename}"')
                self.end_headers()
                self.wfile.write(content)
                return
            elif self.path == "/api/pending-priority-export":
                current=STATE.fresh_pending_data()
                content=priority_order_export(current["rows"],set(current["priority_orders"]))
                self.send_response(200)
                self.send_header("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition",'attachment; filename="pedidos-priorizados-cobertura.xlsx"')
                self.end_headers()
                self.wfile.write(content)
                return
            elif self.path == "/api/pending-import":
                STATE.import_pending(data)
            elif self.path == "/api/pending-priorities":
                STATE.set_priorities(data.get("order_keys"))
            elif self.path == "/api/manual":
                if "content" in data:
                    STATE.import_manual_stock(data)
                    self.respond(STATE.data())
                    return
                if STATE.stock_store is not None:
                    raise ValueError("Importe o estoque pelo formulário de cada filial.")
                stocks = data["stocks"]
                for row in stocks:
                    if len(row)!=4 or not row[0] or not str(row[1]).strip() or not row[2]:
                        raise ValueError("Linha inválida")
                    if row[3] is None or not dec(row[3]).is_finite():
                        raise ValueError("Saldo inválido")
                allocate([],stocks,{}, {})
                with LOCK:
                    updated = dict(stocks=stocks, castanhal_available={str(r[0]):r[3] for r in stocks if r[1]=="Castanhal"}, version="manual", created_at=datetime.now(timezone.utc).isoformat(timespec="seconds"))
                    save_json(HERE/"estoque_manual.json", updated)
                    STATE.snapshot = updated
                    STATE.sync = "Estoque importado manualmente"
            else:
                self.respond({"error":"Não encontrado"},404)
                return
            self.respond(STATE.data())
        except Exception as error:
            self.respond({"error":str(error)},400)


if __name__ == "__main__":
    port = int(os.environ.get("COMERCIAL360_PORT", "8765"))
    with ThreadingHTTPServer(("127.0.0.1", port), Handler) as server:
        STATE = State()
        print(f"Mariza Comercial 360: http://127.0.0.1:{port}", flush=True)
        server.serve_forever()
