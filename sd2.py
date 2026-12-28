"""Importação incremental da SD2, com identidade fiscal por empresa."""
import base64
import csv
import io
import json
import sqlite3
from collections import Counter, defaultdict
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path

from analytics import identity, numeric

DB = Path(__file__).with_name("custos_sd2.sqlite3")
COMPANIES = {"Mariza", "Fruta Sul"}
KEY = ("Filial", "Num. Docto.", "Serie", "Item", "Cliente", "Loja")
REQUIRED = {*KEY, "Emissao", "Produto", "No do Pedido", "Tipo Saida", "Cod. Fiscal",
            "Quantidade", "Vlr.Total", "Custo", "Vlr.ICMS", "Valor Pis", "Valor Cofins"}
TAXES = ("Vlr.ICMS", "Vlr.IPI", "Valor Pis", "Valor Cofins", "ICMS Solid.", "ICMS Difal",
         "Valor FECP", "Vlr FCP Prop", "Vlr FCP ST", "Vl. Pis ST", "Vl. Cof ST", "Ded.ICMS")
NUMBERS = {"Quantidade", "Vlr.Unitario", "Vlr.Total", "Vlr.Bruto", "Prc Tabela", "Desconto",
           "Custo", "Vlr. Frete", "Vlr. Despesa", "Vlr. Seguro", "Qtde Devol.", "Valor Devol.",
           *TAXES, *(f"Comissao {n}" for n in range(1, 6))}
FIELDS = REQUIRED | NUMBERS | {"Item do Ped.", "Desc.Item", "Tipo de N.F.", "Estado Dest.",
                              "Unidade", "N.F.Original", "Serie Orig."}


@contextmanager
def connect(path=DB):
    db = sqlite3.connect(path, timeout=30)
    try:
        with db:
            db.execute("""CREATE TABLE IF NOT EXISTS items (
                company TEXT NOT NULL, fiscal_key TEXT NOT NULL, branch TEXT NOT NULL,
                emission TEXT NOT NULL, payload TEXT NOT NULL,
                PRIMARY KEY(company, fiscal_key))""")
            yield db
    finally:
        db.close()


def code(value):
    value = str(value or "").strip().upper()
    return str(int(value)) if value.isdigit() else value


def read_rows(raw):
    try:
        source = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        source = raw.decode("cp1252")
    handle = io.StringIO(source, newline="")
    first = handle.readline().strip()
    if first.strip('"').upper() == "SD2":
        while True:
            position = handle.tell()
            line = handle.readline()
            if not line or line.strip():
                handle.seek(position)
                break
    else:
        handle.seek(0)
    reader = csv.DictReader(handle, delimiter=";")
    missing = REQUIRED - set(reader.fieldnames or [])
    if missing:
        raise ValueError("Campos obrigatórios ausentes na SD2: " + ", ".join(sorted(missing)))
    rows = {}
    for number, row in enumerate(reader, 1):
        if not any(row.values()):
            continue
        if None in row or any(row.get(key) is None for key in REQUIRED):
            raise ValueError(f"Registro {number}: estrutura CSV incompleta.")
        item = {key: row[key].strip() for key in FIELDS if key in row and row[key] is not None}
        if not all(item[key] for key in KEY):
            raise ValueError(f"Registro {number}: identificação fiscal incompleta.")
        try:
            item["Emissao"] = datetime.strptime(item["Emissao"], "%d/%m/%Y").date().isoformat()
        except ValueError:
            raise ValueError(f"Registro {number}: data de emissão inválida.") from None
        for field in NUMBERS & item.keys():
            item[field] = numeric(item[field], f"registro {number}, {field}") if item[field] else None
        for field in ("Custo", "Quantidade", "Vlr.Total", "Vlr.ICMS", "Valor Pis", "Valor Cofins"):
            if item[field] is None:
                raise ValueError(f"Registro {number}: {field} vazio, informe zero quando aplicável.")
        key = json.dumps([code(item[k]) for k in KEY], ensure_ascii=False)
        if key in rows and rows[key] != item:
            raise ValueError(f"Registro {number}: chave fiscal repetida com valores divergentes.")
        rows[key] = item
    if not rows:
        raise ValueError("O arquivo SD2 está vazio.")
    return rows


def import_file(company, raw, path=DB):
    if company not in COMPANIES:
        raise ValueError("Selecione a empresa de origem do arquivo.")
    rows = read_rows(raw)
    counts = Counter(new=0, updated=0, unchanged=0)
    with connect(path) as db:
        db.execute("BEGIN IMMEDIATE")
        for key, item in rows.items():
            previous = db.execute("SELECT payload FROM items WHERE company=? AND fiscal_key=?", (company, key)).fetchone()
            old = json.loads(previous[0]) if previous else None
            merged = {**(old or {}), **item}
            if merged == old:
                counts["unchanged"] += 1
                continue
            counts["updated" if old else "new"] += 1
            db.execute("""INSERT INTO items VALUES (?,?,?,?,?) ON CONFLICT(company,fiscal_key)
                       DO UPDATE SET branch=excluded.branch,emission=excluded.emission,payload=excluded.payload""",
                       (company, key, item["Filial"], item["Emissao"], json.dumps(merged, ensure_ascii=False)))
    return dict(counts)


def import_request(data):
    raw = base64.b64decode(data["content"], validate=True)
    if len(raw) > 100 * 1024 * 1024:
        raise ValueError("Arquivo maior que 100 MB. Divida por período ou filial.")
    return import_file(data.get("company"), raw)


def match_key(company, branch, invoice, series, date, order, sku, customer):
    return (company, code(branch), code(invoice), code(series), date, code(order), code(sku), code(customer))


def summary(invoices, path=DB):
    """Concilia apenas chaves únicas e filiais cuja empresa foi confirmada."""
    if not path.exists():
        return {"periods": [], "matched": {}}
    branch_companies = {"01 - Castanhal/PA": "Mariza", "02 - Guarulhos/SP": "Mariza",
                        "01 - Capão do Leão/RS": "Fruta Sul"}
    bi = defaultdict(list)
    for row in invoices:
        company = branch_companies.get(row.get("branch"))
        if row.get("type") != "Faturado" or not company or "-" not in row.get("invoice", ""):
            continue
        invoice, series = row["invoice"].rsplit("-", 1)
        key = match_key(company, row["branch"].split(" - ")[0], invoice, series, row["date"],
                        row["order"], row["sku"], row["customer"].split(" - ")[0])
        bi[key].append(row)
    candidates = defaultdict(list)
    periods = Counter()
    with connect(path) as db:
        for company, branch, emission, payload in db.execute("SELECT company,branch,emission,payload FROM items"):
            periods[(company, branch, emission[:7])] += 1
            item = json.loads(payload)
            key = match_key(company, branch, item["Num. Docto."], item["Serie"], emission,
                            item["No do Pedido"], item["Produto"], item["Cliente"])
            if key in bi:
                candidates[key].append(item)
    matched = {}
    for key, items in candidates.items():
        if len(items) != 1 or len(bi[key]) != 1:
            continue
        item, row = items[0], bi[key][0]
        if row.get("quantity") is None or abs(row["quantity"] - item["Quantidade"]) > 0.00001:
            continue
        matched[identity(row)] = {"cmv": item["Custo"], "icms": item["Vlr.ICMS"],
                                   "pis": item["Valor Pis"], "cofins": item["Valor Cofins"],
                                   "taxes": {field: item.get(field) for field in TAXES}}
    return {"periods": [{"company": c, "branch": b, "month": m, "count": n}
                        for (c, b, m), n in sorted(periods.items(), key=lambda x: (x[0][2], x[0][0], x[0][1]), reverse=True)],
            "matched": matched}
