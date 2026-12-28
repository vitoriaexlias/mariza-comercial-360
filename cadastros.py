"""Importação e auditoria local dos cadastros comerciais."""
import base64
import csv
import io
import math
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from uuid import uuid4

from openpyxl import load_workbook


TEMPLATES = {
    "clients": ("Empresa", "Codigo", "Loja", "Razao Social", "UF", "Cidade", "Vendedor", "Tabela", "Status"),
    "sellers": ("Codigo", "Nome", "Supervisor", "Gerente", "Comissao", "Vend.Ativo", "Status", "E SUPERVISOR"),
    "supervisors": ("Codigo", "Nome", "Status"),
    "managers": ("Codigo", "Nome", "Status"),
    "products": ("Empresa", "Item", "Codigo", "Produto", "Grupo", "FC", "UND", "Status Produto"),
    "tables": ("Empresa", "Tabela", "Status Tabela"),
    "prices": ("Empresa", "Item", "Codigo", "Produto", "Tabela", "Preco", "Grupo", "FC", "UND", "Status Produto"),
}


def text(value):
    return str(value).strip() if value is not None else ""


def norm(value):
    return " ".join(unicodedata.normalize("NFKD", text(value)).encode("ascii", "ignore").decode().upper().split())


def code(value):
    raw = text(value).split(" - ", 1)[0].strip()
    # Códigos com zeros à esquerda podem identificar pessoas ou itens distintos.
    return norm(raw)


def company(value):
    name = norm(value).replace(" ", "")
    if name == "MARIZA":
        return "Mariza"
    if name == "FRUTASUL":
        return "Frutasul"
    raise ValueError("Informe a empresa Mariza ou Fruta Sul.")


def status(value, allow_blank=False):
    state = norm(value)
    if state in {"ATIVO", "ATIVA", "SIM", "S", "1"}:
        return "Ativo"
    if state in {"INATIVO", "INATIVA", "NAO", "N", "2"}:
        return "Inativo"
    if not state and allow_blank:
        return ""
    raise ValueError("Status deve ser Ativo ou Inativo.")


def number(value, label):
    raw = text(value)
    if "," in raw:
        raw = raw.replace(".", "").replace(",", ".")
    try:
        result = float(raw)
    except ValueError:
        raise ValueError(f"{label} inválido.") from None
    if not math.isfinite(result) or result < 0:
        raise ValueError(f"{label} inválido.")
    return result


def row_key(kind, row):
    if kind == "clients":
        return (norm(row["company"]), code(row["code"]), code(row["store"]))
    if kind in {"sellers", "supervisors", "managers"}:
        return (code(row["code"]),)
    if kind == "products":
        return (norm(row["company"]), code(row["sku"]), code(row.get("item")))
    if kind == "tables":
        return (norm(row["company"]), code(row["table"]))
    return (norm(row["company"]), code(row["sku"]), code(row.get("item")), code(row["table"]))


def sheet_rows(raw, filename):
    if filename.lower().endswith(".xlsx"):
        book = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        try:
            yield from book.active.values
        finally:
            book.close()
    elif filename.lower().endswith(".csv"):
        try:
            source = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            source = raw.decode("cp1252")
        yield from csv.reader(io.StringIO(source), delimiter=";")
    else:
        raise ValueError("Selecione arquivo XLSX ou CSV com ponto e vírgula.")


def read_import(kind, raw, filename):
    if kind not in TEMPLATES:
        raise ValueError("Tipo de cadastro inválido.")
    headers = {norm(v) for v in TEMPLATES[kind]}
    required = {
        "clients": {"EMPRESA", "CODIGO", "LOJA", "RAZAO SOCIAL", "STATUS"},
        "sellers": {"CODIGO", "NOME"}, "supervisors": {"CODIGO", "NOME", "STATUS"},
        "managers": {"CODIGO", "NOME", "STATUS"},
        "products": {"EMPRESA", "ITEM", "CODIGO", "PRODUTO", "UND", "STATUS PRODUTO"},
        "tables": {"EMPRESA", "TABELA", "STATUS TABELA"},
        "prices": {"EMPRESA", "ITEM", "CODIGO", "PRODUTO", "TABELA", "PRECO", "UND", "STATUS PRODUTO"},
    }[kind]
    reader = iter(sheet_rows(raw, filename))
    for index, line in enumerate(reader, 1):
        names = [norm(v) for v in line]
        if required.issubset(names):
            columns = {name: names.index(name) for name in headers if name in names}
            break
        if index >= 20:
            raise ValueError("Cabeçalho incompatível. Utilize o modelo de importação ou o relatório original.")
    else:
        raise ValueError("Cabeçalho do cadastro não localizado.")
    batch = {}
    repeats = ignored = 0
    for index, line in enumerate(reader, index + 1):
        if not any(v is not None and text(v) for v in line):
            continue
        values = {name: line[pos] if pos < len(line) else None for name, pos in columns.items()}
        first = norm(line[0]) if line else ""
        if (first in {"TOTAL", "TOTAL GERAL"} or first.startswith(("FILTROS APLICADOS:", "DT.REF:", "TOTAL DE REGISTROS IMPRESSOS:"))
                or all(norm(values.get(name)) == name for name in required)):
            continue
        if kind in {"prices", "products", "tables"} and norm(values.get("EMPRESA")) in {"AMAZONSOUL", "POLAR"}:
            ignored += 1
            continue
        try:
            record = parse_record(kind, values)
        except ValueError as exc:
            raise ValueError(f"Linha {index}: {exc}") from None
        if record is None:
            continue
        key = row_key(kind, record)
        if key in batch:
            if batch[key] != record:
                raise ValueError(f"Linha {index}: cadastro repetido com valores divergentes. Confira a chave no arquivo.")
            repeats += 1
        else:
            batch[key] = record
    if not batch:
        raise ValueError("Nenhum registro válido no arquivo.")
    return list(batch.values()), repeats, ignored


def parse_record(kind, row):
    def pick(field):
        return text(row.get(field))
    def require(*fields):
        if any(not pick(field) for field in fields):
            raise ValueError("Preencha " + ", ".join(fields) + ".")
    if kind in {"sellers", "supervisors", "managers"}:
        if not pick("CODIGO") and not pick("NOME"):
            return None
        require("CODIGO", "NOME")
        result = {"code": pick("CODIGO"), "name": pick("NOME")}
        if kind == "sellers":
            for column, field in (("SUPERVISOR", "supervisor"), ("GERENTE", "manager"), ("COMISSAO", "commission"), ("VEND.ATIVO", "active"), ("STATUS", "status"), ("E SUPERVISOR", "is_supervisor")):
                if column in row:
                    result[field] = pick(column)
            if result.get("status"):
                result["status"] = status(result["status"])
            elif result.get("active"):
                status(result["active"])
        else:
            result["status"] = status(pick("STATUS"))
        return result
    if kind == "clients":
        require("EMPRESA", "CODIGO", "LOJA", "RAZAO SOCIAL", "STATUS")
        result = {"company": company(pick("EMPRESA")), "code": pick("CODIGO"), "store": pick("LOJA"),
                  "name": pick("RAZAO SOCIAL"), "status": status(pick("STATUS"))}
        for column, field in (("UF", "uf"), ("CIDADE", "city"), ("VENDEDOR", "seller"), ("TABELA", "table")):
            if column in row:
                result[field] = pick(column)
        return result
    if kind == "tables":
        require("EMPRESA", "TABELA", "STATUS TABELA")
        return {"company": company(pick("EMPRESA")), "table": pick("TABELA"), "status": status(pick("STATUS TABELA"))}
    require("EMPRESA", "ITEM", "CODIGO", "PRODUTO", "UND", "STATUS PRODUTO")
    record = {"company": company(pick("EMPRESA")), "item": pick("ITEM"), "sku": pick("CODIGO"),
              "product": pick("PRODUTO"), "unit": pick("UND").upper(), "active": status(pick("STATUS PRODUTO")).upper()}
    for column, field in (("GRUPO", "group"), ("FC", "factor")):
        if column in row:
            record[field] = pick(column)
    if kind == "prices":
        require("TABELA", "PRECO")
        record.update(table=pick("TABELA"), price=number(row["PRECO"], "Preço"))
    return record


def same(field, old, new):
    if field in {"price", "commission", "factor"}:
        try:
            return number(old, field) == number(new, field)
        except ValueError:
            pass
    if field in {"active", "status"}:
        try:
            return status(old, True) == status(new, True)
        except ValueError:
            pass
    return text(old) == text(new)


def audited(old, incoming, origin, kind):
    timestamp = datetime.now().isoformat(timespec="seconds")
    changes = {field: {"previous": old.get(field), "current": value} for field, value in incoming.items()
               if field not in {"id", "changes", "history"} and not same(field, old.get(field), value)}
    if old and not changes:
        return old
    record = {**old, **incoming, "id": old.get("id") or kind + ":" + uuid4().hex}
    record["changes"] = [*old.get("changes", []), {"date": timestamp, "source": origin, "fields": changes}]
    if kind == "prices":
        record["history"] = list(old.get("history", []))
        if old and "price" in changes:
            record["history"].append({"date": timestamp, "previous": old["price"], "current": incoming["price"]})
    return record


def merge(kind, current, imported, overrides, origin):
    index = defaultdict(list)
    for row in current:
        index[row_key(kind, row)].append(row)
    result = dict(overrides)
    counts = Counter(new=0, updated=0, unchanged=0)
    for incoming in imported:
        candidates = index[row_key(kind, incoming)]
        if len(candidates) > 1:
            raise ValueError("Chave ambígua na base existente. Confira empresa, código, item e tabela.")
        old = candidates[0] if candidates else {}
        record = audited(old, incoming, origin, kind)
        if record is old:
            counts["unchanged"] += 1
        else:
            result[record["id"]] = record
            counts["updated" if old else "new"] += 1
    return result, dict(counts)


def derived_products(prices):
    fields = ("company", "item", "sku", "product", "group", "factor", "unit", "active")
    groups = defaultdict(list)
    for row in prices:
        groups[row_key("products", row)].append(row)
    result = []
    for identity, rows in groups.items():
        record = {field: rows[0].get(field, "") for field in fields}
        for field in ("product", "group", "factor", "unit", "active"):
            if any(not same(field, record[field], row.get(field)) for row in rows[1:]):
                record[field] = "A conferir"
        record["id"] = "product:" + "|".join(identity)
        result.append(record)
    return result


def derived_tables(prices):
    result = {}
    for row in prices:
        identity = row_key("tables", row)
        result.setdefault(identity, {"id": "table:" + "|".join(identity), "company": row["company"],
                                     "table": row["table"], "status": "A conferir"})
    return list(result.values())


def derived_hierarchy(sellers, field):
    lookup = {code(row["code"]): row for row in sellers}
    result = {}
    for row in sellers:
        values = [text(row.get(field))]
        if field == "supervisor" and norm(row.get("is_supervisor")) == "SIM":
            values.append(text(row["code"]))
        for value in values:
            identity = code(value)
            if not identity or set(identity) == {"0"}:
                continue
            person = lookup.get(identity, {})
            try:
                state = status(person.get("status") or person.get("active"), True) or "A conferir"
            except ValueError:
                state = "A conferir"
            result.setdefault(identity, {"id": field + ":" + identity, "code": text(person.get("code")) or value.split(" - ", 1)[0],
                                         "name": text(person.get("name")) or (value.split(" - ", 1)[1] if " - " in value else "A conferir"), "status": state})
    return list(result.values())


def request(data):
    name = text(data.get("name"))
    raw = base64.b64decode(data["content"], validate=True)
    if len(raw) > 30 * 1024 * 1024:
        raise ValueError("Arquivo maior que 30 MB. Divida o cadastro em lotes.")
    kind = data.get("type")
    rows, repeated, ignored = read_import(kind, raw, name)
    return kind, rows, repeated, ignored, name
