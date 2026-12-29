"""Atualizações incrementais dos espelhos BI, preservando os arquivos originais."""
import base64
from collections import Counter
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile

from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException


HERE = Path(__file__).resolve().parent
SOURCES = HERE.parent / "integracao_protheus" / "fontes_manuais"
IMPORTED = HERE / "historico_importado"
REPORTS = {"Faturado": "Espelho Faturado.xlsx", "Bonificação": "Espelho Bonif*",
           "Ruptura": "Espelho Rupturas.xlsx", "Transferência": "Espelho Transfer*"}


def original(kind):
    return next(SOURCES.glob(REPORTS[kind]))


def source(kind, target=IMPORTED):
    path = original(kind)
    merged = target / path.name
    return merged if merged.exists() else path


def read_sheet(file):
    try:
        book = load_workbook(file, read_only=True, data_only=True)
    except (BadZipFile, InvalidFileException, KeyError, OSError) as error:
        raise ValueError("Use uma planilha Excel do espelho selecionado. O nome pode ser qualquer um.") from error
    try:
        rows = iter(book.active.values)
        header = tuple(next(rows, ()))
        if not header and "Export Details" in book.sheetnames:
            details=next(book["Export Details"].values,())
            if details and "DATA CONNECTED TO POWER BI" in normalized(details[0]):
                raise ValueError("Este Excel contém apenas uma conexão dinâmica com o Power BI, sem linhas de dados. Exporte os dados com o layout atual em Excel ou atualize a conexão e salve uma cópia com valores.")
        return header, [tuple(row) + (None,) * max(0, len(header) - len(row)) for row in rows]
    finally:
        book.close()


def normalized(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.isoformat()[:10]
    return str(value).strip().upper()


def identifier(value):
    value = normalized(value).split(" - ", 1)[0]
    return str(int(value)) if value.isdigit() else value


def key(kind, row):
    # Espelhos do BI não apresentam um identificador de item individual.
    # A identidade observada é filial, pedido, data, SKU e, para notas, NF.
    if kind == "Faturado":
        branch, order, day, sku, extra = row[0], row[2], row[3], row[7], (row[4],)
    elif kind == "Bonificação":
        branch, order, day, sku, extra = row[0], row[3], row[1], row[8], (row[2],)
    elif kind == "Ruptura":
        branch, order, day, sku, extra = row[1], row[3], row[2], row[5], (row[0],)
    else:
        branch, order, day, sku, extra = row[0], row[4], row[1], row[10], ()
    if not isinstance(day, (date, datetime)) or not all(normalized(v) for v in (branch, order, sku, *extra)):
        return None
    return (normalized(branch), identifier(order), normalized(day), identifier(sku), *(normalized(v) for v in extra))


def fingerprint(row):
    # Excel pode retornar 1 ou 1.0 para a mesma célula numérica.
    return tuple(v.strip() if isinstance(v, str) else v for v in row)


def import_report(kind, raw, target=IMPORTED, *, current=None, publish=None):
    if kind not in REPORTS:
        raise ValueError("Selecione o tipo de espelho comercial.")
    current = current or source(kind, target)
    expected, existing = read_sheet(current)
    header, incoming = (expected, existing) if raw == current.read_bytes() else read_sheet(BytesIO(raw))
    if tuple(map(normalized, header)) != tuple(map(normalized, expected)):
        raise ValueError("O cabeçalho do arquivo não corresponde ao espelho selecionado. Exporte os dados com o layout original do BI.")
    index = {}
    for i, row in enumerate(existing):
        identity = key(kind, row)
        if identity is None:
            continue
        if identity in index:
            raise ValueError("A base existente possui uma chave de pedido ambígua. É necessário conferir a origem antes da atualização.")
        index[identity] = i
    batch = {}
    counts = Counter(new=0, updated=0, unchanged=0, repeated=0, ignored=0)
    for i, row in enumerate(incoming, 2):
        if not any(v is not None and str(v).strip() for v in row):
            continue
        identity = key(kind, row)
        if identity is None:
            # O BI pode incluir uma linha de totalização ao final.
            if normalized(row[0]) in {"TOTAL", "TOTAL GERAL"} or (
                normalized(row[0]).startswith("FILTROS APLICADOS:") and not any(row[1:])
            ):
                continue
            if (kind == "Faturado" and row[3] is None and normalized(row[4]) in {"", "-"}
                    and row[9] in (None, 0) and row[11] in (None, 0)):
                counts["ignored"] += 1
                continue
            raise ValueError(f"Linha {i}: identificação incompleta. Confira filial, pedido, data, produto e nota quando aplicável.")
        if identity in batch:
            if fingerprint(batch[identity]) != fingerprint(row):
                raise ValueError(f"Linha {i}: existem itens com a mesma chave e valores diferentes. Exporte o espelho consolidado ou confira a identificação dos itens.")
            counts["repeated"] += 1
            continue
        batch[identity] = row
    if not batch:
        raise ValueError("Nenhum registro comercial válido no arquivo.")
    for identity, row in batch.items():
        position = index.get(identity)
        if position is None:
            existing.append(row)
            counts["new"] += 1
        elif fingerprint(existing[position]) != fingerprint(row):
            existing[position] = row
            counts["updated"] += 1
        else:
            counts["unchanged"] += 1
    if counts["new"] or counts["updated"]:
        # Mantém as posições das linhas antigas, inclusive IDs utilizados na análise.
        book = Workbook(write_only=True)
        sheet = book.create_sheet("Espelho")
        sheet.append(expected)
        for row in existing:
            sheet.append(row if key(kind, row) is not None else (None,) * len(expected))
        if publish is not None:
            output = BytesIO()
            book.save(output)
            publish(output.getvalue())
        else:
            target.mkdir(parents=True, exist_ok=True)
            destination = target / original(kind).name
            with NamedTemporaryFile(suffix=".xlsx", dir=target, delete=False) as temporary:
                path = Path(temporary.name)
            try:
                book.save(path)
                path.replace(destination)
            finally:
                if path.exists():
                    path.unlink()
    return {**counts, "total": len(index) + counts["new"], "type": kind,
            "first": min(k[2] for k in batch), "last": max(k[2] for k in batch)}


def import_request(data):
    raw = base64.b64decode(data["content"], validate=True)
    if len(raw) > 30 * 1024 * 1024:
        raise ValueError("Arquivo maior que 30 MB. Divida a exportação por período.")
    return import_report(data.get("type"), raw)
