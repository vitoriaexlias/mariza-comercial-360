"""Validate the local financial and commercial planning inputs."""
import csv
import io
import math
from datetime import date


def numeric(value, label, minimum=None):
    if value is None or str(value).strip()=="":
        raise ValueError(f"Informe {label}; use zero explícito quando aplicável.")
    raw=str(value).strip()
    if "," in raw:
        raw=raw.replace(".","").replace(",",".")
    try:
        n=float(raw)
    except ValueError:
        raise ValueError(f"{label}: número inválido.")
    if not math.isfinite(n) or (minimum is not None and n<minimum):
        raise ValueError(f"{label}: valor inválido.")
    return n


def identity(row):
    return "|".join(str(row.get(k) or "").strip() for k in
                    ("id","branch","order","invoice","date","sku","customer"))


FIELDS=("receita_liquida","cmv","frete","comissao","outras_despesas")


def update(config, data, invoices):
    result={**config}
    action=data.get("action")
    if action=="financial":
        reader=csv.DictReader(io.StringIO(data["csv"].lstrip("\ufeff")),delimiter=";")
        required={"id","branch","order","invoice","date","sku","customer",*FIELDS}
        if not required.issubset(reader.fieldnames or []):
            raise ValueError("Use o modelo CSV disponibilizado na plataforma.")
        known={identity(r) for r in invoices if r["type"]=="Faturado"}
        values={}
        for i,r in enumerate(reader,2):
            if not any(str(r.get(k) or "").strip() for k in FIELDS):
                continue
            key=identity(r)
            if key not in known or key in values:
                raise ValueError(f"Linha {i}: identificação divergente ou duplicada.")
            # Net revenue and CMV are required for gross profit; all variable
            # expenses must be explicit before contribution margin is available.
            values[key]={k:numeric(r[k],f"linha {i}, {k}") if str(r[k] or "").strip() else None for k in FIELDS}
            for k in FIELDS[:2]:
                if values[key][k] is None:
                    raise ValueError(f"Linha {i}: {k} obrigatório.")
        if not values:
            raise ValueError("Nenhuma linha financeira preenchida.")
        result["financial"]={**config.get("financial",{}),**values}
    elif action=="policy":
        category=str(data.get("category") or "").strip()
        limit=numeric(data.get("limit"),"limite de desconto",0)
        if limit>100:
            raise ValueError("Limite máximo de 100%.")
        result["policy"]={**config.get("policy",{}),category:limit}
    elif action=="goal":
        month=str(data.get("month",""))
        if len(month)!=7:
            raise ValueError("Informe o mês.")
        date.fromisoformat(month+"-01")
        level=data.get("level")
        target=str(data.get("target") or "").strip()
        if level not in {"seller","supervisor_master","manager_master"} or not target:
            raise ValueError("Informe o nível e o responsável.")
        value=numeric(data.get("value"),"meta de faturamento",0)
        units=numeric(data.get("units"),"meta de volume",0) if str(data.get("units") or "").strip() else None
        key="|".join((month,level,target))
        result["goals"]={**config.get("goals",{}),key:dict(month=month,level=level,target=target,value=value,units=units)}
    else:
        raise ValueError("Ação inválida.")
    return result
