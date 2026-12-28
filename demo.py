"""Isolated, temporary data for checking the public Vercel demo."""
from copy import deepcopy
from datetime import datetime, timezone
from threading import Lock
from uuid import uuid4

from app import State, dec
from pending_store import PendingConflict
from transferencias import empty_transfer_snapshot, resolve_destinations


class MemorySnapshot:
    def __init__(self, value=None):
        self.record = deepcopy(value)

    def fetch(self, *_):
        return deepcopy(self.record)

    def fetch_since(self, _):
        return self.fetch()

    def save(self, revision, value):
        current = (self.record or {}).get("revision")
        if current != revision:
            raise PendingConflict()
        self.record = {**(self.record or {}), **deepcopy(value)}
        return self.fetch()


class DemoState(State):
    def transfer_snapshot(self):
        return self.transfer_position

    def publish_transfers(self, records):
        if any(not row["sku"].startswith("DEMO-") or not row["order"].startswith("DEMO-")
               for rows in records.values() for row in rows):
            raise ValueError("Use somente o arquivo de transferências fictícias com códigos DEMO.")
        tabs = resolve_destinations(records)
        checked_at = datetime.now(timezone.utc).isoformat(timespec="seconds")
        self.transfer_position = {"tabs": tabs, "checked_at": checked_at, "sheet_url": "", "source": "excel"}
        return {"counts": {kind: len(rows) for kind, rows in tabs.items()},
                "checked_at": checked_at, "queued": 0, "source": "excel"}


def demo_state():
    state = object.__new__(DemoState)
    state.transfer_position = empty_transfer_snapshot()
    today = datetime.now(timezone.utc).date().isoformat()
    products = {"DEMO-01": "Ervilha fictícia", "DEMO-02": "Milho fictício"}
    customers = ("Mercado Exemplo", "Distribuidora Exemplo", "Empório Exemplo")
    state.lines = []
    history = []
    for index, (sku, quantity, price) in enumerate((
        ("DEMO-01", 12, 24), ("DEMO-02", 18, 16), ("DEMO-01", 30, 24),
    ), 1):
        order = f"DEMO-{index:03}"
        customer = customers[index - 1]
        state.lines.append({
            "id": str(index), "order": order, "order_key": f"DEMO-SP|{order}", "date": today,
            "origin": "DEMO-SP", "base": "Guarulhos", "sku": sku,
            "product": products[sku], "category": "Mercearia", "demand": dec(quantity),
            "value": dec(price * quantity), "price": dec(price), "reference_price": dec(price),
            "uf": "SP", "customer": customer, "seller": "DEMO - Vendedor fictício",
            "discount": dec(0), "table": "DEMO", "status": "Pendente",
        })
        history.append({
            "id": f"Faturado:{index}", "type": "Faturado", "order": order,
            "source": "Espelho fictício", "source_row": index, "branch": "DEMO-SP",
            "date": today, "order_date": today, "invoice_date": today, "invoice": f"NF-{index}",
            "sku": sku, "product": products[sku], "category": "Mercearia",
            "customer": customer, "seller": "DEMO - Vendedor fictício",
            "uf": "SP", "scope": "Sul/Sudeste", "quantity": quantity, "weight": quantity,
            "amount": price * quantity, "price": price, "discount": 0, "table": "DEMO",
            "status": "Faturado", "company": "Demonstração", "link": "Dado fictício",
        })
    state.pending_name = "Carteira fictícia"
    state.pending_imported_at = today
    state.pending_revision = state.pending_workbook_revision = str(uuid4())
    state.priority_orders = set()
    state.pending_store = MemorySnapshot({
        "revision": state.pending_revision, "workbook_revision": state.pending_workbook_revision,
        "filename": state.pending_name, "imported_at": today, "priorities": [],
    })
    state.history = {"rows": history, "coverage": [{"type": "Faturado", "scope": "Sul/Sudeste", "count": len(history)}]}
    state.history_revision = {"demo": today}
    state.history_store = None
    state.history_lock = Lock()
    state.admin = {"prices": {}, "sellers": {}}
    state.price_source = [
        {"id": sku, "sku": sku, "unit": "CX", "company": "Mariza", "item": sku,
         "product": label, "table": "DEMO", "price": 24 if sku == "DEMO-01" else 16,
         "group": "Mercearia", "active": "ATIVO", "history": []}
        for sku, label in products.items()
    ]
    state.seller_source = [{"id": "DEMO", "code": "DEMO", "name": "Vendedor fictício", "status": "Ativo"}]
    state.prices = state.price_source.copy()
    state.sellers = state.seller_source.copy()
    state.update_units()
    state.analytics = {"financial": {}, "policy": {}, "goals": {}}
    state.overrides = {}
    state.administration_store = MemorySnapshot()
    state.administration_revision = None
    state.snapshot = {
        "stocks": [["DEMO-01", "Guarulhos", "CX", 18], ["DEMO-02", "Guarulhos", "CX", 8],
                   ["DEMO-01", "Castanhal", "CX", 6], ["DEMO-02", "Castanhal", "CX", 15]],
        "castanhal_available": {"DEMO-01": 6, "DEMO-02": 15}, "complete": False,
        "created_at": today, "version": "demo",
    }
    state.stock_store = MemorySnapshot()
    state.stock_revision = None
    state.sync = "Demonstração com dados fictícios"
    state.mode = "manual"
    return state
