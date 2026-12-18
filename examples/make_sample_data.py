"""Generate a deliberately messy sales export (Spanish column names, mixed issues)."""
import random
from datetime import date, timedelta

import pandas as pd

random.seed(42)
REGIONS = ["Norte", "Sur", "Este", "Oeste"]
PRODUCTS = {"Laptop": 850, "Monitor": 210, "Teclado": 45, "Mouse": 25, "Audífonos": 70}
SELLERS = ["Ana Torres", "Luis Quispe", "María Rojas", "Carlos Huamán", "Rosa Mamani"]

rows, start = [], date(2026, 1, 1)
for i in range(1, 1501):
    product = random.choice(list(PRODUCTS))
    d = start + timedelta(days=random.randint(0, 364))
    rows.append({
        "N° Pedido": f"PED-{i:05d}",
        "Fecha": d.isoformat() if random.random() > .1 else d.strftime("%m/%d/%Y"),  # mixed formats
        "Zona": random.choice(REGIONS) + random.choice(["", "  "]),
        "Vendedor": random.choice(SELLERS).upper() if random.random() < .1 else random.choice(SELLERS),
        "Producto": product,
        "Cantidad": str(random.randint(1, 12)),
        "Precio Unit.": f"$ {PRODUCTS[product] * random.uniform(0.9, 1.1):,.2f}",
    })
for r in random.sample(rows, 12):      # real-world garbage
    r[random.choice(["Cantidad", "Fecha", "Vendedor"])] = random.choice(["", "N/A", "-3", "abc"])
rows += random.sample(rows, 20)        # duplicated export lines
pd.DataFrame(rows).to_csv("examples/ventas_raw.csv", index=False, encoding="utf-8-sig")
print(f"examples/ventas_raw.csv: {len(rows)} rows")
