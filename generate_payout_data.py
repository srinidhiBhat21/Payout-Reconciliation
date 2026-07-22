"""
Seller Payout Reconciliation - synthetic data generator.

Produces payout_reconciliation_raw.xlsx with four sheets:
  Orders, Returns, Commission_Rates, Payouts_Received

Deliberate defects injected (ground truth printed at the end):
  ~5% unsettled  - order has no payout row
  ~3% short-paid - payout less than expected
  ~1% overpaid   - duplicate payout row
  ~8% TAT breach - payout more than 7 days after order
"""

import random
from datetime import date, timedelta

import pandas as pd

random.seed(42)

N_ORDERS = 5000
N_SELLERS = 50
START = date(2025, 1, 1)
DAYS = 90

CATEGORIES = {
    "Mobiles": 0.05,
    "Electronics": 0.08,
    "Fashion": 0.18,
    "Home": 0.12,
    "Beauty": 0.15,
    "Books": 0.10,
}

# --- Commission_Rates -------------------------------------------------
commission_df = pd.DataFrame(
    {"category": list(CATEGORIES), "commission_pct": list(CATEGORIES.values())}
)

# --- Orders -----------------------------------------------------------
orders = []
for i in range(1, N_ORDERS + 1):
    cat = random.choice(list(CATEGORIES))
    base = {
        "Mobiles": (6000, 60000),
        "Electronics": (1500, 40000),
        "Fashion": (300, 4000),
        "Home": (500, 12000),
        "Beauty": (200, 3000),
        "Books": (150, 1500),
    }[cat]
    orders.append(
        {
            "order_id": f"OD{100000 + i}",
            "seller_id": f"S{random.randint(1, N_SELLERS):03d}",
            "order_date": START + timedelta(days=random.randint(0, DAYS)),
            "category": cat,
            "order_value": round(random.uniform(*base), 2),
            "shipping_fee": round(random.choice([0, 40, 60, 90, 120]), 2),
        }
    )
orders_df = pd.DataFrame(orders)

# --- Returns (~10% of orders) ----------------------------------------
returns = []
for o in random.sample(orders, int(N_ORDERS * 0.10)):
    returns.append(
        {
            "order_id": o["order_id"],
            "return_date": o["order_date"] + timedelta(days=random.randint(2, 20)),
            "refund_amount": round(o["order_value"] * random.choice([0.5, 1.0]), 2),
        }
    )
returns_df = pd.DataFrame(returns)
refund_map = dict(zip(returns_df.order_id, returns_df.refund_amount))

# --- Payouts_Received, with defects ----------------------------------
ids = [o["order_id"] for o in orders]
random.shuffle(ids)

n_unsettled = int(N_ORDERS * 0.05)
n_short = int(N_ORDERS * 0.03)
n_over = int(N_ORDERS * 0.01)

unsettled = set(ids[:n_unsettled])
short_paid = set(ids[n_unsettled : n_unsettled + n_short])
overpaid = set(ids[n_unsettled + n_short : n_unsettled + n_short + n_over])

payouts = []
tat_breaches = set()

for o in orders:
    oid = o["order_id"]
    if oid in unsettled:
        continue

    commission = o["order_value"] * CATEGORIES[o["category"]]
    refund = refund_map.get(oid, 0.0)
    expected = o["order_value"] - commission - o["shipping_fee"] - refund

    amount = expected
    if oid in short_paid:
        amount = expected * random.uniform(0.70, 0.95)

    # 8% settled late
    if random.random() < 0.08:
        lag = random.randint(8, 25)
        tat_breaches.add(oid)
    else:
        lag = random.randint(1, 7)

    payouts.append(
        {
            "order_id": oid,
            "payout_date": o["order_date"] + timedelta(days=lag),
            "amount_received": round(amount, 2),
        }
    )

    if oid in overpaid:  # duplicate row = overpayment
        payouts.append(
            {
                "order_id": oid,
                "payout_date": o["order_date"] + timedelta(days=lag + 2),
                "amount_received": round(amount, 2),
            }
        )

payouts_df = pd.DataFrame(payouts)

# --- Write ------------------------------------------------------------
out = "/mnt/user-data/outputs/payout_reconciliation_raw.xlsx"
with pd.ExcelWriter(out, engine="openpyxl", date_format="YYYY-MM-DD") as w:
    orders_df.to_excel(w, sheet_name="Orders", index=False)
    returns_df.to_excel(w, sheet_name="Returns", index=False)
    commission_df.to_excel(w, sheet_name="Commission_Rates", index=False)
    payouts_df.to_excel(w, sheet_name="Payouts_Received", index=False)

print("GROUND TRUTH (keep this - do not put it in the workbook)")
print(f"  Orders        : {len(orders_df)}")
print(f"  Returns       : {len(returns_df)}")
print(f"  Payout rows   : {len(payouts_df)}")
print(f"  Unsettled     : {len(unsettled)}")
print(f"  Short-paid    : {len(short_paid)}")
print(f"  Overpaid (dup): {len(overpaid)}")
print(f"  TAT breaches  : {len(tat_breaches)}")
