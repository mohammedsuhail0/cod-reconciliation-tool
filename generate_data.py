"""
generate_data.py
================
Creates simulated Hyderabad quick-commerce Cash-on-Delivery (COD) sheets:
    - data/system_orders.csv       (what the company system says was delivered)
    - data/rider_collections.csv   (what riders actually submitted at shift end)

IMPORTANT: All data here is 100% simulated practice data — NOT real private
company records.

Run:
    python generate_data.py
"""

from datetime import datetime, timedelta
from pathlib import Path
import random

import pandas as pd


AREAS = [
    "Banjara Hills",
    "Madhapur",
    "Gachibowli",
    "Kondapur",
    "Kukatpally",
    "Bandlaguda",
]

RIDERS = [
    ("R-01", "Imran"),
    ("R-02", "Kiran"),
    ("R-03", "Suresh"),
    ("R-04", "Arjun"),
    ("R-05", "Sameer"),
    ("R-06", "Ravi"),
    ("R-07", "Faisal"),
    ("R-08", "Deepak"),
    ("R-09", "Nikhil"),
    ("R-10", "Zaid"),
    ("R-11", "Prakash"),
    ("R-12", "Tarun"),
    ("R-13", "Ajay"),
    ("R-14", "Salman"),
    ("R-15", "Vikram"),
]

PAYMENT_MODES = ["Cash", "UPI on Delivery", "Cash", "Cash"]


def generate_cod_pair(
    num_orders: int = 500,
    seed: int = 42,
    start_date: str = "2026-10-12",
    prefix: str = "COD",
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Generate a matched pair of system orders and rider collection rows with realistic errors."""
    rng = random.Random(seed)
    base_dt = datetime.strptime(start_date, "%Y-%m-%d")

    system_rows = []
    rider_rows = []

    for i in range(1, num_orders + 1):
        order_id = f"{prefix}-{1000 + i}"
        area = rng.choice(AREAS)
        rider_id, rider_name = rng.choice(RIDERS)
        order_date = (base_dt + timedelta(days=rng.randint(0, 4))).strftime("%Y-%m-%d")
        expected = round(rng.uniform(140, 1450))
        mode = rng.choice(PAYMENT_MODES)

        system_rows.append({
            "order_id": order_id,
            "order_date": order_date,
            "store_area": area,
            "rider_id": rider_id,
            "rider_name": rider_name,
            "payment_mode": mode,
            "expected_amount": expected,
        })

        # Assign realistic payout mismatches — concentrated on a few riders/areas
        roll = rng.random()

        # 1) Missing payout entry in rider sheet (rider forgot or hasn't deposited yet)
        missing_prob = 0.09 if rider_id in ("R-05", "R-11") else 0.025
        if roll < missing_prob:
            continue

        # 2) Short payment (cash short / wrong change handed back)
        short_prob = missing_prob + (0.14 if rider_id in ("R-05", "R-08", "R-14") else 0.03)
        if roll < short_prob:
            short_by = rng.choice([20, 30, 50, 75, 100, 150, 200])
            collected = max(0, expected - short_by)
            rider_rows.append({
                "order_id": order_id,
                "collection_date": order_date,
                "rider_id": rider_id,
                "rider_name": rider_name,
                "payment_mode": mode,
                "collected_amount": collected,
            })
            continue

        # 3) Excess payment (small over-collection or extra note submitted)
        excess_prob = short_prob + 0.025
        if roll < excess_prob:
            extra_by = rng.choice([10, 20, 30, 50])
            rider_rows.append({
                "order_id": order_id,
                "collection_date": order_date,
                "rider_id": rider_id,
                "rider_name": rider_name,
                "payment_mode": mode,
                "collected_amount": expected + extra_by,
            })
            continue

        # 4) Tiny Rs 1-2 rounding difference (lets user test the tolerance control)
        round_prob = excess_prob + 0.025
        collected = expected + rng.choice([-2, -1, 1, 2]) if roll < round_prob else expected

        row = {
            "order_id": order_id,
            "collection_date": order_date,
            "rider_id": rider_id,
            "rider_name": rider_name,
            "payment_mode": mode,
            "collected_amount": collected,
        }
        rider_rows.append(row)

        # 5) Duplicate entry in rider sheet (accidentally logged twice)
        if rng.random() < 0.016:
            rider_rows.append(dict(row))

    # 6) Extra rows in rider sheet whose Order ID does not exist in system orders
    for j in range(1, 5):
        r_id, r_name = rng.choice(RIDERS)
        rider_rows.append({
            "order_id": f"{prefix}-99{j:02d}",
            "collection_date": (base_dt + timedelta(days=rng.randint(0, 4))).strftime("%Y-%m-%d"),
            "rider_id": r_id,
            "rider_name": r_name,
            "payment_mode": "Cash",
            "collected_amount": rng.choice([210, 340, 490, 620]),
        })

    rng.shuffle(rider_rows)
    return pd.DataFrame(system_rows), pd.DataFrame(rider_rows)


def main() -> None:
    data_dir = Path(__file__).resolve().parent / "data"
    data_dir.mkdir(exist_ok=True)

    sys_df, rid_df = generate_cod_pair(num_orders=500, seed=42, start_date="2026-10-12", prefix="COD")
    sys_df.to_csv(data_dir / "system_orders.csv", index=False)
    rid_df.to_csv(data_dir / "rider_collections.csv", index=False)
    print(f"Created {len(sys_df)} system rows and {len(rid_df)} rider rows in {data_dir}")


if __name__ == "__main__":
    main()
