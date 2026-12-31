import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime, date

df = pd.read_excel("task1_marketplace_delivery_sla_raw.xlsx")

original_count = len(df)

df.columns = df.columns.str.strip().str.lower()

text_columns = [
    "city",
    "courier",
    "payment_status",
    "order_status",
    "is_test_order"
]

for col in text_columns:
    df[col] = df[col].astype("string").str.strip().str.lower()

df["city"] = df["city"].replace({
    "bangalore": "bengaluru"
}).str.title()

df["courier"] = df["courier"].replace({
    "shipquick": "ShipQuick",
    "fastbee": "FastBee",
    "blue dart": "Blue Dart",
    "bluedart": "Blue Dart"
})


def fix_date(value):
    if pd.isna(value):
        return pd.NaT

    if isinstance(value, (datetime, date)):
        if value.day <= 12:
            return pd.Timestamp(
                year=value.year,
                month=value.day,
                day=value.month
            )
        return pd.Timestamp(value)

    return pd.to_datetime(
        str(value).strip(),
        format="mixed",
        dayfirst=True,
        errors="coerce"
    )


date_columns = [
    "order_date",
    "shipped_at",
    "delivered_at",
    "updated_at"
]

for col in date_columns:
    df[col] = pd.to_datetime(
        df[col].apply(fix_date),
        errors="coerce"
    )

df = df.drop_duplicates()

df = df.sort_values(
    "updated_at",
    na_position="first",
    kind="stable"
)

df = df.drop_duplicates(
    subset="order_id",
    keep="last"
).copy()

duplicates_removed = original_count - len(df)

df["promised_days"] = pd.to_numeric(
    df["promised_days"], errors="coerce"
)

df["order_value"] = pd.to_numeric(
    df["order_value"], errors="coerce"
)

df["is_test_order"] = df["is_test_order"].fillna("unknown")
df["order_status"] = df["order_status"].fillna("unknown")


def validate_order(row):
    if row["is_test_order"] != "no":
        return "Test or Unknown Order"

    if row["order_status"] != "delivered":
        return "Not Delivered"

    if pd.isna(row["promised_days"]):
        return "Missing Promised Days"

    if row["promised_days"] <= 0:
        return "Invalid Promised Days"

    if pd.isna(row["shipped_at"]):
        return "Missing Shipping Date"

    if pd.isna(row["delivered_at"]):
        return "Missing Delivery Date"

    if row["delivered_at"] < row["shipped_at"]:
        return "Invalid Delivery Date"

    if pd.notna(row["order_date"]):
        if row["shipped_at"] < row["order_date"]:
            return "Shipping Before Order Date"

    if row["delivered_at"].month != 5 or row["delivered_at"].year != 2026:
        return "Outside May 2026"

    return "Valid"


df["validation_status"] = df.apply(validate_order, axis=1)

rejected = df[df["validation_status"] != "Valid"].copy()

cleaned = df[df["validation_status"] == "Valid"].copy()

cleaned["actual_transit_days"] = (
    cleaned["delivered_at"] - cleaned["shipped_at"]
).dt.days

cleaned["sla_met"] = (
    cleaned["actual_transit_days"] <= cleaned["promised_days"]
)

cleaned["delivery_status"] = cleaned["sla_met"].map({
    True: "On Time",
    False: "Late"
})

cleaned["delay_days"] = (
    cleaned["actual_transit_days"] - cleaned["promised_days"]
).clip(lower=0)

summary = cleaned.groupby("courier").agg(
    eligible_orders=("order_id", "count"),
    on_time_orders=("sla_met", "sum")
).reset_index()

summary["on_time_rate"] = (
    summary["on_time_orders"] / summary["eligible_orders"]
).round(2)

total_orders = len(cleaned)

on_time_orders = int(cleaned["sla_met"].sum())

late_orders = total_orders - on_time_orders

overall_rate = (
    on_time_orders / total_orders * 100
    if total_orders > 0 else float("nan")
)

print("\nData Cleaning Summary")

print("Original Records:", original_count)
print("Duplicates Removed:", duplicates_removed)
print("Rejected Orders:", len(rejected))
print("Eligible Orders:", total_orders)

print("\nCleaned Data")

print(cleaned[[
    "order_id",
    "courier",
    "shipped_at",
    "delivered_at",
    "promised_days",
    "actual_transit_days",
    "delivery_status"
]].to_string(index=False))

print("\nRejected Orders")

print(rejected[[
    "order_id",
    "validation_status"
]].to_string(index=False))

print("\nCourier Level Summary")

print(summary.to_string(index=False))

print("\nOverall Performance")

print("Total Eligible Orders:", total_orders)
print("On-Time Orders:", on_time_orders)
print("Late Orders:", late_orders)
print(f"Overall On-Time Rate: {overall_rate:.2f}%")

cleaned.to_excel("cleaned_orders.xlsx", index=False)

rejected.to_excel("rejected_orders.xlsx", index=False)

summary.to_excel("courier_performance.xlsx", index=False)

if not summary.empty:

    plt.figure(figsize=(8, 5))

    bars = plt.bar(
        summary["courier"],
        summary["on_time_rate"] * 100,
        color="steelblue",
        width=0.5
    )

    plt.title("Courier-wise On-Time Delivery Rate - May 2026")
    plt.xlabel("Courier")
    plt.ylabel("On-Time Delivery Rate (%)")
    plt.ylim(0, 110)

    plt.grid(axis="y", linestyle="--", alpha=0.3)

    for bar in bars:
        height = bar.get_height()

        plt.text(
            bar.get_x() + bar.get_width() / 2,
            height + 2,
            f"{height:.0f}%",
            ha="center"
        )

    plt.tight_layout()
    plt.savefig("courier_performance.png", dpi=300)

    late = (
        summary["eligible_orders"] -
        summary["on_time_orders"]
    )

    plt.figure(figsize=(8, 5))

    plt.bar(
        summary["courier"],
        summary["on_time_orders"],
        label="On Time",
        color="seagreen",
        width=0.5
    )

    plt.bar(
        summary["courier"],
        late,
        bottom=summary["on_time_orders"],
        label="Late",
        color="tomato",
        width=0.5
    )

    plt.title("On-Time vs Late Deliveries by Courier - May 2026")
    plt.xlabel("Courier")
    plt.ylabel("Number of Orders")

    plt.yticks(
        range(int(summary["eligible_orders"].max()) + 1)
    )

    plt.legend()
    plt.grid(axis="y", linestyle="--", alpha=0.3)

    plt.tight_layout()
    plt.savefig("delivery_comparison.png", dpi=300)

    plt.show()

else:
    print("No eligible orders found.")

print("\nTask Completed Successfully!")