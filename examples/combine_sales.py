"""Example: join a sales CSV with product names and total by product.

Run: uv run python examples/combine_sales.py sales.csv products.csv
Expected columns: sales = cod_produs,cantitate; products = cod_produs,produs.
"""

from __future__ import annotations

import argparse

import pandas as pd

from spreadsheet_workspace import (
    aggregate,
    import_file,
    join_tables,
    read_table,
    write_table,
)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("sales")
    parser.add_argument("products")
    args = parser.parse_args()
    sales = import_file(args.sales)
    products = import_file(args.products)
    sales_table = read_table(sales.id, text_columns=["cod_produs"])
    products_table = read_table(products.id, text_columns=["cod_produs"])
    sales_table["cantitate"] = pd.to_numeric(sales_table["cantitate"], errors="raise")
    combined = join_tables(
        sales_table, products_table, keys=["cod_produs"], cardinality="many_to_one"
    )
    summary = aggregate(combined, by=["cod_produs", "produs"], values={"cantitate": "sum"})
    output = write_table(
        summary,
        name="total_vanzari",
        input_ids=[sales.id, products.id],
        parameters={"join_key": "cod_produs", "group_by": ["cod_produs", "produs"]},
        expected_totals={"cantitate": float(sales_table["cantitate"].sum())},
        unique_keys=["cod_produs", "produs"],
    )
    print(f"Rezultat: {output.path}; rânduri: {output.validation['row_count']}")


if __name__ == "__main__":
    main()
