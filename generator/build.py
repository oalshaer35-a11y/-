"""Build every template in Arabic and English into ../dist/.

Usage:  python generator/build.py [template ...]
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [HERE, os.path.join(HERE, "templates")]

import commissions  # noqa: E402
import inventory  # noqa: E402
import sales_analysis  # noqa: E402
import warehouse  # noqa: E402

TEMPLATES = {
    "inventory": (inventory, "مخزون", "Inventory"),
    "commissions": (commissions, "عمولات_المندوبين", "Sales_Commissions"),
    "sales": (sales_analysis, "تحليل_المبيعات", "Sales_Analysis"),
    "warehouse": (warehouse, "إدارة_المستودعات", "Warehouse_Management"),
}


def main(selected):
    out_root = os.path.join(os.path.dirname(HERE), "dist")
    for key in selected or TEMPLATES:
        mod, ar_name, en_name = TEMPLATES[key]
        for lang, fname in (("ar", ar_name), ("en", en_name)):
            os.makedirs(os.path.join(out_root, lang), exist_ok=True)
            path = os.path.join(out_root, lang, fname + ".xlsx")
            mod.build(lang).save(path)
            print("built", os.path.relpath(path, os.path.dirname(HERE)))


if __name__ == "__main__":
    main(sys.argv[1:])
