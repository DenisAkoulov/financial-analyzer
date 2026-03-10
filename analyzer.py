"""
חישוב יחסים פיננסיים מתוך נתוני דוח כספי.
"""


def calculate_ratios(data: dict) -> dict:
    """מקבל מילון נתונים פיננסיים ומחזיר יחסים מחושבים."""
    ratios = {}

    # ── יחסי נזילות ──────────────────────────────
    if data.get("current_assets") and data.get("current_liabilities"):
        ratios["Current Ratio"] = round(data["current_assets"] / data["current_liabilities"], 2)

    if data.get("current_assets") and data.get("inventory") and data.get("current_liabilities"):
        quick = (data["current_assets"] - data["inventory"]) / data["current_liabilities"]
        ratios["Quick Ratio"] = round(quick, 2)

    # ── יחסי רווחיות ─────────────────────────────
    if data.get("net_income") and data.get("revenue"):
        ratios["Net Profit Margin (%)"] = round(data["net_income"] / data["revenue"] * 100, 2)

    if data.get("gross_profit") and data.get("revenue"):
        ratios["Gross Profit Margin (%)"] = round(data["gross_profit"] / data["revenue"] * 100, 2)

    if data.get("net_income") and data.get("total_equity"):
        ratios["ROE (%)"] = round(data["net_income"] / data["total_equity"] * 100, 2)

    if data.get("net_income") and data.get("total_assets"):
        ratios["ROA (%)"] = round(data["net_income"] / data["total_assets"] * 100, 2)

    if data.get("ebit") and data.get("revenue"):
        ratios["Operating Margin (%)"] = round(data["ebit"] / data["revenue"] * 100, 2)

    # ── יחסי מינוף ───────────────────────────────
    if data.get("total_debt") and data.get("total_equity"):
        ratios["Debt/Equity"] = round(data["total_debt"] / data["total_equity"], 2)

    if data.get("total_debt") and data.get("total_assets"):
        ratios["Debt/Assets"] = round(data["total_debt"] / data["total_assets"], 2)

    if data.get("ebit") and data.get("interest_expense") and data.get("interest_expense") != 0:
        ratios["Interest Coverage"] = round(data["ebit"] / data["interest_expense"], 2)

    # ── יחסי יעילות ──────────────────────────────
    if data.get("revenue") and data.get("total_assets"):
        ratios["Asset Turnover"] = round(data["revenue"] / data["total_assets"], 2)

    return ratios


def get_ratio_info() -> dict:
    """מחזיר הסברים לכל יחס פיננסי."""
    return {
        "Current Ratio":           ("נזילות", "יכולת פירעון התחייבויות שוטפות. > 1 טוב."),
        "Quick Ratio":             ("נזילות", "כמו Current Ratio אבל ללא מלאי. > 1 טוב."),
        "Net Profit Margin (%)":   ("רווחיות", "אחוז הרווח הנקי מהמכירות."),
        "Gross Profit Margin (%)": ("רווחיות", "אחוז הרווח הגולמי מהמכירות."),
        "ROE (%)":                 ("רווחיות", "תשואה על ההון העצמי. גבוה יותר = טוב יותר."),
        "ROA (%)":                 ("רווחיות", "תשואה על הנכסים הכוללים."),
        "Operating Margin (%)":    ("רווחיות", "יעילות תפעולית לפני ריבית ומס."),
        "Debt/Equity":             ("מינוף", "יחס חוב להון. גבוה = סיכון גבוה יותר."),
        "Debt/Assets":             ("מינוף", "אחוז הנכסים הממומנים בחוב."),
        "Interest Coverage":       ("מינוף", "כמה פעמים ה-EBIT מכסה את הריבית. > 2 טוב."),
        "Asset Turnover":          ("יעילות", "כמה הכנסות נוצרות לכל שקל של נכסים."),
    }
