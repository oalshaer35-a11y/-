"""Sheet names and strings shared by all templates (Arabic / English)."""

SHEETS = {
    "ins": ("التعليمات", "Instructions"),
    "set": ("الإعدادات", "Settings"),
    "lst": ("القوائم", "Lists"),
    "dash": ("لوحة التحكم", "Dashboard"),
}

CURRENCY_DEFAULT = {"ar": "ر.س", "en": "SAR"}


def sheet(ctx, key, extra=None):
    table = dict(SHEETS, **(extra or {}))
    return ctx.L(*table[key])


def common_settings(ctx, company_ar, company_en):
    """Rows every template starts its Settings sheet with."""
    return [
        ("company", ("اسم الشركة", "Company name"), ctx.L(company_ar, company_en), None,
         ("يظهر في أعلى كل ورقة", "Shown at the top of every sheet"), None),
        ("currency", ("العملة", "Currency"), CURRENCY_DEFAULT[ctx.lang], None,
         ("رمز العملة الذي يظهر في لوحة التحكم (مثلاً: ر.س، SAR، AED، USD)",
          "Currency label shown on the dashboard (e.g. SAR, AED, USD)"), None),
    ]
