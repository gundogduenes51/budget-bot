"""N26 CSV -> aylık 50/30/20 bütçe Excel'i.

Güvenlik: Bu script ağa bağlanmaz, bankaya erişmez, şifre/token kullanmaz.
Yalnız senin indirdiğin CSV'yi okur ve YENİ bir Excel dosyası yazar (var olanın üstüne yazmaz).

Kullanım:
    py -3 budget.py --csv n26.csv --template "Budget 2026.06.xlsx" --month 2026-07
"""
import argparse
import csv
import json
import re
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl

HERE = Path(__file__).parent
RULES_FILE = HERE / "rules.json"

# N26 export başlıkları zamanla değişmiş; bilinen adlar.
ALIASES = {
    "date": ["Booking Date", "Date", "Datum", "Buchungsdatum", "Value Date"],
    "partner": ["Partner Name", "Payee", "Empfänger", "Zahlungsempfänger"],
    "ref": ["Payment Reference", "Payment reference", "Verwendungszweck"],
    "type": ["Type", "Transaction type", "Transaktionstyp"],
    "amount": ["Amount (EUR)", "Betrag (EUR)", "Amount"],
}

# Şablondaki alanlar (Budget 2026.06.xlsx düzeni)
LAYOUT = {
    "income": {"Salary": "F8", "Extra": "F9"},
    "needs": {"label_col": "B", "value_col": "F", "rows": range(13, 26)},
    "wants": {"label_col": "H", "value_col": "L", "rows": range(13, 30)},
    "debts": {"label_col": "N", "value_col": "O", "rows": range(13, 18)},
    "savings": {"label_col": "B", "value_col": "F", "rows": range(29, 36)},  # F36 = SUM(F29:F35)
}
GROUPS = {"n": "needs", "w": "wants", "d": "debts", "s": "savings", "i": "income", "x": "skip"}


def pick(header, key):
    for name in ALIASES[key]:
        if name in header:
            return name
    return None


def parse_amount(s):
    s = s.strip().replace("€", "").replace(" ", "")
    if "," in s and "." in s:  # 1.234,56
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    return float(s)


def parse_date(s):
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Tarih okunamadı: {s!r}")


def read_n26(path):
    raw = Path(path).read_text(encoding="utf-8-sig")
    dialect = csv.Sniffer().sniff(raw.splitlines()[0], delimiters=",;")
    rows = list(csv.DictReader(raw.splitlines(), dialect=dialect))
    if not rows:
        sys.exit("CSV boş.")
    header = rows[0].keys()
    cols = {k: pick(header, k) for k in ALIASES}
    missing = [k for k in ("date", "partner", "amount") if not cols[k]]
    if missing:
        sys.exit(f"CSV başlıkları tanınmadı ({missing}). Başlıklar: {list(header)}")
    out = []
    for r in rows:
        out.append({
            "date": parse_date(r[cols["date"]]),
            "partner": (r.get(cols["partner"]) or "").strip(),
            "ref": (r.get(cols["ref"]) or "").strip() if cols["ref"] else "",
            "type": (r.get(cols["type"]) or "").strip() if cols["type"] else "",
            "amount": parse_amount(r[cols["amount"]]),
        })
    return out


def load_rules():
    if RULES_FILE.exists():
        return json.loads(RULES_FILE.read_text(encoding="utf-8"))
    return []


def save_rules(rules):
    RULES_FILE.write_text(json.dumps(rules, ensure_ascii=False, indent=2), encoding="utf-8")


def match(rules, tx):
    text = f"{tx['partner']} {tx['ref']}"
    for rule in rules:
        if re.search(rule["pattern"], text, re.IGNORECASE):
            if "sign" in rule and (tx["amount"] > 0) != (rule["sign"] == "+"):
                continue
            return rule
    return None


def ask(tx, rules):
    print(f"\n? {tx['date']}  {tx['amount']:>9.2f} €  {tx['partner']}  | {tx['ref'][:60]}")
    while True:
        g = input("  grup [n]eeds [w]ants [d]ebts [s]avings [i]ncome [x]atla: ").strip().lower()
        if g in GROUPS:
            break
    group = GROUPS[g]
    if group == "skip":
        label = ""
    elif group == "income":
        label = "Salary" if input("  maaş mı? [e/h]: ").strip().lower() == "e" else "Extra"
    else:
        label = input(f"  satır adı (boş = '{tx['partner']}'): ").strip() or tx["partner"]
    rule = {"pattern": re.escape(tx["partner"]) if tx["partner"] else re.escape(tx["ref"][:30]),
            "group": group, "label": label, "sign": "+" if tx["amount"] > 0 else "-"}
    if tx["partner"] and input("  bu karşı taraf için hatırlansın mı? [e/h]: ").strip().lower() == "e":
        rules.append(rule)
        save_rules(rules)
    return rule


def categorize(txs, rules, interactive=True):
    totals = defaultdict(float)  # (group, label) -> tutar (pozitif)
    unknown = []
    for tx in txs:
        rule = match(rules, tx)
        if rule is None:
            if not interactive:
                unknown.append(tx)
                continue
            rule = ask(tx, rules)
        if rule["group"] == "skip":
            continue
        amt = tx["amount"] if rule["group"] == "income" else -tx["amount"]
        totals[(rule["group"], rule["label"])] += amt
    return totals, unknown


EURO = '_-* #,##0.00 €_-;-* #,##0.00 €_-;_-* "-"?? €_-;_-@_-'
# şablonda biçimsiz kalan para hücreleri (özet farkları, Saved/Lost)
EXTRA_MONEY = ["N2", "M33", "M34", "M35", "M36", "M37", "L37"]
MAX_LABEL = 28


def _style_sheet(ws):
    """Para birimi Euro, 2 ondalık. Sığmayan sayı ve metinler küçülür (#### ya da kesik yok);
    satır sonu olan metin iki satıra kayar. Yanı boş, birleşik olmayan metinler (taşabilir)
    olduğu gibi kalır, yoksa okunmaz hale gelirdi."""
    from copy import copy
    merged = set()
    for rng in ws.merged_cells.ranges:
        merged.add(rng.start_cell.coordinate)
    for a in EXTRA_MONEY:
        ws[a].number_format = EURO
    for row in ws.iter_rows(min_row=1, max_row=40, max_col=21):
        for c in row:
            if "$" in (c.number_format or ""):
                c.number_format = EURO
            if c.value is None:
                continue
            al = copy(c.alignment)
            if isinstance(c.value, str) and "\n" in c.value and not c.value.startswith("="):
                al.wrap_text, al.shrink_to_fit = True, False
            else:
                right = ws.cell(row=c.row, column=c.column + 1).value
                if c.coordinate in merged or not isinstance(c.value, str) or right is not None \
                        or "€" in (c.number_format or ""):
                    al.shrink_to_fit = True
            c.alignment = al
    ws.column_dimensions["M"].width = 13  # özet DIF sütunu (şablonda dar, tutar küçülüyordu)
    for col in ("K", "L"):  # özetteki kalın 14 punto tutarlar sığsın
        ws.column_dimensions[col].width = max(ws.column_dimensions[col].width or 0, 14.5)
    # borç satırlarının yazı tipi/hizası şablonda tutarsız: ilk satırınki hepsine
    for r in LAYOUT["debts"]["rows"]:
        ws[f"N{r}"].alignment = copy(ws["N13"].alignment)
        ws[f"N{r}"].font = copy(ws["N13"].font)


def _place(ws, group, items, warnings):
    """items: [(label, amount)]. Şablondaki sabit adlı satırlar korunur, kalanlar büyükten küçüğe.
    Satır yetmezse son satır 'Diğer' olur ve uyarı döner."""
    L = LAYOUT[group]
    rows = list(L["rows"])
    fixed = {}
    for r in rows:
        v = (ws[f"{L['label_col']}{r}"].value or "").strip()
        if v:
            fixed[v.lower()] = r
    free = [r for r in rows if r not in fixed.values()]
    rest = []
    for label, amt in items:
        r = fixed.get(label.lower())
        if r:
            ws[f"{L['value_col']}{r}"] = round((ws[f"{L['value_col']}{r}"].value or 0) + amt, 2)
        else:
            rest.append((label, amt))
    rest.sort(key=lambda x: -x[1])
    if len(rest) > len(free):
        keep = len(free) - 1
        other = rest[keep:]
        rest = rest[:keep] + [("Diğer", round(sum(a for _, a in other), 2))]
        warnings.append((f"{GROUP_TITLE[group]}: {len(other)} kalem Diğer'de",
                         f"{GROUP_TITLE[group]}: satır yetmedi, {len(other)} kalem 'Diğer'e toplandı: "
                         + ", ".join(l for l, _ in other)))
    for (label, amt), r in zip(rest, free):
        ws[f"{L['label_col']}{r}"] = label[:MAX_LABEL]
        ws[f"{L['value_col']}{r}"] = round(amt, 2)
    for r in rows:
        v = ws[f"{L['value_col']}{r}"].value
        if isinstance(v, (int, float)) and v < 0:
            name = ws[f"{L['label_col']}{r}"].value
            warnings.append((f"{name} eksi",
                             f"{GROUP_TITLE[group]}: '{name}' eksi ({v:.2f} €), geri ödeme harcamadan büyük"))


GROUP_TITLE = {"needs": "Needs", "wants": "Wants", "debts": "Debts", "savings": "Savings"}


def fill(template, out_path, totals, month, note="", overwrite=False):
    """Şablonu doldurur. -> [(kısa, uzun)] uyarılar. overwrite=False iken var olan dosyaya dokunmaz."""
    if Path(out_path).exists() and not overwrite:
        sys.exit(f"{out_path} zaten var; üstüne yazmıyorum.")
    wb = openpyxl.load_workbook(template)
    ws = wb.worksheets[0]
    # eski ayın değerlerini temizle (formüller ve needs/savings'teki sabit satır adları kalır)
    ws[LAYOUT["income"]["Salary"]] = None
    ws[LAYOUT["income"]["Extra"]] = None
    for g in ("needs", "wants", "debts", "savings"):
        L = LAYOUT[g]
        for r in L["rows"]:
            ws[f"{L['value_col']}{r}"] = None
            if g in ("wants", "debts"):  # bu iki bölüm her ay kalem kalem değişiyor
                ws[f"{L['label_col']}{r}"] = None
                if g == "wants":
                    ws[f"K{r}"] = None
    for a in ("H8", "H9", "H10"):
        ws[a] = None
    warnings = []
    groups = defaultdict(list)
    for (group, label), amt in totals.items():
        amt = round(amt, 2)
        if group == "income":
            cell = LAYOUT["income"].get(label, LAYOUT["income"]["Extra"])
            ws[cell] = round((ws[cell].value or 0) + amt, 2)
        elif abs(amt) >= 0.005:
            groups[group].append((label, amt))
    for g in ("needs", "wants", "debts", "savings"):
        _place(ws, g, groups.get(g, []), warnings)
    ws["K2"] = f"{datetime.now():%d.%m.%Y %H:%M}"
    if note:
        ws["H8"] = note
    if warnings:
        ws["H9"] = "⚠ " + "; ".join(w[0] for w in warnings)
    _style_sheet(ws)
    wb.properties.subject = "budget-bot"
    wb.save(out_path)
    return warnings


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--csv", required=True)
    ap.add_argument("--template", required=True, help="önceki ayın Excel'i")
    ap.add_argument("--month", required=True, help="YYYY-MM")
    ap.add_argument("--out", help="çıktı dosyası (varsayılan: 'Budget YYYY.MM.xlsx')")
    ap.add_argument("--check", action="store_true", help="soru sorma, tanınmayanları listele")
    a = ap.parse_args()
    y, m = map(int, a.month.split("-"))
    txs = [t for t in read_n26(a.csv) if t["date"].year == y and t["date"].month == m]
    print(f"{a.month}: {len(txs)} hareket")
    rules = load_rules()
    totals, unknown = categorize(txs, rules, interactive=not a.check)
    if a.check:
        for t in unknown:
            print(f"  tanınmadı: {t['date']} {t['amount']:.2f} {t['partner']}")
        print(f"{len(txs) - len(unknown)}/{len(txs)} kural ile tanındı.")
        return
    out = a.out or str(Path(a.template).with_name(f"Budget {y}.{m:02d}.xlsx"))
    fill(a.template, out, totals, a.month)
    for (g, l), v in sorted(totals.items()):
        print(f"  {g:8} {l:25} {v:9.2f}")
    print(f"Yazıldı: {out}")


if __name__ == "__main__":
    main()
