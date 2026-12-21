"""Bütçe çekirdeği: hareketleri saklar, kategorize eder, soruları ve Excel'i yönetir.

Telegram'dan bağımsızdır; bot.py bunu kullanır, testler doğrudan çağırır.
"""
import calendar
import json
import re
import sqlite3
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path
from types import SimpleNamespace

import n26pdf

HERE = Path(__file__).parent
CONFIG_FILE = HERE / "categories.json"
RULES_FILE = HERE / "rules.json"

GROUP_NAMES = {
    "needs": "Needs", "wants": "Wants", "debts": "Borç", "savings": "Birikim",
    "income": "Gelir", "reimb": "Geri ödeme", "skip": "Atla",
}
MONTH_TR = ["", "Oca", "Şub", "Mar", "Nis", "May", "Haz", "Tem", "Ağu", "Eyl", "Eki", "Kas", "Ara"]
MONTHS_DE = {"januar": 1, "februar": 2, "märz": 3, "maerz": 3, "april": 4, "mai": 5, "juni": 6,
             "juli": 7, "august": 8, "september": 9, "oktober": 10, "november": 11, "dezember": 12}
COMPANY = re.compile(r"\b(gmbh|ag|se|kg|ohg|e\.?\s?v|ug|ltd|inc|sarl|s\.a|bank|versicherung|"
                     r"stadt|amt|kasse|rundfunk|paypal|klarna|finanz|verwaltung|universit\w*|hochschule|schule)\b|\d", re.I)


class ExcelLocked(Exception):
    """Excel dosyası açık olduğu için yazılamadı."""


def load_json(path, default):
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else default


def norm_partner(p):
    """Her alışverişte değişen numaraları atar: 'BOLT.EUO1234567890' -> 'BOLT',
    'AMZN Mktp DE*AB12345C6' -> 'AMZN MKTP DE', 'BURGER STORE 0001' -> 'BURGER STORE'."""
    s = re.sub(r"[A-Za-z]*\d[\w-]*", " ", p)
    s = re.sub(r"[^\wÄÖÜäöüß&]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip().upper()
    return s if len(s) >= 3 else p.strip().upper()


LEGAL = {"GMBH", "AG", "SE", "KG", "OHG", "CO", "UG", "LTD", "INC", "S", "A", "R", "L", "ET", "CIE", "C"}


def pretty_partner(p):
    """Yeni satır adı önerisi: 'ACME Sports GmbH' -> 'Acme Sports'."""
    words = [w for w in norm_partner(p).split() if w not in LEGAL] or norm_partner(p).split()
    return " ".join(words).title()[:28]


def is_person(partner):
    """Kart ödemesi olmayan transferlerde karşı taraf bir kişi mi (şirket işareti yok, 2-4 kelime)."""
    return 2 <= len(partner.split()) <= 4 and not COMPANY.search(partner)


def as_tx(row):
    """DB satırını classify'ın beklediği nesneye çevirir."""
    d = dict(row)
    d["is_card"] = d["kind"] == "Mastercard"
    return SimpleNamespace(**d)


def month_add(ym, k):
    y, m = map(int, ym.split("-"))
    m += k
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    return f"{y:04d}-{m:02d}"


def month_last_day(ym):
    y, m = map(int, ym.split("-"))
    return date(y, m, calendar.monthrange(y, m)[1])


class Budget:
    def __init__(self, db_path, rules_file=None):
        self.rules_file = Path(rules_file) if rules_file else RULES_FILE
        self.db = sqlite3.connect(db_path)
        self.db.row_factory = sqlite3.Row
        self.db.executescript("""
            CREATE TABLE IF NOT EXISTS tx (
                id TEXT PRIMARY KEY, booking TEXT, value TEXT, month TEXT,
                partner TEXT, kind TEXT, category TEXT, reference TEXT, amount REAL, fx TEXT,
                grp TEXT, label TEXT, status TEXT, source TEXT);
            CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);
        """)
        self.cfg = load_json(CONFIG_FILE, {})
        self.rules = self._migrate(load_json(self.rules_file, []))

    # ---------- meta ----------
    def get_meta(self, key, default=None):
        r = self.db.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
        return r["value"] if r else default

    def set_meta(self, key, value):
        self.db.execute("INSERT OR REPLACE INTO meta VALUES (?,?)", (key, str(value)))
        self.db.commit()

    def del_meta(self, key):
        self.db.execute("DELETE FROM meta WHERE key=?", (key,))
        self.db.commit()

    # ---------- kurallar ----------
    def _migrate(self, rules):
        """Eski '^Tam Ad$' kurallarını normalize edilmiş satıcı adına çevirir."""
        out, changed = [], False
        for r in rules:
            p = r.get("pattern", "")
            if p.startswith("^") and p.endswith("$"):
                r = {k: v for k, v in r.items() if k != "pattern"}
                r["partner"] = norm_partner(re.sub(r"\\(.)", r"\1", p[1:-1]))
                changed = True
            out.append(r)
        if changed:
            self.rules_file.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
        return out

    def _save_rules(self):
        self.rules_file.write_text(json.dumps(self.rules, ensure_ascii=False, indent=2),
                                   encoding="utf-8")

    def _never_remember(self, partner):
        return any(re.search(p, partner, re.I) for p in self.cfg.get("never_remember", []))

    def remember_mode(self, t):
        """None: hatırlama sunulmaz. 'partner': satıcı adı yeter. 'amount': kişi + benzer tutar."""
        if self._never_remember(t["partner"]) or t["kind"] == "MoneyBeam":
            return None
        if t["kind"] != "Mastercard" and is_person(t["partner"]):
            return None if t["amount"] > 0 else "amount"
        return "partner"

    def _rule_match(self, rule, t):
        """-> None (eşleşmedi), 'trusted' ya da 'normal'."""
        if (t.amount > 0) != (rule["sign"] == "+"):
            return None
        if rule.get("not_card") and t.is_card:
            return None
        if "partner" in rule:
            if norm_partner(t.partner) != rule["partner"]:
                return None
            ref = rule.get("amount")
            if rule.get("mode") == "amount":
                return "trusted" if ref and abs(t.amount - ref) <= abs(ref) * 0.05 else None
            if ref and abs(t.amount - ref) <= abs(ref) * 0.10:
                return "trusted"
            return "normal"
        if re.search(rule["pattern"], f"{t.partner} {t.reference}", re.I):
            return "trusted" if rule.get("trusted_any_amount") else "normal"
        return None

    # ---------- içe alma ----------
    def ingest(self, pdf_bytes):
        """PDF'i işler. -> dict. Hata: n26pdf.StatementError.

        Ekstrenin kapsadığı günlerde DB'de olup bu PDF'te olmayan hareketler (ön ekstreden
        kalan, tutarı ya da tarihi değişmiş) silinir; cevabı yeni hareketine taşınır."""
        start, end, txs, summary = n26pdf.parse(pdf_bytes)
        s_iso, e_iso = start.isoformat(), end.isoformat()
        lo, hi = (start - timedelta(days=3)).isoformat(), (end + timedelta(days=3)).isoformat()
        existing = {r["id"]: r for r in self.db.execute(
            "SELECT * FROM tx WHERE booking BETWEEN ? AND ?", (lo, hi))}
        matched, fresh = set(), []
        for t in txs:
            if t.id in existing:
                matched.add(t.id)
            else:
                fresh.append(t)
        still = []
        for t in fresh:  # aynı hareket, ön ekstrede farklı tarihle
            m = self._fuzzy(t, existing, matched, same_amount=True)
            if not m:
                still.append(t)
        vanished = {i: r for i, r in existing.items()
                    if i not in matched and s_iso <= r["booking"] <= e_iso}
        guard = len(vanished) > max(3, 0.2 * len(txs))  # beklenmedik kadar çok: silme, uyar
        used = set()
        new = auto = replaced = 0
        for t in still:
            new += 1
            src = None if guard else self._fuzzy(t, vanished, used, same_amount=False)
            if src and vanished[src]["status"] == "done":
                old = vanished[src]
                grp, label, why, status = old["grp"], old["label"], "önceki ekstreden", "done"
                month = old["month"]
                replaced += 1
            else:
                grp, label, why = self.classify(t)
                status = "done" if grp else "pending"
                month = self.budget_month(t.booking.isoformat(), t.reference, grp, label)
            auto += status == "done"
            self.db.execute("INSERT INTO tx VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)", (
                t.id, t.booking.isoformat(), t.value.isoformat() if t.value else None,
                month, t.partner, t.kind, t.category, t.reference,
                t.amount, t.fx, grp, label, status, why))
        removed = 0
        if not guard:
            for i in vanished:
                self.db.execute("DELETE FROM tx WHERE id=?", (i,))
                removed += 1
        self._add_coverage(start, end, bool(summary.get("preliminary")))
        self.db.commit()
        return {"period": (start, end), "new": new, "auto": auto, "pending": new - auto,
                "removed": removed, "replaced": replaced,
                "preliminary": bool(summary.get("preliminary")),
                "guard": len(vanished) if guard else 0}

    def _fuzzy(self, t, pool, used, same_amount):
        """pool'da t ile aynı hareketi bulur (±3 gün), bulduğunu used'a ekler."""
        lo, hi = (t.booking - timedelta(days=3)).isoformat(), (t.booking + timedelta(days=3)).isoformat()
        for i, r in pool.items():
            if i in used or r["partner"] != t.partner or r["kind"] != t.kind:
                continue
            if not lo <= r["booking"] <= hi:
                continue
            if same_amount:
                if r["amount"] != t.amount or r["reference"] != t.reference:
                    continue
            elif (r["amount"] > 0) != (t.amount > 0):
                continue
            used.add(i)
            return i
        return None

    # ---------- kapsam (hangi günler hangi ekstreyle geldi) ----------
    def coverage(self):
        return [(date.fromisoformat(a), date.fromisoformat(b), p)
                for a, b, p in json.loads(self.get_meta("coverage", "[]"))]

    def _add_coverage(self, start, end, prelim):
        cov = [c for c in self.coverage() if not (start <= c[0] and c[1] <= end)]
        cov.append((start, end, prelim))
        cov.sort()
        self.set_meta("coverage", json.dumps([[a.isoformat(), b.isoformat(), p] for a, b, p in cov]))

    def _covered_days(self):
        days = set()
        for a, b, _ in self.coverage():
            d = a
            while d <= b:
                days.add(d)
                d += timedelta(days=1)
        return days

    def month_cover(self, month):
        """-> (ilk gün, son gün, tam_mı) ya da None."""
        first = date.fromisoformat(month + "-01")
        last = month_last_day(month)
        days = sorted(d for d in self._covered_days() if first <= d <= last)
        if not days:
            return None
        return days[0], days[-1], len(days) == (last - first).days + 1

    def cover_note(self, month):
        c = self.month_cover(month)
        if not c:
            return ""
        if c[2]:
            return "Kapsam: tüm ay"
        return f"Kapsam: {c[0]:%d.%m}–{c[1]:%d.%m} (ara ekstre, ay bitmedi)"

    def gaps(self, today=None):
        """Eksik gün aralıkları: ekstreler arasındaki boşluklar ve bitmiş ayların eksik sonu."""
        today = today or date.today()
        days = self._covered_days()
        if not days:
            return []
        out = []
        d, end = min(days), max(days)
        while d <= end:
            if d not in days:
                s = d
                while d not in days:
                    d += timedelta(days=1)
                out.append((s, d - timedelta(days=1)))
            d += timedelta(days=1)
        last_m = end.strftime("%Y-%m")
        if end < month_last_day(last_m) < today:
            out.append((end + timedelta(days=1), month_last_day(last_m)))
        return out

    # ---------- sınıflandırma ----------
    def budget_month(self, booking_iso, reference, grp, label):
        """Hangi ayın bütçesine yazılacak. Kira gibi satırlarda açıklamadaki ay ('Dezember Miete')
        esas alınır: 30.11'de ödenen Aralık kirası Aralık'a yazılır."""
        bm = booking_iso[:7]
        if grp and label in self.cfg.get("month_from_reference", []):
            for w in re.findall(r"[a-zäöü]+", (reference or "").lower()):
                if w in MONTHS_DE:
                    for k in (-1, 0, 1, 2):
                        cand = month_add(bm, k)
                        if int(cand[5:]) == MONTHS_DE[w]:
                            return cand
        return bm

    def classify(self, t):
        """-> (grp, label, kaynak) ya da (None, None, sebep) = sorulacak."""
        ask_above = self.cfg.get("ask_above", 100)
        for rule in self.rules + self.cfg.get("fixed_rules", []):
            hit = self._rule_match(rule, t)
            if hit:
                if abs(t.amount) >= ask_above and hit != "trusted":
                    return None, None, "büyük tutar"
                return rule["group"], rule["label"], "kural"
        if t.amount > 0 and t.is_card:
            # kart iadesi: aynı satıcıya aynı tutarda önceki ödeme varsa onun satırından (ve ayından) düş
            r = self.db.execute(
                "SELECT grp,label,month FROM tx WHERE partner=? AND amount=? AND status='done' "
                "AND grp IN ('needs','wants') ORDER BY booking DESC", (t.partner, -t.amount)).fetchone()
            if r:
                return "reimb", f"{r['grp']}:{r['label']}@{r['month']}", "iade eşleşti"
            return None, None, "iade"
        if t.is_card and t.amount < 0 and not self._never_remember(t.partner):
            m = self.cfg.get("card_categories", {}).get(t.category)
            if m and m != "ask" and abs(t.amount) < ask_above:
                return m[0], m[1], "N26 kategorisi"
        return None, None, "bilinmiyor"

    def suggestion(self, t, grp):
        """Soru sırasında öne çıkarılacak satır (N26 kategorisinden)."""
        m = self.cfg.get("card_categories", {}).get(t["category"] or "")
        return m[1] if isinstance(m, list) and m[0] == grp else None

    # ---------- sorular ----------
    def pending(self):
        return self.db.execute(
            "SELECT * FROM tx WHERE status='pending' ORDER BY booking, rowid").fetchall()

    def tx(self, tx_id):
        return self.db.execute("SELECT * FROM tx WHERE id=?", (tx_id,)).fetchone()

    def labels(self, grp):
        """Bu grup için önerilecek satır adları (şablon + en sık kullanılanlar)."""
        names = list(self.cfg.get("default_labels", {}).get(grp, []))
        for r in self.db.execute(
                "SELECT label, COUNT(*) c FROM tx WHERE grp=? AND label IS NOT NULL "
                "GROUP BY label ORDER BY c DESC", (grp,)):
            if r["label"] not in names:
                names.append(r["label"])
        return names

    def reimb_targets(self, month):
        """Geri ödeme hedefleri 'grp:label@YYYY-MM': bu ay ve geçen ayın harcamaları, sonra şablon."""
        out = []
        for m in (month, month_add(month, -1)):
            for r in self.db.execute(
                    "SELECT grp,label,SUM(-amount) s FROM tx WHERE month=? AND status='done' "
                    "AND grp IN ('needs','wants') GROUP BY grp,label ORDER BY s DESC", (m,)):
                out.append(f"{r['grp']}:{r['label']}@{m}")
        for g in ("needs", "wants"):
            for l in self.labels(g):
                if not any(o.startswith(f"{g}:{l}@") for o in out):
                    out.append(f"{g}:{l}@{month}")
        return out

    @staticmethod
    def reimb_display(value, month):
        target, m = value.rsplit("@", 1) if "@" in value else (value, month)
        label = target.split(":", 1)[1]
        return label if m == month else f"{label} · {MONTH_TR[int(m[5:])]}"

    def answer(self, tx_id, grp, label, remember=False):
        t = self.tx(tx_id)
        month = self.budget_month(t["booking"], t["reference"], grp, label)
        self.db.execute("UPDATE tx SET grp=?, label=?, month=?, status='done', source='cevap' "
                        "WHERE id=?", (grp, label, month, tx_id))
        self.db.commit()
        mode = self.remember_mode(t)
        if remember and mode and grp not in ("reimb", "skip"):
            rule = {"partner": norm_partner(t["partner"]), "sign": "+" if t["amount"] > 0 else "-",
                    "group": grp, "label": label, "amount": t["amount"], "mode": mode}
            self.rules = [r for r in self.rules if not (
                r.get("partner") == rule["partner"] and r["sign"] == rule["sign"])]
            self.rules.insert(0, rule)
            self._save_rules()
            for p in self.pending():  # aynı satıcıdan bekleyen diğer soruları da kapat
                g, l, _ = self.classify(as_tx(p))
                if g:
                    self._auto(p, g, l)
        self._recheck_refunds()

    def _auto(self, p, g, l):
        self.db.execute("UPDATE tx SET grp=?, label=?, month=?, status='done', source='kural' "
                        "WHERE id=?", (g, l, self.budget_month(p["booking"], p["reference"], g, l),
                                       p["id"]))
        self.db.commit()

    def _recheck_refunds(self):
        """Orijinal alışveriş sonradan cevaplandıysa bekleyen kart iadeleri artık eşleşebilir."""
        for p in self.pending():
            if p["amount"] > 0 and p["kind"] == "Mastercard":
                g, l, _ = self.classify(as_tx(p))
                if g:
                    self._auto(p, g, l)

    # ---------- özet ve Excel ----------
    def totals(self, month):
        tot = defaultdict(float)
        for r in self.db.execute("SELECT * FROM tx WHERE status='done' AND "
                                 "(month=? OR grp='reimb')", (month,)):
            g, l, a = r["grp"], r["label"], r["amount"]
            if g == "skip":
                continue
            if g == "reimb":
                target, m = l.rsplit("@", 1) if "@" in l else (l, r["month"])
                if m == month:
                    tg, tl = target.split(":", 1)
                    tot[(tg, tl)] -= a  # gelen para harcamadan düşülür
            elif r["month"] != month:
                continue
            elif g == "income":
                tot[("income", l)] += a
            else:
                tot[(g, l)] += -a
        return dict(tot)

    def month_status(self, month):
        r = self.db.execute(
            "SELECT COUNT(*) n, SUM(status='pending') p FROM tx WHERE month=?", (month,)).fetchone()
        return r["n"] or 0, r["p"] or 0

    def months_to_write(self):
        """Kapsamı olan ve bekleyen sorusu kalmamış aylar."""
        out = []
        for r in self.db.execute("SELECT DISTINCT month FROM tx ORDER BY month"):
            n, p = self.month_status(r["month"])
            if n and not p and self.month_cover(r["month"]):
                out.append(r["month"])
        return out

    @staticmethod
    def _is_bot_file(path):
        import openpyxl
        try:
            wb = openpyxl.load_workbook(path, read_only=True)
            ok = wb.properties.subject == "budget-bot" or str(
                wb.worksheets[0]["K2"].value or "").startswith("oluşturuldu")
            wb.close()
            return ok
        except Exception:
            return False

    def write_excel(self, month, template, out_dir):
        """Ayın Excel'ini yazar ya da günceller. -> (yol, uyarılar). Dosya açıksa ExcelLocked."""
        import budget  # şablon doldurucu
        y, m = month.split("-")
        std = Path(out_dir) / f"Budget {y}.{m}.xlsx"
        alt = Path(out_dir) / f"Budget {y}.{m} (bot).xlsx"
        rec = self.get_meta(f"excel:{month}")
        if rec and Path(rec).exists():
            out = Path(rec)  # botun daha önce yazdığı dosya: güncellenir
        elif not std.exists() or self._is_bot_file(std):
            out = std
        else:
            out = alt  # elle yapılmış dosyaya dokunulmaz
        if out.resolve() == Path(template).resolve():
            out = alt
        try:
            warnings = budget.fill(template, str(out), self.totals(month), month,
                                   note=self.cover_note(month), overwrite=True)
        except PermissionError as e:
            raise ExcelLocked(out.name) from e
        self.set_meta(f"excel:{month}", str(out))
        return out, warnings
