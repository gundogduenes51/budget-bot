"""N26 Kontoauszug PDF'ini hareketlere çevirir ve özet sayfasıyla doğrular.

PDF bellekte (bytes) işlenir, diske yazılmaz.
"""
import hashlib
import io
import re
from dataclasses import dataclass, field
from datetime import date, datetime

import pypdf

AMOUNT_LINE = re.compile(r"^(\d{2}\.\d{2}\.\d{4}) ([+-][\d.]+,\d{2})€$")
WERT = re.compile(r"^Wertstellung (\d{2}\.\d{2}\.\d{4})$")
PERIOD = re.compile(r"(\d{2}\.\d{2}\.\d{4}) bis (\d{2}\.\d{2}\.\d{4})")
IBAN_LINE = re.compile(r"^IBAN: ")
TITLE = re.compile(r"^(Vorläufiger )?Kontoauszug( Nr\.)?")  # sayfa altı başlığı (aylık ya da ay ortası)
FX = re.compile(r"^Ursprungsbetrag ")
SUMMARY = {
    "old": re.compile(r"^Dein alter Kontostand ([+-][\d.]+,\d{2})€"),
    "out": re.compile(r"^Ausgehende Transaktionen ([+-][\d.]+,\d{2})€"),
    "in": re.compile(r"^Einkommende Transaktionen ([+-][\d.]+,\d{2})€"),
    "new": re.compile(r"^Dein neuer Kontostand ([+-][\d.]+,\d{2})€"),
}


class StatementError(ValueError):
    pass


def eur(s):
    return float(s.replace(".", "").replace(",", "."))


def d(s):
    return datetime.strptime(s, "%d.%m.%Y").date()


@dataclass
class Tx:
    booking: date
    value: date | None
    partner: str
    kind: str  # "Mastercard", "Belastungen", "Gutschriften", "Lastschriften", "MoneyBeam", ...
    category: str  # N26 kategorisi (yalnız kart ödemelerinde)
    reference: str
    amount: float
    fx: str = ""
    id: str = field(default="")

    @property
    def is_card(self):
        return self.kind == "Mastercard"


def _parse_block(lines, booking, amount):
    if not lines:
        raise StatementError("Boş hareket bloğu")
    partner = lines[0].strip()
    rest = [l.strip() for l in lines[1:]]
    kind_line = rest.pop(0) if rest else ""
    kind, category = kind_line, ""
    if " • " in kind_line:
        kind, category = kind_line.split(" • ", 1)
    value, fx, ref = None, "", []
    for l in rest:
        if m := WERT.match(l):
            value = d(m.group(1))
        elif IBAN_LINE.match(l):
            continue  # karşı tarafın IBAN'ı saklanmaz
        elif FX.match(l):
            fx = l
        else:
            ref.append(l)
    return Tx(booking=booking, value=value, partner=partner, kind=kind.strip(),
              category=category.strip(), reference=" ".join(ref).strip(), amount=amount, fx=fx)


def parse(pdf_bytes):
    """-> (period_start, period_end, [Tx], summary dict). Toplamlar tutmazsa StatementError."""
    try:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    except Exception as e:  # bozuk ya da PDF olmayan dosya
        raise StatementError(f"PDF okunamadı: {e}") from e
    if reader.is_encrypted:
        raise StatementError("PDF şifreli")
    period = None
    txs, summary = [], {}
    is_n26 = prelim = False
    for page in reader.pages:
        text = page.extract_text() or ""
        prelim |= "Vorläufiger Kontoauszug" in text
        if "NTSBDEB1" in text and ("Kontoauszug" in text or "Zusammenfassung" in text):
            is_n26 = True
        if m := PERIOD.search(text):
            period = (d(m.group(1)), d(m.group(2)))
        lines = text.splitlines()
        if "Beschreibung Verbuchungsdatum Betrag" in lines:
            body = lines[lines.index("Beschreibung Verbuchungsdatum Betrag") + 1:]
            block = []
            for l in body:
                if TITLE.match(l.strip()) or PERIOD.fullmatch(l.strip() or "x"):
                    break
                if m := AMOUNT_LINE.match(l.strip()):
                    txs.append(_parse_block(block, d(m.group(1)), eur(m.group(2))))
                    block = []
                else:
                    block.append(l)
            if block:
                raise StatementError(f"Sayfa sonunda tamamlanmamış blok: {block[:2]}")
        for key, rx in SUMMARY.items():
            for l in lines:
                if m := rx.match(l.strip()):
                    summary[key] = eur(m.group(1))
    if not is_n26:
        raise StatementError("Bu bir N26 Kontoauszug'u gibi görünmüyor")
    if period is None:
        raise StatementError("Ekstre dönemi bulunamadı")
    if len(summary) < 4:
        raise StatementError("Özet sayfası bulunamadı")
    out = round(sum(t.amount for t in txs if t.amount < 0), 2)
    inc = round(sum(t.amount for t in txs if t.amount > 0), 2)
    if abs(out - summary["out"]) > 0.005 or abs(inc - summary["in"]) > 0.005:
        raise StatementError(f"Toplamlar tutmuyor: okunan giden {out}, özet {summary['out']}; "
                             f"okunan gelen {inc}, özet {summary['in']}")
    if abs(summary["old"] + summary["out"] + summary["in"] - summary["new"]) > 0.005:
        raise StatementError("Özet sayfası kendi içinde tutarsız")
    # kalıcı kimlik: aynı gün aynı tutarlı aynı hareketler sıra numarasıyla ayrılır
    seen = {}
    for t in txs:
        key = f"{t.booking}|{t.value}|{t.partner}|{t.kind}|{t.reference}|{t.amount:.2f}"
        n = seen.get(key, 0)
        seen[key] = n + 1
        t.id = hashlib.sha256(f"{key}|{n}".encode()).hexdigest()[:16]
    summary["preliminary"] = prelim  # ay ortası (ön) ekstre mi
    return period[0], period[1], txs, summary
