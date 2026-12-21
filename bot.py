"""Telegram bütçe botu (laptopta çalışır, long polling: dışarıdan bağlantı kabul etmez).

Güvenlik:
- Yalnız .env'deki ALLOWED_CHAT_ID'ye cevap verir; diğer herkes yok sayılır.
- PDF bellekte işlenir, diske yazılmaz; gönderdiğin PDF mesajı sohbetten hemen silinir.
- Tutar içeren bot mesajları DELETE_AFTER_MIN dakika sonra sohbetten silinir.
- Excel yalnız /dosya ile istenince Telegram'a gönderilir ve DELETE_AFTER_MIN dakika sonra silinir.
- Token loglanmaz (httpx logları kapalı). Bankaya erişim yok, para hareketi yok.
- Token sızdığından şüphelenirsen BotFather'da /revoke ile hemen iptal et.
"""
import asyncio
import json
import logging
import shutil
import subprocess
import time
from datetime import date, datetime, timedelta
from pathlib import Path

from telegram.error import NetworkError, TimedOut
from telegram import InlineKeyboardButton as B, InlineKeyboardMarkup as KB, Update
from telegram.ext import (Application, CallbackQueryHandler, CommandHandler, ContextTypes,
                          MessageHandler, filters)

import drive
import n26pdf
from core import GROUP_NAMES, Budget, ExcelLocked, pretty_partner

HERE = Path(__file__).parent
(HERE / "data").mkdir(exist_ok=True)
logging.basicConfig(level=logging.WARNING, format="%(asctime)s %(levelname)s %(message)s",
                    handlers=[logging.StreamHandler(), logging.FileHandler(
                        HERE / "data" / ("bot.log" if __name__ == "__main__" else "test.log"), encoding="utf-8")])
logging.getLogger("httpx").setLevel(logging.WARNING)  # URL'de token var, INFO loglanmasın
log = logging.getLogger("budgetbot")
log.setLevel(logging.INFO)


def load_env():
    env = {}
    for line in (HERE / ".env").read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k, v = line.split("=", 1)
            env[k.strip()] = v.strip().strip('"')
    return env


ENV = load_env()
TOKEN = ENV["TELEGRAM_TOKEN"]
CHAT = int(ENV["ALLOWED_CHAT_ID"]) if ENV.get("ALLOWED_CHAT_ID") else None
TEMPLATE = ENV.get("TEMPLATE", "")
OUT_DIR = ENV.get("OUTPUT_DIR", str(HERE / "out"))
REMIND_DAY = int(ENV.get("REMIND_WEEKDAY", "0"))  # 0 = Pazartesi
REMIND_HOUR = int(ENV.get("REMIND_HOUR", "9"))
DELETE_AFTER = int(ENV.get("DELETE_AFTER_MIN", "30"))
MAX_PDF = 5 * 1024 * 1024
TG_DELETE_LIMIT = 47 * 3600  # Telegram 48 saatten eski mesajı sildirmiyor

BUDGET = Budget(HERE / "data" / "budget.db")
ONLY_ME = filters.Chat(chat_id=CHAT) if CHAT else filters.Chat(chat_id=[])


# ---------- kalıcı soru durumu (bot yeniden başlasa da butonlar çalışır) ----------
def qstate(tx_id):
    return json.loads(BUDGET.get_meta(f"q:{tx_id}", "{}"))


def set_qstate(tx_id, **kw):
    st = qstate(tx_id)
    st.update(kw)
    BUDGET.set_meta(f"q:{tx_id}", json.dumps(st, ensure_ascii=False))


# ---------- mesaj silme takibi ----------
def track(msg_id, minutes=DELETE_AFTER):
    lst = json.loads(BUDGET.get_meta("to_delete", "[]"))
    lst.append([msg_id, time.time() + minutes * 60, time.time()])
    BUDGET.set_meta("to_delete", json.dumps(lst))


async def sweep(ctx: ContextTypes.DEFAULT_TYPE):
    lst = json.loads(BUDGET.get_meta("to_delete", "[]"))
    keep, too_old = [], 0
    for item in lst:
        mid, due = item[0], item[1]
        sent = item[2] if len(item) > 2 else due - DELETE_AFTER * 60
        if time.time() < due:
            keep.append(item)
            continue
        try:
            await ctx.bot.delete_message(CHAT, mid)
        except Exception:
            if time.time() - sent > TG_DELETE_LIMIT:
                too_old += 1  # laptop uzun süre kapalı kaldı, Telegram artık sildirmiyor
    BUDGET.set_meta("to_delete", json.dumps(keep))
    if too_old:
        await ctx.bot.send_message(
            CHAT, f"⚠ {too_old} eski bot mesajı 48 saati geçtiği için silinemedi. "
                  "Tutar içerebilirler, sohbeti elle temizle.")


async def say(ctx, text, markup=None, sensitive=True, parse_mode=None):
    """Butonlu mesaj gönderilirken önceki butonlu mesaj silinir: ekranda tek soru kalır."""
    if markup is not None:
        old = BUDGET.get_meta("active_msg")
        if old:
            try:
                await ctx.bot.delete_message(CHAT, int(old))
            except Exception:
                pass
    for attempt in range(4):  # Wi-Fi/DNS anlık kopabiliyor: 2, 4, 8 sn bekleyip tekrar dene
        try:
            m = await ctx.bot.send_message(CHAT, text, reply_markup=markup, parse_mode=parse_mode)
            break
        except (NetworkError, TimedOut):
            if attempt == 3:
                raise
            await asyncio.sleep(2 ** (attempt + 1))
    if markup is not None:
        BUDGET.set_meta("active_msg", m.message_id)
    if sensitive:
        track(m.message_id)
    return m


# ---------- kapsam ve hatırlatma (laptop geç açılırsa açılınca gelir) ----------
def fmt_gaps(gaps):
    return ", ".join(f"{a:%d.%m}–{b:%d.%m}" for a, b in gaps)


def gap_request(gaps):
    """Eksik günler için hangi ekstrenin isteneceği."""
    if not gaps:
        return ""
    months = sorted({a.strftime("%m.%Y") for a, _ in gaps})
    return (f"\nEksik günler var ({fmt_gaps(gaps)}). Bunlar için şu ayların tam ekstresini de "
            f"gönder: {', '.join(months)}.")


def due_week():
    now = datetime.now()
    monday = (now - timedelta(days=now.weekday())).replace(hour=0, minute=0, second=0)
    due = monday + timedelta(days=REMIND_DAY, hours=REMIND_HOUR)
    return due, now.strftime("%G-W%V")


async def reminder(ctx: ContextTypes.DEFAULT_TYPE):
    due, week = due_week()
    if datetime.now() < due or BUDGET.get_meta("reminded_week") == week:
        return
    BUDGET.set_meta("reminded_week", week)
    gaps = BUDGET.gaps()
    if BUDGET.get_meta("ingest_week") == week and not gaps:
        return  # bu hafta zaten gönderdin
    await say(ctx, "Yeni hafta. Bu ayın güncel N26 Kontoauszug'unu (PDF) gönderir misin?"
              + gap_request(gaps), sensitive=False)


# ---------- Google Drive girişi (telefondan, device flow) ----------
DRIVE_ASK_EVERY = 12 * 3600  # giriş yapılmadıysa en çok 12 saatte bir tekrar sor
_drive_login = {"running": False}


async def drive_login(ctx, reason=""):
    """Telegram'a link + kod gönderir, sen telefonda izin verene kadar Google'ı yoklar."""
    if _drive_login["running"]:
        await say(ctx, "Drive girişi zaten bekliyor, son gönderdiğim kodu kullan.", sensitive=False)
        return
    _drive_login["running"] = True
    BUDGET.set_meta("drive_login_asked", int(time.time()))
    try:
        try:
            d = await asyncio.to_thread(drive.device_start)
        except Exception as e:
            log.warning("Drive giriş başlatılamadı: %s", e.__class__.__name__)
            await say(ctx, f"⚠ Drive girişi başlatılamadı ({e}). Daha sonra /drive yaz.",
                      sensitive=False)
            return
        msg = await say(ctx, (reason + "\n\n" if reason else "") +
                        "☁ Google Drive girişi (telefondan):\n"
                        f"1. Aç: {d['verification_url']}\n"
                        "2. Aşağıdaki kodu gir (üstüne dokununca kopyalanır)\n"
                        "3. Bütçe için kullandığın Google hesabını seç ve izin ver.\n"
                        "Kod 30 dakika geçerli. Bu kodu kimseyle paylaşma.", sensitive=False)
        code = await say(ctx, f"<code>{d['user_code']}</code>", sensitive=False, parse_mode="HTML")
        track(msg.message_id, minutes=35)
        track(code.message_id, minutes=35)
        interval = d["interval"]
        while time.time() < d["expires_at"]:
            await asyncio.sleep(interval)
            try:
                r = await asyncio.to_thread(drive.device_poll, d["device_code"])
            except Exception as e:  # ağ kesintisi: biraz bekleyip devam
                log.warning("Drive giriş yoklama: %s", e.__class__.__name__)
                continue
            if r == "pending":
                continue
            if r == "slow_down":
                interval += 5
                continue
            kind, info = r
            if kind == "ok":
                await say(ctx, "✅ Drive girişi tamam. Erişim 6 gün sonra yenilenecek, "
                               "o zaman yine buradan link gelecek.", sensitive=False)
                log.info("Drive girişi yenilendi")
            else:
                await say(ctx, f"⚠ Drive girişi: {info} Tekrar denemek için /drive yaz.",
                          sensitive=False)
                log.warning("Drive girişi başarısız: %s", info)
            return
        await say(ctx, "⌛ Drive giriş kodunun süresi doldu. Yeni kod için /drive yaz.",
                  sensitive=False)
    except Exception:
        log.exception("Drive girişi beklenmedik hata")
    finally:
        _drive_login["running"] = False


async def drive_check(ctx: ContextTypes.DEFAULT_TYPE):
    """Saatte bir: erişim bitmek üzereyse kendiliğinden giriş linki gönderir."""
    if _drive_login["running"]:
        return
    asked = int(BUDGET.get_meta("drive_login_asked") or 0)
    if time.time() - asked < DRIVE_ASK_EVERY:
        return
    try:
        need = await asyncio.to_thread(drive.needs_login)
    except Exception as e:  # ağ yoksa sonra tekrar bakılır
        log.warning("Drive kontrol: %s", e.__class__.__name__)
        return
    if need:
        asyncio.create_task(drive_login(ctx, "Drive erişimi yenilenmeli (Google 7 günde bir istiyor)."))


async def on_drive(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if not drive.DEVICE_CLIENT.exists():
        await say(ctx, "Telefondan giriş kurulmamış: data/google_device_client.json yok "
                       "(README, Google Drive bölümü).", sensitive=False)
        return
    asyncio.create_task(drive_login(ctx))


# ---------- sorular ----------
def describe(t, n):
    lines = [f"❓ {n} soru kaldı · {t['booking'][8:10]}.{t['booking'][5:7]} · {t['amount']:+.2f} €",
             t["partner"], t["kind"] + (f" • {t['category']}" if t["category"] else "")]
    if t["reference"]:
        lines.append(t["reference"][:90])
    if t["fx"]:
        lines.append(t["fx"])
    return "\n".join(lines)


def grid(buttons, per_row=2):
    rows = []
    for i in range(0, len(buttons), per_row):
        rows.append(buttons[i:i + per_row])
    return rows


async def ask_next(ctx):
    BUDGET.del_meta("await_label")
    pend = BUDGET.pending()
    if not pend:
        await finish(ctx)
        return
    t = pend[0]
    if t["amount"] > 0:
        rows = [[B("Maaş", callback_data=f"g:{t['id']}:salary"),
                 B("Ek gelir", callback_data=f"g:{t['id']}:extra")],
                [B("Geri ödeme / iade", callback_data=f"g:{t['id']}:reimb")],
                [B("Atla", callback_data=f"g:{t['id']}:skip")]]
    else:
        rows = [[B("Needs", callback_data=f"g:{t['id']}:needs"),
                 B("Wants", callback_data=f"g:{t['id']}:wants")],
                [B("Borç", callback_data=f"g:{t['id']}:debts"),
                 B("Birikim", callback_data=f"g:{t['id']}:savings")],
                [B("Atla", callback_data=f"g:{t['id']}:skip")]]
    await say(ctx, describe(t, len(pend)), KB(rows))


async def ask_label(ctx, t, grp):
    if grp == "reimb":
        opts = BUDGET.reimb_targets(t["month"])[:10]
        names = [BUDGET.reimb_display(o, t["month"]) for o in opts]
        title = "Hangi harcamadan düşülsün?"
    else:
        opts = BUDGET.labels(grp)
        sug = BUDGET.suggestion(t, grp)
        if sug:  # N26 kategorisinden gelen öneri en başta
            opts = [sug] + [o for o in opts if o != sug]
        opts = opts[:8]
        names = opts
        title = f"{GROUP_NAMES[grp]}: hangi satır?"
    set_qstate(t["id"], grp=grp, opts=opts)
    buttons = [B(n, callback_data=f"l:{t['id']}:{i}") for i, n in enumerate(names)]
    rows = grid(buttons)
    if grp != "reimb":
        p = pretty_partner(t["partner"])
        if p not in opts:
            rows.append([B(f"➕ Yeni satır: {p[:22]}", callback_data=f"l:{t['id']}:new")])
    rows.append([B("✏️ Kendim yazayım", callback_data=f"l:{t['id']}:type")])
    await say(ctx, f"{title}\n({t['partner']}, {t['amount']:+.2f} €)", KB(rows))


async def ask_remember(ctx, t, grp, label):
    mode = BUDGET.remember_mode(t)
    if mode is None:  # kişi transferleri, PayPal vb.: her seferinde sorulur
        BUDGET.answer(t["id"], grp, label)
        await ask_next(ctx)
        return
    set_qstate(t["id"], ans=[grp, label])
    if mode == "amount":
        text = (f"'{t['partner']}' kişisine yaklaşık {abs(t['amount']):.2f} € (±%5) giden ödemeler "
                f"bundan sonra hep {GROUP_NAMES[grp]} / {label} olsun mu?")
    else:
        text = f"'{pretty_partner(t['partner'])}' bundan sonra hep {GROUP_NAMES[grp]} / {label} olsun mu?"
    await say(ctx, text, KB([[B("Evet, hatırla", callback_data=f"r:{t['id']}:1"),
                              B("Sadece bu sefer", callback_data=f"r:{t['id']}:0")]]))


async def finish(ctx):
    done, notes = [], []
    if TEMPLATE:
        for m in BUDGET.months_to_write():
            try:
                path, warnings = BUDGET.write_excel(m, TEMPLATE, OUT_DIR)
            except ExcelLocked as e:
                notes.append(f"⚠ {e} Excel'de açık, güncellenemedi. Kapatıp /excel yaz.")
                continue
            done.append(f"{path.name} ({BUDGET.cover_note(m)})")
            notes += [f"⚠ {path.name}: {w[1]}" for w in warnings]
            if drive.enabled():
                notes += await to_drive(m, path)
    msg = "✓ Bekleyen soru yok."
    if done:
        msg += "\nExcel laptopa yazıldı (Telegram'a gönderilmedi):\n" + "\n".join(done)
    if notes:
        msg += "\n\n" + "\n".join(notes)
    await say(ctx, msg, sensitive=bool(notes))


# ---------- Google Drive ----------
def month_fingerprint(m):
    """Ayın içeriği değişmediyse Drive'a tekrar yüklenmez."""
    import hashlib
    data = json.dumps([sorted((f"{g}:{l}", round(v, 2)) for (g, l), v in BUDGET.totals(m).items()),
                       BUDGET.cover_note(m)], ensure_ascii=False)
    return hashlib.sha256(data.encode()).hexdigest()[:16]


async def to_drive(m, path):
    """Hesaplanmış kopyayı Drive'daki Budget klasörüne yükler. -> uyarı listesi."""
    fp = month_fingerprint(m)
    if BUDGET.get_meta(f"drive:{m}") == fp:
        return []
    tmp = HERE / "data" / "tmp"
    tmp.mkdir(exist_ok=True)
    xlsx, pdf = tmp / path.name, tmp / (path.stem + ".pdf")
    shutil.copy(path, xlsx)
    try:
        await asyncio.to_thread(excel_export, xlsx, pdf)  # başarısızsa da hesaplanmamış hali yüklenir
        where = await asyncio.to_thread(drive.upload, xlsx, path.name)
        BUDGET.set_meta(f"drive:{m}", fp)
        return [f"☁ Drive'a yüklendi: {where}"]
    except drive.DriveError as e:
        log.warning("Drive: %s", e)
        return [f"⚠ Drive: {e}"]
    except Exception as e:  # kütüphane/ağ hatası botu düşürmesin
        log.warning("Drive beklenmeyen hata: %s", e.__class__.__name__)
        return [f"⚠ Drive yüklemesi başarısız ({e.__class__.__name__}), bir sonraki seferde tekrar denenecek."]
    finally:
        for f in (xlsx, pdf):
            f.unlink(missing_ok=True)


# ---------- handler'lar ----------
async def on_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if CHAT is None:
        log.info("KURULUM: chat id = %s  (.env içine ALLOWED_CHAT_ID olarak yaz)",
                 update.effective_chat.id)
        return
    if update.effective_chat.id != CHAT:
        await on_stranger(update, ctx)
        return
    await say(ctx, "Hazırım. N26 Kontoauszug PDF'ini gönder ya da /durum yaz.", sensitive=False)


async def on_pdf(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    if doc.file_size and doc.file_size > MAX_PDF:
        await say(ctx, "Dosya çok büyük, işlenmedi.", sensitive=False)
        return
    data = bytes(await (await doc.get_file()).download_as_bytearray())
    try:
        await update.message.delete()  # PDF sohbette kalmasın
    except Exception:
        log.warning("PDF mesajı silinemedi; elle sil.")
    try:
        r = BUDGET.ingest(data)
    except n26pdf.StatementError as e:
        await say(ctx, f"Ekstre işlenmedi: {e}", sensitive=False)
        return
    finally:
        del data
    BUDGET.set_meta("ingest_week", datetime.now().strftime("%G-W%V"))
    s, e = r["period"]
    kind = "ara ekstre" if r["preliminary"] else "ekstre"
    lines = [f"✓ {kind.capitalize()} okundu ({s:%d.%m}–{e:%d.%m}), toplamlar özetle tutuyor.",
             f"{r['new']} yeni hareket: {r['auto']} otomatik, {r['pending']} soru."]
    if r["replaced"] or r["removed"]:
        lines.append(f"Önceki ekstreye göre değişen {r['removed']} hareket güncellendi "
                     f"({r['replaced']} cevabın korundu).")
    if r["guard"]:
        lines.append(f"⚠ Önceki ekstrede olup bunda olmayan {r['guard']} hareket var. Beklenenden "
                     "fazla olduğu için silmedim; yanlış hesap ya da yanlış PDF olabilir.")
    lines.append(gap_request(BUDGET.gaps()).strip())
    await say(ctx, "\n".join(l for l in lines if l))
    await ask_next(ctx)


async def on_button(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    if CHAT is None or q.message.chat.id != CHAT:
        await q.answer()
        return
    await q.answer()
    BUDGET.del_meta("await_label")  # "Kendim yazayım" yarım kaldıysa iptal
    kind, tx_id, val = q.data.split(":", 2)
    t = BUDGET.tx(tx_id)
    try:
        await q.message.delete()
    except Exception:
        pass
    if t is None or t["status"] == "done":
        await ask_next(ctx)
        return
    st = qstate(tx_id)
    if kind == "g":
        if val == "skip":
            BUDGET.answer(tx_id, "skip", None)
            await ask_next(ctx)
        elif val in ("salary", "extra"):
            await ask_remember(ctx, t, "income", "Salary" if val == "salary" else "Extra")
        else:
            await ask_label(ctx, t, val)
    elif kind == "l":
        grp = st.get("grp")
        if grp is None:
            await ask_next(ctx)
            return
        if val == "type":
            BUDGET.set_meta("await_label", json.dumps([tx_id, grp]))
            await say(ctx, "Satır adını yaz (en çok 28 karakter):", sensitive=False)
            return
        label = pretty_partner(t["partner"]) if val == "new" else st["opts"][int(val)]
        if grp == "reimb":
            BUDGET.answer(tx_id, "reimb", label)
            await ask_next(ctx)
        else:
            await ask_remember(ctx, t, grp, label)
    elif kind == "r":
        if not st.get("ans"):
            await ask_next(ctx)
            return
        grp, label = st["ans"]
        BUDGET.answer(tx_id, grp, label, remember=val == "1")
        BUDGET.del_meta(f"q:{tx_id}")
        await ask_next(ctx)


async def on_text(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    track(update.message.message_id)
    raw = BUDGET.get_meta("await_label")
    BUDGET.del_meta("await_label")
    if not raw:
        await say(ctx, "PDF gönder, /durum, /sorular, /excel ya da /dosya yaz.", sensitive=False)
        return
    tx_id, grp = json.loads(raw)
    label = " ".join(update.message.text.split())[:28]
    t = BUDGET.tx(tx_id)
    if t is None or t["status"] == "done" or not label:
        await ask_next(ctx)
    elif grp == "reimb":
        await say(ctx, "Geri ödeme için listeden seçmen gerekiyor.", sensitive=False)
        await ask_label(ctx, t, grp)
    else:
        await ask_remember(ctx, t, grp, label)


async def on_status(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    month = datetime.now().strftime("%Y-%m")
    n, p = BUDGET.month_status(month)
    tot = BUDGET.totals(month)
    sums = {}
    for (g, _), v in tot.items():
        sums[g] = sums.get(g, 0) + v
    lines = [f"{month}: {n} hareket, {p} cevapsız soru", BUDGET.cover_note(month) or "Kapsam: yok"]
    lines += [f"{GROUP_NAMES.get(g, g)}: {v:.2f} €" for g, v in sorted(sums.items())]
    gaps = BUDGET.gaps()
    if gaps:
        lines.append(f"Eksik günler: {fmt_gaps(gaps)}")
    await say(ctx, "\n".join(l for l in lines if l))


async def on_questions(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await ask_next(ctx)


async def on_excel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    if BUDGET.pending():
        await say(ctx, "Önce bekleyen soruları bitirelim.", sensitive=False)
        await ask_next(ctx)
    else:
        await finish(ctx)


async def on_file(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """/dosya [YYYY-MM]: ayın Excel'ini güncelleyip Telegram'a gönderir; mesaj DELETE_AFTER dk sonra silinir."""
    track(update.message.message_id)
    month = ctx.args[0] if ctx.args else datetime.now().strftime("%Y-%m")
    if len(month) != 7 or month[4] != "-" or not BUDGET.month_cover(month):
        await say(ctx, f"{month} için ekstre yok. Kullanım: /dosya ya da /dosya 2026-12", sensitive=False)
        return
    n, p = BUDGET.month_status(month)
    if p:
        await say(ctx, f"{month} için {p} cevapsız soru var, önce onları bitirelim.", sensitive=False)
        await ask_next(ctx)
        return
    note = ""
    try:
        path, _ = BUDGET.write_excel(month, TEMPLATE, OUT_DIR)
    except ExcelLocked as e:
        rec = BUDGET.get_meta(f"excel:{month}")
        if not rec or not Path(rec).exists():
            await say(ctx, f"⚠ {e} Excel'de açık ve yazılamadı. Kapatıp tekrar dene.", sensitive=False)
            return
        path, note = Path(rec), "\n⚠ Dosya laptopta açık olduğu için güncellenemedi, son kaydedilen hali bu."
    tmp = HERE / "data" / "tmp"
    tmp.mkdir(exist_ok=True)
    xlsx, pdf = tmp / path.name, tmp / (path.stem + ".pdf")
    shutil.copy(path, xlsx)  # laptoptaki dosya açık olsa da kopyası işlenir
    try:
        ok = await asyncio.to_thread(excel_export, xlsx, pdf)
        caption = f"{BUDGET.cover_note(month)}\n{DELETE_AFTER} dakika sonra buradan silinecek." + note
        if not ok:
            caption += "\n⚠ Excel hesaplatamadı: telefonda toplamlar 0 görünebilir, laptopta doğru."
        files = ([pdf] if ok and pdf.exists() else []) + [xlsx]
        for i, f in enumerate(files):
            with open(f, "rb") as fh:
                m = await ctx.bot.send_document(CHAT, fh, filename=f.name,
                                                caption=caption if i == len(files) - 1 else None)
            track(m.message_id)
    finally:
        for f in (xlsx, pdf):
            f.unlink(missing_ok=True)  # finans verisi geçici klasörde kalmasın


def excel_export(xlsx, pdf):
    """excel_export.ps1 ile formülleri hesaplatıp PDF çıkarır. -> başarılı mı."""
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                            str(HERE / "excel_export.ps1"), str(xlsx), str(pdf)],
                           capture_output=True, timeout=120,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if r.returncode != 0:
            log.warning("Excel dışa aktarım hatası: %s", r.stderr.decode(errors="ignore")[-300:])
        return r.returncode == 0 and pdf.exists()
    except Exception as e:
        log.warning("Excel dışa aktarım çalışmadı: %s", e)
        return False


async def on_stranger(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    log.warning("Yetkisiz sohbetten mesaj yok sayıldı (chat id %s)", update.effective_chat.id)


def main():
    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", on_start))  # kurulumda chat id öğrenmek için
    if CHAT is not None:
        app.add_handler(CommandHandler("durum", on_status, filters=ONLY_ME))
        app.add_handler(CommandHandler("sorular", on_questions, filters=ONLY_ME))
        app.add_handler(CommandHandler("excel", on_excel, filters=ONLY_ME))
        app.add_handler(CommandHandler("dosya", on_file, filters=ONLY_ME))
        app.add_handler(CommandHandler("drive", on_drive, filters=ONLY_ME))
        app.add_handler(MessageHandler(ONLY_ME & filters.Document.PDF, on_pdf))
        app.add_handler(MessageHandler(ONLY_ME & filters.TEXT & ~filters.COMMAND, on_text))
        app.add_handler(CallbackQueryHandler(on_button))
        app.add_handler(MessageHandler(~ONLY_ME, on_stranger))
        app.job_queue.run_repeating(reminder, interval=900, first=5)
        app.job_queue.run_repeating(sweep, interval=300, first=5)
        app.job_queue.run_repeating(drive_check, interval=3600, first=60)  # açılışta hemen temizle
    else:
        log.info("KURULUM MODU: bota Telegram'dan /start yaz, chat id burada görünecek.")
    app.run_polling(allowed_updates=["message", "callback_query"], drop_pending_updates=False,
                    bootstrap_retries=-1)  # laptop açılışında internet geç gelirse bekler


if __name__ == "__main__":
    main()
