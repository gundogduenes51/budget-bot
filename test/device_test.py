"""Telefondan Drive girişi (device flow): sahte Google ve sahte Telegram ile."""
import sys, asyncio, json, base64, time, shutil
from pathlib import Path
from types import SimpleNamespace as NS
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
T = Path(__file__).parent
ok = lambda c, m: print(("OK  " if c else "FAIL") + " " + m)
import drive

d = T / "dev"; shutil.rmtree(d, ignore_errors=True); d.mkdir()
drive.TOKEN, drive.DEVICE_CLIENT, drive.ACCOUNT = d / "tok.json", d / "client.json", d / "acc.txt"
drive.DEVICE_CLIENT.write_text(json.dumps({"installed": {"client_id": "CID", "client_secret": "SEC"}}))

def idt(email):
    p = base64.urlsafe_b64encode(json.dumps({"email": email}).encode()).decode().rstrip("=")
    return f"h.{p}.s"

class Resp:
    def __init__(s, code, j): s.status_code, s._j, s.content = code, j, b"x"
    def json(s): return s._j
script = []; posts = []
def post(url, data, timeout):
    posts.append((url, data))
    if url == drive.DEVICE_URL:
        return Resp(200, {"verification_url": "https://www.google.com/device", "user_code": "ABC-DEF",
                          "device_code": "DC", "interval": 0, "expires_in": 1800})
    return script.pop(0)
import requests; requests.post = post

st = drive.device_start()
ok(st["user_code"] == "ABC-DEF" and "drive.file" in posts[0][1]["scope"], "kod alındı, scope drive.file")
script[:] = [Resp(428, {"error": "authorization_pending"})]
ok(drive.device_poll("DC") == "pending", "bekliyor")
script[:] = [Resp(403, {"error": "slow_down"})]
ok(drive.device_poll("DC") == "slow_down", "yavaşla")
script[:] = [Resp(403, {"error": "access_denied"})]
ok(drive.device_poll("DC")[0] == "error", "reddedildi")
ok(posts[-1][1]["grant_type"].endswith("device_code") and posts[-1][1]["client_secret"] == "SEC", "token isteği doğru")
ok(drive.needs_login(), "token yokken giriş gerekir")

ok_tok = {"access_token": "A", "refresh_token": "R", "id_token": idt("User@Example.com")}
script[:] = [Resp(200, ok_tok)]
r = drive.device_poll("DC")
tok = json.loads(drive.TOKEN.read_text())
ok(r == ("ok", "user@example.com") and tok["refresh_token"] == "R" and tok["issued_at"], f"giriş kaydedildi {r}")
ok(drive.ACCOUNT.read_text() == "user@example.com", "hesap kilitlendi")

# yabancı hesap reddedilir, token değişmez
script[:] = [Resp(200, {**ok_tok, "refresh_token": "EVIL", "id_token": idt("x@evil.com")})]
r = drive.device_poll("DC")
ok(r[0] == "error" and json.loads(drive.TOKEN.read_text())["refresh_token"] == "R", "başka hesap reddedildi")

# yaş: taze → service denenir; 6 günü geçince giriş ister
drive._service = lambda: None
ok(not drive.needs_login(), "taze token: giriş gerekmez")
tok["issued_at"] = time.time() - 6.5 * 86400; drive.TOKEN.write_text(json.dumps(tok))
ok(drive.needs_login(), "6 günü geçmiş: giriş gerekir")

# bot akışı
import core, bot
sent = []
class Bot:
    async def send_message(s, chat, text, reply_markup=None, parse_mode=None):
        sent.append(text); return NS(message_id=len(sent))
    async def delete_message(s, *a): pass
(T / "dev.db").unlink(missing_ok=True)
bot.BUDGET = core.Budget(T / "dev.db", rules_file=T / "rules_smoke.json"); bot.CHAT = 1
ctx = NS(bot=Bot())
script[:] = [Resp(428, {"error": "authorization_pending"}), Resp(200, ok_tok)]
asyncio.run(bot.drive_login(ctx, "yenile"))
ok("<code>ABC-DEF</code>" in sent and not any("ABC-DEF" in t and "Aç:" in t for t in sent) and "tamam" in sent[-1], f"bot: kod gönderildi, giriş tamam ({sent[-1][:30]})")
asyncio.run(bot.drive_check(ctx))
ok(len(sent) == 3, "12 saat içinde tekrar sormaz")
bot.BUDGET.set_meta("drive_login_asked", 0)
tok = json.loads(drive.TOKEN.read_text()); tok["issued_at"] = time.time() - 7 * 86400
drive.TOKEN.write_text(json.dumps(tok))
script[:] = [Resp(200, {**ok_tok, "id_token": idt("x@evil.com")})]
async def chk():
    await bot.drive_check(ctx); await asyncio.sleep(0.2)
asyncio.run(chk())
ok("reddedildi" in sent[-1], "bot: süresi geçince kendiliğinden sorar, yabancı hesabı bildirir")
shutil.rmtree(d, ignore_errors=True)
