"""Google Drive yüklemesi (isteğe bağlı).

Yetki: yalnız 'drive.file'. Bot Drive'ındaki diğer dosyaları göremez, yalnız kendi oluşturduğu
klasör ve dosyalara erişir. Giriş bir kez `py -3 drive.py giris` ile yapılır; erişim anahtarı
data/google_token.json içinde durur (git'e girmez, içeriği loglanmaz).

Kurulumda Google'dan indirilen OAuth istemci dosyası data/google_client.json olarak konur.

Telefondan giriş (device flow): Google Cloud'daki "TVs and Limited Input devices" istemcisinin
dosyası data/google_device_client.json olarak konur. Bot Telegram'a bir link ve kod gönderir,
telefonda açıp izin verirsin. Uygulama Google'da "Test" durumunda olduğu için erişim 7 günde bir
biter; bot 6. günde kendiliğinden yeni link gönderir.

Hesap kilidi: ilk girişteki Google hesabı data/google_account.txt'ye yazılır. Sonraki girişlerde
farklı hesap reddedilir (Telegram'daki kodu başkası kendi hesabıyla kullanırsa bütçe dosyaları
onun Drive'ına gitmesin diye).
"""
import base64
import json
import sys
import time
from pathlib import Path

HERE = Path(__file__).parent
CLIENT = HERE / "data" / "google_client.json"
TOKEN = HERE / "data" / "google_token.json"
DEVICE_CLIENT = HERE / "data" / "google_device_client.json"
ACCOUNT = HERE / "data" / "google_account.txt"
SCOPES = ["https://www.googleapis.com/auth/drive.file"]
DEVICE_SCOPES = SCOPES + ["openid", "email"]  # e-posta yalnız hesap kilidi için
DEVICE_URL = "https://oauth2.googleapis.com/device/code"
TOKEN_URL = "https://oauth2.googleapis.com/token"
RENEW_AFTER = 6 * 24 * 3600  # Test modunda refresh token 7 gün yaşar; 6. günde yenile
FOLDER = "Budget"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class DriveError(Exception):
    pass


def enabled():
    return TOKEN.exists()


def _service():
    from google.auth.exceptions import RefreshError
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from googleapiclient.discovery import build
    data = json.loads(TOKEN.read_text(encoding="utf-8"))
    creds = Credentials.from_authorized_user_info(data)
    if not creds.valid:
        try:
            creds.refresh(Request())
        except RefreshError as e:
            raise DriveError("Google girişinin süresi dolmuş ya da iptal edilmiş. "
                             "Telegram'da /drive yaz, telefondan giriş yap.") from e
        new = json.loads(creds.to_json())
        # refresh token'ın veriliş zamanı korunur (eski dosyada yoksa dosya tarihi esas)
        new["issued_at"] = data.get("issued_at") or TOKEN.stat().st_mtime
        _write_token(new)
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def _folder(svc):
    q = (f"name='{FOLDER}' and mimeType='application/vnd.google-apps.folder' "
         "and trashed=false")
    found = svc.files().list(q=q, fields="files(id)", spaces="drive").execute().get("files", [])
    if found:
        return found[0]["id"]
    meta = {"name": FOLDER, "mimeType": "application/vnd.google-apps.folder"}
    return svc.files().create(body=meta, fields="id").execute()["id"]


def upload(path, name=None):
    """Dosyayı Drive'daki 'Budget' klasörüne yükler; aynı adlı dosya varsa üzerine yeni sürüm yazar.
    -> Drive'daki dosya adı. Hata: DriveError."""
    from googleapiclient.errors import HttpError
    from googleapiclient.http import MediaFileUpload
    name = name or Path(path).name
    try:
        svc = _service()
        folder = _folder(svc)
        q = f"name='{name}' and '{folder}' in parents and trashed=false"
        found = svc.files().list(q=q, fields="files(id)").execute().get("files", [])
        media = MediaFileUpload(str(path), mimetype=XLSX, resumable=False)
        if found:
            svc.files().update(fileId=found[0]["id"], media_body=media).execute()
        else:
            svc.files().create(body={"name": name, "parents": [folder]}, media_body=media,
                               fields="id").execute()
        return f"{FOLDER}/{name}"
    except HttpError as e:
        raise DriveError(f"Drive yüklemesi başarısız (HTTP {e.status_code}).") from e
    except OSError as e:
        raise DriveError(f"Drive'a bağlanılamadı: {e.__class__.__name__}.") from e


def _write_token(data):
    TOKEN.write_text(json.dumps(data), encoding="utf-8")
    import getpass
    import subprocess
    subprocess.run(["icacls", str(TOKEN), "/inheritance:r", "/grant:r", f"{getpass.getuser()}:F"],
                   capture_output=True)  # anahtar dosyası yalnız sana okunur


def token_age():
    """Refresh token'ın yaşı (saniye); bilinmiyorsa dosyanın değişme zamanı esas alınır."""
    if not TOKEN.exists():
        return None
    issued = json.loads(TOKEN.read_text(encoding="utf-8")).get("issued_at")
    return time.time() - (issued or TOKEN.stat().st_mtime)


def needs_login():
    """Giriş gerekiyor mu: anahtar yok, 6 günü geçmiş ya da Google reddediyor."""
    if not DEVICE_CLIENT.exists():
        return False  # telefondan giriş kurulmamış
    age = token_age()
    if age is None or age > RENEW_AFTER:
        return True
    try:
        _service()
        return False
    except DriveError:
        return True  # Google reddetti; ağ hatası çağırana gider (sonra tekrar bakılır)


def _device_client():
    d = json.loads(DEVICE_CLIENT.read_text(encoding="utf-8"))
    d = d.get("installed") or d.get("web") or d
    return d["client_id"], d.get("client_secret", "")


def device_start():
    """-> dict(verification_url, user_code, device_code, interval, expires_at)."""
    import requests
    cid, _ = _device_client()
    r = requests.post(DEVICE_URL, data={"client_id": cid, "scope": " ".join(DEVICE_SCOPES)},
                      timeout=20)
    if r.status_code != 200:
        raise DriveError(f"Google giriş kodu vermedi (HTTP {r.status_code}).")
    j = r.json()
    return {"verification_url": j["verification_url"], "user_code": j["user_code"],
            "device_code": j["device_code"], "interval": int(j.get("interval", 5)),
            "expires_at": time.time() + int(j.get("expires_in", 1800))}


def _email_from_id_token(id_token):
    """Google'ın token uç noktasından (TLS) doğrudan gelen id_token'ın e-postası."""
    payload = id_token.split(".")[1]
    payload += "=" * (-len(payload) % 4)
    return json.loads(base64.urlsafe_b64decode(payload)).get("email", "").lower()


def device_poll(device_code):
    """-> 'pending' | 'slow_down' | ('ok', email) | ('error', mesaj)."""
    import requests
    cid, secret = _device_client()
    r = requests.post(TOKEN_URL, data={
        "client_id": cid, "client_secret": secret, "device_code": device_code,
        "grant_type": "urn:ietf:params:oauth:grant-type:device_code"}, timeout=20)
    j = r.json() if r.content else {}
    if r.status_code != 200:
        err = j.get("error", f"HTTP {r.status_code}")
        if err == "authorization_pending":
            return "pending"
        if err == "slow_down":
            return "slow_down"
        if err == "access_denied":
            return ("error", "İzin verilmedi.")
        return ("error", f"Google girişi başarısız ({err}).")
    email = _email_from_id_token(j.get("id_token", "")) if j.get("id_token") else ""
    if not email:
        return ("error", "Google hesap e-postasını vermedi; giriş kaydedilmedi.")
    if ACCOUNT.exists():
        expected = ACCOUNT.read_text(encoding="utf-8").strip().lower()
        if email != expected:
            return ("error", "Bu giriş ilk kurulumdaki Google hesabıyla yapılmadı; reddedildi. "
                             "Kodu başkası kullanmış olabilir, Google hesabının güvenliğine bak.")
    if not j.get("refresh_token"):
        return ("error", "Google kalıcı erişim anahtarı vermedi; tekrar dene.")
    _write_token({"token": j["access_token"], "refresh_token": j["refresh_token"],
                  "token_uri": TOKEN_URL, "client_id": cid, "client_secret": secret,
                  "scopes": DEVICE_SCOPES, "issued_at": time.time(), "type": "authorized_user"})
    if not ACCOUNT.exists():
        ACCOUNT.write_text(email, encoding="utf-8")
    return ("ok", email)


def login():
    """Tek seferlik giriş: tarayıcıda Google hesabınla izin verirsin, anahtar kaydedilir."""
    from google_auth_oauthlib.flow import InstalledAppFlow
    if not CLIENT.exists():
        sys.exit(f"Önce Google Cloud'dan indirdiğin OAuth istemci dosyasını şuraya koy: {CLIENT}")
    flow = InstalledAppFlow.from_client_secrets_file(str(CLIENT), SCOPES)
    creds = flow.run_local_server(port=0, open_browser=True)
    data = json.loads(creds.to_json())
    data["issued_at"] = time.time()
    _write_token(data)
    print(f"Giriş tamam. Anahtar kaydedildi: {TOKEN}")
    print("Bu dosyayı kimseyle paylaşma. İptal etmek için: myaccount.google.com > Güvenlik > "
          "Hesabına erişimi olan üçüncü taraf uygulamalar.")


if __name__ == "__main__":
    if sys.argv[1:] == ["giris"]:
        login()
    elif sys.argv[1:2] == ["dene"]:
        print("Yüklendi:", upload(sys.argv[2]))
    else:
        print("Kullanım: py -3 drive.py giris   |   py -3 drive.py dene <dosya.xlsx>")
