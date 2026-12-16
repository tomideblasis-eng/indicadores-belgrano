"""Descarga del correo (IMAP) los adjuntos Rep.Belgrano_dd-mm-aa.xlsx que todavia no esten en archivos/
y regenera archivos/index.json con la lista de archivos."""
import email, imaplib, json, os, re, sys
from datetime import date, timedelta
from email.header import decode_header, make_header

CARPETA = os.path.join(os.path.dirname(__file__), "..", "archivos")
PATRON = re.compile(r"rep\.?\s*belgrano.*?(\d{1,2})[-_.](\d{1,2})[-_.](\d{2,4}).*\.xls[xm]?$", re.I)


def nombre_normal(nombre):
    m = PATRON.search(nombre)
    if not m:
        return None
    d, mth, y = m.groups()
    return f"Rep.Belgrano_{int(d):02d}-{int(mth):02d}-{y[-2:]}.xlsx"


def buscar_mail():
    user, pwd = os.environ.get("MAIL_USUARIO"), os.environ.get("MAIL_CLAVE")
    if not user or not pwd:
        print("Faltan los secretos MAIL_USUARIO / MAIL_CLAVE: no se revisa el correo.")
        return
    host = os.environ.get("MAIL_SERVIDOR") or "imap.gmail.com"
    carpeta = os.environ.get("MAIL_CARPETA") or "INBOX"
    dias = int(os.environ.get("MAIL_DIAS") or 7)
    desde = (date.today() - timedelta(days=dias)).strftime("%d-%b-%Y")
    imap = imaplib.IMAP4_SSL(host)
    imap.login(user, pwd)
    imap.select(f'"{carpeta}"', readonly=True)
    _, data = imap.search(None, "SINCE", desde)
    nuevos = 0
    for num in data[0].split():
        _, msg_data = imap.fetch(num, "(RFC822)")
        msg = email.message_from_bytes(msg_data[0][1])
        for parte in msg.walk():
            fn = parte.get_filename()
            if not fn:
                continue
            fn = str(make_header(decode_header(fn)))
            destino = nombre_normal(fn)
            if not destino:
                continue
            ruta = os.path.join(CARPETA, destino)
            if os.path.exists(ruta):
                continue
            with open(ruta, "wb") as f:
                f.write(parte.get_payload(decode=True))
            print("Nuevo archivo:", destino)
            nuevos += 1
    imap.logout()
    print(f"Revisados los correos desde {desde}: {nuevos} archivo(s) nuevo(s).")


def indice():
    archivos = sorted(f for f in os.listdir(CARPETA) if f.lower().endswith((".xlsx", ".xls", ".xlsm")))
    with open(os.path.join(CARPETA, "index.json"), "w") as f:
        json.dump(archivos, f, indent=0)
    print(len(archivos), "archivo(s) en el historial.")


if __name__ == "__main__":
    os.makedirs(CARPETA, exist_ok=True)
    if "--solo-indice" not in sys.argv:
        buscar_mail()
    indice()
