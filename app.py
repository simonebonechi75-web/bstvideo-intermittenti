import streamlit as st
import pandas as pd
import os
import io
import json
import time
from datetime import datetime, timedelta
from docx import Document
from fpdf import FPDF
import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.utils import formatdate, make_msgid
from xml.sax.saxutils import escape as xml_escape

# Importazione gspread
try:
    import gspread
    from google.oauth2.service_account import Credentials
    HAS_GSPREAD = True
except ImportError:
    HAS_GSPREAD = False

# ==========================================
# CONFIGURAZIONE PAGINA & DESIGN SYSTEM
# ==========================================
st.set_page_config(
    page_title="BSTvideo Assunzioni",
    page_icon="🎬",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={
        "Get Help": None,
        "Report a bug": None,
        "About": None
    }
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    /* Nasconde barra GitHub, Share, menu Streamlit e badge (mantenendo il tasto sidebar mobile) */
    #MainMenu,
    [data-testid="stMainMenu"],
    [data-testid="stToolbarActions"],
    [data-testid="stActionButtonIcon"],
    .stAppDeployButton,
    [data-testid="stDecoration"],
    footer,
    [class*="viewerBadge"],
    [class*="StatusWidget"] {
        display: none !important;
        visibility: hidden !important;
    }

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', sans-serif;
        background-color: #F8FAFC;
    }
    
    .hero-header {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 50%, #0F766E 100%);
        padding: 1.5rem 1.8rem;
        border-radius: 18px;
        color: white;
        margin-bottom: 1.5rem;
        box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.25);
    }
    .hero-title {
        font-size: 1.75rem;
        font-weight: 800;
        letter-spacing: -0.5px;
        background: linear-gradient(90deg, #38BDF8, #2DD4BF);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin: 0;
    }
    .hero-subtitle {
        font-size: 0.9rem;
        color: #94A3B8;
        margin-top: 0.2rem;
    }

    .warning-banner {
        background: #FEF2F2;
        border: 2px solid #F87171;
        border-radius: 14px;
        padding: 1.2rem 1.5rem;
        margin-bottom: 1.5rem;
        box-shadow: 0 6px 20px rgba(239, 68, 68, 0.12);
    }
    .warning-title {
        font-size: 1.1rem;
        font-weight: 800;
        color: #991B1B;
        margin-bottom: 0.4rem;
    }

    .metric-card {
        background: #FFFFFF;
        border-radius: 14px;
        padding: 1.1rem;
        border: 1px solid #E2E8F0;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.03);
        text-align: center;
    }
    .metric-value {
        font-size: 1.6rem;
        font-weight: 800;
        color: #0F172A;
    }
    .metric-label {
        font-size: 0.78rem;
        font-weight: 600;
        text-transform: uppercase;
        color: #64748B;
        letter-spacing: 0.5px;
    }

    .call-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 14px;
        padding: 1.2rem;
        margin-bottom: 1rem;
        box-shadow: 0 4px 14px rgba(0, 0, 0, 0.04);
        transition: all 0.2s ease-in-out;
    }
    .call-card:hover {
        border-color: #38BDF8;
        box-shadow: 0 8px 24px rgba(56, 189, 248, 0.12);
    }
    
    .badge {
        display: inline-block;
        padding: 0.3rem 0.75rem;
        font-size: 0.75rem;
        font-weight: 700;
        border-radius: 9999px;
        text-transform: uppercase;
        letter-spacing: 0.6px;
    }
    .badge-pending {
        background-color: #FEF3C7;
        color: #B45309;
        border: 1px solid #FDE68A;
    }
    .badge-sent {
        background-color: #D1FAE5;
        color: #047857;
        border: 1px solid #A7F3D0;
    }
    .pay-tag {
        background-color: #F0FDF4;
        color: #15803D;
        font-weight: 700;
        padding: 0.25rem 0.65rem;
        border-radius: 8px;
        font-size: 0.85rem;
        border: 1px solid #DCFCE7;
    }
    .pay-missing {
        background-color: #FEF2F2;
        color: #991B1B;
        font-weight: 700;
        padding: 0.25rem 0.65rem;
        border-radius: 8px;
        font-size: 0.85rem;
        border: 1px solid #FCA5A5;
    }

    .login-container {
        max-width: 420px;
        margin: 4rem auto;
        background: #FFFFFF;
        padding: 2.2rem;
        border-radius: 18px;
        box-shadow: 0 20px 40px rgba(0,0,0,0.08);
        border: 1px solid #E2E8F0;
    }

    .stButton > button {
        border-radius: 10px;
        font-weight: 600;
        padding: 0.55rem 1rem;
        transition: all 0.2s ease;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# DATI DEMO DI FALLBACK
# ==========================================
INITIAL_ANAGRAFICA = [
    {"Nome": "Mario", "Cognome": "Rossi", "CF": "RSSMRA80A01H501Z"},
    {"Nome": "Giuseppe", "Cognome": "Verdi", "CF": "VRDGPP85M15F205Y"},
    {"Nome": "Francesca", "Cognome": "Bianchi", "CF": "BNCFNC92T48H501W"},
    {"Nome": "Nicola", "Cognome": "Monaco", "CF": "MNCNCL00B22D612T"}
]

INITIAL_CHIAMATE = [
    {"ID_chiamata": "CHM-2026-001", "Tecnico": "Mario Rossi", "Data inizio": "28/05/2026", "Data Fine": "28/05/2026", "stato invio": "da inviare", "Paga Netta": 150.0},
    {"ID_chiamata": "CHM-2026-002", "Tecnico": "Giuseppe Verdi", "Data inizio": "28/05/2026", "Data Fine": "28/05/2026", "stato invio": "da inviare", "Paga Netta": 0.0}, # Senza paga per test alert admin
    {"ID_chiamata": "CHM-2026-003", "Tecnico": "Nicola Monaco", "Data inizio": "28/05/2026", "Data Fine": "28/05/2026", "stato invio": "da inviare", "Paga Netta": 160.0},
]

if "mock_anagrafica" not in st.session_state:
    st.session_state.mock_anagrafica = pd.DataFrame(INITIAL_ANAGRAFICA)

if "mock_chiamate" not in st.session_state:
    st.session_state.mock_chiamate = pd.DataFrame(INITIAL_CHIAMATE)

# Account dinamici gestiti dall'Admin
if "custom_users" not in st.session_state:
    st.session_state.custom_users = {
        "admin": ("bstadmin123", "admin"),
        "operatore": ("bstvideo123", "operator")
    }

# ==========================================
# CONFIGURAZIONE PEC & EMAIL (SECRETS + LOCALE)
# ==========================================
LOCAL_PEC_CONFIG_FILE = ".pec_config.local.json"

SMTP_PRESETS = {
    "Aruba Mail (info@bstvideo.it)": {
        "smtp_server": "smtps.aruba.it",
        "smtp_port": 465,
        "use_ssl": True,
        "default_user": "info@bstvideo.it",
        "note": "Consigliato su Streamlit Cloud (server esterno): usa la casella ordinaria Aruba info@bstvideo.it."
    },
    "Aruba PEC (@pec.it)": {
        "smtp_server": "smtps.pec.aruba.it",
        "smtp_port": 465,
        "use_ssl": True,
        "default_user": "bonechisimone75@pec.it",
        "note": "PEC Aruba: perfetta in locale dall'Italia; da server esteri (Streamlit Cloud) Aruba potrebbe bloccare gli IP USA."
    },
    "Gmail (Password per le App)": {
        "smtp_server": "smtp.gmail.com",
        "smtp_port": 465,
        "use_ssl": True,
        "default_user": "",
        "note": "Affidabile 100% da Streamlit Cloud. Usa una 'Password per le app' (16 caratteri) dal tuo account Google."
    },
    "Personalizzato": {
        "smtp_server": "",
        "smtp_port": 465,
        "use_ssl": True,
        "default_user": "",
        "note": "Inserisci manualmente i parametri SMTP del tuo provider."
    }
}

def load_initial_pec_config():
    """Carica la configurazione SMTP/PEC da Streamlit Secrets, poi file locale, poi predefiniti."""
    defaults = {
        "provider": "Aruba Mail (info@bstvideo.it)",
        "pec_invio": "info@bstvideo.it",
        "pec_ricezione": "intermittenti@pec.lavoro.gov.it",
        "email_notifica": "info@bstvideo.it",
        "email_consulente": "consulente@studiolavoro.it",
        "smtp_server": "smtps.aruba.it",
        "smtp_port": 465,
        "smtp_user": "info@bstvideo.it",
        "smtp_password": "",
        "use_ssl": True,
        "invia_a_ministero": True,
        "invio_copia_obbligatorio": True,
        "_source": "sessione"
    }

    # 1. Prova da file locale (uso su Mac)
    if os.path.exists(LOCAL_PEC_CONFIG_FILE):
        try:
            with open(LOCAL_PEC_CONFIG_FILE, "r", encoding="utf-8") as f:
                local_data = json.load(f)
            if isinstance(local_data, dict):
                defaults.update(local_data)
                defaults["_source"] = "file_locale"
        except Exception:
            pass

    # 2. Prova da Streamlit Secrets [smtp] (uso 24/7 su Streamlit Cloud)
    try:
        if "smtp" in st.secrets:
            sec = dict(st.secrets["smtp"])
            for k in [
                "provider", "pec_invio", "pec_ricezione", "email_notifica",
                "email_consulente", "smtp_server", "smtp_port", "smtp_user",
                "smtp_password", "use_ssl", "invia_a_ministero"
            ]:
                if k in sec:
                    defaults[k] = sec[k]
            defaults["_source"] = "streamlit_secrets"
    except Exception:
        pass

    return defaults

def save_local_pec_config(cfg):
    """Salva la configurazione localmente (se filesystem scrivibile, ignorato su Git)."""
    try:
        data_to_save = {k: v for k, v in cfg.items() if not k.startswith("_")}
        with open(LOCAL_PEC_CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(data_to_save, f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False

if "pec_config" not in st.session_state:
    st.session_state.pec_config = load_initial_pec_config()

# ==========================================
# GESTIONE INVIO EMAIL E PEC REALE (SMTP)
# ==========================================
def _smtp_dispatch(smtp_server, smtp_port, smtp_user, smtp_pass, sender_email, recip_list, raw_msg, use_ssl, context):
    if use_ssl or smtp_port == 465:
        with smtplib.SMTP_SSL(smtp_server, smtp_port, context=context, timeout=15) as server:
            server.ehlo()
            server.login(smtp_user, smtp_pass)
            server.sendmail(sender_email, recip_list, raw_msg)
    else:
        with smtplib.SMTP(smtp_server, smtp_port, timeout=15) as server:
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
            server.login(smtp_user, smtp_pass)
            server.sendmail(sender_email, recip_list, raw_msg)

def send_real_email(subject, body_text, recipients, attachments=None):
    """
    Spedisce una vera mail / PEC via SMTP con intestazioni RFC-5322 complete,
    fallback intelligente SOLO su errori di connessione/TLS (mai su errori di login
    per evitare blocchi IP anti-abuso) e diagnostica chiara con errore reale del server.
    """
    if "pec_config" not in st.session_state:
        return False, "Configurazione PEC/Email non trovata."

    cfg = st.session_state.pec_config
    smtp_server = str(cfg.get("smtp_server", "")).strip()
    smtp_port = int(cfg.get("smtp_port", 465))
    smtp_user = str(cfg.get("smtp_user", "")).strip()
    smtp_pass = str(cfg.get("smtp_password", "")).strip()
    use_ssl = bool(cfg.get("use_ssl", True))
    sender_email = str(cfg.get("pec_invio", smtp_user)).strip() or smtp_user

    if not smtp_server or not smtp_user or not smtp_pass:
        return False, "Credenziali SMTP non complete: inserisci Server, Username e Password nella scheda 'Gestione Account & PEC'."

    if isinstance(recipients, str):
        recip_list = [r.strip() for r in recipients.split(",") if r.strip()]
    else:
        recip_list = [str(r).strip() for r in recipients if str(r).strip()]

    if not recip_list:
        return False, "Nessun destinatario valido specificato."

    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = ", ".join(recip_list)
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    domain_part = sender_email.split("@")[-1] if "@" in sender_email else "bstvideo.it"
    msg["Message-ID"] = make_msgid(domain=domain_part)
    msg.attach(MIMEText(body_text, "plain", "utf-8"))

    if attachments:
        for fname, content in attachments:
            ext = fname.lower().rsplit(".", 1)[-1] if "." in fname else ""
            if ext == "xml":
                subtype = "xml"
            elif ext == "pdf":
                subtype = "pdf"
            elif ext == "docx":
                subtype = "vnd.openxmlformats-officedocument.wordprocessingml.document"
            else:
                subtype = "octet-stream"
            part = MIMEApplication(content, _subtype=subtype, Name=fname)
            part["Content-Disposition"] = f'attachment; filename="{fname}"'
            msg.attach(part)

    raw_msg = msg.as_string()
    strict_ctx = ssl.create_default_context()

    def _format_smtp_error(exc):
        raw_err = str(exc)
        low = raw_err.lower()
        if isinstance(exc, smtplib.SMTPAuthenticationError) or "535" in raw_err:
            if "gmail" in smtp_server.lower():
                hint = "Per Gmail serve obbligatoriamente una 'Password per le app' (16 caratteri) generata nelle impostazioni Sicurezza di Google, NON la password normale."
            elif "pec.aruba" in smtp_server.lower():
                hint = "Aruba PEC ha rifiutato il login: controlla la password della casella PEC oppure se Aruba sta bloccando l'accesso dall'estero (Streamlit Cloud usa server USA). Prova a passare al preset 'Aruba Mail (info@bstvideo.it)' o 'Gmail'."
            else:
                hint = "Username o Password rifiutati dal server SMTP. Controlla anche che 'PEC / Email di Invio' coincida con 'Username'."
            return f"Errore Autenticazione (535): {hint} [Risposta server: {raw_err}]"
        if "554" in raw_err or "bloccato" in low or "abuso" in low or "5.7.1" in raw_err:
            return (
                f"Accesso bloccato dal server ({smtp_server}): l'IP del server cloud (USA) è bloccato temporaneamente da Aruba PEC. "
                f"Soluzione rapida: cambia preset su 'Aruba Mail (info@bstvideo.it)' oppure 'Gmail (Password per le App)'. [Risposta server: {raw_err}]"
            )
        if "550" in raw_err or "553" in raw_err or "sender" in low:
            return f"Mittente o destinatario rifiutato: assicurati che 'Email/PEC di Invio' ({sender_email}) corrisponda allo Username ({smtp_user}). [Risposta server: {raw_err}]"
        return f"Errore SMTP ({smtp_server}:{smtp_port}): {raw_err}"

    # TENTATIVO 1: Connessione principale con certificato SSL verificato
    try:
        _smtp_dispatch(smtp_server, smtp_port, smtp_user, smtp_pass, sender_email, recip_list, raw_msg, use_ssl, strict_ctx)
        mode_lbl = "SSL" if (use_ssl or smtp_port == 465) else "STARTTLS"
        return True, f"Spedita via {mode_lbl} ({smtp_server}:{smtp_port}) a: {', '.join(recip_list)}"
    except (smtplib.SMTPAuthenticationError, smtplib.SMTPRecipientsRefused, smtplib.SMTPSenderRefused, smtplib.SMTPDataError) as auth_err:
        # NON ritentare su un'altra porta: il server ha risposto, ritentare causerebbe blocco IP!
        return False, _format_smtp_error(auth_err)
    except smtplib.SMTPResponseException as resp_err:
        return False, _format_smtp_error(resp_err)
    except ssl.SSLError as ssl_err:
        # Fallback certificato solo se il problema è puramente SSL/TLS
        relaxed_ctx = ssl.create_default_context()
        relaxed_ctx.check_hostname = False
        relaxed_ctx.verify_mode = ssl.CERT_NONE
        try:
            _smtp_dispatch(smtp_server, smtp_port, smtp_user, smtp_pass, sender_email, recip_list, raw_msg, use_ssl, relaxed_ctx)
            return True, f"Spedita via SSL compatibile ({smtp_server}:{smtp_port}) a: {', '.join(recip_list)}"
        except Exception as err2:
            return False, _format_smtp_error(err2)
    except Exception as conn_err:
        # Fallback porta alternativa (465 <-> 587) SOLO in caso di errore di rete/porta
        alt_port = 587 if (use_ssl or smtp_port == 465) else 465
        alt_ssl = (alt_port == 465)
        try:
            _smtp_dispatch(smtp_server, alt_port, smtp_user, smtp_pass, sender_email, recip_list, raw_msg, alt_ssl, strict_ctx)
            return True, f"Spedita via porta alternativa ({smtp_server}:{alt_port}) a: {', '.join(recip_list)}"
        except Exception as err2:
            return False, f"Connessione fallita su {smtp_server}:{smtp_port} ({conn_err}) e su porta {alt_port} ({err2})."

def _log_notification(entry):
    if "notification_logs" not in st.session_state:
        st.session_state.notification_logs = []
    st.session_state.notification_logs.append(entry)

def notify_modification(action_type, details, attachments=None):
    """Invia una notifica email interna a info@bstvideo.it e al consulente del lavoro."""
    timestamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    recipients = ["info@bstvideo.it"]

    if "pec_config" in st.session_state:
        cfg = st.session_state.pec_config
        if cfg.get("email_consulente"):
            for e in str(cfg.get("email_consulente")).split(","):
                e_clean = e.strip()
                if e_clean and e_clean not in recipients:
                    recipients.append(e_clean)

    recip_str = ", ".join(recipients)
    subject = f"BSTvideo Intermittenti: {action_type}"
    body = (
        f"Notifica Automatica BSTvideo\n\n"
        f"Operazione: {action_type}\n"
        f"Dettagli: {details}\n"
        f"Utente: {st.session_state.get('username', 'N/D')}\n"
        f"Data e Ora: {timestamp}\n\n"
        f"Email generata automaticamente dall'app BSTvideo Intermittenti."
    )

    ok_mail, msg_mail = send_real_email(subject, body, recipients, attachments)
    log_msg = f"[{timestamp}] {action_type} - {details} -> {recip_str} | Esito: {'SPEDITA' if ok_mail else 'NON SPEDITA: ' + msg_mail}"
    _log_notification(log_msg)

    if ok_mail:
        st.toast(f"✅ Email inviata a: {recip_str}", icon="📧")
    else:
        st.toast(f"ℹ️ Salvato (email non inviata: controlla log PEC)", icon="ℹ️")

    return ok_mail, msg_mail

def send_official_pec_communication(items_list, pdf_bytes, doc_bytes, xml_bytes, annullamento=False):
    """
    Invia la comunicazione ufficiale conforme al modulo UNI-Intermittente del Ministero del Lavoro:
    1) Alla casella Ministeriale (intermittenti@pec.lavoro.gov.it):
       - Oggetto e corpo identici al pulsante 'Genera XML e invia via email' del PDF ufficiale
       - UN SOLO allegato .xml (tracciato ufficiale ML-15-01, ZERO dati interni/paga)
    2) In copia a info@bstvideo.it e al Consulente del Lavoro:
       - Riepilogo leggibile + PDF + XML ufficiale (+ DOCX)
    """
    timestamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    ts_file = datetime.now().strftime("%Y%m%d_%H%M%S")
    cfg = st.session_state.get("pec_config", {})
    pec_ministero = str(cfg.get("pec_ricezione", "intermittenti@pec.lavoro.gov.it")).strip()
    invia_a_ministero = bool(cfg.get("invia_a_ministero", True))

    n_items = len(items_list)
    xml_name = f"UNI_Intermittenti_{ts_file}.xml"
    pdf_name = f"Comunicazione_Obbligatoria_Intermittenti_{ts_file}.pdf"
    doc_name = f"Comunicazione_Obbligatoria_Intermittenti_{ts_file}.docx"

    righe_riepilogo = []
    ids_list = []
    for it in items_list:
        w = it["worker"]
        c = it["call"]
        ids_list.append(str(c.get("ID_chiamata", "")))
        righe_riepilogo.append(
            f"- {w.get('Nome', '')} {w.get('Cognome', '')} (CF: {w.get('CF', 'N/D')}) | "
            f"Dal {c.get('Data inizio', '')} al {c.get('Data Fine', '')} | ID interno: {c.get('ID_chiamata', '')}"
        )
    riepilogo_txt = "\n".join(righe_riepilogo)
    tipo_op = "ANNULLAMENTO" if annullamento else "CHIAMATA"

    results = []
    all_ok = True

    # 1. Invio Ufficiale al Ministero: ESATTAMENTE 1 allegato .xml, oggetto/corpo ufficiali
    if invia_a_ministero and pec_ministero:
        ok_min, msg_min = send_real_email(
            "Invio telematico Modulo Intermittenti",
            "Invio telematico Modulo Intermittenti",
            [pec_ministero],
            attachments=[(xml_name, xml_bytes)]
        )
        _log_notification(f"[{timestamp}] INVIO UFFICIALE XML MINISTERO ({tipo_op}: {', '.join(ids_list)}) -> {pec_ministero} | {'SPEDITA' if ok_min else 'ERRORE: ' + msg_min}")
        results.append(f"Ministero XML ({pec_ministero}): {'✅ Spedita' if ok_min else '❌ ' + msg_min}")
        if not ok_min:
            all_ok = False

    # 2. Invio Copia a info@bstvideo.it + Consulente del Lavoro (PDF + XML + DOCX)
    ok_int, msg_int = notify_modification(
        f"Invio Comunicazione Obbligatoria {tipo_op} ({n_items} pratiche)",
        f"Tipo: {tipo_op}\nInviata al Ministero: {'Sì (' + pec_ministero + ')' if (invia_a_ministero and pec_ministero) else 'No (solo copia interna)'}\n\nPratiche:\n{riepilogo_txt}",
        attachments=[(pdf_name, pdf_bytes), (xml_name, xml_bytes), (doc_name, doc_bytes)]
    )
    results.append(f"Copia Azienda/Consulente: {'✅ Spedita' if ok_int else '❌ ' + msg_int}")
    if not ok_int:
        all_ok = False

    return all_ok, " | ".join(results)

# ==========================================
# AUTENTICAZIONE E RUOLI
# ==========================================
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if "username" not in st.session_state:
    st.session_state.username = None

if "user_role" not in st.session_state:
    st.session_state.user_role = "operator"

def _has_custom_secret_users():
    try:
        return "users" in st.secrets and len(st.secrets["users"]) > 0
    except Exception:
        return False

def check_credentials(username, password):
    u_low = str(username).strip().lower()
    p_str = str(password).strip()

    # 1. Verifica da Streamlit Secrets [users]
    try:
        if "users" in st.secrets:
            for k, v in st.secrets["users"].items():
                if str(k).strip().lower() == u_low and str(v) == p_str:
                    role = "admin" if u_low in ["admin", "proprietario", "titolare", "simone"] else "operator"
                    return True, role
    except Exception:
        pass

    # 2. Verifica da foglio Google Sheets 'Utenti' (se connesso)
    try:
        sheet_users = load_users_from_sheets()
        if u_low in sheet_users:
            correct_pass, role = sheet_users[u_low]
            if p_str == correct_pass:
                return True, role
    except Exception:
        pass

    # 3. Fallback utenti predefiniti (solo se non sovrascritti da Secrets per lo stesso username)
    users_dict = st.session_state.custom_users
    if u_low in users_dict:
        # Se lo username è definito nei Secrets, non accettare la vecchia password demo
        secret_defined = False
        try:
            if "users" in st.secrets:
                secret_defined = any(str(k).strip().lower() == u_low for k in st.secrets["users"].keys())
        except Exception:
            pass
        if not secret_defined:
            correct_pass, role = users_dict[u_low]
            if p_str == correct_pass:
                return True, role

    return False, None

def login_form():
    st.markdown('<div class="login-container">', unsafe_allow_html=True)
    st.markdown("## 🎬 BSTvideo Intermittenti")
    st.markdown("### Accesso al Sistema")
    
    with st.form("form_login"):
        user_in = st.text_input("Username").strip()
        pass_in = st.text_input("Password", type="password").strip()
        submit_btn = st.form_submit_button("🔑 Accedi", type="primary", use_container_width=True)
        
        if submit_btn:
            ok, role = check_credentials(user_in, pass_in)
            if ok:
                st.session_state.authenticated = True
                st.session_state.username = user_in
                st.session_state.user_role = role
                st.toast(f"Benvenuto {user_in}! Ruolo: {role.upper()}", icon="🎉")
                time.sleep(0.5)
                st.rerun()
            else:
                st.error("Credenziali non valide. Riprova.")
                
    if not _has_custom_secret_users():
        st.caption("💡 Login predefiniti: **admin** / `bstadmin123` oppure **operatore** / `bstvideo123`")
    st.markdown('</div>', unsafe_allow_html=True)

# ==========================================
# GOOGLE SHEETS & GSPREAD (AUTO-SETUP)
# ==========================================
ANAGRAFICA_COLS = ["Nome", "Cognome", "CF"]
CHIAMATE_COLS = ["ID_chiamata", "Tecnico", "Data inizio", "Data Fine", "stato invio", "Paga Netta"]
UTENTI_COLS = ["Username", "Password", "Ruolo"]

def get_default_sheet_target():
    try:
        if "spreadsheet_url" in st.secrets and str(st.secrets["spreadsheet_url"]).strip():
            return str(st.secrets["spreadsheet_url"]).strip()
        if "spreadsheet_name" in st.secrets and str(st.secrets["spreadsheet_name"]).strip():
            return str(st.secrets["spreadsheet_name"]).strip()
    except Exception:
        pass
    return "BSTvideo_Intermittenti"

def get_gspread_client():
    if not HAS_GSPREAD:
        return None
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    try:
        if "gcp_service_account" in st.secrets:
            creds = Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=scopes)
            return gspread.authorize(creds)
    except Exception:
        pass
    if os.path.exists("service_account.json"):
        try:
            creds = Credentials.from_service_account_file("service_account.json", scopes=scopes)
            return gspread.authorize(creds)
        except Exception:
            pass
    return None

def _open_spreadsheet(client, sheet_target):
    """Apre il foglio Google tramite URL completo, ID oppure Nome."""
    target = str(sheet_target or "").strip()
    if not target:
        target = get_default_sheet_target()
    if target.startswith("http://") or target.startswith("https://"):
        return client.open_by_url(target)
    if len(target) >= 30 and " " not in target and "/" not in target:
        try:
            return client.open_by_key(target)
        except Exception:
            pass
    return client.open(target)

def _get_or_create_worksheet(spreadsheet, title, headers):
    """Restituisce il foglio o lo crea automaticamente con le intestazioni richieste."""
    try:
        ws = spreadsheet.worksheet(title)
    except Exception:
        ws = spreadsheet.add_worksheet(title=title, rows=500, cols=max(len(headers), 6))
        ws.append_row(headers)
        return ws
    existing_headers = ws.row_values(1)
    if not existing_headers:
        ws.append_row(headers)
    else:
        # Aggiunge eventuali colonne mancanti (es. 'Paga Netta') in coda senza cancellare i dati
        missing = [h for h in headers if h not in existing_headers]
        if missing:
            start_col = len(existing_headers) + 1
            for offset, col_name in enumerate(missing):
                ws.update_cell(1, start_col + offset, col_name)
    return ws

def _safe_float(val):
    try:
        s = str(val).replace("€", "").replace(" ", "").replace(",", ".").strip()
        return float(s) if s else 0.0
    except Exception:
        return 0.0

def load_users_from_sheets(sheet_target=None):
    """Carica eventuali account operatori dal foglio 'Utenti' di Google Sheets."""
    client = get_gspread_client()
    if client is None:
        return {}
    try:
        spreadsheet = _open_spreadsheet(client, sheet_target or get_default_sheet_target())
        ws = _get_or_create_worksheet(spreadsheet, "Utenti", UTENTI_COLS)
        records = ws.get_all_records()
        users = {}
        for r in records:
            u = str(r.get("Username", "")).strip().lower()
            p = str(r.get("Password", "")).strip()
            role = str(r.get("Ruolo", "operator")).strip().lower() or "operator"
            if u and p:
                users[u] = (p, role)
        return users
    except Exception:
        return {}

def save_user_to_sheets(username, password, role, sheet_target=None):
    """Salva o aggiorna un account utente nel foglio 'Utenti' di Google Sheets."""
    u_low = str(username).strip().lower()
    st.session_state.custom_users[u_low] = (str(password).strip(), str(role).strip().lower())
    client = get_gspread_client()
    if client is None:
        return True, "Utente salvato in modalità Demo"
    try:
        spreadsheet = _open_spreadsheet(client, sheet_target or get_default_sheet_target())
        ws = _get_or_create_worksheet(spreadsheet, "Utenti", UTENTI_COLS)
        records = ws.get_all_records()
        for i, r in enumerate(records, start=2):
            if str(r.get("Username", "")).strip().lower() == u_low:
                ws.update_cell(i, 2, str(password).strip())
                ws.update_cell(i, 3, str(role).strip().lower())
                return True, "Utente aggiornato su Google Sheets!"
        ws.append_row([u_low, str(password).strip(), str(role).strip().lower()])
        return True, "Utente salvato su Google Sheets!"
    except Exception as e:
        return False, f"Errore salvataggio utente su Google Sheets: {str(e)}"

def load_data_from_sheets(sheet_name="BSTvideo_Intermittenti"):
    client = get_gspread_client()
    if client is None:
        return None, None, "Credenziali Google Sheets non configurate (Modalità Demo)"
    try:
        spreadsheet = _open_spreadsheet(client, sheet_name)
        sheet1 = _get_or_create_worksheet(spreadsheet, "Foglio1", ANAGRAFICA_COLS)
        raw_ana = sheet1.get_all_records()
        anagrafica_df = pd.DataFrame(raw_ana) if raw_ana else pd.DataFrame(columns=ANAGRAFICA_COLS)
        for c in ANAGRAFICA_COLS:
            if c not in anagrafica_df.columns:
                anagrafica_df[c] = ""

        sheet2 = _get_or_create_worksheet(spreadsheet, "Foglio2", CHIAMATE_COLS)
        raw_ch = sheet2.get_all_records()
        chiamate_df = pd.DataFrame(raw_ch) if raw_ch else pd.DataFrame(columns=CHIAMATE_COLS)
        for c in CHIAMATE_COLS:
            if c not in chiamate_df.columns:
                chiamate_df[c] = 0.0 if c == "Paga Netta" else ""
        chiamate_df["Paga Netta"] = chiamate_df["Paga Netta"].apply(_safe_float)
        return anagrafica_df, chiamate_df, None
    except Exception as e:
        return None, None, f"Errore Google Sheets: {str(e)}"

def update_pay_amount(id_chiamata, new_pay, sheet_name="BSTvideo_Intermittenti"):
    """Aggiorna il compenso netto per una specifica chiamata."""
    client = get_gspread_client()
    if client is None:
        df = st.session_state.mock_chiamate
        df.loc[df["ID_chiamata"] == id_chiamata, "Paga Netta"] = float(new_pay)
        st.session_state.mock_chiamate = df
        notify_modification("Aggiornamento Paga Netta", f"ID {id_chiamata} -> € {new_pay:.2f}")
        return True, "Paga aggiornata!"
    try:
        spreadsheet = _open_spreadsheet(client, sheet_name)
        sheet2 = _get_or_create_worksheet(spreadsheet, "Foglio2", CHIAMATE_COLS)
        headers = sheet2.row_values(1)
        col_idx = headers.index("Paga Netta") + 1
        records = sheet2.get_all_records()
        for i, row in enumerate(records, start=2):
            if str(row.get("ID_chiamata")) == str(id_chiamata):
                sheet2.update_cell(i, col_idx, float(new_pay))
                notify_modification("Aggiornamento Paga Netta Cloud", f"ID {id_chiamata} -> € {new_pay:.2f}")
                return True, "Paga aggiornata su Google Sheets!"
        return False, "ID non trovato"
    except Exception as e:
        return False, f"Errore: {str(e)}"

def update_multiple_calls_status(id_chiamate_list, new_status="Inviato", sheet_name="BSTvideo_Intermittenti", send_notify=False):
    client = get_gspread_client()
    if client is None:
        df = st.session_state.mock_chiamate
        df.loc[df["ID_chiamata"].isin(id_chiamate_list), "stato invio"] = new_status
        st.session_state.mock_chiamate = df
        if send_notify:
            notify_modification("Aggiornamento Stato Pratiche", f"Pratiche -> {new_status}: {', '.join(id_chiamate_list)}")
        return True, "Stati aggiornati in modalità Demo"
    try:
        spreadsheet = _open_spreadsheet(client, sheet_name)
        sheet2 = _get_or_create_worksheet(spreadsheet, "Foglio2", CHIAMATE_COLS)
        headers = sheet2.row_values(1)
        col_idx = headers.index("stato invio") + 1
        records = sheet2.get_all_records()
        for i, row in enumerate(records, start=2):
            if str(row.get("ID_chiamata")) in [str(x) for x in id_chiamate_list]:
                sheet2.update_cell(i, col_idx, new_status)
        if send_notify:
            notify_modification("Aggiornamento Stato Pratiche Cloud", f"Pratiche -> {new_status}: {', '.join(id_chiamate_list)}")
        return True, f"Google Sheets aggiornato per {len(id_chiamate_list)} pratiche!"
    except Exception as e:
        return False, f"Errore: {str(e)}"

def add_new_call_to_sheets(call_data, sheet_name="BSTvideo_Intermittenti"):
    client = get_gspread_client()
    notify_modification("Nuova Assunzione Registrata", f"Tecnico {call_data.get('Tecnico')} per il {call_data.get('Data inizio')}")
    if client is None:
        new_row = pd.DataFrame([call_data])
        st.session_state.mock_chiamate = pd.concat([st.session_state.mock_chiamate, new_row], ignore_index=True)
        return True, "Chiamata registrata in modalità Demo"
    try:
        spreadsheet = _open_spreadsheet(client, sheet_name)
        sheet2 = _get_or_create_worksheet(spreadsheet, "Foglio2", CHIAMATE_COLS)
        headers = sheet2.row_values(1)
        row_vals = [call_data.get(col, "") for col in headers]
        sheet2.append_row(row_vals)
        return True, "Chiamata salvata su Google Sheets!"
    except Exception as e:
        return False, f"Errore aggiunta chiamata: {str(e)}"

def add_technician_to_sheets(tech_data, sheet_name="BSTvideo_Intermittenti"):
    client = get_gspread_client()
    notify_modification("Nuovo Tecnico in Anagrafica", f"{tech_data.get('Nome')} {tech_data.get('Cognome')} (CF: {tech_data.get('CF')})")
    if client is None:
        new_row = pd.DataFrame([tech_data])
        st.session_state.mock_anagrafica = pd.concat([st.session_state.mock_anagrafica, new_row], ignore_index=True)
        return True, "Tecnico aggiunto in modalità Demo"
    try:
        spreadsheet = _open_spreadsheet(client, sheet_name)
        sheet1 = _get_or_create_worksheet(spreadsheet, "Foglio1", ANAGRAFICA_COLS)
        headers = sheet1.row_values(1)
        row_vals = [tech_data.get(col, "") for col in headers]
        sheet1.append_row(row_vals)
        return True, "Tecnico salvato su Google Sheets!"
    except Exception as e:
        return False, f"Errore aggiunta tecnico: {str(e)}"

if not st.session_state.authenticated:
    login_form()
    st.stop()

# ==========================================
# GENERAZIONE DOCUMENTI MULTIPLI (PDF & WORD)
# ==========================================
def _create_builtin_word_template(filepath):
    """Crea il modello Word ufficiale 1:1 direttamente da app.py (autonomo anche su Streamlit Cloud)."""
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.6)
        section.right_margin = Inches(0.6)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_p.add_run("Comunicazione Obbligatoria\nIntermittenti")
    title_run.font.name = "Arial"
    title_run.font.size = Pt(18)
    title_run.font.bold = True
    title_run.font.underline = True
    title_run.font.color.rgb = RGBColor(0, 0, 0)
    doc.add_paragraph()

    def add_blue_banner(text):
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        cell = tbl.cell(0, 0)
        cell.width = Inches(7.0)
        shading = parse_xml(r'<w:shd {} w:fill="90C8FF"/>'.format(nsdecls("w")))
        cell._tc.get_or_add_tcPr().append(shading)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.font.name = "Arial"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0, 0, 0)
        doc.add_paragraph()

    add_blue_banner("Datore di Lavoro")
    employer_tbl = doc.add_table(rows=1, cols=4)
    employer_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    employer_tbl.autofit = False
    row_emp = employer_tbl.rows[0]
    row_emp.cells[0].width = Inches(1.5)
    row_emp.cells[0].paragraphs[0].add_run("codice fiscale *").font.name = "Arial"
    row_emp.cells[1].width = Inches(2.0)
    r2 = row_emp.cells[1].paragraphs[0].add_run("{{CODICE_FISCALE_DATORE}}")
    r2.font.name = "Arial"
    r2.font.bold = True
    row_emp.cells[2].width = Inches(1.0)
    row_emp.cells[2].paragraphs[0].add_run("e-mail *").font.name = "Arial"
    row_emp.cells[3].width = Inches(2.5)
    r4 = row_emp.cells[3].paragraphs[0].add_run("{{EMAIL_DATORE}}")
    r4.font.name = "Arial"
    r4.font.bold = True
    doc.add_paragraph()

    add_blue_banner("Elenco lavoratori - prestazioni lavorative")
    list_tbl = doc.add_table(rows=11, cols=4)
    list_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    list_tbl.autofit = False
    headers = [
        ("Codice Fiscale lavoratore", Inches(2.3)),
        ("Codice comunicazione", Inches(1.7)),
        ("Data inizio", Inches(1.5)),
        ("Data fine", Inches(1.5)),
    ]
    for idx, (title, width) in enumerate(headers):
        cell = list_tbl.rows[0].cells[idx]
        cell.width = width
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(title)
        r.font.name = "Arial"
        r.font.size = Pt(10)
        r.font.bold = True

    for row_i in range(1, 11):
        row_data = list_tbl.rows[row_i]
        row_data.cells[0].paragraphs[0].add_run("{{" + f"CF_{row_i}" + "}}").font.name = "Arial"
        row_data.cells[1].paragraphs[0].add_run("{{" + f"ID_CHIAMATA_{row_i}" + "}}").font.name = "Arial"
        row_data.cells[2].paragraphs[0].add_run("{{" + f"DATA_INIZIO_{row_i}" + "}}").font.name = "Arial"
        row_data.cells[3].paragraphs[0].add_run("{{" + f"DATA_FINE_{row_i}" + "}}").font.name = "Arial"
        for c_idx in range(4):
            row_data.cells[c_idx].width = headers[c_idx][1]

    doc.add_paragraph()
    ann_p = doc.add_paragraph()
    r_ann_b = ann_p.add_run("Annullamento  ")
    r_ann_b.font.name = "Arial"
    r_ann_b.font.bold = True
    ann_p.add_run("☐  Selezionare la casella per effettuare l'ANNULLAMENTO delle prestazioni sopraindicate.").font.name = "Arial"
    doc.add_paragraph()
    doc.add_paragraph().add_run("I campi contrassegnati con * sono obbligatori.").font.name = "Arial"
    doc.save(filepath)

def ensure_template_exists():
    if not os.path.exists("Comunicazione Obbligatoria.docx"):
        try:
            from template_generator import create_default_template
            create_default_template("Comunicazione Obbligatoria.docx")
        except ImportError:
            _create_builtin_word_template("Comunicazione Obbligatoria.docx")

def get_employer_info():
    cf_datore = "BNCSMN75L11D612O"
    email_datore = "info@bstvideo.it"
    try:
        if "codice_fiscale_datore" in st.secrets:
            cf_datore = st.secrets["codice_fiscale_datore"]
        if "email_datore" in st.secrets:
            email_datore = st.secrets["email_datore"]
    except Exception:
        pass
    return cf_datore, email_datore

def _normalize_date_it(val):
    """Normalizza una data in formato GG/MM/AAAA richiesto dal modulo UNI-Intermittente."""
    s = str(val or "").strip().split(" ")[0]
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return s

def generate_official_ministerial_xml(items_list, annullamento=False):
    """
    Genera il file XML UTF-8 identico 1:1 a quello esportato dal pulsante
    'Genera XML e invia via email' del modulo ufficiale UNI_Intermittenti (ML-15-01).
    """
    cf_datore, email_datore = get_employer_info()
    ann_val = "1" if annullamento else "0"

    parts = [
        '<?xml version="1.0" encoding="UTF-8"?>\n',
        "<moduloIntermittenti><Campi>",
        f"<CFdatorelavoro>{xml_escape(str(cf_datore).strip().upper())}</CFdatorelavoro>",
        "<BCbarcodeModello01>ML-15-01</BCbarcodeModello01>",
        "<BCbarcodeModello01>ML-15-01</BCbarcodeModello01>",
        f"<EMmail>{xml_escape(str(email_datore).strip())}</EMmail>",
        f"<ANannullamento>{ann_val}</ANannullamento>",
    ]

    for i in range(1, 11):
        if i <= len(items_list):
            item = items_list[i - 1]
            w_info = item["worker"]
            c_info = item["call"]
            cf_lav = xml_escape(str(w_info.get("CF", "")).strip().upper())
            cod_com = xml_escape(str(c_info.get("Codice_UNILAV", "")).strip())
            dt_ini = xml_escape(_normalize_date_it(c_info.get("Data inizio", "")))
            dt_fin = xml_escape(_normalize_date_it(c_info.get("Data Fine", "")))
            parts.append(f"<CFlavoratore{i}>{cf_lav}</CFlavoratore{i}>")
            parts.append(f"<CCcodcomunicazione{i}>{cod_com}</CCcodcomunicazione{i}>" if cod_com else f"<CCcodcomunicazione{i}/>")
            parts.append(f"<DTdatainizio{i}>{dt_ini}</DTdatainizio{i}>")
            parts.append(f"<DTdatafine{i}>{dt_fin}</DTdatafine{i}>")
        else:
            parts.append(f"<CFlavoratore{i}/>")
            parts.append(f"<CCcodcomunicazione{i}/>")
            parts.append(f"<DTdatainizio{i}/>")
            parts.append(f"<DTdatafine{i}/>")

    parts.append("</Campi></moduloIntermittenti>")
    return "".join(parts).encode("utf-8")

def generate_multi_word_communication(items_list):
    ensure_template_exists()
    doc = Document("Comunicazione Obbligatoria.docx")
    cf_datore, email_datore = get_employer_info()
    
    replacements = {
        "{{CODICE_FISCALE_DATORE}}": cf_datore,
        "{{EMAIL_DATORE}}": email_datore,
    }
    
    for i in range(1, 11):
        cf_key = "{{" + f"CF_{i}" + "}}"
        id_key = "{{" + f"ID_CHIAMATA_{i}" + "}}"
        di_key = "{{" + f"DATA_INIZIO_{i}" + "}}"
        df_key = "{{" + f"DATA_FINE_{i}" + "}}"
        
        if i <= len(items_list):
            item = items_list[i - 1]
            w_info = item["worker"]
            c_info = item["call"]
            replacements[cf_key] = str(w_info.get("CF", "")).strip().upper()
            replacements[id_key] = str(c_info.get("Codice_UNILAV", "")).strip()
            replacements[di_key] = _normalize_date_it(c_info.get("Data inizio", ""))
            replacements[df_key] = _normalize_date_it(c_info.get("Data Fine", ""))
        else:
            replacements[cf_key] = ""
            replacements[id_key] = ""
            replacements[di_key] = ""
            replacements[df_key] = ""

    for p in doc.paragraphs:
        for key, val in replacements.items():
            if key in p.text:
                p.text = p.text.replace(key, str(val))
                
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for key, val in replacements.items():
                        if key in p.text:
                            p.text = p.text.replace(key, str(val))
                            
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

def generate_multi_pdf_communication(items_list, annullamento=False):
    pdf = FPDF()
    pdf.add_page()
    cf_datore, email_datore = get_employer_info()
    
    pdf.set_font("Helvetica", "BU", 16)
    pdf.set_text_color(0, 0, 0)
    pdf.cell(0, 8, "Comunicazione Obbligatoria", ln=True, align="C")
    pdf.cell(0, 8, "Intermittenti", ln=True, align="C")
    pdf.ln(6)
    
    def draw_blue_banner(text):
        pdf.set_fill_color(144, 200, 255)
        pdf.set_font("Helvetica", "B", 12)
        pdf.cell(0, 9, f"  {text}", border=0, fill=True, align="C", ln=True)
        pdf.ln(3)

    draw_blue_banner("Datore di Lavoro")
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(32, 8, "codice fiscale *", ln=False)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(55, 8, f"  {cf_datore}", border=1, ln=False)
    pdf.cell(10, 8, "", ln=False)
    pdf.set_font("Helvetica", "", 10)
    pdf.cell(18, 8, "e-mail *", ln=False)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(75, 8, f"  {email_datore}", border=1, ln=True)
    pdf.ln(8)
    
    draw_blue_banner("Elenco lavoratori - prestazioni lavorative")
    col_w = [55, 45, 45, 45]
    headers = ["Codice Fiscale lavoratore", "Codice comunicazione", "Data inizio", "Data fine"]
    
    pdf.set_font("Helvetica", "B", 9)
    for idx, text in enumerate(headers):
        pdf.cell(col_w[idx], 8, text, border=1, align="C")
    pdf.ln()
    
    pdf.set_font("Helvetica", "", 9.5)
    for i in range(10):
        if i < len(items_list):
            item = items_list[i]
            w_info = item["worker"]
            c_info = item["call"]
            pdf.cell(col_w[0], 7.5, f"  {str(w_info.get('CF', '')).strip().upper()}", border=1)
            pdf.cell(col_w[1], 7.5, f"  {str(c_info.get('Codice_UNILAV', '')).strip()}", border=1)
            pdf.cell(col_w[2], 7.5, f"  {_normalize_date_it(c_info.get('Data inizio', ''))}", border=1, align="C")
            pdf.cell(col_w[3], 7.5, f"  {_normalize_date_it(c_info.get('Data Fine', ''))}", border=1, align="C")
        else:
            for c_idx in range(4):
                pdf.cell(col_w[c_idx], 7, "", border=1)
        pdf.ln()
        
    pdf.ln(6)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(32, 6, "Annullamento ", ln=False)
    pdf.set_font("Helvetica", "", 9.5)
    ann_box = "[X]" if annullamento else "[  ]"
    pdf.cell(0, 6, f"{ann_box}  Selezionare la casella per effettuare l'ANNULLAMENTO delle prestazioni sopraindicate.", ln=True)
    pdf.ln(4)
    
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 6, "I campi contrassegnati con * sono obbligatori.", ln=True)
    
    buffer = io.BytesIO()
    pdf.output(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# ==========================================
# INTERFACCIA STREAMLIT MAIN
# ==========================================

# Header Hero
st.markdown("""
<div class="hero-header">
    <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;">
        <div>
            <h1 class="hero-title">🎬 BSTvideo — Comunicazioni Intermittenti</h1>
            <p class="hero-subtitle">Gestione assunzioni, account operatori, avvisi paghe e notifiche</p>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)

# Sidebar
with st.sidebar:
    st.subheader(f"👤 Utente: {st.session_state.username}")
    role_badge = "🔴 ADMIN (Titolare)" if st.session_state.user_role == "admin" else "🔵 OPERATORE"
    st.markdown(f"**Ruolo**: {role_badge}")
    
    if st.button("🚪 Disconnetti (Logout)", use_container_width=True):
        st.session_state.authenticated = False
        st.session_state.username = None
        st.session_state.user_role = "operator"
        st.rerun()

    st.divider()
    st.subheader("⚙️ Connessione Cloud")
    sheet_name_input = st.text_input("Google Sheet (URL, ID o Nome)", value=get_default_sheet_target())
    
    if st.button("🔄 Sincronizza Ora", type="secondary"):
        st.toast("Dati aggiornati!", icon="✨")
        st.rerun()

    anagrafica_df, chiamate_df, err_msg = load_data_from_sheets(sheet_name_input)
    
    if err_msg or anagrafica_df is None:
        st.info("💡 **Modalità Demo Attiva**")
        if err_msg and "non configurate" not in err_msg:
            st.warning(f"⚠️ {err_msg}")
        anagrafica_df = st.session_state.mock_anagrafica
        chiamate_df = st.session_state.mock_chiamate
    else:
        st.success("🟢 **Connesso a Google Sheets**")

    st.divider()
    st.caption("📱 BSTvideo Intermittenti App v5.0 (XML + Cloud)")

# ==========================================
# AVVISO ADMIN: ASSUNZIONI SENZA PAGA NETTA
# ==========================================
missing_pay_calls = pd.DataFrame()
if not chiamate_df.empty and "Paga Netta" in chiamate_df.columns:
    missing_pay_calls = chiamate_df[chiamate_df["Paga Netta"].apply(_safe_float) <= 0.0]

if st.session_state.user_role == "admin" and not missing_pay_calls.empty:
    st.markdown(f"""
    <div class="warning-banner">
        <div class="warning-title">⚠️ ATTENZIONE AMMINISTRATORE: Assunzioni da completare!</div>
        <div>Ci sono <b>{len(missing_pay_calls)} assunzioni</b> registrate dagli operatori senza la paga netta impostata. Inserisci i compensi qui sotto per completare la pratica.</div>
    </div>
    """, unsafe_allow_html=True)
    
    with st.expander("✏️ INSERISCI PAGHE MANCANTI ORA", expanded=True):
        for idx, r in missing_pay_calls.iterrows():
            cid = str(r.get("ID_chiamata"))
            tec = str(r.get("Tecnico"))
            dt = str(r.get("Data inizio"))
            
            c1, c2, c3 = st.columns([3, 2, 1])
            with c1:
                st.write(f"📌 **{cid}** — {tec} (Giorno: {dt})")
            with c2:
                new_p = st.number_input(f"Paga Netta (€) per {cid}", value=150.0, step=10.0, key=f"inp_pay_{cid}")
            with c3:
                if st.button("💾 Salva", key=f"save_pay_{cid}", type="primary"):
                    ok, msg = update_pay_amount(cid, new_p, sheet_name_input)
                    if ok:
                        st.toast(f"Paga impostata a € {new_p:.2f} per {cid}!")
                        time.sleep(0.4)
                        st.rerun()
                    else:
                        st.error(msg)
        st.divider()

# Metriche
n_tot = len(chiamate_df)
n_da_inviare = len(chiamate_df[chiamate_df["stato invio"].astype(str).str.lower() == "da inviare"])
n_inviati = len(chiamate_df[chiamate_df["stato invio"].astype(str).str.lower() == "inviato"])
tot_paga_netta = chiamate_df["Paga Netta"].astype(float).sum() if "Paga Netta" in chiamate_df.columns else 0.0

if st.session_state.user_role == "admin":
    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown(f'<div class="metric-card"><div class="metric-value">{n_tot}</div><div class="metric-label">Totale Chiamate</div></div>', unsafe_allow_html=True)
    with m2:
        st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: #B45309;">{n_da_inviare}</div><div class="metric-label">Da Inviare</div></div>', unsafe_allow_html=True)
    with m3:
        st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: #047857;">{n_inviati}</div><div class="metric-label">Inviati PEC</div></div>', unsafe_allow_html=True)
    with m4:
        st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: #0D9488;">€ {tot_paga_netta:.2f}</div><div class="metric-label">Totale Netti (Admin)</div></div>', unsafe_allow_html=True)
else:
    m1, m2, m3 = st.columns(3)
    with m1:
        st.markdown(f'<div class="metric-card"><div class="metric-value">{n_tot}</div><div class="metric-label">Totale Chiamate</div></div>', unsafe_allow_html=True)
    with m2:
        st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: #B45309;">{n_da_inviare}</div><div class="metric-label">Da Inviare</div></div>', unsafe_allow_html=True)
    with m3:
        st.markdown(f'<div class="metric-card"><div class="metric-value" style="color: #047857;">{n_inviati}</div><div class="metric-label">Inviati PEC</div></div>', unsafe_allow_html=True)

st.write("")

# Tab
tab_titles = ["📋 Registro & Assunzioni Multiple", "⚡ Assunzione Rapida", "👥 Anagrafica Tecnici"]
if st.session_state.user_role == "admin":
    tab_titles.append("📊 Report & Totali Mensili (Admin)")
    tab_titles.append("⚙️ Gestione Account & PEC (Admin)")

tabs = st.tabs(tab_titles)
tab_chiamate = tabs[0]
tab_nuova = tabs[1]
tab_anagrafica = tabs[2]
tab_report = tabs[3] if st.session_state.user_role == "admin" else None
tab_settings = tabs[4] if st.session_state.user_role == "admin" else None

# ------------------------------------------
# TAB 1: REGISTRO & ASSUNZIONI MULTIPLE
# ------------------------------------------
with tab_chiamate:
    st.subheader("📋 Registro Chiamate & Generazione PDF Multiplo")
    
    col_f1, col_f2 = st.columns([2, 1])
    with col_f1:
        filtro_stato = st.selectbox("Filtra per stato invio:", options=["da inviare", "Inviato", "Tutti"], index=0)
        
    df_filtered = chiamate_df.copy()
    if filtro_stato != "Tutti":
        df_filtered = df_filtered[df_filtered["stato invio"].astype(str).str.lower() == filtro_stato.lower()]
        
    if df_filtered.empty:
        st.info(f"Nessuna chiamata trovata con stato '{filtro_stato}'.")
    else:
        st.markdown("#### 📑 Seleziona le chiamate da raggruppare nello STESSO PDF (max 10):")
        
        selected_ids = []
        if st.checkbox("✅ Seleziona tutte quelle visibili", value=False):
            selected_ids = list(df_filtered["ID_chiamata"].astype(str).unique())[:10]

        calls_data_map = {}
        for idx, row in df_filtered.iterrows():
            id_chiamata = str(row.get("ID_chiamata", f"CHM-{idx}"))
            tecnico = str(row.get("Tecnico", "N/D"))
            data_inizio = str(row.get("Data inizio", "N/D"))
            data_fine = str(row.get("Data Fine", "N/D"))
            stato = str(row.get("stato invio", "da inviare"))
            paga_n = float(row.get("Paga Netta", 0.0))
            
            worker_info = {"Nome": tecnico, "Cognome": "", "CF": "N/D"}
            if not anagrafica_df.empty:
                match = anagrafica_df[(anagrafica_df["Nome"] + " " + anagrafica_df["Cognome"]).str.lower() == tecnico.lower()]
                if match.empty:
                    match = anagrafica_df[(anagrafica_df["Cognome"] + " " + anagrafica_df["Nome"]).str.lower() == tecnico.lower()]
                if match.empty and "Nome" in anagrafica_df.columns:
                    match = anagrafica_df[anagrafica_df["Nome"].str.lower() == tecnico.lower()]
                    
                if not match.empty:
                    w_row = match.iloc[0]
                    worker_info = {
                        "Nome": str(w_row.get("Nome", "")),
                        "Cognome": str(w_row.get("Cognome", "")),
                        "CF": str(w_row.get("CF", "N/D"))
                    }

            calls_data_map[id_chiamata] = {
                "worker": worker_info,
                "call": {"ID_chiamata": id_chiamata, "Data inizio": data_inizio, "Data Fine": data_fine},
                "stato": stato,
                "paga": paga_n
            }

            badge_class = "badge-sent" if stato.lower() == "inviato" else "badge-pending"
            
            pay_str = ""
            if st.session_state.user_role == "admin":
                if paga_n > 0:
                    pay_str = f" | 💶 € {paga_n:.2f}"
                else:
                    pay_str = " | ⚠️ Paga Mancante"

            is_checked = id_chiamata in selected_ids
            chk = st.checkbox(
                f"📌 **{id_chiamata}** — 👤 {worker_info.get('Nome')} {worker_info.get('Cognome')} ({worker_info.get('CF')}) | 📅 {data_inizio} | Stato: [{stato}]{pay_str}",
                value=is_checked,
                key=f"chk_{id_chiamata}_{idx}"
            )
            if chk and id_chiamata not in selected_ids:
                selected_ids.append(id_chiamata)
            elif not chk and id_chiamata in selected_ids:
                selected_ids.remove(id_chiamata)

        st.divider()

        if selected_ids:
            if len(selected_ids) > 10:
                st.warning("⚠️ Hai selezionato più di 10 assunzioni. Nel PDF verranno incluse le prime 10.")
                selected_ids = selected_ids[:10]
                
            items_to_generate = [calls_data_map[cid] for cid in selected_ids]
            st.success(f"🎯 **{len(selected_ids)} assunzioni selezionate** — pronte per la generazione del file **XML ufficiale ministeriale** (+ PDF/Word).")

            is_annullamento = st.checkbox(
                "Annullamento — seleziona SOLO per annullare le prestazioni sopraindicate",
                value=False,
                key="chk_annullamento_batch"
            )
            
            b_col1, b_col2, b_col3, b_col4 = st.columns([2, 1, 1, 1])
            
            with b_col1:
                if st.button(f"🚀 GENERA XML/PDF E INVIA ({len(selected_ids)} PRATICHE)", type="primary", use_container_width=True):
                    with st.spinner("Generazione XML ministeriale ufficiale, PDF e invio email in corso..."):
                        xml_multi_bytes = generate_official_ministerial_xml(items_to_generate, annullamento=is_annullamento)
                        pdf_multi_bytes = generate_multi_pdf_communication(items_to_generate, annullamento=is_annullamento)
                        doc_multi_bytes = generate_multi_word_communication(items_to_generate)
                        
                        new_state = "Annullato" if is_annullamento else "Inviato"
                        ok, msg = update_multiple_calls_status(selected_ids, new_state, sheet_name_input, send_notify=False)
                        
                        # Invia XML ufficiale al Ministero + copia PDF/XML a info@bstvideo.it e Consulente
                        ok_mail, msg_mail = send_official_pec_communication(
                            items_to_generate, pdf_multi_bytes, doc_multi_bytes, xml_multi_bytes, annullamento=is_annullamento
                        )
                        
                        if ok:
                            st.session_state["xml_batch"] = xml_multi_bytes
                            st.session_state["pdf_batch"] = pdf_multi_bytes
                            st.session_state["doc_batch"] = doc_multi_bytes
                            if ok_mail:
                                st.success(f"🎉 Pratiche aggiornate e spedite con XML ufficiale! {msg_mail}")
                            else:
                                st.warning(f"✅ Stato aggiornato a '{new_state}', ma controlla l'invio email: {msg_mail}")
                            time.sleep(1.2)
                            st.rerun()
                        else:
                            st.error(msg)
                            
            with b_col2:
                xml_data_b = generate_official_ministerial_xml(items_to_generate, annullamento=is_annullamento)
                st.download_button(
                    label="🧾 Scarica XML",
                    data=xml_data_b,
                    file_name=f"UNI_Intermittenti_{len(selected_ids)}_Lavoratori.xml",
                    mime="application/xml",
                    use_container_width=True
                )

            with b_col3:
                pdf_data_b = generate_multi_pdf_communication(items_to_generate, annullamento=is_annullamento)
                st.download_button(
                    label="📄 Scarica PDF",
                    data=pdf_data_b,
                    file_name=f"Comunicazione_Multipla_{len(selected_ids)}_Lavoratori.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )
                
            with b_col4:
                doc_data_b = generate_multi_word_communication(items_to_generate)
                st.download_button(
                    label="📝 Scarica DOCX",
                    data=doc_data_b,
                    file_name=f"Comunicazione_Multipla_{len(selected_ids)}_Lavoratori.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True
                )
        else:
            st.info("💡 Seleziona una o più caselle sopra per generare un PDF unico contenente assunzioni multiple.")

# ------------------------------------------
# TAB 2: ASSUNZIONE RAPIDA (ORA / DOMANI)
# ------------------------------------------
with tab_nuova:
    st.subheader("⚡ Nuova Chiamata Istantanea")
    
    opzioni_tecnici = []
    if not anagrafica_df.empty:
        for _, r in anagrafica_df.iterrows():
            opzioni_tecnici.append(f"{r.get('Nome', '')} {r.get('Cognome', '')}".strip())
    if not opzioni_tecnici:
        opzioni_tecnici = ["Mario Rossi", "Giuseppe Verdi", "Francesca Bianchi"]

    st.markdown("#### 1. Scegli Preset Data:")
    col_p1, col_p2, col_p3 = st.columns(3)
    
    today_str = datetime.now().strftime("%d/%m/%Y")
    tomorrow_str = (datetime.now() + timedelta(days=1)).strftime("%d/%m/%Y")
    
    if "selected_date" not in st.session_state:
        st.session_state.selected_date = today_str

    with col_p1:
        if st.button("⚡ OGGI (Assunzione Istantanea)", use_container_width=True):
            st.session_state.selected_date = today_str
            st.toast(f"Data impostata su OGGI ({today_str})")
            
    with col_p2:
        if st.button("📅 DOMANI (Giorno Successivo)", use_container_width=True):
            st.session_state.selected_date = tomorrow_str
            st.toast(f"Data impostata su DOMANI ({tomorrow_str})")

    with col_p3:
        st.info(f"Data selezionata: **{st.session_state.selected_date}**")

    st.divider()
    st.markdown("#### 2. Dettagli Chiamata:")
    
    with st.form("form_assunzione_rapida", clear_on_submit=True):
        tecnico_sel = st.selectbox("Seleziona Tecnico / Lavoratore*", options=opzioni_tecnici)
        data_prestazione = st.text_input("Data Prestazione (GG/MM/AAAA)*", value=st.session_state.selected_date)
        
        paga_netta_val = 0.0
        if st.session_state.user_role == "admin":
            paga_netta_val = st.number_input("Paga Netta Giornaliera (€)* (Riservato Admin)", value=150.0, step=10.0)
            
        id_gen = f"CHM-{datetime.now().strftime('%Y%m%d%H%M%S')}"
        id_custom = st.text_input("ID Chiamata", value=id_gen)
        
        sub_fast = st.form_submit_button("🚀 REGISTRA CHIAMATA ISTANTANEA", type="primary")
        
        if sub_fast:
            new_call = {
                "ID_chiamata": id_custom,
                "Tecnico": tecnico_sel,
                "Data inizio": data_prestazione,
                "Data Fine": data_prestazione,
                "stato invio": "da inviare",
                "Paga Netta": float(paga_netta_val)
            }
            ok, msg = add_new_call_to_sheets(new_call, sheet_name_input)
            if ok:
                st.success(f"✅ Chiamata {id_custom} registrata per {tecnico_sel} in data {data_prestazione}!")
                time.sleep(0.6)
                st.rerun()
            else:
                st.error(msg)

# ------------------------------------------
# TAB 3: ANAGRAFICA TECNICI
# ------------------------------------------
with tab_anagrafica:
    st.subheader("👥 Anagrafica Tecnici BSTvideo")
    st.dataframe(anagrafica_df, use_container_width=True, hide_index=True)
    
    with st.expander("➕ Aggiungi Nuovo Tecnico"):
        with st.form("form_nuovo_tecnico_tab", clear_on_submit=True):
            col_t1, col_t2 = st.columns(2)
            with col_t1:
                nome_n = st.text_input("Nome*")
            with col_t2:
                cognome_n = st.text_input("Cognome*")
            cf_n = st.text_input("Codice Fiscale (CF)*").upper()
            
            if st.form_submit_button("💾 Salva in Anagrafica"):
                if nome_n and cognome_n and cf_n:
                    tech_dict = {"Nome": nome_n, "Cognome": cognome_n, "CF": cf_n}
                    ok, msg = add_technician_to_sheets(tech_dict, sheet_name_input)
                    if ok:
                        st.success(f"Tecnico {nome_n} {cognome_n} salvato!")
                        time.sleep(0.6)
                        st.rerun()
                    else:
                        st.error(msg)
                else:
                    st.warning("Compila tutti i campi obbligatori (*).")

# ------------------------------------------
# TAB 4: REPORT & TOTALI MENSILI (SOLO ADMIN)
# ------------------------------------------
if st.session_state.user_role == "admin" and tab_report is not None:
    with tab_report:
        st.subheader("📊 Riassunto Mensile Giornate & Compensi (Riservato Admin)")
        
        if chiamate_df.empty:
            st.info("Nessuna chiamata presente nel registro.")
        else:
            df_rep = chiamate_df.copy()
            grouped = []
            for tecnico, group in df_rep.groupby("Tecnico"):
                qta_chiamate = len(group)
                giorni_list = list(group["Data inizio"].astype(str).unique())
                giorni_str = ", ".join(giorni_list)
                qta_giorni = len(giorni_list)
                tot_netto = group["Paga Netta"].astype(float).sum() if "Paga Netta" in group.columns else 0.0
                
                cf_val = "N/D"
                if not anagrafica_df.empty:
                    match = anagrafica_df[(anagrafica_df["Nome"] + " " + anagrafica_df["Cognome"]).str.lower() == tecnico.lower()]
                    if not match.empty:
                        cf_val = match.iloc[0].get("CF", "N/D")

                grouped.append({
                    "Lavoratore": tecnico,
                    "Codice Fiscale": cf_val,
                    "Quantità Chiamate": qta_chiamate,
                    "Giorni Lavorati (Quantità)": qta_giorni,
                    "Elenco Date": giorni_str,
                    "Totale Paga Netta (€)": tot_netto
                })
                
            summary_df = pd.DataFrame(grouped)
            st.dataframe(summary_df, use_container_width=True, hide_index=True)
            
            csv_buffer = summary_df.to_csv(index=False).encode('utf-8')
            st.download_button(
                label="📥 Scarica Report Mensile Contabilità (CSV)",
                data=csv_buffer,
                file_name=f"Report_BSTvideo_Intermittenti_{datetime.now().strftime('%m_%Y')}.csv",
                mime="text/csv",
                type="primary"
            )

# ------------------------------------------
# TAB 5: GESTIONE ACCOUNT & PEC (SOLO ADMIN)
# ------------------------------------------
if st.session_state.user_role == "admin" and tab_settings is not None:
    with tab_settings:
        st.subheader("⚙️ Configurazione Amministratore & PEC")
        
        t_acc, t_pec, t_logs = st.tabs(["👤 Account Operatori", "📧 PEC & Notifiche Mail", "📜 Registro Notifiche (info@bstvideo.it)"])
        
        # Sub-tab 1: Account Operatori
        with t_acc:
            st.markdown("#### Gestione Credenziali Operatori")
            
            # Tabella Account Attuali (Secrets + Google Sheets + Sessione)
            merged_users = dict(st.session_state.custom_users)
            merged_users.update(load_users_from_sheets(sheet_name_input))
            try:
                if "users" in st.secrets:
                    for k, v in st.secrets["users"].items():
                        u_k = str(k).strip().lower()
                        r_k = "admin" if u_k in ["admin", "proprietario", "titolare", "simone"] else "operator"
                        merged_users[u_k] = (str(v), r_k)
            except Exception:
                pass
            u_list = []
            for uname, (pword, role) in merged_users.items():
                u_list.append({"Username": uname, "Password": "●●●●●●●●", "Ruolo": role.upper()})
            st.dataframe(pd.DataFrame(u_list), use_container_width=True, hide_index=True)
            
            with st.expander("➕ Crea Nuovo Account Operatore"):
                with st.form("form_new_user"):
                    new_u = st.text_input("Username Operatore*").strip().lower()
                    new_p = st.text_input("Password Operatore*").strip()
                    new_role = st.selectbox("Ruolo*", options=["operator", "admin"], format_func=lambda x: "OPERATORE (Standard)" if x=="operator" else "ADMINISTRATOR (Titolare)")
                    
                    if st.form_submit_button("💾 Salva Nuovo Utente", type="primary"):
                        if new_u and new_p:
                            ok_u, msg_u = save_user_to_sheets(new_u, new_p, new_role, sheet_name_input)
                            notify_modification("Nuovo Utente Creato", f"Username: {new_u} (Ruolo: {new_role})")
                            if ok_u:
                                st.success(f"Utente '{new_u}' salvato! ({msg_u})")
                            else:
                                st.warning(msg_u)
                            time.sleep(0.5)
                            st.rerun()
                        else:
                            st.warning("Inserisci username e password validi.")
                            
        # Sub-tab 2: Configurazione PEC & Email
        with t_pec:
            st.markdown("#### Configurazione Indirizzi PEC, Server SMTP e Account di Invio")

            cfg_src = st.session_state.pec_config.get("_source", "sessione")
            if cfg_src == "streamlit_secrets":
                st.success("🔒 Configurazione email caricata in modo permanente dai **Secrets di Streamlit Cloud**.")
            elif cfg_src == "file_locale":
                st.info("💾 Configurazione email caricata dal **file locale salvato** su questo computer.")
            else:
                st.warning("⚠️ Configurazione salvata solo nella sessione corrente. Dopo aver verificato che il test funziona, copiala nei **Secrets di Streamlit Cloud** usando il riquadro in fondo.")

            # Selettore Preset Rapido (fuori dal form così aggiorna subito i campi)
            preset_names = list(SMTP_PRESETS.keys())
            cur_provider = st.session_state.pec_config.get("provider", preset_names[0])
            if cur_provider not in preset_names:
                cur_provider = "Personalizzato"

            col_pr1, col_pr2 = st.columns([3, 1])
            with col_pr1:
                selected_preset = st.selectbox(
                    "⚡ Scegli Provider Email / PEC (compila automaticamente Server e Porta):",
                    options=preset_names,
                    index=preset_names.index(cur_provider)
                )
            with col_pr2:
                st.write("")
                st.write("")
                if st.button("Applica Preset", use_container_width=True):
                    p_info = SMTP_PRESETS[selected_preset]
                    st.session_state.pec_config["provider"] = selected_preset
                    if p_info["smtp_server"]:
                        st.session_state.pec_config["smtp_server"] = p_info["smtp_server"]
                    st.session_state.pec_config["smtp_port"] = p_info["smtp_port"]
                    st.session_state.pec_config["use_ssl"] = p_info["use_ssl"]
                    if p_info["default_user"]:
                        st.session_state.pec_config["smtp_user"] = p_info["default_user"]
                        st.session_state.pec_config["pec_invio"] = p_info["default_user"]
                    st.rerun()

            st.caption(f"💡 {SMTP_PRESETS[selected_preset]['note']}")

            with st.form("form_pec_settings"):
                pec_invio = st.text_input("PEC / Email Mittente (BSTvideo)*", value=st.session_state.pec_config.get("pec_invio", "info@bstvideo.it"))
                pec_ricezione = st.text_input("PEC di Ricezione Ministeriale (UNILAV)*", value=st.session_state.pec_config.get("pec_ricezione", "intermittenti@pec.lavoro.gov.it"))
                email_consulente = st.text_input("Email Consulente del Lavoro / Commercialista (separati da virgola)", value=st.session_state.pec_config.get("email_consulente", "consulente@studiolavoro.it"))
                email_notifica = st.text_input("Email Notifica Aziendale (Obbligatoria)*", value="info@bstvideo.it", disabled=True)
                invia_a_ministero = st.checkbox(
                    "Invia automaticamente anche alla PEC Ministeriale (intermittenti@pec.lavoro.gov.it) quando premi 'Genera PDF e Invia'",
                    value=bool(st.session_state.pec_config.get("invia_a_ministero", True))
                )
                
                st.markdown("##### 🔌 Credenziali Server SMTP / PEC per l'Invio Automatico:")
                c_s1, c_s2 = st.columns(2)
                with c_s1:
                    smtp_server = st.text_input("Server SMTP (es. smtps.aruba.it / smtp.gmail.com)*", value=st.session_state.pec_config.get("smtp_server", "smtps.aruba.it"))
                    smtp_user = st.text_input("Username / Email Account Invio*", value=st.session_state.pec_config.get("smtp_user", "info@bstvideo.it"))
                with c_s2:
                    smtp_port = st.number_input("Porta Server (465 SSL oppure 587 TLS)*", value=int(st.session_state.pec_config.get("smtp_port", 465)), step=1)
                    smtp_pass = st.text_input("Password Account di Invio / App Password*", value=st.session_state.pec_config.get("smtp_password", ""), type="password")
                
                use_ssl = st.checkbox("Utilizza SSL/TLS Cifrato (attivo per porta 465; disattivo per STARTTLS porta 587)", value=bool(st.session_state.pec_config.get("use_ssl", True)))
                
                col_save1, col_save2 = st.columns(2)
                with col_save1:
                    save_btn = st.form_submit_button("💾 Salva Impostazioni", type="primary", use_container_width=True)
                with col_save2:
                    test_btn = st.form_submit_button("🧪 Test Connessione (invia solo a info@bstvideo.it)", use_container_width=True)
                
                if save_btn or test_btn:
                    st.session_state.pec_config["provider"] = selected_preset
                    st.session_state.pec_config["pec_invio"] = pec_invio.strip()
                    st.session_state.pec_config["pec_ricezione"] = pec_ricezione.strip()
                    st.session_state.pec_config["email_consulente"] = email_consulente.strip()
                    st.session_state.pec_config["invia_a_ministero"] = invia_a_ministero
                    st.session_state.pec_config["smtp_server"] = smtp_server.strip()
                    st.session_state.pec_config["smtp_port"] = int(smtp_port)
                    st.session_state.pec_config["smtp_user"] = smtp_user.strip()
                    st.session_state.pec_config["smtp_password"] = smtp_pass.strip()
                    st.session_state.pec_config["use_ssl"] = use_ssl
                    save_local_pec_config(st.session_state.pec_config)

                if save_btn:
                    st.success("✅ Impostazioni salvate! Premi 'Test Connessione' per verificare l'invio.")

                if test_btn:
                    with st.spinner(f"Test invio verso {smtp_server}:{int(smtp_port)} in corso..."):
                        ok_test, msg_test = send_real_email(
                            "TEST CONNESSIONE EMAIL/PEC — BSTvideo Intermittenti",
                            (
                                f"Test riuscito!\n\n"
                                f"Server: {smtp_server}:{int(smtp_port)}\n"
                                f"Mittente: {pec_invio}\n"
                                f"Data: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n"
                            ),
                            ["info@bstvideo.it"]
                        )
                        if ok_test:
                            st.success(f"🎉 TEST RIUSCITO! {msg_test}")
                        else:
                            st.error(f"❌ TEST FALLITO: {msg_test}")

            with st.expander("📋 Salva definitivamente su Streamlit Cloud (24/7 — copia in Secrets)"):
                cfg_now = st.session_state.pec_config
                toml_snippet = f"""[smtp]
provider = "{cfg_now.get('provider', 'Aruba Mail (info@bstvideo.it)')}"
pec_invio = "{cfg_now.get('pec_invio', '')}"
pec_ricezione = "{cfg_now.get('pec_ricezione', 'intermittenti@pec.lavoro.gov.it')}"
email_notifica = "info@bstvideo.it"
email_consulente = "{cfg_now.get('email_consulente', '')}"
smtp_server = "{cfg_now.get('smtp_server', 'smtps.aruba.it')}"
smtp_port = {int(cfg_now.get('smtp_port', 465))}
smtp_user = "{cfg_now.get('smtp_user', '')}"
smtp_password = "INSERISCI_QUI_LA_PASSWORD"
use_ssl = {'true' if cfg_now.get('use_ssl', True) else 'false'}
invia_a_ministero = {'true' if cfg_now.get('invia_a_ministero', True) else 'false'}"""
                st.caption("Incolla questo blocco in Streamlit Cloud -> Manage app -> Settings -> Secrets (sostituendo la password):")
                st.code(toml_snippet, language="toml")
                    
        # Sub-tab 3: Registro Notifiche
        with t_logs:
            st.markdown("#### Storico Notifiche Inviate a info@bstvideo.it")
            logs = st.session_state.get("notification_logs", [])
            if not logs:
                st.info("Nessuna notifica registrata finora.")
            else:
                for l in reversed(logs):
                    st.code(l, language="markdown")
