import streamlit as st
import pandas as pd
import os
import io
import time
from datetime import datetime, timedelta
from docx import Document
from fpdf import FPDF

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
    page_title="BSTvideo - Gestione Intermittenti",
    page_icon="🎬",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
    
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

# Configurazione PEC & Email
if "pec_config" not in st.session_state:
    st.session_state.pec_config = {
        "pec_invio": "bstvideo@pec.it",
        "pec_ricezione": "intermittenti@pec.lavoro.gov.it",
        "email_notifica": "info@bstvideo.it",
        "email_consulente": "consulente@studiolavoro.it",
        "smtp_server": "smtps.pec.aruba.it",
        "smtp_port": 465,
        "smtp_user": "bstvideo@pec.it",
        "smtp_password": "",
        "use_ssl": True,
        "invio_copia_obbligatorio": True
    }

# ==========================================
# GESTIONE INVIO EMAIL E PEC REALE (SMTP)
# ==========================================
import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication

def send_real_email(subject, body_text, recipients, attachments=None):
    """
    Spedisce una vera mail / PEC via SMTP con contesto SSL/TLS avanzato, 
    fallback automatico tra SSL (465) e STARTTLS (587) e diagnosi dettagliata.
    """
    if "pec_config" not in st.session_state:
        return False, "Configurazione PEC non trovata"
        
    cfg = st.session_state.pec_config
    smtp_server = str(cfg.get("smtp_server", "")).strip()
    smtp_port = int(cfg.get("smtp_port", 465))
    smtp_user = str(cfg.get("smtp_user", "")).strip()
    smtp_pass = str(cfg.get("smtp_password", "")).strip()
    use_ssl = bool(cfg.get("use_ssl", True))
    sender_email = str(cfg.get("pec_invio", smtp_user)).strip() or smtp_user
    
    if not smtp_server or not smtp_user or not smtp_pass:
        return False, "Credenziali SMTP/PEC non complete (verificare Server, Username e Password nella scheda Gestione PEC)."
        
    if isinstance(recipients, str):
        recip_list = [r.strip() for r in recipients.split(",") if r.strip()]
    else:
        recip_list = list(recipients)

    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = ", ".join(recip_list)
    msg["Subject"] = subject
    msg.attach(MIMEText(body_text, "plain", "utf-8"))
    
    if attachments:
        for fname, content in attachments:
            part = MIMEApplication(content, Name=fname)
            part['Content-Disposition'] = f'attachment; filename="{fname}"'
            msg.attach(part)
            
    # Contesto SSL sicuro flessibile
    context = ssl.create_default_context()
    context.check_hostname = False
    context.verify_mode = ssl.CERT_NONE  # Permette massima compatibilità con server PEC italiani
    
    # TENTATIVO 1: Modalità principale selezionata (SSL o STARTTLS)
    try:
        if use_ssl or smtp_port == 465:
            server = smtplib.SMTP_SSL(smtp_server, smtp_port, context=context, timeout=12)
            server.login(smtp_user, smtp_pass)
            server.sendmail(sender_email, recip_list, msg.as_string())
            server.quit()
            return True, f"Spedita via SMTP_SSL ({smtp_server}:{smtp_port}) a: {', '.join(recip_list)}"
        else:
            server = smtplib.SMTP(smtp_server, smtp_port, timeout=12)
            server.starttls(context=context)
            server.login(smtp_user, smtp_pass)
            server.sendmail(sender_email, recip_list, msg.as_string())
            server.quit()
            return True, f"Spedita via STARTTLS ({smtp_server}:{smtp_port}) a: {', '.join(recip_list)}"
    except Exception as err1:
        # TENTATIVO 2: Fallback automatico sulla modalità alternativa (STARTTLS 587 o SSL 465)
        try:
            alt_port = 587 if (use_ssl or smtp_port == 465) else 465
            if alt_port == 587:
                server = smtplib.SMTP(smtp_server, 587, timeout=12)
                server.starttls(context=context)
            else:
                server = smtplib.SMTP_SSL(smtp_server, 465, context=context, timeout=12)
                
            server.login(smtp_user, smtp_pass)
            server.sendmail(sender_email, recip_list, msg.as_string())
            server.quit()
            return True, f"Spedita con successo tramite modalità di riserva ({smtp_server}:{alt_port}) a: {', '.join(recip_list)}"
        except Exception as err2:
            # Diagnostica dettagliata ed intuitiva dell'errore
            err_str = str(err1)
            err_str2 = str(err2)
            
            if "535" in err_str or "auth" in err_str.lower() or "credentials" in err_str.lower() or "535" in err_str2:
                diag = (
                    "❌ ERRORE AUTENTICAZIONE (Codice 535): Username o Password non riconosciuti dal server PEC/Email. "
                    "Verifica che la password sia corretta. Per Gmail/Outlook è richiesta la 'Password per le App'."
                )
            elif "SSL" in err_str or "WRONG_VERSION_NUMBER" in err_str or "certificate" in err_str.lower():
                diag = (
                    f"❌ ERRORE CIFRATURA SSL/TLS ({smtp_server}:{smtp_port}): Prova a disattivare/attivare la spunta SSL "
                    f"oppure usa la porta 465 per Aruba PEC SSL, o 587 per TLS. (Dettaglio: {err_str})"
                )
            elif "timeout" in err_str.lower() or "getaddrinfo" in err_str.lower() or "refused" in err_str.lower():
                diag = (
                    f"❌ SERVER NON RAGGIUNGIBILE ({smtp_server}:{smtp_port}): Impossibile connettersi al server. "
                    f"Verifica che l'indirizzo del server sia corretto (es. smtps.pec.aruba.it per Aruba). (Dettaglio: {err_str})"
                )
            else:
                diag = f"❌ Dettaglio Errore 1: {err_str} | Dettaglio Fallback: {err_str2}"
                
            return False, diag

def notify_modification(action_type, details, attachments=None):
    """Invia una vera mail/PEC se il server è configurato e registra il log."""
    timestamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    recipients = ["info@bstvideo.it"]
    
    if "pec_config" in st.session_state:
        cfg = st.session_state.pec_config
        if cfg.get("email_consulente"):
            for e in cfg.get("email_consulente").split(","):
                if e.strip() and e.strip() not in recipients:
                    recipients.append(e.strip())

    recip_str = ", ".join(recipients)
    subject = f"🎬 BSTvideo Intermittenti: {action_type}"
    body = f"Notifica Automatica BSTvideo\n\nOperazione: {action_type}\nDettagli: {details}\nData e Ora: {timestamp}\n\nQuesta email è stata generata dall'applicazione BSTvideo Intermittenti."
    
    ok_mail, msg_mail = send_real_email(subject, body, recipients, attachments)
    
    log_msg = f"📩 [{timestamp}] {action_type} - {details} -> Destinatari: {recip_str} | Esito SMTP: {'✅ SPEDITA' if ok_mail else '⚠️ NON SPEDITA (' + msg_mail + ')'}"
    
    if ok_mail:
        st.toast(f"✅ PEC/Email inviata a: {recip_str}", icon="📧")
    else:
        st.toast(f"💡 Pratica salvata. Nota email: {msg_mail}", icon="ℹ️")
        
    if "notification_logs" not in st.session_state:
        st.session_state.notification_logs = []
    st.session_state.notification_logs.append(log_msg)
    return ok_mail, msg_mail

# ==========================================
# AUTENTICAZIONE E RUOLI
# ==========================================
if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if "username" not in st.session_state:
    st.session_state.username = None

if "user_role" not in st.session_state:
    st.session_state.user_role = "operator"

def check_credentials(username, password):
    # 1. Verifica da secrets
    try:
        if "users" in st.secrets and username in st.secrets["users"]:
            if str(st.secrets["users"][username]) == str(password):
                role = "admin" if username.lower() in ["admin", "proprietario", "titolare"] else "operator"
                return True, role
    except Exception:
        pass
    
    # 2. Verifica da utenti gestiti in session state / admin
    users_dict = st.session_state.custom_users
    if username.lower() in users_dict:
        correct_pass, role = users_dict[username.lower()]
        if password == correct_pass:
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
                
    st.caption("💡 Login predefiniti: **admin** / `bstadmin123` oppure **operatore** / `bstvideo123`")
    st.markdown('</div>', unsafe_allow_html=True)

if not st.session_state.authenticated:
    login_form()
    st.stop()

# ==========================================
# GOOGLE SHEETS & GSPREAD
# ==========================================
def get_gspread_client():
    if not HAS_GSPREAD:
        return None
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    try:
        if "gcp_service_account" in st.secrets:
            creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scopes)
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

def load_data_from_sheets(sheet_name="BSTvideo_Intermittenti"):
    client = get_gspread_client()
    if client is None:
        return None, None, "Credenziali Google Sheets non configurate (Modalità Demo)"
    try:
        spreadsheet = client.open(sheet_name)
        sheet1 = spreadsheet.worksheet("Foglio1")
        anagrafica_df = pd.DataFrame(sheet1.get_all_records())
        sheet2 = spreadsheet.worksheet("Foglio2")
        chiamate_df = pd.DataFrame(sheet2.get_all_records())
        if "Paga Netta" not in chiamate_df.columns:
            chiamate_df["Paga Netta"] = 0.0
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
        spreadsheet = client.open(sheet_name)
        sheet2 = spreadsheet.worksheet("Foglio2")
        records = sheet2.get_all_records()
        for i, row in enumerate(records, start=2):
            if str(row.get("ID_chiamata")) == str(id_chiamata):
                if "Paga Netta" in row:
                    col_idx = list(row.keys()).index("Paga Netta") + 1
                    sheet2.update_cell(i, col_idx, float(new_pay))
                    notify_modification("Aggiornamento Paga Netta Cloud", f"ID {id_chiamata} -> € {new_pay:.2f}")
                    return True, "Paga aggiornata su Google Sheets!"
        return False, "ID non trovato"
    except Exception as e:
        return False, f"Errore: {str(e)}"

def update_multiple_calls_status(id_chiamate_list, new_status="Inviato", sheet_name="BSTvideo_Intermittenti"):
    client = get_gspread_client()
    if client is None:
        df = st.session_state.mock_chiamate
        df.loc[df["ID_chiamata"].isin(id_chiamate_list), "stato invio"] = new_status
        st.session_state.mock_chiamate = df
        notify_modification("Inoltro PEC Multiplo", f"Inviate pratiche: {', '.join(id_chiamate_list)}")
        return True, "Stati aggiornati in modalità Demo"
    try:
        spreadsheet = client.open(sheet_name)
        sheet2 = spreadsheet.worksheet("Foglio2")
        records = sheet2.get_all_records()
        for i, row in enumerate(records, start=2):
            if str(row.get("ID_chiamata")) in [str(x) for x in id_chiamate_list]:
                col_idx = list(row.keys()).index("stato invio") + 1
                sheet2.update_cell(i, col_idx, new_status)
        notify_modification("Inoltro PEC Cloud Multiplo", f"Inviate pratiche: {', '.join(id_chiamate_list)}")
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
        spreadsheet = client.open(sheet_name)
        sheet2 = spreadsheet.worksheet("Foglio2")
        sheet2.append_row(list(call_data.values()))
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
        spreadsheet = client.open(sheet_name)
        sheet1 = spreadsheet.worksheet("Foglio1")
        sheet1.append_row(list(tech_data.values()))
        return True, "Tecnico salvato su Google Sheets!"
    except Exception as e:
        return False, f"Errore aggiunta tecnico: {str(e)}"

# ==========================================
# GENERAZIONE DOCUMENTI MULTIPLI (PDF & WORD)
# ==========================================
def ensure_template_exists():
    if not os.path.exists("Comunicazione Obbligatoria.docx"):
        from template_generator import create_default_template
        create_default_template("Comunicazione Obbligatoria.docx")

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
            replacements[cf_key] = w_info.get("CF", "")
            replacements[id_key] = c_info.get("ID_chiamata", "")
            replacements[di_key] = c_info.get("Data inizio", "")
            replacements[df_key] = c_info.get("Data Fine", "")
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

def generate_multi_pdf_communication(items_list):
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
            pdf.cell(col_w[0], 7.5, f"  {w_info.get('CF', '')}", border=1)
            pdf.cell(col_w[1], 7.5, f"  {c_info.get('ID_chiamata', '')}", border=1)
            pdf.cell(col_w[2], 7.5, f"  {c_info.get('Data inizio', '')}", border=1, align="C")
            pdf.cell(col_w[3], 7.5, f"  {c_info.get('Data Fine', '')}", border=1, align="C")
        else:
            for c_idx in range(4):
                pdf.cell(col_w[c_idx], 7, "", border=1)
        pdf.ln()
        
    pdf.ln(6)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(32, 6, "Annullamento ", ln=False)
    pdf.set_font("Helvetica", "", 9.5)
    pdf.cell(0, 6, "[  ]  Selezionare la casella per effettuare l'ANNULLAMENTO delle prestazioni sopraindicate.", ln=True)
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
    sheet_name_input = st.text_input("Nome Google Sheet", value="BSTvideo_Intermittenti")
    
    if st.button("🔄 Sincronizza Ora", type="secondary"):
        st.toast("Dati aggiornati!", icon="✨")
        st.rerun()

    anagrafica_df, chiamate_df, err_msg = load_data_from_sheets(sheet_name_input)
    
    if err_msg or anagrafica_df is None:
        st.info("💡 **Modalità Demo Attiva**")
        anagrafica_df = st.session_state.mock_anagrafica
        chiamate_df = st.session_state.mock_chiamate
    else:
        st.success("🟢 **Connesso a Google Sheets**")

    st.divider()
    st.caption("📱 BSTvideo Intermittenti App v4.0 (Admin Complete)")

# ==========================================
# AVVISO ADMIN: ASSUNZIONI SENZA PAGA NETTA
# ==========================================
missing_pay_calls = []
if "Paga Netta" in chiamate_df.columns:
    missing_pay_calls = chiamate_df[chiamate_df["Paga Netta"].astype(float) <= 0.0]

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
                    pay_str = f" | <span class='pay-tag'>€ {paga_n:.2f}</span>"
                else:
                    pay_str = " | <span class='pay-missing'>⚠️ Paga Mancante</span>"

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
            st.success(f"🎯 **{len(selected_ids)} assunzioni selezionate** per la generazione del documento unico PDF/Word.")
            
            b_col1, b_col2, b_col3 = st.columns([2, 1, 1])
            
            with b_col1:
                if st.button(f"🚀 GENERATO PDF UNICO E SEGLA INVIATO ({len(selected_ids)} PRATICHE)", type="primary", use_container_width=True):
                    with st.spinner("Compilazione modello unico per assunzioni multiple e invio PEC..."):
                        pdf_multi_bytes = generate_multi_pdf_communication(items_to_generate)
                        doc_multi_bytes = generate_multi_word_communication(items_to_generate)
                        
                        # Allegati per la PEC
                        attachments = [
                            (f"Comunicazione_Multipla_{len(selected_ids)}_Lavoratori.pdf", pdf_multi_bytes),
                            (f"Comunicazione_Multipla_{len(selected_ids)}_Lavoratori.docx", doc_multi_bytes)
                        ]
                        
                        ok, msg = update_multiple_calls_status(selected_ids, "Inviato", sheet_name_input)
                        
                        # Invia vera mail / PEC con allegati
                        ok_mail, msg_mail = notify_modification(
                            "Inoltro PEC Comunicazione Multipla",
                            f"Inviata comunicazione per {len(selected_ids)} assunzioni ({', '.join(selected_ids)})",
                            attachments=attachments
                        )
                        
                        if ok:
                            if ok_mail:
                                st.success(f"🎉 Pratiche aggiornate e spedite via PEC con allegati! ({msg_mail})")
                            else:
                                st.warning(f"✅ Pratiche contrassegnate come INVIATE su Google Sheets! (Nota PEC: {msg_mail})")
                            st.session_state["pdf_batch"] = pdf_multi_bytes
                            st.session_state["doc_batch"] = doc_multi_bytes
                            time.sleep(0.6)
                            st.rerun()
                        else:
                            st.error(msg)
                            
            with b_col2:
                items_to_generate = [calls_data_map[cid] for cid in selected_ids]
                pdf_data_b = st.session_state.get("pdf_batch") or generate_multi_pdf_communication(items_to_generate)
                st.download_button(
                    label="📄 Scarica PDF Unico Multiplo",
                    data=pdf_data_b,
                    file_name=f"Comunicazione_Multipla_{len(selected_ids)}_Lavoratori.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )
                
            with b_col3:
                items_to_generate = [calls_data_map[cid] for cid in selected_ids]
                doc_data_b = st.session_state.get("doc_batch") or generate_multi_word_communication(items_to_generate)
                st.download_button(
                    label="📝 Scarica DOCX Unico Multiplo",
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
            
            # Tabella Account Attuali
            u_list = []
            for uname, (pword, role) in st.session_state.custom_users.items():
                u_list.append({"Username": uname, "Password": "●●●●●●●●", "Ruolo": role.upper()})
            st.dataframe(pd.DataFrame(u_list), use_container_width=True, hide_index=True)
            
            with st.expander("➕ Crea Nuovo Account Operatore"):
                with st.form("form_new_user"):
                    new_u = st.text_input("Username Operatore*").strip().lower()
                    new_p = st.text_input("Password Operatore*").strip()
                    new_role = st.selectbox("Ruolo*", options=["operator", "admin"], format_func=lambda x: "OPERATORE (Standard)" if x=="operator" else "ADMINISTRATOR (Titolare)")
                    
                    if st.form_submit_button("💾 Salva Nuovo Utente", type="primary"):
                        if new_u and new_p:
                            st.session_state.custom_users[new_u] = (new_p, new_role)
                            notify_modification("Nuovo Utente Creato", f"Username: {new_u} (Ruolo: {new_role})")
                            st.success(f"Utente '{new_u}' creato con successo!")
                            time.sleep(0.5)
                            st.rerun()
                        else:
                            st.warning("Inserisci username e password validi.")
                            
        # Sub-tab 2: Configurazione PEC & Email
        with t_pec:
            st.markdown("#### Configurazione Indirizzi PEC, Server SMTP e Account di Invio")
            
            with st.form("form_pec_settings"):
                pec_invio = st.text_input("PEC / Email di Invio (BSTvideo)*", value=st.session_state.pec_config.get("pec_invio", "bstvideo@pec.it"))
                pec_ricezione = st.text_input("PEC di Ricezione Ministeriale (UNILAV)*", value=st.session_state.pec_config.get("pec_ricezione", "intermittenti@pec.lavoro.gov.it"))
                email_consulente = st.text_input("Email Consulente del Lavoro / Commercialista (separati da virgola)", value=st.session_state.pec_config.get("email_consulente", "consulente@studiolavoro.it"))
                email_notifica = st.text_input("Email Notifica Aziendale (Obbligatoria)*", value="info@bstvideo.it", disabled=True)
                
                st.markdown("##### 🔌 Credenziali Server SMTP / PEC per l'Invio Automatico:")
                c_s1, c_s2 = st.columns(2)
                with c_s1:
                    smtp_server = st.text_input("Server SMTP / PEC (es. smtps.pec.aruba.it)*", value=st.session_state.pec_config.get("smtp_server", "smtps.pec.aruba.it"))
                    smtp_user = st.text_input("Username / Email Account Invio*", value=st.session_state.pec_config.get("smtp_user", "bstvideo@pec.it"))
                with c_s2:
                    smtp_port = st.number_input("Porta Server (es. 465 SSL o 587 TLS)*", value=int(st.session_state.pec_config.get("smtp_port", 465)), step=1)
                    smtp_pass = st.text_input("Password Account di Invio / PEC*", value=st.session_state.pec_config.get("smtp_password", ""), type="password")
                
                use_ssl = st.checkbox("Utilizza SSL/TLS Cifrato (consigliato per PEC Aruba/Register/Legalmail)", value=st.session_state.pec_config.get("use_ssl", True))

                st.info("ℹ️ **Nota**: Inserendo le credenziali del tuo provider PEC (es. Aruba, Legalmail, Register), l'applicazione invierà direttamente i file PDF e Word via PEC ed email agli indirizzi impostati.")
                
                col_save1, col_save2 = st.columns(2)
                with col_save1:
                    save_btn = st.form_submit_button("💾 Salva Impostazioni Account di Invio & Server SMTP", type="primary")
                with col_save2:
                    test_btn = st.form_submit_button("🧪 Test Connessione & Invia Email di Prova")
                
                if save_btn:
                    st.session_state.pec_config["pec_invio"] = pec_invio
                    st.session_state.pec_config["pec_ricezione"] = pec_ricezione
                    st.session_state.pec_config["email_consulente"] = email_consulente
                    st.session_state.pec_config["smtp_server"] = smtp_server
                    st.session_state.pec_config["smtp_port"] = smtp_port
                    st.session_state.pec_config["smtp_user"] = smtp_user
                    st.session_state.pec_config["smtp_password"] = smtp_pass
                    st.session_state.pec_config["use_ssl"] = use_ssl
                    st.toast("Impostazioni Server Account di Invio salvate!", icon="✅")
                    notify_modification("Aggiornamento Server Invio", f"SMTP Server: {smtp_server}:{smtp_port} (User: {smtp_user})")

                if test_btn:
                    st.session_state.pec_config["pec_invio"] = pec_invio
                    st.session_state.pec_config["pec_ricezione"] = pec_ricezione
                    st.session_state.pec_config["email_consulente"] = email_consulente
                    st.session_state.pec_config["smtp_server"] = smtp_server
                    st.session_state.pec_config["smtp_port"] = smtp_port
                    st.session_state.pec_config["smtp_user"] = smtp_user
                    st.session_state.pec_config["smtp_password"] = smtp_pass
                    st.session_state.pec_config["use_ssl"] = use_ssl
                    
                    with st.spinner("Invio email di test in corso via SMTP..."):
                        ok_test, msg_test = send_real_email(
                            "🧪 TEST CONNESSIONE PEC/EMAIL — BSTvideo",
                            "Questa è un'email di prova inviata con successo dall'applicazione BSTvideo Intermittenti.",
                            ["info@bstvideo.it"]
                        )
                        if ok_test:
                            st.success(f"🎉 TEST RIUSCITO! {msg_test}")
                        else:
                            st.error(f"❌ TEST FALLITO: {msg_test}")
                    
        # Sub-tab 3: Registro Notifiche
        with t_logs:
            st.markdown("#### Storico Notifiche Inviate a info@bstvideo.it")
            logs = st.session_state.get("notification_logs", [])
            if not logs:
                st.info("Nessuna notifica registrata finora.")
            else:
                for l in reversed(logs):
                    st.code(l, language="markdown")
