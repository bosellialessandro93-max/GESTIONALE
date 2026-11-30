import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import date, timedelta
from uuid import uuid4
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import json
import os
import sqlite3
import hmac
from pathlib import Path
from urllib.request import Request, urlopen
from urllib.parse import urlparse
from urllib.error import HTTPError, URLError
import re


st.set_page_config(page_title='HCM | Construction Management', layout='wide', page_icon='🛡️')
st.markdown('''<style>
.stApp {background:#f2f6fa;color:#142d46} [data-testid="stSidebar"] {background:#102c43} [data-testid="stSidebar"] label,[data-testid="stSidebar"] p,[data-testid="stSidebar"] h2 {color:white!important} [data-testid="stMetric"] {background:white;border:1px solid #dce5ee;border-radius:12px;padding:18px} h1,h2,h3 {letter-spacing:-.025em} [data-testid="stSidebar"] [role="radiogroup"] {gap:7px} [data-testid="stSidebar"] [role="radiogroup"] label {padding:5px 7px;border-radius:8px} [data-testid="stSidebar"] [role="radiogroup"] label:hover {background:#254b66} .stDownloadButton button {border-radius:8px;border-color:#8aa8b7}  .block-container {max-width:1450px;padding-top:2rem} div[data-testid="stVerticalBlockBorderWrapper"] {background:white;border-radius:12px} </style>''',unsafe_allow_html=True)

SITES={'Serracapriola Wind':'Wind'}
PAGES=['Home','Archivio documentale','Sinottici','Checklist mezzi','Sopralluoghi HSE','Gestionale CSE','Induction','Pre-Job Check','Action Tracker','Eventi HSE','Toolbox Talk','Dashboard','Amministrazione cantiere','Configurazione']
COLS=['Impresa','Attività','Area','Inizio','Fine','Lavoratori','Mezzi','POS']
TODAY=date.today(); MON=TODAY-timedelta(days=TODAY.weekday())
QUESTIONS={'Scavi':['Protezione contro franamenti verificata?','Accessi allo scavo adeguati?','Sottoservizi identificati?'],'Sollevamenti':['Piano di sollevamento disponibile?','Area di manovra segregata?','Accessori di sollevamento verificati?'],'Elettrico':['Misure contro il rischio elettrico verificate?','Procedure applicabili disponibili?']}
GENERAL=['Pre-job effettuato?','Area delimitata e segnalata?','DPI appropriati utilizzati?','Attività coerente con POS?']


QUESTIONS.update({
 'Allestimento e viabilità':['Accessi, percorsi e separazione pedoni/mezzi definiti?','Viabilità mantenuta e segnalata?','Servizi e apprestamenti disponibili?'],
 'Movimento terra e rilevati':['Stabilità del terreno e pendenze valutate?','Distanze da scarpate e mezzi in movimento rispettate?','Retromarcia e manovre gestite?'],
 'Fondazioni e armature':['Ferri sporgenti protetti?','Armature stabilizzate nelle fasi transitorie?','Accessi e protezioni contro caduta predisposti?'],
 'Casserature e getti':['Casserature e puntellamenti verificati?','Area pompa e tubazioni gestita?','Contatto con calcestruzzo prevenuto?'],
 'Demolizioni':['Sequenza e stabilità residua verificate?','Area di caduta materiali segregata?','Polveri e sottoservizi gestiti?'],
 'Lavori in quota e coperture':['Protezione collettiva o sistema anticaduta idoneo?','Accessi e ancoraggi verificati?','Recupero in emergenza pianificato?'],
 'Ponteggi e trabattelli':['Configurazione e documenti applicabili verificati?','Piani di lavoro, accessi e parapetti integri?'],
 'PLE':['Terreno e stabilizzatori verificati?','Operatori abilitati e procedura di recupero disponibile?','Interferenze e condizioni meteo valutate?'],
 'Montaggio aerogeneratori':['Limiti meteo del costruttore rispettati?','Sequenza di montaggio e zone interdette definite?','Accesso torre e recupero in quota gestiti?'],
 'Montaggio strutture fotovoltaiche':['Stabilità delle strutture durante il montaggio verificata?','Utensili e movimentazione manuale gestiti?'],
 'Posa moduli fotovoltaici':['Rischio elettrico in presenza di irraggiamento gestito?','Movimentazione pannelli e vento valutati?'],
 'Installazione BESS':['Movimentazione container e interferenze gestite?','Rischi specifici batterie e indicazioni del costruttore considerati?','Misure di emergenza e segregazione disponibili?'],
 'Posa cavi e cavidotti':['Bobine stabilizzate e attrezzature di tiro verificate?','Zone di tiro e punti di schiacciamento segregati?'],
 'TOC e perforazioni':['Sottoservizi e tracciato verificati?','Zone di rotazione e pressione segregate?','Gestione fluidi e sversamenti prevista?'],
 'Montaggio SSE e apparecchiature AT/MT/BT':['Interferenze con parti attive valutate?','Stabilità e movimentazione apparecchiature verificate?'],
 'Prove e commissioning':['Confini di prova e accessi definiti?','Responsabili e comunicazioni di prova identificati?','Energie pericolose e ripristino gestiti?'],
 'Lavori a caldo':['Materiali combustibili e sorgenti di innesco gestiti?','Presidi antincendio e permessi applicabili disponibili?'],
 'Spazi confinati':['Qualificazione e procedura applicabili verificate?','Atmosfera, sorveglianza e recupero gestiti?'],
 'Trasporti e scarico materiali':['Piano scarico e appoggi verificati?','Area manovra segregata e carichi assicurati?'],
 'Movimentazione manuale':['Peso, ingombro e ausili valutati?','Percorsi e modalità di movimentazione adeguati?'],
 'Utensili e macchine da banco':['Protezioni e dispositivi di arresto integri?','Operatori istruiti e materiali stabilizzati?'],
 'Manutenzione e riparazioni':['Energie residue e avviamenti intempestivi prevenuti?','Attrezzature e procedure di manutenzione adeguate?'],
 'Sostanze chimiche e rifornimenti':['Schede di sicurezza e contenimento disponibili?','Stoccaggio e protezioni adeguati?'],
 'Asfaltatura e lavori stradali':['Separazione traffico e area lavori verificata?','Esposizione a materiali caldi e fumi gestita?'],
 'Rilievi, topografia e campionamenti':['Accessi e interferenze con mezzi valutati?','Lavoro isolato e comunicazioni di emergenza gestiti?'],
 'Vegetazione e sfalcio':['Area di proiezione materiali segregata?','Attrezzature e protezioni idonee?'],
 'Pulizia e gestione rifiuti':['Materiali e rifiuti segregati correttamente?','Percorsi e aree di deposito sicuri?'],
 'Lavori meccanici':['Componenti stabilizzati e energie isolate dove necessario?','Zone di schiacciamento e utensili gestiti?'],
 'Lavoro notturno':['Illuminazione, visibilità e comunicazioni adeguate?','Organizzazione emergenze e affaticamento valutate?'],
 'Altro':[]})
VEHICLE_GROUPS = {
 'Cabina':['Pulizia','Stato delle cinture','Estintore','Strumentazione identificata correttamente','Pedaliere in buone condizioni','Finestrini/Tergicristalli/Parabrezza/Griglie di protezione','Specchietti retrovisori','Manuale operativo disponibile sul mezzo'],
 'Impianto idraulico':['Fuoriuscita olio idraulico/Gasolio/Diesel/Aria','Sistemi di tenuta','Deterioramento tubi flessibili olio in pressione'],
 'Accesso':['Corrimano','Appoggi'],
 'Segnalazioni e allarmi':['Clacson','Avviso della retromarcia','Segnalatore lampeggiante','Porte su entrambi i lati','Allarmi sul cruscotto','Cunei per bloccare le ruote'],
 'Carrozzeria':['Colore carrozzeria','Corrosione','Deformazioni','Rotture','Targa e logo'],
 'Trazione':['Pneumatici/Cingolato','Ruote','Rotture','Freno di stazionamento']}

def new_site(technology):
    return {'technology':technology,'companies':[], 'contacts':{k:'' for k in ['HSE Manager','CSE','PM','Site Manager','Responsabile dei lavori','Assistente CSE','Coordinatore ambientale']},'contract':'','links':{},'planning':[], 'induction':[], 'vehicles':[], 'inspections':[], 'cse':[], 'actions':[], 'events':[], 'toolbox':[], 'prejob':[]}

REGISTERS=['planning','induction','vehicles','inspections','cse','actions','events','toolbox','prejob']
def company_key(value):
    return ' '.join(str(value).split()).casefold()

def merge_companies(existing, proposed):
    seen={company_key(c) for c in existing}
    result=[]
    for value in proposed:
        value=str(value).strip()
        key=company_key(value)
        if key and key not in seen:
            seen.add(key);result.append(value)
    return result

def company_in_use(item, name):
    key=company_key(name)
    if item['links'].get('POS · '+name): return True
    return any(company_key(r.get(field,''))==key for register in REGISTERS for r in item[register] for field in ('Impresa','Appaltatore'))

def encode(data):
    return json.dumps(data,ensure_ascii=False,sort_keys=True,default=str,allow_nan=False)

def normalize(data):
    if not isinstance(data,dict) or not data: raise ValueError('Archivio privo di cantieri')
    for name, item in data.items():
        if not isinstance(name,str) or not name.strip() or not isinstance(item,dict) or not isinstance(item.get('technology'),str): raise ValueError('Anagrafica non valida')
        base=new_site(item['technology'])
        for k in base:
            if k not in item or not isinstance(item[k],type(base[k])): raise ValueError('Campo non valido: '+k)
        if not all(isinstance(x,str) for x in item['companies']): raise ValueError('Imprese non valide')
        if not all(isinstance(x,str) for k in ['contacts','links'] for x in item[k].values()): raise ValueError('Metadati non validi')
        for k in REGISTERS:
            if not all(isinstance(r,dict) for r in item[k]): raise ValueError('Registro non valido: '+k)
        for r in item['planning']:
            if not set(COLS)<=r.keys(): raise ValueError('Sinottico non valido')
            for k in ['Inizio','Fine']: r[k]=date.fromisoformat(str(r[k]))
            if r['Fine']<r['Inizio']: raise ValueError('Date non valide')
        for k,required in {'induction':['Sessione','Data','Ora','Sito','Animator','Codice documento','Argomenti','Nome','Appaltatore','ID lavoratore'],'vehicles':['Codice','Data','Controlli'],'prejob':['Attività','Data','Controlli'],'actions':['ID','Descrizione','Stato']}.items():
            for r in item[k]:
                if not set(required)<=r.keys(): raise ValueError('Registro incompleto: '+k)
                if k in ['vehicles','prejob'] and (not isinstance(r['Controlli'],list) or not all(isinstance(c,dict) and {'Sezione','Controllo','Esito','Note'}<=c.keys() for c in r['Controlli'])): raise ValueError('Controlli non validi')
        item['contacts']={**base['contacts'],**item['contacts']}
    return data

def secret(k):
    try: return str(st.secrets.get(k,''))
    except Exception: return os.environ.get(k,'')

PASSWORD=secret('HCM_PASSWORD')
URL=secret('HCM_SUPABASE_URL').strip().rstrip('/')
KEY=(secret('HCM_SUPABASE_SERVICE_ROLE_KEY') or secret('HCM_SUPABASE_SECRET_KEY')).strip()
if bool(URL)!=bool(KEY) or (URL and not PASSWORD):
    st.error('Configurazione archivio incompleta: impostare URL, chiave e password nei Secrets.'); st.stop()
if PASSWORD and len(PASSWORD)<12:
    st.error('Configurare una password di almeno 12 caratteri.'); st.stop()
if PASSWORD and not st.session_state.get('hcm_authenticated'):
    st.title('🔐 HCM · Accesso riservato')
    with st.form('login'):
        candidate=st.text_input('Password',type='password')
        if st.form_submit_button('Accedi'):
            if hmac.compare_digest(candidate.encode(),PASSWORD.encode()):
                st.session_state.hcm_authenticated=True; st.rerun()
            else: st.error('Password non valida.')
    st.stop()
MODE='cloud' if URL else ('local' if PASSWORD else 'session')
DB=Path(os.environ.get('HCM_SQLITE_PATH',str(Path.home()/'.hcm'/'archive.sqlite3')))

class ArchiveError(RuntimeError):
    pass

def remote(method,query='',body=None):
    parsed=urlparse(URL)
    if parsed.scheme!='https' or not parsed.hostname or not parsed.hostname.endswith('.supabase.co') or parsed.path or parsed.query or parsed.fragment or parsed.username or parsed.password:
        raise ArchiveError('URL non valido: utilizzare https://ID-PROGETTO.supabase.co nei Secrets.')
    if KEY.startswith('sb_publishable_'):
        raise ArchiveError('Chiave pubblicabile non valida per questo archivio. Usare la chiave segreta sb_secret_ o service_role legacy.')
    headers={'apikey':KEY,'Content-Type':'application/json','Accept':'application/json','Prefer':'return=representation','User-Agent':'HCM-Server/0.7'}
    if not KEY.startswith('sb_secret_'):
        headers['Authorization']='Bearer '+KEY
    req=Request(URL+'/rest/v1/hcm_archive'+query,data=None if body is None else encode(body).encode(),headers=headers,method=method)
    try:
        with urlopen(req,timeout=20) as response:
            return json.loads(response.read())
    except HTTPError as exc:
        code=''
        try:
            raw=json.loads(exc.read(8192)); candidate=str(raw.get('code',''))
            if re.fullmatch(r'[A-Z0-9_]{1,40}',candidate): code=candidate
        except Exception: pass
        if exc.code==401: hint='Verificare la chiave segreta nei Secrets e che appartenga allo stesso progetto dell’URL.'
        elif exc.code==403: hint='Verificare i permessi di service_role sulla tabella e che la Data API sia abilitata.'
        elif exc.code==404: hint='Verificare URL del progetto, tabella public.hcm_archive e Data API.'
        elif exc.code>=500: hint='Verificare che il progetto Supabase sia attivo e riprovare.'
        else: hint='Verificare configurazione Data API e struttura della tabella.'
        raise ArchiveError(f'HTTP {exc.code} {code}: {hint}') from None
    except (URLError,TimeoutError,OSError):
        raise ArchiveError('Connessione non riuscita: verificare URL, disponibilità del progetto Supabase e rete.') from None
    except (ValueError,TypeError):
        raise ArchiveError('Risposta API non valida: verificare URL e Data API.') from None

def archive_diagnostic(exc):
    if isinstance(exc,ArchiveError): st.caption(str(exc))
    else: st.caption('Archivio o struttura dati non compatibile ('+type(exc).__name__+'). Verificare tabella e payload senza cancellare dati.')


def db_connect():
    DB.parent.mkdir(parents=True,exist_ok=True)
    con=sqlite3.connect(DB,timeout=15)
    con.execute('CREATE TABLE IF NOT EXISTS archive (id INTEGER PRIMARY KEY, revision INTEGER NOT NULL, payload TEXT NOT NULL)')
    return con

def load_archive():
    if MODE=='cloud':
        rows=remote('GET','?id=eq.1&select=revision,payload')
        if not rows: raise ArchiveError('Riga id=1 non trovata in hcm_archive. Verificare che sia presente e che la chiave sia privilegiata.')
        return rows[0]['revision'],rows[0]['payload']
    if MODE=='local':
        from contextlib import closing
        with closing(db_connect()) as con, con:
            con.execute('INSERT OR IGNORE INTO archive VALUES (1,0,?)',(encode({}),))
            rev,payload=con.execute('SELECT revision,payload FROM archive WHERE id=1').fetchone()
        return rev,json.loads(payload)
    return 0,{}

def save_archive(data,revision):
    if MODE=='cloud':
        rows=remote('PATCH',f'?id=eq.1&revision=eq.{revision}',{'revision':revision+1,'payload':json.loads(encode(data))})
        if len(rows)!=1: raise RuntimeError('Conflitto archivio')
    elif MODE=='local':
        from contextlib import closing
        with closing(db_connect()) as con, con:
            cur=con.execute('UPDATE archive SET payload=?, revision=revision+1 WHERE id=1 AND revision=?',(encode(data),revision))
            if cur.rowcount!=1: raise RuntimeError('Conflitto archivio')
    return revision+1

def persist():
    try:
        st.session_state.hcm_revision=save_archive(st.session_state.sites,st.session_state.hcm_revision)
        st.session_state.hcm_saved=encode(st.session_state.sites)
        st.session_state.hcm_flash='Modifiche salvate' if MODE!='session' else 'Modifiche registrate nella sessione'
    except Exception as exc:
        st.error('Salvataggio non riuscito (connessione o modifica concorrente). Scaricare il backup prima di ricaricare l’archivio.')
        archive_diagnostic(exc)
        st.download_button('Scarica modifiche non salvate',encode(st.session_state.sites),'hcm_recupero.json',mime='application/json',key='emergency_backup')
        st.stop()

def init():
    if st.session_state.get('schema_version')!=3:
        try:
            rev,data=load_archive()
            st.session_state.sites=normalize(data) if data else (st.session_state.get('sites') or {s:new_site(t) for s,t in SITES.items()})
            st.session_state.hcm_revision=rev
            st.session_state.schema_version=3
            st.session_state.hcm_saved=encode(st.session_state.sites)
        except Exception as exc:
            st.error('Impossibile aprire l’archivio. Nessun dato è stato sovrascritto.')
            archive_diagnostic(exc)
            if st.button('Riprova connessione',key='retry_archive'): st.rerun()
            st.stop()
    elif MODE!='session' and encode(st.session_state.sites)==st.session_state.hcm_saved:
        try:
            rev,data=load_archive()
            if rev!=st.session_state.hcm_revision:
                st.session_state.sites=normalize(data);st.session_state.hcm_revision=rev;st.session_state.hcm_saved=encode(st.session_state.sites)
        except Exception as exc:
            st.error('Archivio non raggiungibile. Riprova prima di modificare i dati.')
            archive_diagnostic(exc)
            if st.button('Riprova connessione',key='retry_archive'): st.rerun()
            st.stop()
    elif MODE!='session':
        # A failed save must not be silently overwritten by a later edit.
        st.error('Sono presenti modifiche non salvate. Scaricare il backup e ricaricare l’archivio.')
        st.download_button('Scarica recupero',encode(st.session_state.sites),'hcm_recupero.json',mime='application/json')
        if st.button('Ricarica archivio (scarta modifiche locali)'):
            st.session_state.pop('sites',None);st.session_state.schema_version=0;st.rerun()
        st.stop()

ICONS=dict(zip(PAGES,['🏠','📁','📅','🚜','🔍','📋','👥','☑️','🎯','⚠️','💬','📊','🏗️','⚙️']))
init()
def switch_site():
    # Reset explicit form widgets to avoid carrying input across sites.
    for k in list(st.session_state.keys()):
        if k.startswith(('vehicle_','pj_')) or k=='ind_rows' or k.startswith('hquestion_'):
            del st.session_state[k]

with st.sidebar:
    st.title('HCM')
    st.caption('CONSTRUCTION MANAGEMENT')
    if st.session_state.get('hcm_pending_site'):
        st.session_state.hcm_site=st.session_state.pop('hcm_pending_site')
    if st.session_state.get('hcm_site') not in st.session_state.sites: st.session_state.hcm_site=next(iter(st.session_state.sites))
    site=st.selectbox('Cantiere',list(st.session_state.sites),key='hcm_site',on_change=switch_site)
    with st.expander('➕ Nuovo cantiere', expanded=True):
        with st.form('create_site',clear_on_submit=True):
            name=st.text_input('Nome cantiere'); tech=st.selectbox('Tecnologia',['Wind','Solar','BESS','Altro'])
            if st.form_submit_button('Crea cantiere'):
                name=name.strip()
                if not name or any(name.casefold()==n.casefold() for n in st.session_state.sites): st.error('Nome mancante o già presente.')
                else:
                    st.session_state.sites[name]=new_site(tech);persist();switch_site();st.session_state.hcm_pending_site=name;st.rerun()
    page=st.radio('Navigazione',PAGES,label_visibility='collapsed',format_func=lambda p: ICONS.get(p,'')+'  '+p)
    st.caption('v0.7 · '+{'cloud':'Archivio cloud','local':'Archivio locale','session':'Archivio di sessione'}[MODE])
    if PASSWORD and st.button('Esci'):
        st.session_state.clear();st.rerun()
d=st.session_state.sites[site]
st.caption(f'HCM  /  {site}  /  {page}')
st.title(ICONS.get(page,'')+'  '+page)
st.caption(f'{site} · {d["technology"]}')
st.markdown("""
<div style='margin:0.35rem 0 1.25rem 0;padding:1.2rem 1.35rem;border-radius:18px;background:linear-gradient(135deg,#0f2740 0%,#133f5c 45%,#1d5d6b 100%);color:#ffffff;box-shadow:0 10px 24px rgba(16,44,67,.12);border:1px solid rgba(255,255,255,.08);'>
  <div style='display:flex;justify-content:space-between;align-items:flex-start;gap:1rem;flex-wrap:wrap;'>
    <div>
      <div style='font-size:0.78rem;letter-spacing:.14em;text-transform:uppercase;opacity:.72;font-weight:700;'>Integrated portfolio overview</div>
      <div style='font-size:1.55rem;font-weight:700;line-height:1.15;margin-top:.25rem;'>Wind · Solar · BESS</div>
      <div style='font-size:0.98rem;opacity:.88;margin-top:.45rem;max-width:760px;'>Piattaforma unica per la gestione documentale, operativa e HSE dei cantieri, con un'esperienza più chiara, visiva e orientata alle tecnologie di progetto.</div>
    </div>
    <div style='display:flex;gap:.65rem;flex-wrap:wrap;align-items:center;'>
      <div style='background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.14);padding:.8rem 1rem;border-radius:14px;min-width:116px;text-align:center;'>
        <div style='font-size:1.6rem;'>🌬️</div><div style='font-weight:700;margin-top:.2rem;'>Wind</div>
      </div>
      <div style='background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.14);padding:.8rem 1rem;border-radius:14px;min-width:116px;text-align:center;'>
        <div style='font-size:1.6rem;'>☀️</div><div style='font-weight:700;margin-top:.2rem;'>Solar</div>
      </div>
      <div style='background:rgba(255,255,255,.08);border:1px solid rgba(255,255,255,.14);padding:.8rem 1rem;border-radius:14px;min-width:116px;text-align:center;'>
        <div style='font-size:1.6rem;'>🔋</div><div style='font-weight:700;margin-top:.2rem;'>BESS</div>
      </div>
    </div>
  </div>
</div>
""", unsafe_allow_html=True)
if MODE=='session': st.caption('Archivio di sessione · Salvataggio permanente non attivo. Configurare l’archivio prima di inserire informazioni riservate.')
elif MODE=='local': st.caption('Archivio locale attivo. Su Streamlit Cloud la conservazione dopo riavvii non è garantita.')
else: st.caption('Archivio cloud collegato.')
if st.session_state.get('hcm_flash'): st.success(st.session_state.pop('hcm_flash'))

def format_sheet(ws,headers,widths):
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for row in ws.iter_rows():
        for c in row:
            if c.data_type=='f': c.data_type='s'
            c.alignment=Alignment(wrap_text=True,vertical='center'); c.border=Border(bottom=Side(style='thin',color='C7D4DC'))
            if c.row in headers: c.fill=PatternFill('solid',fgColor='C8E2C0'); c.font=Font(bold=True,color='123D58')
    ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0

def download_check(title,record,checks,options,key):
    wb=Workbook(); ws=wb.active; ws.title='Scheda'; ws.append([title,site]); headers=[1]
    for k,v in record.items():
        if k!='Controlli': ws.append([k,str(v)])
    ws.append(['LISTA DI RISCONTRO']); headers.append(ws.max_row); last=None
    for r in checks:
        if last!=r['Sezione']:
            ws.append([r['Sezione'],*options,'Note']); headers.append(ws.max_row); last=r['Sezione']
        ws.append([r['Controllo'],*['X' if r['Esito']==o else '' for o in options],r['Note']])
    ws.append(['Firma responsabile','']); ws.append(['Firma HSE / preposto',''])
    if key=='prejob_sheet':
        for worker in str(record.get('Lavoratori','')).splitlines(): ws.append([worker,'Firma:'])
    format_sheet(ws,headers,[65,18,18,18,45]); out=BytesIO(); wb.save(out); st.download_button('⬇ Scarica scheda compilata',out.getvalue(),key+'.xlsx',key=key)

def company_input():
    return st.selectbox('Impresa',d['companies'],index=None,placeholder='Seleziona impresa') if d['companies'] else st.text_input('Impresa (da censire in Amministrazione cantiere)')

def workbook(title, rows, columns=None):
    wb=Workbook(); ws=wb.active; ws.title='Registro'
    cols=columns or list(dict.fromkeys(k for r in rows for k in r)) or ['ID','Data','Descrizione']
    ws.append([title]); ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(cols))
    ws.append(['Cantiere: '+site]); ws.merge_cells(start_row=2,start_column=1,end_row=2,end_column=len(cols))
    ws.append(cols)
    for r in rows:
        ws.append([str(r.get(c,'')) if isinstance(r.get(c), (list,dict)) else r.get(c,'') for c in cols])
    for row in ws.iter_rows():
        for cell in row:
            if cell.data_type=='f': cell.data_type='s'
            cell.alignment=Alignment(vertical='center',wrap_text=True)
            if cell.row in (1,3):
                cell.fill=PatternFill('solid',fgColor='123D58' if cell.row==1 else 'D7E9DF'); cell.font=Font(bold=True,color='FFFFFF' if cell.row==1 else '123D58')
    for i,c in enumerate(cols,1): ws.column_dimensions[get_column_letter(i)].width=min(48,max(16,len(c)+4))
    ws.freeze_panes='A4'; ws.auto_filter.ref=f'A3:{get_column_letter(len(cols))}{max(3,ws.max_row)}'
    ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    out=BytesIO(); wb.save(out); return out.getvalue()


def sheet_bytes(wb):
    out=BytesIO(); wb.save(out); return out.getvalue()

def safe_cells(ws):
    for row in ws.iter_rows():
        for c in row:
            if c.data_type=='f': c.data_type='s'

def planning_export(rows,start,end):
    # Provisional graphical export, until the original weekly template is supplied.
    from openpyxl import load_workbook
    wb=load_workbook(BytesIO(workbook('Registro sinottico',rows,COLS)))
    ws=wb.create_sheet('Sinottico',0)
    days=[start+timedelta(days=i) for i in range((end-start).days)]
    ws.append(['SINOTTICO OPERATIVO | '+site]); ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=8+len(days))
    ws.append(['Periodo',str(start)+' – '+str(end-timedelta(days=1))]); ws.merge_cells('B2:H2')
    ws.append(COLS+days)
    palette=['1666AD','008C83','8A6BC0','D79A29','476C88']; colors={c:palette[i%len(palette)] for i,c in enumerate(dict.fromkeys(r['Impresa'] for r in rows))}
    for r in rows:
        a=date.fromisoformat(str(r['Inizio'])[:10]); b=date.fromisoformat(str(r['Fine'])[:10]); ws.append([r.get(c,'') for c in COLS]+['●' if a<=day<=b else '' for day in days]); n=ws.max_row
        for i,day in enumerate(days,9):
            if a<=day<=b:
                cell=ws.cell(n,i);cell.fill=PatternFill('solid',fgColor=colors[r['Impresa']]);cell.font=Font(color='FFFFFF',bold=True);cell.alignment=Alignment(horizontal='center',vertical='center')
    format_sheet(ws,[1,3],[24,40,20,15,15,12,30,28]+[12]*len(days))
    for c in ws[3][8:]: c.number_format='ddd dd/mm';c.alignment=Alignment(horizontal='center',wrap_text=True)
    for row in ws.iter_rows(min_row=4,min_col=9):
        for c in row: c.alignment=Alignment(horizontal='center',vertical='center')
    ws.freeze_panes='I4';ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A3;ws.print_title_rows='1:3';safe_cells(ws)
    return sheet_bytes(wb)

def vehicle_export(record):
    wb=Workbook();ws=wb.active;ws.title='Guida ispezione veicolo';headers=[1,3,9,14]
    ws.append(['HCM | MACCHINARIO','Guida Ispezione Veicolo','Versione','0','Data',str(record.get('Data',''))])
    ws.append(['Codice macchinario',record.get('Codice',''),'Cantiere',site,'Impresa',record.get('Impresa','')])
    ws.append(['Verifiche mensili prima dell’utilizzo']);ws.merge_cells('A3:F3')
    ws.append(['Dichiarazione contrattuale',record.get('Ruolo',''),'Macchina operatrice',record.get('Mezzo',''),'Foto / riferimento',record.get('Foto','')])
    ws.append(['Responsabile macchina',record.get('Responsabile',''),'Responsabile HSE',record.get('HSE',''),'HSE struttura in sito',record.get('HSE sito','')])
    ws.append(['Firma','','Firma','','Firma',''])
    ws.append(['Data approvazione / validità',record.get('Approvazione / validità',''),'Approvato fino al',record.get('Validità fino al','')])
    ws.append(['Proprietà',record.get('Proprietà',''),'Nolo',record.get('Nolo',''),'Ruolo',record.get('Ruolo','')])
    ws.append(['IDENTIFICAZIONE E DOCUMENTAZIONE']);ws.merge_cells('A9:F9')
    ws.append(['Casa costruttrice',record.get('Costruttore',''),'Modello',record.get('Modello',''),'N° serie',record.get('Serie','')])
    ws.append(['Documentazione e manutenzione',record.get('Documentazione','')]);ws.merge_cells('B11:F11')
    ws.append(['Note generali',record.get('Note','')]);ws.merge_cells('B12:F12')
    ws.append([]);ws.append(['LISTA DI RISCONTRO']);ws.merge_cells('A14:F14')
    if record.get('Verifiche documentali'):
        ws.append(['VERIFICHE DOCUMENTALI']);headers.append(ws.max_row);ws.merge_cells(start_row=ws.max_row,start_column=1,end_row=ws.max_row,end_column=6)
        for label,value in record['Verifiche documentali'].items(): ws.append([label,value])
    checks=record.get('Controlli',[])
    for group in dict.fromkeys([*VEHICLE_GROUPS,*[c['Sezione'] for c in checks]]):
        ws.append([group,'Controllo','OK','NO','NA','Note']);headers.append(ws.max_row)
        for c in [x for x in checks if x['Sezione']==group]:
            ws.append(['',c['Controllo'],*['X' if c['Esito']==v else '' for v in ['OK','NO','NA']],c.get('Note','')])
    format_sheet(ws,headers,[28,56,20,20,24,42]);ws.page_setup.orientation='landscape';ws.print_title_rows='1:3';ws.freeze_panes='C15';safe_cells(ws)
    return sheet_bytes(wb)

def inspection_rows(record):
    if isinstance(record.get('Controlli'),list): return record['Controlli']
    return [{'Sezione':'Controlli precedenti','Controllo':k,'Esito':v,'Note':'','Azione ID':''} for k,v in record.items() if isinstance(v,str) and v in ('Conforme','Non conforme','N/A','Non verificato')]

def inspection_export(record,actions):
    wb=Workbook();ws=wb.active;ws.title='Sopralluogo HSE';headers=[1]
    ws.append(['HCM | VERBALE SOPRALLUOGO HSE']);ws.merge_cells('A1:G1')
    for k,v in [('Cantiere',site),*[(k,record.get(k,'')) for k in ['ID','Data','Impresa','Area','Attività','Verificatore','Riferimento POS','Note']]]:
        ws.append([k,str(v)]);ws.merge_cells(start_row=ws.max_row,start_column=2,end_row=ws.max_row,end_column=7)
    ws.append(['Sezione','Controllo','Conforme','Non conforme','N/A','Note / evidenze','Azione ID']);headers.append(ws.max_row)
    for c in inspection_rows(record):
        ws.append([c['Sezione'],c['Controllo'],*['X' if c['Esito']==v else '' for v in ['Conforme','Non conforme','N/A']],c.get('Note',''),c.get('Azione ID','')])
    ws.append(['Firma verificatore','','Firma referente impresa']);format_sheet(ws,headers,[32,70,14,16,12,50,20]);ws.page_setup.orientation='landscape'
    a=wb.create_sheet('Azioni collegate');cols=['ID','Fonte','Impresa','Descrizione','Responsabile','Scadenza','Stato','Evidenza'];a.append(cols)
    ids={c.get('Azione ID') for c in inspection_rows(record)}
    for r in actions:
        if r.get('ID') in ids or (r.get('Sopralluogo ID') and r.get('Sopralluogo ID')==record.get('ID')): a.append([str(r.get(k,'')) for k in cols])
    format_sheet(a,[1],[20,25,28,72,32,18,18,48]);a.freeze_panes='A2';safe_cells(ws);safe_cells(a);return sheet_bytes(wb)


def download(title, rows, key, columns=None):
    st.download_button('⬇  Scarica Excel · '+title,workbook(title,rows,columns),key+'.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',key='xlsx_'+key)

def records(key):
    rows=d[key]
    if rows:
        df=pd.DataFrame(rows)
        st.dataframe(df,hide_index=True,use_container_width=True)
        st.download_button('Esporta CSV',df.to_csv(index=False).encode('utf-8-sig'),f'{key}.csv',key='dl_'+key)
    else: st.info('Nessuna registrazione presente.')
    download(page,rows,key)

def add(key,values):
    if 'Impresa' in values and not values['Impresa']: st.error('Indicare impresa.'); return
    d[key].append({'ID':uuid4().hex[:10],**values}); st.success('Registrazione aggiunta.')

def action(source,company,description):
    d['actions'].append({'ID':uuid4().hex[:10],'Fonte':source,'Impresa':company,'Descrizione':description,'Scadenza':TODAY+timedelta(days=7),'Stato':'Aperta'})

def link(label):
    url=d['links'].get(label,'')
    if url.startswith('https://'): st.link_button(label,url)
    else: st.caption(label+' · Collegamento da configurare')

def metrics():
    cols=st.columns(4)
    for c,(k,v) in zip(cols,[('Attività pianificate',len(d['planning'])),('Induction registrate',len(d['induction'])),('Controlli mezzi',len(d['vehicles'])),('Azioni aperte',sum(a['Stato']!='Chiusa' for a in d['actions']))]): c.metric(k,v)

if page=='Home':
    metrics()
    a,b=st.columns(2)
    with a:
        with st.container(border=True):
            st.subheader('Anagrafica cantiere'); st.write('Tecnologia:',d['technology']); st.write('Contratto:',d['contract']); st.write('Imprese:',', '.join(d['companies']))
            link('PSC');link('PEE');link('SharePoint')
    with b:
        with st.container(border=True):
            st.subheader('Referenti'); st.table(pd.DataFrame(d['contacts'].items(),columns=['Ruolo','Referente']))
    st.subheader('Imprese e POS')
    for company in d['companies']: link('POS · '+company)
    download('Anagrafica',[{'Campo':k,'Valore':v} for k,v in {'Cantiere':site,'Tecnologia':d['technology'],'Contratto':d['contract'],**d['contacts'],'Imprese':', '.join(d['companies'])}.items()],'home')
elif page=='Archivio documentale':
    for label in ['SharePoint','PSC','PEE','Sinottici','Verbali CSE','Checklist','Induction','Eventi HSE']+['POS · '+c for c in d['companies']]: link(label)
    download('Archivio documentale',[{'Documento':k,'URL':v} for k,v in d['links'].items()],'archive',['Documento','URL'])
elif page=='Sinottici':
    st.subheader('Pianificazione interattiva')
    st.caption('Impresa mancante? Aggiungila in Amministrazione cantiere, poi torna al sinottico.')
    c1,c2,c3=st.columns(3); ref=c1.date_input('Data di riferimento',TODAY); view=c2.selectbox('Vista',['Settimana','Giorno','Mese']); companies=c3.multiselect('Imprese',d['companies'],default=d['companies'])
    if view=='Settimana': start=ref-timedelta(days=ref.weekday()); end=start+timedelta(days=7)
    elif view=='Giorno': start=ref; end=ref+timedelta(days=1)
    else: start=ref.replace(day=1); end=(start.replace(day=28)+timedelta(days=4)).replace(day=1)
    if d['planning']:
        df=pd.DataFrame(d['planning']); df['Inizio']=pd.to_datetime(df['Inizio']); df['Fine']=pd.to_datetime(df['Fine']); df=df[(df.Impresa.isin(companies or list(df.Impresa.unique())))&(df.Inizio<pd.Timestamp(end))&(df.Fine>=pd.Timestamp(start))].copy()
        if not df.empty:
            df['Fine grafico']=df.Fine+pd.Timedelta(days=1); df['Riga']=df.Area+' · '+df.Attività
            fig=px.timeline(df,x_start='Inizio',x_end='Fine grafico',y='Riga',color='Impresa',custom_data=['Attività','Area','Impresa','Lavoratori','Mezzi','POS','Inizio','Fine'],color_discrete_sequence=['#1666ad','#008c83','#8a6bc0','#d79a29'])
            fig.update_traces(hovertemplate='<b>%{customdata[0]}</b><br>Area: %{customdata[1]}<br>Impresa: %{customdata[2]}<br>Lavoratori: %{customdata[3]}<br>Mezzi: %{customdata[4]}<br>POS: %{customdata[5]}<br>Dal %{customdata[6]|%d/%m} al %{customdata[7]|%d/%m}<extra></extra>')
            fig.update_yaxes(autorange='reversed',title='');fig.update_xaxes(range=[start,end],title='',tickformat='%a %d/%m');fig.update_layout(height=max(330,65*len(df)+130),paper_bgcolor='white',plot_bgcolor='white',legend_title='',margin=dict(l=10,r=10,t=20,b=20));st.plotly_chart(fig,use_container_width=True)
            for i,a in enumerate(df.to_dict('records')):
                for b in df.iloc[i+1:].to_dict('records'):
                    if a['Area']==b['Area'] and a['Impresa']!=b['Impresa'] and max(a['Inizio'],b['Inizio'])<=min(a['Fine'],b['Fine']): st.warning(f"Potenziale sovrapposizione: {a['Area']} · {a['Impresa']} / {b['Impresa']}")
            st.dataframe(df[COLS],hide_index=True,use_container_width=True)
        else: st.info('Nessuna attività nel periodo selezionato.')
    selected_rows=[r for r in d['planning'] if (not companies or r['Impresa'] in companies) and r['Inizio']<end and r['Fine']>=start]
    st.download_button('⬇ Scarica sinottico grafico del periodo',planning_export(selected_rows,start,end),'sinottico_periodo.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    download('Registro completo sinottici',d['planning'],'planning',COLS)
    with st.expander('Aggiungi attività'):
        with st.form(site+'::planning'):
            company=company_input(); activity=st.text_input('Attività'); area=st.text_input('Area'); begin=st.date_input('Inizio',ref); finish=st.date_input('Fine',ref); workers=st.number_input('Numero lavoratori',min_value=0,step=1); machines=st.text_input('Mezzi'); pos=st.text_input('Riferimento POS')
            if st.form_submit_button('Salva attività'):
                if not company or not activity.strip() or not area.strip() or finish<begin: st.error('Compilare attività e area; verificare le date.')
                else: d['planning'].append(dict(zip(COLS,[company,activity.strip(),area.strip(),begin,finish,workers,machines,pos]))); persist(); st.rerun()
    with st.expander('Importa sinottico Excel'):
        buffer=BytesIO();pd.DataFrame(columns=COLS).to_excel(buffer,index=False);st.download_button('Scarica modello Excel',buffer.getvalue(),'modello_sinottico.xlsx')
        upload=st.file_uploader('File Excel conforme al modello',type=['xlsx'])
        if upload and st.button('Valida e importa'):
            try:
                frame=pd.read_excel(upload);missing=set(COLS)-set(frame.columns)
                if missing: raise ValueError('Colonne mancanti: '+', '.join(sorted(missing)))
                batch=[]
                for _,r in frame.iterrows():
                    if any(pd.isna(r[k]) for k in ['Impresa','Attività','Area','Inizio','Fine','Lavoratori']):raise ValueError('Campi obbligatori mancanti')
                    matches=[c for c in d['companies'] if company_key(c)==company_key(r.Impresa)]
                    if len(matches)!=1:raise ValueError('Impresa non censita o ambigua: '+str(r.Impresa)+'. Verificare Amministrazione cantiere.')
                    a=pd.to_datetime(r.Inizio,errors='raise').date();b=pd.to_datetime(r.Fine,errors='raise').date();n=float(r.Lavoratori)
                    if b<a or n<0 or not n.is_integer():raise ValueError('Date o numero lavoratori non validi')
                    batch.append(dict(zip(COLS,[matches[0],str(r.Attività).strip(),str(r.Area).strip(),a,b,int(n),'' if pd.isna(r.Mezzi) else str(r.Mezzi),'' if pd.isna(r.POS) else str(r.POS)])))
                d['planning'].extend([r for r in batch if r not in d['planning']]);st.success('Importazione completata.');persist();st.rerun()
            except Exception as e:st.error(f'Importazione annullata: {e}')
elif page=='Induction':
    st.subheader('Registro induction lavoratori')
    st.caption('Intestazione sessione, elenco partecipanti e spazio firma da compilare sul registro stampato.')
    with st.form(site+'::induction'):
        a,b,c=st.columns(3); day=a.date_input('Data'); hour=b.time_input('Ora'); location=c.text_input('Sito / area')
        trainer=st.text_input('Animator / formatore'); doc=st.text_input('Codice documento'); topics=st.text_area('Argomenti trattati')
        participants=st.data_editor(pd.DataFrame([{'Nome':'','Appaltatore':'','ID lavoratore':'','Firma':''}]),num_rows='dynamic',hide_index=True,column_config={'Firma':st.column_config.TextColumn('Firma (su carta)',disabled=True),**({'Appaltatore':st.column_config.SelectboxColumn('Appaltatore',options=d['companies'])} if d['companies'] else {})},key='ind_rows')
        if st.form_submit_button('Registra sessione'):
            rows=[r for r in participants.fillna('').to_dict('records') if str(r['Nome']).strip()]
            if not trainer.strip() or not rows or any(not str(r['Appaltatore']).strip() or not str(r['ID lavoratore']).strip() for r in rows): st.error('Compilare formatore, nome, appaltatore e ID per ogni partecipante.')
            else:
                sid=uuid4().hex[:10]
                for r in rows: d['induction'].append({'Sessione':sid,'Data':day,'Ora':str(hour),'Sito':location,'Animator':trainer,'Codice documento':doc,'Argomenti':topics,**r})
                st.success('Sessione registrata.')
    records('induction')
    if d['induction']:
        sid=st.selectbox('Sessione da stampare',list(dict.fromkeys(r['Sessione'] for r in d['induction'])))
        rows=[r for r in d['induction'] if r['Sessione']==sid]; first=rows[0]
        wb=Workbook(); ws=wb.active; ws.title='Induction'; ws.append(['SICUREZZA','CONSENSO INDUCTION LAVORATORI','Ed. / Rev.','Codice documento']); ws.append(['',site,'',first['Codice documento']]); ws.append(['Data',str(first['Data']),'Ora',first['Ora']]); ws.append(['Sito',first['Sito']]); ws.append(['Argomenti trattati',first['Argomenti']]); ws.append(['NOME','APPALTATORE','ID','FIRMA'])
        for r in rows: ws.append([r['Nome'],r['Appaltatore'],r['ID lavoratore'],''])
        for _ in range(max(0,12-len(rows))): ws.append(['','','',''])
        ws.append(['Animator',first['Animator']]); format_sheet(ws,[1,6],[34,42,22,24]); out=BytesIO(); wb.save(out); st.download_button('⬇ Scarica registro sessione',out.getvalue(),'induction_'+sid+'.xlsx')
elif page=='Checklist mezzi':
    groups=['Cabina','Impianto idraulico','Accesso','Segnalazioni e allarmi','Carrozzeria','Trazione']
    st.caption('Scheda strutturata per sezioni; inserire i controlli approvati. Nessun esito equivale a un’autorizzazione.')
    with st.form(site+'::vehicle'):
        a,b,c=st.columns(3); company=company_input(); vehicle=a.text_input('Macchina operatrice'); code=b.text_input('Codice macchinario'); day=c.date_input('Data verifica')
        a,b,c=st.columns(3); maker=a.text_input('Casa costruttrice'); model=b.text_input('Modello'); serial=c.text_input('Numero serie')
        a,b,c=st.columns(3); owner=a.text_input('Proprietà'); rental=b.selectbox('Nolo',['','Caldo','Freddo','Non applicabile']); role=c.selectbox('Ruolo',['','Appaltatore principale','Subappaltatore','Terzo'])
        inspector=st.text_input('Responsabile macchina / verificatore'); hse=st.text_input('Responsabile HSE'); sitehse=st.text_input('HSE struttura in sito'); approval=st.text_input('Data approvazione / validità (se applicabile)'); photo=st.text_input('Riferimento foto'); valid_until=st.text_input('Approvato fino al (se applicabile)'); docs=st.text_area('Documentazione e manutenzione'); doc_checks={}
        for label in ['Manuale operatore','Certificato di conformità','Libretto di manutenzione','Piano di manutenzione','Elenco interventi','Interventi presi in carico','Interventi non eseguiti','Interventi non eseguiti presi in carico']:
            doc_checks[label]=st.selectbox(label,['Da verificare','Sì','No','N/A'],key='vehicle_doc_'+label)
        checks=[]
        for g in groups:
            st.markdown('**'+g+'**')
            frame=st.data_editor(pd.DataFrame([{'Controllo':q,'Esito':'','Note':''} for q in VEHICLE_GROUPS[g]]),num_rows='dynamic',hide_index=True,key='vehicle_'+g,column_config={'Esito':st.column_config.SelectboxColumn('Esito',options=['OK','NO','NA'])})
            checks.extend({'Sezione':g,**r} for r in frame.fillna('').to_dict('records') if str(r['Controllo']).strip())
        notes=st.text_area('Note generali')
        if st.form_submit_button('Registra controllo'):
            if not all([company,vehicle.strip(),code.strip(),inspector.strip()]) or not checks or any(r['Esito'] not in ['OK','NO','NA'] for r in checks): st.error('Compilare dati e almeno un controllo con esito.')
            else:
                add('vehicles',{'Impresa':company,'Mezzo':vehicle,'Codice':code,'Data':day,'Costruttore':maker,'Modello':model,'Serie':serial,'Proprietà':owner,'Nolo':rental,'Ruolo':role,'Responsabile':inspector,'HSE':hse,'HSE sito':sitehse,'Approvazione / validità':approval,'Foto':photo,'Validità fino al':valid_until,'Documentazione':docs,'Verifiche documentali':doc_checks,'Controlli':checks,'Note':notes})
                for r in checks:
                    if r['Esito']=='NO': action('Checklist mezzi',company,code+' · '+r['Controllo'])
    records('vehicles')
    if d['vehicles']:
        r=st.selectbox('Scheda da scaricare',d['vehicles'],format_func=lambda x:x['Codice']+' · '+str(x['Data']))
        st.download_button('⬇ Scarica scheda mezzo strutturata',vehicle_export(r),'scheda_mezzo.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        with st.expander('Formato precedente'):
            download_check('Guida ispezione veicolo',r,r['Controlli'],['OK','NO','NA'],'vehicle_sheet')
elif page=='Pre-Job Check':
    st.caption('Modulo distinto dal sinottico. Compilare con i controlli approvati; le firme restano da acquisire.')
    with st.form(site+'::prejob'):
        company=company_input(); a,b,c=st.columns(3); day=a.date_input('Data'); hour=b.time_input('Ora'); area=c.text_input('Area impianto'); activity=st.text_area('Descrizione attività'); ptw=st.text_input('Riferimento PTW / POS'); supervisor=st.text_input('Preposto lavori impresa'); workers=st.text_area('Lavoratori (uno per riga)')
        checks=[]
        for g in ['Documentazione safety','Organizzazione attività','Ambiente di lavoro, interferenze, ordine e pulizia','Metodologia di lavoro','Verifica DPI/DPC ed attrezzature']:
            st.markdown('**'+g+'**'); frame=st.data_editor(pd.DataFrame([{'Controllo':'','Esito':'','Note':''}]),num_rows='dynamic',hide_index=True,key='pj_'+g,column_config={'Esito':st.column_config.SelectboxColumn('Esito',options=['SI','NO','NA'])}); checks.extend({'Sezione':g,**r} for r in frame.fillna('').to_dict('records') if str(r['Controllo']).strip())
        notes=st.text_area('Note'); outcome=st.selectbox('Esito dichiarato',['Non definito','Positivo','Negativo'])
        if st.form_submit_button('Registra Pre-Job'):
            if not company or not activity.strip() or not supervisor.strip() or not checks or any(r['Esito'] not in ['SI','NO','NA'] for r in checks): st.error('Completare dati e controlli.')
            elif outcome=='Positivo' and any(r['Esito']=='NO' for r in checks): st.error('Esito positivo incompatibile con risposte NO.')
            else: add('prejob',{'Impresa':company,'Data':day,'Ora':str(hour),'Area':area,'Attività':activity,'PTW/POS':ptw,'Preposto':supervisor,'Lavoratori':workers,'Controlli':checks,'Note':notes,'Esito dichiarato':outcome})
    records('prejob')
    if d['prejob']:
        r=st.selectbox('Pre-Job da scaricare',d['prejob'],format_func=lambda x:x['Attività']+' · '+str(x['Data'])); download_check('PRE-JOB CHECK',r,r['Controlli'],['SI','NO','NA'],'prejob_sheet')
elif page=='Sopralluoghi HSE':
    st.subheader('🔍 Sopralluogo operativo')
    st.caption('Seleziona tutte le attività osservate: il questionario si adatta alle lavorazioni. Verificare sempre PSC, POS e procedure applicabili; il questionario è una base da validare.')
    company=company_input(); a,b,c=st.columns(3);area=a.text_input('Area');day=b.date_input('Data sopralluogo');inspector=c.text_input('Verificatore')
    categories=st.multiselect('1 · Tipologie di attività',list(QUESTIONS),key='hquestion_categories')
    custom=st.text_area('Descrizione altre attività / controlli aggiuntivi (una domanda per riga)',key='hquestion_custom') if 'Altro' in categories else ''
    pos=st.text_input('Riferimento POS / procedura')
    if categories:
        st.markdown('### 2 · Lista di riscontro')
        with st.form(site+'::inspection_dynamic'):
            checks=[]
            groups=[('Verifiche generali',GENERAL)]+[(g,QUESTIONS[g]) for g in categories if g!='Altro']
            if 'Altro' in categories: groups.append(('Altro',[q.strip() for q in custom.splitlines() if q.strip()]))
            for group,questions in groups:
                st.markdown('**'+group+'**')
                for i,q in enumerate(questions):
                    k='hquestion_'+site+'_'+group+'_'+str(i)+'_'+q
                    st.markdown(q)
                    a,b=st.columns([2,3]);v=a.radio('Esito',['Non verificato','Conforme','Non conforme','N/A'],horizontal=True,key=k,label_visibility='collapsed');n=b.text_input('Note / evidenza / azione proposta',key=k+'_note')
                    checks.append({'Sezione':group,'Controllo':q,'Esito':v,'Note':n,'Azione ID':''})
            notes=st.text_area('Note generali');owner=st.text_input('Responsabile azioni (se non definito: da assegnare)');due=st.date_input('Scadenza azioni',TODAY+timedelta(days=7))
            if st.form_submit_button('💾 Salva sopralluogo e genera azioni',type='primary'):
                if not company or not area.strip() or not inspector.strip() or ('Altro' in categories and not custom.strip()) or any(c['Esito']=='Non verificato' for c in checks): st.error('Completare impresa, area, verificatore, eventuali altri controlli e tutti gli esiti.')
                elif any(c['Esito']=='Non conforme' and not c['Note'].strip() for c in checks): st.error('Descrivere l’evidenza per ogni non conformità.')
                else:
                    sid=uuid4().hex[:10]; linked=[]
                    for c in checks:
                        if c['Esito']=='Non conforme':
                            aid=uuid4().hex[:10];c['Azione ID']=aid
                            linked.append({'ID':aid,'Fonte':'Sopralluogo HSE','Sopralluogo ID':sid,'Impresa':company,'Area':area,'Descrizione':area+' · '+c['Sezione']+' · '+c['Controllo']+' · '+c['Note'],'Responsabile':owner.strip() or 'Da assegnare','Scadenza':due,'Stato':'Aperta'})
                    d['inspections'].append({'ID':sid,'Impresa':company,'Attività':' / '.join(categories),'Area':area,'Data':day,'Verificatore':inspector,'Riferimento POS':pos,'Controlli':checks,'Note':notes});d['actions'].extend(linked)
                    persist();st.success(f'Sopralluogo salvato. Azioni generate: {len(linked)}.')
    else: st.info('Seleziona almeno una tipologia di attività per generare le domande.')
    st.markdown('### 3 · Archivio e download')
    records('inspections')
    if d['inspections']:
        r=st.selectbox('Sopralluogo da scaricare',list(reversed(d['inspections'])),format_func=lambda x:str(x.get('Data',''))+' · '+str(x.get('Area',''))+' · '+str(x.get('Impresa',''))+' · '+str(x.get('ID','')))
        st.download_button('⬇ Scarica sopralluogo completo e azioni collegate',inspection_export(r,d['actions']),'sopralluogo_'+str(r.get('ID','storico'))+'.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
elif page=='Gestionale CSE':
    with st.form(site+'::cse'):
        kind=st.selectbox('Tipologia',['Verbale coordinamento','Verbale sopralluogo']);number=st.text_input('Numero verbale');day=st.date_input('Data');company=company_input();summary=st.text_area('Contenuto');url=st.text_input('Link documento SharePoint');prescription=st.text_area('Prescrizione da tracciare (facoltativa)')
        if st.form_submit_button('Registra verbale'):
            if not company or not number.strip() or not summary.strip():st.error('Inserire numero e contenuto.')
            else:
                add('cse',{'Tipo':kind,'Numero':number,'Data':day,'Impresa':company,'Contenuto':summary,'Link':url});
                if prescription.strip():action(kind,company,prescription)
    records('cse')
elif page=='Action Tracker':
    with st.form(site+'::new_action'):
        company=company_input();description=st.text_area('Azione');owner=st.text_input('Responsabile');due=st.date_input('Scadenza',TODAY+timedelta(days=7))
        if st.form_submit_button('Inserisci azione'):
            if not company or not description.strip() or not owner.strip():st.error('Inserire azione e responsabile.')
            else:add('actions',{'Fonte':'Manuale','Impresa':company,'Descrizione':description,'Responsabile':owner,'Scadenza':due,'Stato':'Aperta'})
    if d['actions']:
        selected=st.selectbox('Azione da aggiornare',d['actions'],format_func=lambda x:x['ID']+' · '+x['Descrizione']);status=st.selectbox('Nuovo stato',['Aperta','In corso','Chiusa']);evidence=st.text_input('Evidenza / nota di aggiornamento');owner=st.text_input('Responsabile',selected.get('Responsabile',''))
        if st.button('Aggiorna azione'):
            if status=='Chiusa' and not evidence.strip():st.error('Inserire evidenza di chiusura.')
            else:selected.update({'Stato':status,'Evidenza':evidence,'Responsabile':owner});st.success('Aggiornata.')
    records('actions')
elif page in ['Eventi HSE','Toolbox Talk']:
    key='events' if page=='Eventi HSE' else 'toolbox'
    with st.form(site+'::'+key):
        company=company_input();kind=st.selectbox('Tipologia',['Near miss','Infortunio','Stop Work','Evento ambientale','Altro'] if key=='events' else ['Toolbox Talk','Sensibilizzazione']);day=st.date_input('Data');area=st.text_input('Area');description=st.text_area('Descrizione')
        if st.form_submit_button('Registra'):
            if not company or not description.strip():st.error('Inserire descrizione.')
            else:add(key,{'Impresa':company,'Tipo':kind,'Data':day,'Area':area,'Descrizione':description})
    records(key)
elif page=='Dashboard':
    metrics();st.subheader('Azioni per stato')
    if d['actions']:st.bar_chart(pd.Series([a['Stato'] for a in d['actions']]).value_counts())
    st.subheader('Riepilogo registri');summary=[{'Registro':k,'Registrazioni':len(d[k])} for k in ['planning','induction','vehicles','inspections','cse','actions','events','toolbox','prejob']]; st.dataframe(pd.DataFrame(summary),hide_index=True); download('Dashboard',summary,'dashboard')
elif page=='Amministrazione cantiere':
    st.subheader('🏗️ Modifica cantiere')
    st.caption('Aggiorna l’anagrafica del cantiere selezionato in qualsiasi momento. I registri esistenti vengono conservati.')
    with st.form(site+'::admin_anagrafica'):
        name=st.text_input('Nome cantiere',site)
        technologies=list(dict.fromkeys(['Wind','Solar','BESS','Altro',d['technology']]))
        tech=st.selectbox('Tecnologia',technologies,index=technologies.index(d['technology']))
        contract=st.text_input('Contratto',d['contract'])
        st.markdown('**Referenti di cantiere**')
        contacts={k:st.text_input(k,v) for k,v in d['contacts'].items()}
        if st.form_submit_button('Salva anagrafica',type='primary'):
            name=name.strip()
            if not name or any(n!=site and n.casefold()==name.casefold() for n in st.session_state.sites):
                st.error('Nome mancante o già utilizzato da un altro cantiere.')
            else:
                d.update(technology=tech,contract=contract,contacts=contacts)
                if name!=site:
                    st.session_state.sites={name if k==site else k:v for k,v in st.session_state.sites.items()}
                persist()
                if name!=site:
                    switch_site();st.session_state.hcm_pending_site=name
                st.rerun()
    st.divider()
    st.subheader('🏢 Imprese del cantiere')
    st.caption('Aggiungi una o più imprese: saranno disponibili immediatamente nelle sezioni operative.')
    if d['companies']:
        st.dataframe(pd.DataFrame({'Impresa':d['companies']}),hide_index=True,use_container_width=True)
    else:
        st.info('Nessuna impresa censita.')
    with st.form(site+'::admin_companies',clear_on_submit=True):
        raw=st.text_area('Nuove imprese (una per riga)',placeholder='Ragione sociale')
        if st.form_submit_button('Aggiungi imprese',type='primary'):
            additions=merge_companies(d['companies'],raw.splitlines())
            if not additions: st.warning('Nessuna nuova impresa da aggiungere.')
            else:
                d['companies'].extend(additions);persist();st.rerun()
    if d['companies']:
        with st.expander('Correggi o rimuovi un’impresa non utilizzata'):
            selected=st.selectbox('Impresa da modificare',d['companies'],key=site+'::admin_selected_company')
            used=company_in_use(d,selected)
            if used:
                st.info('Impresa collegata a registrazioni o POS: mantenuta per preservare lo storico. Puoi aggiungere altre imprese senza limitazioni.')
            else:
                with st.form(site+'::admin_edit_company'):
                    replacement=st.text_input('Nuova denominazione',selected)
                    remove=st.checkbox('Rimuovi questa impresa dall’elenco')
                    if st.form_submit_button('Conferma modifica'):
                        replacement=replacement.strip()
                        if remove or (replacement and not any(c!=selected and company_key(c)==company_key(replacement) for c in d['companies'])):
                            d['companies']=[replacement if c==selected else c for c in d['companies'] if not (remove and c==selected)]
                            d['links'].pop('POS · '+selected,None)
                            persist();st.rerun()
                        else: st.error('Nome mancante o duplicato.')
    st.divider()
    st.subheader('📁 Documenti e collegamenti')
    with st.form(site+'::admin_links'):
        labels=list(dict.fromkeys(['SharePoint','PSC','PEE','Sinottici','Verbali CSE','Checklist','Induction','Eventi HSE']+['POS · '+c for c in d['companies']]+list(d['links'])))
        links={k:st.text_input(k,d['links'].get(k,'')) for k in labels}
        if st.form_submit_button('Salva collegamenti',type='primary'):
            if any(v.strip() and not v.strip().startswith('https://') for v in links.values()): st.error('Utilizzare collegamenti HTTPS.')
            else:
                d['links'].update({k:v.strip() for k,v in links.items()});persist();st.rerun()
    download('Amministrazione cantiere',[{'Campo':k,'Valore':v} for k,v in {'Cantiere':site,'Tecnologia':d['technology'],'Contratto':d['contract'],'Imprese':', '.join(d['companies']),**d['contacts'],**d['links']}.items()],'admin')
elif page=='Configurazione':
    st.info('Per modificare anagrafica, imprese, referenti e collegamenti, apri Amministrazione cantiere nel menu laterale.')
    download('Configurazione',[{'Campo':k,'Valore':v} for k,v in {'Contratto':d['contract'],**d['contacts'],**d['links']}.items()],'config')

    st.divider(); st.subheader('💾 Archivio e backup')
    st.download_button('Scarica backup completo di tutti i cantieri',encode(st.session_state.sites),'hcm_backup.json',mime='application/json')
    uploaded=st.file_uploader('Ripristina backup JSON',type=['json'],key='backup_upload')
    confirm=st.checkbox('Confermo la sostituzione di tutti i cantieri e registri')
    if st.button('Ripristina archivio',disabled=not(uploaded and confirm)):
        try:
            if uploaded.size>20_000_000: raise ValueError('Backup troppo grande')
            restored=normalize(json.loads(uploaded.getvalue()))
        except Exception:
            st.error('Backup non valido. Archivio invariato.')
        else:
            st.session_state.sites=restored;persist();switch_site();st.session_state.hcm_pending_site=next(iter(restored));st.rerun()
    with st.expander('Impostazioni di conservazione'):
        st.markdown('**Locale:** impostare `HCM_PASSWORD` nei Secrets di Streamlit. Il database SQLite rimane disponibile finché il disco del server viene conservato.')
        st.markdown('**Cloud:** usare un progetto Supabase autorizzato. Creare la tabella tramite SQL Editor e configurare i Secrets. Non inserire credenziali nel repository.')
        st.code("""create table if not exists public.hcm_archive (
  id integer primary key check (id = 1),
  revision bigint not null default 0,
  payload jsonb not null default '{}'::jsonb
);
alter table public.hcm_archive enable row level security;
revoke all on public.hcm_archive from anon, authenticated;
grant select, update on public.hcm_archive to service_role;
insert into public.hcm_archive (id) values (1) on conflict do nothing;""",language='sql')
        st.code('HCM_PASSWORD = "password-lunga-e-casuale"\nHCM_SUPABASE_URL = "https://PROGETTO.supabase.co"\nHCM_SUPABASE_SERVICE_ROLE_KEY = "CHIAVE_SERVER_LEGACY"',language='toml')
        st.caption('Accesso con password condivisa: non sostituisce autenticazione aziendale, ruoli, audit e autorizzazioni per dati personali.')

# Save all changed registers and linked actions together in one transaction.
if encode(st.session_state.sites)!=st.session_state.hcm_saved:
    persist()
