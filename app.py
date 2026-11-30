import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import date, timedelta
from uuid import uuid4
from io import BytesIO

st.set_page_config(page_title='HCM | Construction Management', layout='wide', page_icon='🛡️')
st.markdown('''<style>
.stApp {background:#f4f7fb;color:#142d46} [data-testid="stSidebar"] {background:#102d49} [data-testid="stSidebar"] label,[data-testid="stSidebar"] p,[data-testid="stSidebar"] h2 {color:white!important} [data-testid="stMetric"] {background:white;border:1px solid #dce5ee;border-radius:12px;padding:18px} h1,h2,h3 {letter-spacing:-.025em} .block-container {max-width:1450px;padding-top:2rem} div[data-testid="stVerticalBlockBorderWrapper"] {background:white;border-radius:12px} </style>''',unsafe_allow_html=True)

SITES={'Serracapriola Wind':'Wind','Progetto Solar demo':'Solar','Progetto BESS demo':'BESS'}
PAGES=['Home','Archivio documentale','Sinottici','Checklist mezzi','Sopralluoghi HSE','Gestionale CSE','Induction','Action Tracker','Eventi HSE','Toolbox Talk','Dashboard','Configurazione']
COLS=['Impresa','Attività','Area','Inizio','Fine','Lavoratori','Mezzi','POS']
TODAY=date.today(); MON=TODAY-timedelta(days=TODAY.weekday())
QUESTIONS={'Scavi':['Protezione contro franamenti verificata?','Accessi allo scavo adeguati?','Sottoservizi identificati?'],'Sollevamenti':['Piano di sollevamento disponibile?','Area di manovra segregata?','Accessori di sollevamento verificati?'],'Elettrico':['Misure contro il rischio elettrico verificate?','Procedure applicabili disponibili?']}
GENERAL=['Pre-job effettuato?','Area delimitata e segnalata?','DPI appropriati utilizzati?','Attività coerente con POS?']

def init():
    if 'sites' not in st.session_state:
        st.session_state.sites={}
        for s,t in SITES.items():
            st.session_state.sites[s]={'technology':t,'companies':['Impresa A','Impresa B'],'contacts':{'HSE Manager':'Da configurare','CSE':'Da configurare','PM':'Da configurare','Site Manager':'Da configurare'},'contract':'Da configurare','links':{},'planning':[], 'induction':[], 'vehicles':[], 'inspections':[], 'cse':[], 'actions':[], 'events':[], 'toolbox':[]}
        st.session_state.sites['Serracapriola Wind']['planning']=[dict(zip(COLS,['Impresa A','Scavi','WTG01',MON,MON+timedelta(days=2),5,'Escavatore','Demo POS § 4'])),dict(zip(COLS,['Impresa B','Sollevamenti','WTG04',MON+timedelta(days=1),MON+timedelta(days=4),6,'Autogrù','Demo POS § 7']))]
init()
with st.sidebar:
    st.title('HCM')
    st.caption('CONSTRUCTION MANAGEMENT')
    site=st.selectbox('Cantiere',list(st.session_state.sites))
    page=st.radio('Navigazione',PAGES,label_visibility='collapsed')
    st.caption('v0.1 · Ambiente dimostrativo')
d=st.session_state.sites[site]
st.caption(f'HCM  /  {site}  /  {page}')
st.title(page)
st.caption(f'{site} · {d["technology"]} · Ambiente dimostrativo')
st.warning('Usare esclusivamente dati fittizi. I dati sono conservati nella sessione, non in un database. Non utilizzare per autorizzazioni operative.')

def records(key):
    rows=d[key]
    if rows:
        df=pd.DataFrame(rows)
        st.dataframe(df,hide_index=True,use_container_width=True)
        st.download_button('Esporta CSV',df.to_csv(index=False).encode('utf-8-sig'),f'{key}.csv',key='dl_'+key)
    else: st.info('Nessuna registrazione presente.')

def add(key,values):
    d[key].append({'ID':uuid4().hex[:10],**values}); st.success('Registrazione aggiunta alla sessione.')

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
elif page=='Archivio documentale':
    for label in ['SharePoint','PSC','PEE','Sinottici','Verbali CSE','Checklist','Induction','Eventi HSE']+['POS · '+c for c in d['companies']]: link(label)
elif page=='Sinottici':
    st.subheader('Pianificazione interattiva')
    c1,c2,c3=st.columns(3); ref=c1.date_input('Data di riferimento',TODAY); view=c2.selectbox('Vista',['Settimana','Giorno','Mese']); companies=c3.multiselect('Imprese',d['companies'],default=d['companies'])
    if view=='Settimana': start=ref-timedelta(days=ref.weekday()); end=start+timedelta(days=7)
    elif view=='Giorno': start=ref; end=ref+timedelta(days=1)
    else: start=ref.replace(day=1); end=(start.replace(day=28)+timedelta(days=4)).replace(day=1)
    if d['planning']:
        df=pd.DataFrame(d['planning']); df['Inizio']=pd.to_datetime(df['Inizio']); df['Fine']=pd.to_datetime(df['Fine']); df=df[(df.Impresa.isin(companies))&(df.Inizio<pd.Timestamp(end))&(df.Fine>=pd.Timestamp(start))].copy()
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
    with st.expander('Aggiungi attività'):
        with st.form('planning'):
            company=st.selectbox('Impresa',d['companies']); activity=st.text_input('Attività'); area=st.text_input('Area'); begin=st.date_input('Inizio',ref); finish=st.date_input('Fine',ref); workers=st.number_input('Numero lavoratori',min_value=0,step=1); machines=st.text_input('Mezzi'); pos=st.text_input('Riferimento POS')
            if st.form_submit_button('Salva attività'):
                if not activity.strip() or not area.strip() or finish<begin: st.error('Compilare attività e area; verificare le date.')
                else: d['planning'].append(dict(zip(COLS,[company,activity.strip(),area.strip(),begin,finish,workers,machines,pos]))); st.rerun()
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
                    if r.Impresa not in d['companies']:raise ValueError('Impresa non censita: '+str(r.Impresa))
                    a=pd.to_datetime(r.Inizio,errors='raise').date();b=pd.to_datetime(r.Fine,errors='raise').date();n=float(r.Lavoratori)
                    if b<a or n<0 or not n.is_integer():raise ValueError('Date o numero lavoratori non validi')
                    batch.append(dict(zip(COLS,[r.Impresa,str(r.Attività).strip(),str(r.Area).strip(),a,b,int(n),'' if pd.isna(r.Mezzi) else str(r.Mezzi),'' if pd.isna(r.POS) else str(r.POS)])))
                d['planning'].extend([r for r in batch if r not in d['planning']]);st.success('Importazione completata.');st.rerun()
            except Exception as e:st.error(f'Importazione annullata: {e}')
elif page=='Induction':
    with st.form('induction'):
        company=st.selectbox('Impresa',d['companies']);worker=st.text_input('Nominativo demo');code=st.text_input('ID lavoratore demo');day=st.date_input('Data induction');trainer=st.text_input('Formatore');notes=st.text_area('Note')
        if st.form_submit_button('Registra induction'):
            if not worker.strip() or not code.strip() or not trainer.strip():st.error('Compilare nominativo, ID e formatore.')
            elif day>TODAY:st.error('La data non può essere futura.')
            else:add('induction',{'Impresa':company,'Lavoratore':worker,'Codice':code,'Data':day,'Formatore':trainer,'Note':notes})
    records('induction')
elif page=='Checklist mezzi':
    with st.form('vehicle'):
        company=st.selectbox('Impresa',d['companies']); vehicle=st.text_input('Tipo mezzo'); code=st.text_input('Matricola demo'); day=st.date_input('Data controllo'); inspector=st.text_input('Verificatore demo')
        checks={q:st.radio(q,['Non verificato','Conforme','Non conforme','N/A'],horizontal=True,key='v'+q) for q in ['Documentazione disponibile','Stato generale','Dispositivi di sicurezza','Accessi e gradini','Assenza perdite visibili']};notes=st.text_area('Note / evidenze')
        if st.form_submit_button('Registra controllo'):
            if not all(x.strip() for x in [vehicle,code,inspector]) or 'Non verificato' in checks.values():st.error('Completare dati e verifiche.')
            else:
                add('vehicles',{'Impresa':company,'Mezzo':vehicle,'Matricola':code,'Data':day,'Verificatore':inspector,**checks,'Note':notes})
                for q,v in checks.items():
                    if v=='Non conforme':action('Checklist mezzi',company,code+' · '+q)
    records('vehicles')
elif page=='Sopralluoghi HSE':
    company=st.selectbox('Impresa',d['companies']); category=st.selectbox('Lavorazione',list(QUESTIONS)+['Altro']);area=st.text_input('Area');day=st.date_input('Data sopralluogo')
    st.caption('Checklist dimostrativa, non sostitutiva delle verifiche previste.')
    with st.form('inspection'):
        checks={q:st.radio(q,['Non verificato','Conforme','Non conforme','N/A'],horizontal=True,key='h'+q) for q in GENERAL+QUESTIONS.get(category,[])};notes=st.text_area('Note / evidenze')
        if st.form_submit_button('Registra sopralluogo'):
            if not area.strip() or 'Non verificato' in checks.values():st.error('Compilare area e tutte le verifiche.')
            else:
                add('inspections',{'Impresa':company,'Attività':category,'Area':area,'Data':day,**checks,'Note':notes})
                for q,v in checks.items():
                    if v=='Non conforme':action('Sopralluogo HSE',company,area+' · '+q)
    records('inspections')
elif page=='Gestionale CSE':
    with st.form('cse'):
        kind=st.selectbox('Tipologia',['Verbale coordinamento','Verbale sopralluogo']);number=st.text_input('Numero verbale');day=st.date_input('Data');company=st.selectbox('Impresa',d['companies']);summary=st.text_area('Contenuto');url=st.text_input('Link documento SharePoint');prescription=st.text_area('Prescrizione da tracciare (facoltativa)')
        if st.form_submit_button('Registra verbale'):
            if not number.strip() or not summary.strip():st.error('Inserire numero e contenuto.')
            else:
                add('cse',{'Tipo':kind,'Numero':number,'Data':day,'Impresa':company,'Contenuto':summary,'Link':url});
                if prescription.strip():action(kind,company,prescription)
    records('cse')
elif page=='Action Tracker':
    with st.form('new_action'):
        company=st.selectbox('Impresa',d['companies']);description=st.text_area('Azione');owner=st.text_input('Responsabile demo');due=st.date_input('Scadenza',TODAY+timedelta(days=7))
        if st.form_submit_button('Inserisci azione'):
            if not description.strip() or not owner.strip():st.error('Inserire azione e responsabile.')
            else:add('actions',{'Fonte':'Manuale','Impresa':company,'Descrizione':description,'Responsabile':owner,'Scadenza':due,'Stato':'Aperta'})
    if d['actions']:
        selected=st.selectbox('Azione da aggiornare',d['actions'],format_func=lambda x:x['ID']+' · '+x['Descrizione']);status=st.selectbox('Nuovo stato',['Aperta','In corso','Chiusa']);evidence=st.text_input('Evidenza / nota di aggiornamento');owner=st.text_input('Responsabile',selected.get('Responsabile',''))
        if st.button('Aggiorna azione'):
            if status=='Chiusa' and not evidence.strip():st.error('Inserire evidenza di chiusura.')
            else:selected.update({'Stato':status,'Evidenza':evidence,'Responsabile':owner});st.success('Aggiornata.')
    records('actions')
elif page in ['Eventi HSE','Toolbox Talk']:
    key='events' if page=='Eventi HSE' else 'toolbox'
    with st.form(key):
        company=st.selectbox('Impresa',d['companies']);kind=st.selectbox('Tipologia',['Near miss','Infortunio','Stop Work','Evento ambientale','Altro'] if key=='events' else ['Toolbox Talk','Sensibilizzazione']);day=st.date_input('Data');area=st.text_input('Area');description=st.text_area('Descrizione demo')
        if st.form_submit_button('Registra'):
            if not description.strip():st.error('Inserire descrizione.')
            else:add(key,{'Impresa':company,'Tipo':kind,'Data':day,'Area':area,'Descrizione':description})
    records(key)
elif page=='Dashboard':
    metrics();st.subheader('Azioni per stato')
    if d['actions']:st.bar_chart(pd.Series([a['Stato'] for a in d['actions']]).value_counts())
    st.subheader('Riepilogo registri');st.dataframe(pd.DataFrame([{'Registro':k,'Registrazioni':len(d[k])} for k in ['planning','induction','vehicles','inspections','cse','actions','events','toolbox']]),hide_index=True)
elif page=='Configurazione':
    with st.form('config'):
        contract=st.text_input('Contratto demo',d['contract']);contacts={k:st.text_input(k,v) for k,v in d['contacts'].items()};newcompany=st.text_input('Aggiungi impresa demo');labels=['SharePoint','PSC','PEE','Sinottici','Verbali CSE','Checklist','Induction','Eventi HSE']+['POS · '+c for c in d['companies']];links={k:st.text_input(k,d['links'].get(k,'')) for k in labels}
        if st.form_submit_button('Salva configurazione'):
            if any(v and not v.startswith('https://') for v in links.values()):st.error('Utilizzare collegamenti HTTPS.')
            else:
                d.update(contract=contract,contacts=contacts,links=links)
                if newcompany.strip() and newcompany.strip() not in d['companies']:d['companies'].append(newcompany.strip())
                st.success('Configurazione salvata nella sessione.')
