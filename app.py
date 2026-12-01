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
PAGES=['Home','Archivio documentale','Sinottici','Checklist mezzi','Sopralluoghi HSE','Gestionale CSE','Induction','Pre-Job Check','Action Tracker','Eventi HSE','Toolbox Talk','Dashboard','Amministrazione cantiere','Configurazione','Layout attività in corso']
COLS=['Impresa','Attività','Area','Inizio','Fine','Lavoratori','Mezzi','POS']
PLAN_EXTRA=['PSC','Attrezzature','PtW','Pre Job Check','Preposti','Alto rischio','Prescrizioni CSE']
PLAN_DAYS=['Lun','Mar','Mer','Gio','Ven','Sab','Dom']
PLAN_IMPORT=COLS+PLAN_EXTRA+PLAN_DAYS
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

# Libreria specialistica v0.8: domande proposte da validare con PSC/POS.
SPECIALIST_CHECKS = {'Scavi': ['Il tracciamento dei sottoservizi è riportato sul terreno e condiviso con il manovratore?', 'La configurazione effettiva delle pareti corrisponde alla soluzione di protezione prevista?', 'Materiali di risulta e mezzi sono tenuti fuori dalla fascia di rispetto del ciglio definita?', 'Sono presenti accessi sicuri e vie di uscita per chi opera nello scavo?', 'Dopo pioggia o variazioni del terreno sono state ripetute le verifiche di stabilità?', 'È impedita la presenza di persone nel raggio di azione della benna?'], 'Armatura fondazioni e anchor cage': ['I ferri e la gabbia sono stabilizzati prima dello sgancio dei mezzi di sollevamento?', 'I punti di aggancio della gabbia sono quelli previsti dal piano di movimentazione?', 'La posa dei ferri avviene evitando la permanenza sotto carichi sospesi?', 'Le barre sporgenti sono protette contro infilzamento e urti?', 'Sono disponibili passerelle e accessi sicuri all’interno della fondazione?', 'Il serraggio e il bloccaggio provvisorio sono verificati prima di rimuovere i sostegni?', 'La zona di interferenza fra ferraioli, gru e mezzi è controllata dal preposto?'], 'Casseratura e disarmo': ['Il montaggio rispetta la sequenza e la configurazione previste dal progetto della casseratura?', 'Tiranti, puntelli, appoggi e controventi sono integri e correttamente posizionati?', 'Gli elementi sono stabilizzati prima dello sgancio della gru?', 'Le postazioni di montaggio e disarmo dispongono di protezione contro la caduta?', 'Il disarmo avviene solo dopo verifica delle condizioni e autorizzazione prevista?', 'Sono interdette le zone di possibile caduta o ribaltamento dei pannelli?'], 'Getto calcestruzzo con autopompa': ['Il piazzamento dell’autopompa e la portanza del terreno sono stati verificati?', 'Gli stabilizzatori sono configurati secondo le istruzioni della macchina?', 'Il braccio della pompa mantiene le distanze dalle linee e parti elettriche attive previste?', 'Tubazioni, giunti e terminali risultano integri e correttamente assicurati?', 'È gestito il rischio di colpo di frusta del terminale durante avvio, blocco e ripresa del getto?', 'È impedita la presenza di persone sotto il braccio o in zone di manovra pericolose?', 'La pulizia della tubazione avviene in area segregata secondo procedura?', 'Sono previsti DPI e mezzi di lavaggio in caso di contatto con cemento fresco?', 'Le autobetoniere accedono e manovrano secondo percorsi e segnali concordati?'], 'Elettrico AT/MT – lavori fuori tensione': ['L’impianto e i confini della zona di lavoro sono identificati univocamente?', 'Le figure responsabili e la consegna dell’impianto risultano formalizzate secondo procedura?', 'Sono individuate tutte le possibili alimentazioni, incluse quelle di ritorno?', 'Il sezionamento e la protezione contro la richiusura sono stati verificati dalle figure competenti?', 'La verifica di assenza tensione risulta effettuata con metodo e strumenti idonei?', 'Le messe a terra e in cortocircuito previste risultano applicate e mantenute?', 'Le parti attive adiacenti sono identificate e le misure di protezione applicate?', 'È gestita la restituzione dell’impianto e la rimozione controllata dei dispositivi?'], 'Elettrico BT e quadri': ['Sono identificati circuito, quadro e fonti di energia, anche ausiliarie o di ritorno?', 'La modalità di lavoro elettrico è definita e gli addetti possiedono le attribuzioni necessarie?', 'I dispositivi di sezionamento e blocco sono identificati e applicati secondo procedura?', 'Gli strumenti di verifica e i DPI elettrici sono idonei e controllati?', 'Sono protette le parti attive adiacenti accessibili durante il lavoro?', 'Sono gestiti l’arco elettrico, i ripristini e le prove secondo la procedura applicabile?'], 'Lavori in prossimità di parti elettriche attive': ['Tensione nominale e parti attive accessibili sono note e identificate?', 'Le distanze applicabili sono determinate per persone, utensili, mezzi e carichi?', 'Sono valutati sbraccio, oscillazioni, sollevamento e possibili errori di manovra?', 'Barriere, delimitazioni e misure organizzative previste sono installate?', 'Sono definiti i limiti operativi e le modalità di sorveglianza?', 'Sono state valutate condizioni meteo e variazioni della configurazione impiantistica?'], 'Sollevamenti complessi e tandem lift': ['Il piano specifico identifica peso, baricentro, configurazione e accessori?', 'Sono verificate portanza e reazioni agli stabilizzatori nelle posizioni previste?', 'La configurazione delle gru corrisponde alle condizioni del piano?', 'I ruoli di segnalatore, imbracatore e coordinatore sono assegnati?', 'I limiti meteo e le modalità di arresto sono definiti e monitorati?', 'Il percorso del carico e le zone interdette sono mantenuti liberi?', 'Sono gestiti trasferimenti di carico e comunicazioni fra operatori?', 'Gli accessori di presa sono identificati, compatibili e verificati?'], 'Posa e tiro cavi AT/MT/BT': ['Bobine, cavalletti e dispositivi di frenatura sono dimensionati e stabilizzati?', 'Argano, calze di tiro e rulli sono compatibili con le forze previste?', 'Sono individuate e segregate le zone di tiro, rinvio e possibile rottura?', 'Gli addetti comunicano con un sistema concordato e possono arrestare il tiro?', 'Sono protetti i punti di schiacciamento presso imbocchi e rulli?', 'Sono gestiti accessi a pozzetti, movimentazione bobine e interferenze elettriche?'], 'Installazione e connessione batterie BESS': ['Il modello dei rack e le istruzioni del costruttore sono identificati?', 'I circuiti DC e le possibili energie residue sono considerati nella procedura?', 'Sono previsti protezione contro cortocircuiti e utensili idonei?', 'Le batterie presentano assenza di danni visibili, deformazioni o perdite?', 'Sono applicate le misure previste per incendio, gas e possibile propagazione termica?', 'Le aree di installazione e i percorsi di evacuazione sono liberi?', 'Sono definite le modalità di isolamento e gestione di unità anomale?'], 'Montaggio tracker e infissione pali FV': ['Sono verificati tracciamento, sottoservizi e stabilità del mezzo battipalo?', 'È segregata la zona di infissione e di movimentazione dei pali?', 'Sono gestite le parti mobili e i punti di cesoiamento dei tracker?', 'Le strutture sono stabilizzate nelle fasi intermedie di montaggio?', 'Sono rispettate le condizioni meteo previste per montaggio e movimentazione?', 'Le prove di movimento avvengono con area libera e comunicazioni concordate?'], 'Montaggio torre, navicella e pale': ['La sequenza di montaggio e la configurazione di sollevamento sono quelle previste?', 'Sono verificati limiti vento specifici per componente e fase?', 'Le zone di esclusione tengono conto di rotazione e ingombro del carico?', 'È verificato il fissaggio temporaneo prima dello sgancio?', 'Sono disponibili accessi protetti e piano di recupero dalla torre/navicella?', 'Gli utensili in quota sono assicurati contro la caduta?', 'Sono gestite le interferenze con squadre a terra e montatori?'], 'Lavori a caldo': ['Il permesso applicabile identifica area, durata e attività effettiva?', 'Materiali combustibili sono rimossi o protetti anche sul lato opposto della lavorazione?', 'Bombole e tubazioni sono protette e i dispositivi di sicurezza verificati?', 'Sono disponibili presidi antincendio e sorveglianza prevista durante e dopo il lavoro?', 'Fumi, ventilazione e protezione degli addetti e dei terzi sono gestiti?', 'Sono segregati scintille e proiezioni rispetto alle lavorazioni vicine?'], 'Spazi confinati': ['Lo spazio e le condizioni di accesso sono identificati nella procedura?', 'Sono verificati requisiti di qualificazione e autorizzazione degli addetti?', 'Le misure atmosferiche e il monitoraggio sono eseguiti secondo procedura?', 'Le energie e gli ingressi di sostanze sono isolati secondo piano?', 'La persona di sorveglianza esterna e le comunicazioni sono presenti?', 'Il recupero è pianificato e i dispositivi previsti sono disponibili e verificati?', 'Sono definite le condizioni di evacuazione e interruzione immediata?'], 'Altro': []}
for _category, _questions in SPECIALIST_CHECKS.items():
    QUESTIONS[_category] = list(dict.fromkeys(QUESTIONS.get(_category, []) + _questions))


for _category, _questions in {'Allestimento e viabilità': ['Sono individuati accessi carrabili, pedonali e punti di raccolta?', 'La segnaletica corrisponde al layout aggiornato?', 'Sono presenti barriere nei punti di attraversamento e nelle zone di retromarcia?', 'Le condizioni del fondo, drenaggio e visibilità sono verificate dopo le intemperie?', 'Sono mantenuti accessi per i soccorsi e mezzi antincendio?'], 'Movimento terra e rilevati': ['Le aree di scarico e compattazione sono separate dalle altre squadre?', 'La stabilità del rilevato e la distanza dal bordo sono valutate prima delle manovre?', 'Il manovratore ha visibilità sufficiente o assistenza prevista?', 'Sono controllati i rischi di ribaltamento su pendenze e fondo cedevole?', 'È gestito il rischio di polvere e perdita di visibilità?'], 'Demolizioni': ['È disponibile la sequenza di demolizione prevista dalla documentazione applicabile?', 'Sono individuati materiali pericolosi e impianti da isolare?', 'Le strutture adiacenti e la stabilità durante ogni fase sono verificate?', 'Il mezzo opera su piano idoneo e fuori dalle zone di crollo?', 'Sono previsti contenimento polveri e rimozione controllata dei detriti?'], 'Lavori in quota e coperture': ['I bordi, le aperture e le superfici fragili sono individuati e protetti?', 'La scelta di protezioni collettive e individuali è coerente con la lavorazione?', 'Il tirante d’aria e il rischio pendolo sono valutati dove si utilizzano sistemi anticaduta?', 'Sono verificati accessi, ancoraggi e compatibilità dei componenti?', 'Utensili e materiali sono trattenuti e la zona sottostante protetta?', 'Il piano di recupero è attuabile con le risorse presenti?'], 'Ponteggi e trabattelli': ['Sono disponibili documenti, schemi e verifiche previsti per la configurazione effettiva?', 'Appoggi, stabilizzatori, ancoraggi e verticalità risultano controllati?', 'Gli impalcati sono completi e dotati di parapetti e fermapiedi?', 'L’accesso è interno o comunque conforme alla configurazione prevista?', 'Sono rispettati carichi, condizioni meteo e limiti di utilizzo?', 'Montaggio, modifica e spostamento sono effettuati da personale competente secondo istruzioni?'], 'PLE': ['La macchina è idonea per altezza, sbraccio e carico richiesti?', 'Sono controllati arresti, comandi di emergenza e discesa ausiliaria?', 'La configurazione del terreno e la posizione degli stabilizzatori corrispondono alle istruzioni?', 'È gestito il rischio di intrappolamento contro strutture sovrastanti?', 'Sono identificati limiti vento e distanze dalle parti elettriche attive?', 'La persona a terra conosce i comandi e il piano di recupero?'], 'Posa moduli fotovoltaici': ['I connettori e i cavi sono integri e compatibili secondo il costruttore?', 'Sono protette le terminazioni dei circuiti DC durante montaggio e collegamento?', 'Il metodo di movimentazione evita caduta, rottura e schiacciamento dei pannelli?', 'Sono rispettate le condizioni di vento previste per la posa dei moduli?', 'Gli utensili e il serraggio sono conformi alle indicazioni di montaggio?'], 'TOC e perforazioni': ['Il tracciato e le quote dei sottoservizi sono verificati prima dell’avvio?', 'La macchina è stabilizzata e le aste movimentate con dispositivi idonei?', 'Sono impediti accessi alle zone di rotazione e trascinamento?', 'Tubi e raccordi in pressione sono controllati e protetti?', 'È gestita l’interferenza tra ingresso e uscita della perforazione?', 'Sono previste raccolta dei fanghi e azioni in caso di fuoriuscita?'], 'Prove e commissioning': ['La prova è identificata e autorizzata dalle figure responsabili?', 'I confini di prova e i circuiti interessati sono chiaramente segnalati?', 'È verificata l’assenza di personale estraneo nelle aree che possono essere energizzate?', 'Sono identificati strumenti, tensioni di prova e rischi da energia residua?', 'Sono previsti arresto, scarica e ripristino secondo procedura?', 'Il passaggio dallo stato di costruzione allo stato di impianto in servizio è comunicato?'], 'Trasporti e scarico materiali': ['Il carico è assicurato prima di rimuovere i vincoli di trasporto?', 'Il terreno di scarico è idoneo al mezzo e ai carichi?', 'Sono verificati accessori, punti di presa e stabilità del materiale?', 'Sono impediti accessi fra automezzo, carico e punti di schiacciamento?', 'Il conducente e gli addetti condividono le modalità di comunicazione?'], 'Movimentazione manuale': ['Sono valutati peso, geometria e frequenza dei sollevamenti?', 'Sono disponibili ausili appropriati quando richiesti?', 'Sono evitati sollevamenti in torsione e prese instabili?', 'La movimentazione in squadra è coordinata?', 'Le aree di deposito sono stabili e facilmente raggiungibili?'], 'Utensili e macchine da banco': ['Il disco o utensile è compatibile con materiale e velocità della macchina?', 'I ripari, interblocchi e arresti sono integri e non manomessi?', 'Sono disponibili dispositivi di spinta e bloccaggio del pezzo ove previsti?', 'Cavi, alimentazioni e protezioni elettriche risultano integri?', 'Sono gestite proiezioni, rumore, polveri e accessi di terzi?'], 'Manutenzione e riparazioni': ['Sono identificate tutte le energie elettriche, meccaniche, idrauliche e pneumatiche?', 'Sono applicati isolamento, blocco e verifica delle condizioni sicure secondo procedura?', 'Le parti sollevate sono sostenute da dispositivi idonei?', 'Sono gestiti fluidi in pressione e superfici calde?', 'Il ripristino dei ripari e la prova finale avvengono in condizioni controllate?'], 'Sostanze chimiche e rifornimenti': ['I contenitori sono identificati e le schede di sicurezza accessibili?', 'Sono separati i prodotti incompatibili e protetti da urti?', 'Sono disponibili sistemi di contenimento e kit di emergenza appropriati?', 'Durante rifornimento sono controllate sorgenti di innesco e sversamenti?', 'I DPI sono scelti in base al prodotto e alla modalità di esposizione?'], 'Asfaltatura e lavori stradali': ['Lo schema di segnalamento e deviazione corrisponde alla situazione effettiva?', 'Sono individuate zone cieche e interferenze con traffico e mezzi d’opera?', 'Sono adottate misure contro contatto con bitume e superfici calde?', 'Sono gestiti vapori, esposizione termica e idratazione?', 'Gli addetti a terra sono visibili e mantengono le distanze previste dai rulli?'], 'Rilievi, topografia e campionamenti': ['Sono identificati i punti di misura e le condizioni di accesso?', 'Gli operatori sono separati dalle manovre dei mezzi e visibili?', 'Sono valutati scarpate, terreno irregolare e vicinanza a parti attive?', 'Sono definiti contatti e modalità di soccorso in aree isolate?', 'Le attrezzature di campionamento sono integre e utilizzate secondo procedura?'], 'Vegetazione e sfalcio': ['Sono individuati ostacoli, pietre, linee e sottoservizi nell’area?', 'Sono controllati ripari e organi di taglio?', 'Le distanze di esclusione tengono conto delle proiezioni?', 'Sono gestiti pendenza del terreno, incendio e rifornimento?', 'Sono previsti DPI specifici per taglio, rumore e proiezioni?'], 'Pulizia e gestione rifiuti': ['I rifiuti sono identificati e separati secondo le modalità previste?', 'I contenitori sono integri, stabili e non sovraccarichi?', 'Sono gestiti materiali taglienti e sostanze potenzialmente pericolose?', 'Le operazioni di raccolta non interferiscono con mezzi o parti attive?', 'Sono mantenute libere vie di esodo e accessi ai presidi?'], 'Lavori meccanici': ['Sono identificati punti di schiacciamento e componenti soggetti a movimento?', 'Sono stabilizzati i componenti prima di rimuovere vincoli e fissaggi?', 'Sono utilizzati strumenti e coppie di serraggio previsti?', 'Sono gestite energie elastiche, idrauliche o pneumatiche residue?', 'Il rimontaggio dei ripari e le prove sono controllati?'], 'Lavoro notturno': ['Le aree di lavoro e i percorsi sono illuminati senza abbagliamento?', 'La segnaletica e i lavoratori sono visibili ai manovratori?', 'Sono verificati turni, pause e condizioni di affaticamento?', 'Le comunicazioni e i soccorsi sono disponibili per tutta la durata del turno?', 'È garantita illuminazione di emergenza ove necessaria?']}.items():
    QUESTIONS[_category] = list(dict.fromkeys(QUESTIONS.get(_category, []) + _questions))

INSPECTION_RELATED = {
 'Casserature e getti':['Casseratura e disarmo','Getto calcestruzzo con autopompa'],
 'Fondazioni e armature':['Armatura fondazioni e anchor cage'],
 'Elettrico':['Elettrico AT/MT – lavori fuori tensione','Elettrico BT e quadri','Lavori in prossimità di parti elettriche attive'],
 'Sollevamenti':['Sollevamenti complessi e tandem lift'],
 'Montaggio aerogeneratori':['Montaggio torre, navicella e pale'],
 'Montaggio strutture fotovoltaiche':['Montaggio tracker e infissione pali FV'],
 'Installazione BESS':['Installazione e connessione batterie BESS'],
 'Posa cavi e cavidotti':['Posa e tiro cavi AT/MT/BT'],
 'Montaggio SSE e apparecchiature AT/MT/BT':['Lavori in prossimità di parti elettriche attive','Sollevamenti complessi e tandem lift']}

def inspection_groups(categories, custom):
    seen=set(GENERAL); result=[('Verifiche generali',GENERAL)]
    expanded=list(dict.fromkeys(g for c in categories for g in [c]+INSPECTION_RELATED.get(c,[])))
    for group in expanded:
        prompts=[q.strip() for q in custom.splitlines() if q.strip()] if group=='Altro' else QUESTIONS[group]
        fresh=[]
        for q in prompts:
            if q not in seen:seen.add(q);fresh.append(q)
        if fresh:result.append((group,fresh))
    return result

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

ICONS=dict(zip(PAGES,['🏠','📁','📅','🚜','🔍','📋','👥','☑️','🎯','⚠️','💬','📊','🏗️','⚙️','📍']))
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
    st.caption('v0.11 · '+{'cloud':'Archivio cloud','local':'Archivio locale','session':'Archivio di sessione'}[MODE])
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

def weekly_counts(record, monday):
    a=date.fromisoformat(str(record['Inizio'])[:10]); b=date.fromisoformat(str(record['Fine'])[:10])
    specific=record.get('Lavoratori per data',{})
    return [specific.get(str(day), record.get('Lavoratori','')) if a<=day<=b else '' for day in (monday+timedelta(days=i) for i in range(7))]

# v0.9: importazione PDF tabellare PAVING, senza servizi esterni.
PDF_META=['Affidataria PDF','Esecutrice PDF','Interruzione viabilità','Orario notturno','Spazio confinato','Lavori a caldo PDF','Interferenze PDF','Misure coordinamento PDF','Revisione PDF','File PDF','Hash PDF','Periodo PDF','Totali dichiarati PDF']

def pdf_clean(value):
    return ' '.join(str(value or '').split())

def parse_planning_pdf(content, filename):
    try:
        import pdfplumber
    except ImportError as exc:
        raise ValueError('Aggiungere pdfplumber al file requirements.txt e riavviare Streamlit.') from exc
    import hashlib
    from datetime import datetime
    if len(content)>15*1024*1024: raise ValueError('PDF superiore a 15 MB.')
    digest=hashlib.sha256(content).hexdigest(); result=[]
    with pdfplumber.open(BytesIO(content)) as pdf:
        if len(pdf.pages)>30: raise ValueError('PDF superiore a 30 pagine.')
        for page_no, pg in enumerate(pdf.pages,1):
            for table in pg.extract_tables():
                head=next((i for i,row in enumerate(table) if row and pdf_clean(row[0]).casefold()=='area di lavoro' and len(row)>=19 and pdf_clean(row[1]).casefold()=='attività'),None)
                if head is None: continue
                if len(table)<=head+1: raise ValueError('Intestazione giorni incompleta.')
                header=table[head]; dates_row=table[head+1]
                top=' '.join(pdf_clean(v) for row in table[:head] for v in row if v)
                dates=re.search(r'\bDAL\s+(\d{1,2}/\d{1,2}/\d{4})\s+AL\s+(\d{1,2}/\d{1,2}/\d{4})',top,re.I)
                if not dates: raise ValueError('Periodo DAL/AL non riconosciuto.')
                first,last=[datetime.strptime(v,'%d/%m/%Y').date() for v in dates.groups()]
                if last<first or (last-first).days>7: raise ValueError('Periodo settimanale non valido.')
                rev=re.search(r'\brev\.?\s*([\w.-]+)',top,re.I); revision=rev.group(1) if rev else ''
                # Identifica le colonne per intestazione, senza dipendere dalle coordinate della pagina.
                def col(label):
                    return next((i for i,v in enumerate(header) if label in pdf_clean(v).casefold()),None)
                exec_i=col('esecutrice'); aff_i=col('affidataria'); supervisor_i=col('preposto'); note_i=col('misure di coordinamento')
                if None in (exec_i,aff_i,supervisor_i,note_i): raise ValueError('Colonne impresa/preposto/coordinamento non riconosciute.')
                daycols=[]
                for j in range(exec_i+1,supervisor_i):
                    day=first+timedelta(days=len(daycols))
                    if j>=len(dates_row) or pdf_clean(dates_row[j])!=str(day.day): raise ValueError('Date giornaliere non coerenti con il periodo.')
                    daycols.append((j,day))
                if not daycols: raise ValueError('Nessuna colonna giornaliera.')
                totals={}
                for row in table[head+2:]:
                    if row and 'tot forza lavoro' in pdf_clean(row[0]).casefold():
                        totals={str(day):pdf_clean(row[j]) for j,day in daycols if j<len(row)};break
                for row in table[head+2:]:
                    if not row or 'tot forza lavoro' in pdf_clean(row[0]).casefold() or 'guida alla compilazione' in pdf_clean(row[0]).casefold(): break
                    if not pdf_clean(row[0]) and not pdf_clean(row[1]): continue
                    if len(row)<=note_i or not pdf_clean(row[0]) or not pdf_clean(row[1]): raise ValueError('Riga attività incompleta: pagina '+str(page_no))
                    def val(i): return pdf_clean(row[i]) if i is not None and i<len(row) else ''
                    daily={}
                    for j,day in daycols:
                        mark=val(j).upper()
                        if not mark or mark=='0': continue
                        if day>last: raise ValueError('Attività marcata fuori dal periodo dichiarato.')
                        if mark=='X': daily[str(day)]='X'
                        elif re.fullmatch(r'\d+',mark): daily[str(day)]=int(mark)
                        else: raise ValueError('Presenza giornaliera non riconosciuta: '+mark)
                    if not daily: continue
                    source=val(exec_i)
                    if not source: raise ValueError('Impresa esecutrice mancante.')
                    # Mantiene le discontinuità come segmenti distinti per il calendario e le interferenze.
                    runs=[]
                    for day in sorted(daily):
                        dt=date.fromisoformat(day)
                        if not runs or dt!=runs[-1][-1]+timedelta(days=1):runs.append([])
                        runs[-1].append(dt)
                    for run in runs:
                        specific={str(dt):daily[str(dt)] for dt in run}
                        counts=list(specific.values()); uniform=counts[0] if all(v==counts[0] for v in counts) else 'Vedi giorni'
                        entry=dict(zip(COLS,[source,val(1),val(0),run[0],run[-1],uniform,val(col("mezzi d'opera")),'']))
                        entry.update({'Preposti':val(supervisor_i),'Alto rischio': 'Lavori a caldo' if val(col('lavori a caldo')).casefold() in ('x','si','sì','yes') else '', 'Lavoratori per data':specific,'Affidataria PDF':val(aff_i),'Esecutrice PDF':source,'Interruzione viabilità':val(col('interruz')),'Orario notturno':val(col('orario')),'Spazio confinato':val(col('spazio')),'Lavori a caldo PDF':val(col('lavori a caldo')),'Interferenze PDF':val(col('immessi o derivanti')),'Misure coordinamento PDF':val(note_i),'Revisione PDF':revision,'File PDF':filename,'Hash PDF':digest,'Periodo PDF':str(first)+' / '+str(last),'Totali dichiarati PDF':totals})
                        result.append(entry)
    if not result: raise ValueError('Nessuna attività riconosciuta. Formato PDF non supportato o scansione senza tabella estraibile.')
    return result

def planning_export(rows,start,end):
    # One landscape A3 sheet per week, based on the supplied 19-column layout.
    from openpyxl import load_workbook
    wb=load_workbook(BytesIO(workbook('Registro sinottico',rows,PLAN_IMPORT)))
    monday=start-timedelta(days=start.weekday()); index=0
    headers=['Descrizione attività','Area di esecuzione','Impresa Esecutrice','Riferimento POS','Riferimento PSC','Mezzi operativi presenti','Attrezzature presenti','Nr. lavoratori previsti','','','','','','','PtW n°','Eseguito Pre Job Check','Nominativi Preposti presenti sul fronte di lavoro','Presenza di attività ad Alto Rischio:\nLavori a caldo · Lavori in quota · Rischio elettrico · Sollevamenti Complessi · Luoghi Confinati','Prescrizioni/Azioni/Richieste del CSE']
    while monday<end:
        ws=wb.create_sheet('Sett '+monday.strftime('%d-%m-%Y'),index);index+=1
        ws.append(['SINOTTICO SETTIMANALE A CARICO DI OGNI IMPRESA AFFIDATARIA']);ws.merge_cells('A1:S1')
        ws.append(['Cantiere: '+site+'   |   Settimana: '+monday.strftime('%d/%m/%Y')+' – '+(monday+timedelta(days=6)).strftime('%d/%m/%Y')]);ws.merge_cells('A2:S2')
        ws.append(headers);ws.append(['']*7+[d+' '+(monday+timedelta(days=i)).strftime('%d/%m') for i,d in enumerate(['L','M','M','G','V','S','D'])]+['']*5)
        for col in list(range(1,8))+list(range(15,20)):ws.merge_cells(start_row=3,start_column=col,end_row=4,end_column=col)
        ws.merge_cells('H3:N3')
        for r in rows:
            if r['Inizio']>=monday+timedelta(days=7) or r['Fine']<monday:continue
            ws.append([r.get('Esecutrice PDF',r.get(k,'')) if k=='Impresa' else r.get(k,'') for k in ['Attività','Area','Impresa','POS','PSC','Mezzi','Attrezzature']]+weekly_counts(r,monday)+[r.get(k,'') for k in ['PtW','Pre Job Check','Preposti','Alto rischio','Prescrizioni CSE']])
        for _ in range(max(0,9-(ws.max_row-4))):ws.append(['']*19)
        last=ws.max_row
        border=Border(left=Side(style='thin',color='4B5563'),right=Side(style='thin',color='4B5563'),top=Side(style='thin',color='4B5563'),bottom=Side(style='thin',color='4B5563'))
        for row in ws.iter_rows(min_row=3,max_row=last,max_col=19):
            for c in row:
                c.border=border;c.alignment=Alignment(horizontal='center' if c.row<=4 or 8<=c.column<=14 else 'left',vertical='center',wrap_text=True);c.font=Font(name='Calibri',size=10,bold=c.row<=4)
                if c.row<=4:c.fill=PatternFill('solid',fgColor='87CEEB' if c.column==19 else 'FFC000')
        for i,w in enumerate([23,18,24,17,17,23,22]+[7]*7+[12,16,24,37,29],1):ws.column_dimensions[get_column_letter(i)].width=w
        ws.row_dimensions[1].height=30;ws.row_dimensions[2].height=23;ws.row_dimensions[3].height=80;ws.row_dimensions[4].height=25
        for i in range(5,last+1):ws.row_dimensions[i].height=40
        ws['A1'].font=Font(bold=True,size=15,color='123D58');ws['A1'].alignment=Alignment(horizontal='center',vertical='center');ws['A2'].font=Font(bold=True,color='123D58')
        ws.append(['N.B. X = attività prevista, numero lavoratori non dichiarato. La programmazione non costituisce autorizzazione operativa. Verificare le prescrizioni contrattuali e ottenere le autorizzazioni richieste prima dell’avvio o di ogni variazione.']);ws.merge_cells(start_row=last+1,start_column=1,end_row=last+1,end_column=19);ws.cell(last+1,1).alignment=Alignment(wrap_text=True,vertical='center');ws.row_dimensions[last+1].height=36
        ws.freeze_panes='H5';ws.sheet_view.showGridLines=False;ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A3;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0;ws.print_title_rows='1:4';ws.print_area=f'A1:S{last+1}';safe_cells(ws)
        monday+=timedelta(days=7)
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

def layout_key(value):
    s=re.sub(r'[^A-Z0-9]+','',str(value).upper()).replace('WGT','WTG')
    m=re.fullmatch(r'(WTG|IR|SP)0*(\d+)',s)
    return m[1]+str(int(m[2])).zfill(2) if m else s

def parse_layout(raw, filename):
    import zipfile, xml.etree.ElementTree as ET, math
    if len(raw)>8_000_000: raise ValueError('File troppo grande (max 8 MB).')
    if filename.lower().endswith('.kmz'):
        with zipfile.ZipFile(BytesIO(raw)) as z:
            entries=[i for i in z.infolist() if i.filename.lower().endswith('.kml')]
            if not entries: raise ValueError('KMZ senza KML.')
            entry=next((i for i in entries if i.filename.lower()=='doc.kml'),entries[0])
            if entry.file_size>12_000_000: raise ValueError('KML troppo grande.')
            raw=z.read(entry)
    if b'<!DOCTYPE' in raw.upper() or b'<!ENTITY' in raw.upper(): raise ValueError('XML non ammesso.')
    root=ET.fromstring(raw); features=[]; points=[]; ignored=0
    def coords(el):
        out=[]
        for token in (el.findtext('.//{*}coordinates') or '').split():
            try:
                x,y=map(float,token.split(',')[:2])
                if math.isfinite(x) and math.isfinite(y) and -180<=x<=180 and -90<=y<=90:out.append([round(x,7),round(y,7)])
            except (ValueError,TypeError):continue
        return out
    for i,p in enumerate(root.findall('.//{*}Placemark')):
        name=(p.findtext('{*}name') or '').strip(); meta={x.get('name','').upper():(x.text or '') for x in p.findall('.//{*}SimpleData')}
        meta.update({x.get('name','').upper():(x.findtext('{*}value') or '') for x in p.findall('.//{*}Data')})
        desc=meta.get('DESCRIZION') or meta.get('DESCRIPTION') or p.findtext('{*}description') or ''
        desc=re.sub('<[^>]*>',' ',desc).strip()
        if 'rifiut' in (name+' '+desc).casefold(): ignored+=1;continue
        label=desc or name or 'Geometria '+str(i+1)
        polygons=[coords(x) for x in p.findall('.//{*}Polygon')]; lines=[coords(x) for x in p.findall('.//{*}LineString')]; pts=[coords(x) for x in p.findall('.//{*}Point')]
        # Never assign a single placemark label to multiple geographic points.
        match=re.search(r'\b(?:WTG|WGT)\s*[-_]?\s*(\d+)\b',desc or name,re.I)
        area='WTG'+str(int(match[1])).zfill(2) if match else ''
        if not area and re.search(r'sottostazione',label,re.I):area='SSE'
        if not area and re.fullmatch(r'(?:IR|SP)\s*\d+|SITE\s*CAMP',name,re.I):area=layout_key(name)
        for j,poly in enumerate(polygons):
            if len(poly)<3:continue
            features.append({'kind':'polygon','label':label,'coords':poly})
            if area and ('piazzola aerogeneratore' in desc.casefold() or (len(polygons)==1 and 'assemblaggio' not in desc.casefold())):
                ring=poly[:-1] if poly[0]==poly[-1] else poly
                points.append({'id':f'{i}-{j}','name':area,'lon':sum(x[0] for x in ring)/len(ring),'lat':sum(x[1] for x in ring)/len(ring),'source':'Metadati geometria: '+label})
        for line in lines:
            if len(line)>1 and 'cavidotto' not in label.casefold():features.append({'kind':'line','label':label,'coords':line})
        if not polygons and len(pts)==1 and pts[0] and (area or name):
            x,y=pts[0][0]; points.append({'id':f'{i}-p','name':area or name,'lon':x,'lat':y,'source':'Punto KML: '+label})
        if len(pts)>1:ignored+=len(pts)
    if not features and not points:raise ValueError('Nessuna geometria utilizzabile.')
    if sum(len(f['coords']) for f in features)>100000:raise ValueError('Troppe coordinate nel layout.')
    return {'filename':filename,'features':features,'points':points,'aliases':{},'ignored':ignored}

def layout_daily(rows,day):
    result=[]
    for r in rows:
        try:
            if not date.fromisoformat(str(r['Inizio'])[:10])<=day<=date.fromisoformat(str(r['Fine'])[:10]):continue
        except (ValueError,KeyError):continue
        specific=r.get('Lavoratori per data',{})
        value=specific.get(str(day),r.get('Lavoratori',''))
        if str(day) in specific and str(value).strip() in ('','0','0.0'):continue
        result.append({**r,'Presenza giorno':value})
    return result

def layout_match(area,layout):
    k=layout_key(area); pts=layout['points']; alias=layout.get('aliases',{}).get(k)
    if alias is not None:return [p for p in pts if p['id']==alias]
    exact=[p for p in pts if layout_key(p['name'])==k]
    return exact if len(exact)==1 else []

def render_activity_layout(site,d):
    import plotly.graph_objects as go
    from html import escape
    st.subheader('📍 Layout attività in corso')
    st.caption('Programmazione giornaliera dai sinottici manuali, Excel e PDF · non rilevamento in tempo reale.')
    layout=d.get('activity_layout')
    with st.expander('⚙️ Carica o sostituisci layout KMZ / KML',expanded=not bool(layout)):
        upload=st.file_uploader('Layout del cantiere',type=['kmz','kml'],key=site+'::layout_upload')
        if upload:
            try:
                preview=parse_layout(upload.getvalue(),upload.name)
                st.write(f"{len(preview['points'])} punti identificabili · {len(preview['features'])} geometrie · {preview['ignored']} elementi esclusi o ambigui")
                st.dataframe(pd.DataFrame([{k:p[k] for k in ('name','source')} for p in preview['points']]),hide_index=True)
                confirm=st.checkbox('Confermo il layout e la sostituzione delle eventuali associazioni precedenti',key=site+'::layout_confirm')
                if st.button('Salva layout',disabled=not confirm,key=site+'::layout_save'):
                    d['activity_layout']=preview;persist();st.rerun()
            except Exception as exc:st.error('Impossibile leggere il layout: '+str(exc))
    if not layout:st.info('Carica il KMZ del cantiere per attivare la mappa. Le attività saranno comunque consultabili sotto.')
    layout=layout or {'points':[],'features':[],'aliases':{}}
    st.caption('Layout: '+layout.get('filename','non configurato'))
    ref=st.date_input('Settimana di riferimento',TODAY,key=site+'::layout_week'); monday=ref-timedelta(days=ref.weekday())
    day=st.select_slider('Giorno operativo',options=[monday+timedelta(days=i) for i in range(7)],value=ref,format_func=lambda x:['Lun','Mar','Mer','Gio','Ven','Sab','Dom'][x.weekday()]+' '+x.strftime('%d/%m'),key=site+'::layout_day')
    companies=sorted({str(r.get('Impresa','')) for r in d['planning']}); chosen=st.multiselect('Filtra imprese',companies,default=companies,key=site+'::layout_company')
    rows=[r for r in layout_daily(d['planning'],day) if r.get('Impresa') in chosen]
    grouped={}; unknown=[]; output=[]
    for r in rows:
        matches=layout_match(r.get('Area',''),layout)
        if not matches:unknown.append(r)
        for p in matches:grouped.setdefault(p['id'],[]).append(r)
        output.append({**r,'Localizzazione':matches[0]['name'] if matches else 'Identificazione non attendibile'})
    a,b,c=st.columns(3);a.metric('Attività programmate',len(rows));b.metric('Aree attive localizzate',len(grouped));c.metric('Attività da localizzare',len(unknown))
    def hover(items):
        chunks=[]
        for r in items:
            val=r.get('Presenza giorno',''); val='Non indicato' if str(val).upper() in ('X','','VEDI GIORNI') else str(val)
            chunks.append('<br>'.join(escape(str(k))+': '+escape(str(v)) for k,v in [('Area',r.get('Area','')),('Attività',r.get('Attività','')),('Impresa',r.get('Esecutrice PDF') or r.get('Impresa','')),('Lavoratori',val),('Mezzi',r.get('Mezzi','')),('Preposti',r.get('Preposti','')),('POS',r.get('POS',''))]))
        return '<br>────────<br>'.join(chunks)
    fig=go.Figure()
    for f in layout['features']:
        xy=f['coords']; road='strada' in f['label'].casefold(); fill='#dedbd0' if road else '#b8d5c1'
        fig.add_trace(go.Scatter(x=[x[0] for x in xy],y=[x[1] for x in xy],mode='lines',line=dict(color='#b3b7a9' if road else '#83a68c',width=1),fill='toself' if f['kind']=='polygon' else None,fillcolor=fill,hoverinfo='skip',showlegend=False))
    for active in (False,True):
        pts=[p for p in layout['points'] if (p['id'] in grouped)==active]
        if pts:fig.add_trace(go.Scatter(x=[p['lon'] for p in pts],y=[p['lat'] for p in pts],mode='markers+text',text=[escape(p['name']) for p in pts],textposition='top center',marker=dict(size=17 if active else 11,color='#008d86' if active else '#94a3a8',line=dict(color='white',width=2)),name='Attività programmata' if active else 'Nessuna attività',hovertext=[hover(grouped[p['id']]) if active else escape(p['name'])+' · Nessuna attività programmata' for p in pts],hovertemplate='%{hovertext}<extra></extra>'))
    if layout['features'] or layout['points']:
        import math
        latitudes=[p['lat'] for p in layout['points']] or [f['coords'][0][1] for f in layout['features']]
        fig.update_yaxes(scaleanchor='x',scaleratio=1/max(.1,math.cos(math.radians(sum(latitudes)/len(latitudes)))),visible=False)
        fig.update_xaxes(visible=False)
        fig.update_layout(height=620,plot_bgcolor='#e5ebdf',paper_bgcolor='white',margin=dict(l=8,r=8,t=12,b=10),legend=dict(orientation='h',y=-.03),dragmode='pan',hoverlabel=dict(bgcolor='#17384b',font_color='white'),uirevision=site)
        st.plotly_chart(fig,use_container_width=True,config={'scrollZoom':True,'displaylogo':False,'toImageButtonOptions':{'filename':'layout_'+str(day),'format':'png','scale':2}})
        st.caption('Geometrie KMZ · nord in alto · zoom e download PNG dalla barra del grafico. Nessuna cartografia esterna.')
    if unknown:
        with st.container(border=True):
            st.markdown('### 🟠 ? Identificazione non attendibile')
            st.caption('Simbolo universale fuori mappa: nessuna coordinata inventata.')
            for r in unknown:
                with st.expander(str(r.get('Area',''))+' · '+str(r.get('Attività',''))):
                    st.write({k:r.get(k,'') for k in ('Impresa','Mezzi','Preposti','POS','Presenza giorno')})
    if layout['points']:
        with st.expander('🔗 Associazione manuale area → punto del layout'):
            area_options=sorted({str(r.get('Area','')) for r in d['planning'] if r.get('Area')})
            if area_options:
                area=st.selectbox('Area del sinottico',area_options,key=site+'::layout_alias_area'); options={p['id']:p for p in layout['points']}
                target=st.selectbox('Punto verificato',list(options),format_func=lambda k:options[k]['name']+' · '+options[k]['source'],key=site+'::layout_alias_point')
                if st.button('Salva associazione',key=site+'::layout_alias_save'):
                    layout.setdefault('aliases',{})[layout_key(area)]=target;persist();st.rerun()
                if layout_key(area) in layout.get('aliases',{}) and st.button('Rimuovi associazione',key=site+'::layout_alias_remove'):
                    del layout['aliases'][layout_key(area)];persist();st.rerun()
    st.subheader('Attività del giorno')
    if output:st.dataframe(pd.DataFrame(output)[['Area','Attività','Impresa','Presenza giorno','Localizzazione']],hide_index=True,use_container_width=True)
    else:st.info('Nessuna attività programmata per il giorno selezionato.')
    download('Layout operativo '+str(day),output,'layout_daily',COLS+['Presenza giorno','Localizzazione','Preposti'])


# v0.11 — read-only summaries; all original registers and persistence remain unchanged.
def overview_date(value):
    try: return date.fromisoformat(str(value)[:10])
    except (ValueError,TypeError): return None


def overview_counts(values):
    from collections import Counter
    return dict(Counter(str(v).strip() or 'Non indicato' for v in values))


def overview_people(rows):
    return len({(company_key(r.get('Appaltatore','')), str(r.get('ID lavoratore','')).strip().casefold()) for r in rows if str(r.get('ID lavoratore','')).strip()})


def overview_series(rows, field, monthly=False):
    counts={}
    for r in rows:
        day=overview_date(r.get(field))
        if day is not None:
            label=day.strftime('%Y-%m' if monthly else '%Y-%m-%d')
            counts[label]=counts.get(label,0)+1
    return dict(sorted(counts.items()))


def overview_data(page, item, today, monthly=False):
    # No record is edited here. Each panel reports what is actually recorded.
    reg={'Induction':'induction','Checklist mezzi':'vehicles','Sopralluoghi HSE':'inspections','Gestionale CSE':'cse','Pre-Job Check':'prejob','Action Tracker':'actions','Eventi HSE':'events','Toolbox Talk':'toolbox'}
    rows=item.get(reg.get(page,''),[])
    charts=[]; note=''; kpis=[]
    def chart(title,values,axis='Registrazioni'):
        charts.append((title,values,axis))
    def k(label,value): kpis.append((label,value))
    if page=='Induction':
        k('Partecipazioni totali',len(rows)); k('Persone distinte',overview_people(rows)); k('Sessioni',len({r.get('Sessione') for r in rows if r.get('Sessione')})); k('Appaltatori coinvolti',len({company_key(r.get('Appaltatore')) for r in rows if r.get('Appaltatore')}))
        series=overview_series(rows,'Data',monthly); series['TOTALE REGISTRO']=len(rows)
        chart('Persone sottoposte a induction per '+('mese' if monthly else 'giorno'),series,'Partecipazioni'); chart('Partecipazioni per appaltatore',overview_counts(r.get('Appaltatore','') for r in rows),'Partecipazioni')
        note='Il totale somma tutte le partecipazioni registrate, anche ripetute. Le persone distinte sono identificate dalla coppia appaltatore + ID lavoratore. Le date non valide non entrano nel dettaglio temporale.'
    elif page in ('Sinottici','Layout attività in corso'):
        planning=item['planning']; daily=layout_daily(planning,today); areas={str(r.get('Area','')) for r in daily if r.get('Area')}; layout=item.get('activity_layout') or {'points':[],'aliases':{}}
        k('Attività in archivio',len(planning)); k('Programmate oggi',len(daily)); k('Aree attive oggi',len(areas))
        if page=='Layout attività in corso': k('Da localizzare oggi',sum(not layout_match(r.get('Area',''),layout) for r in daily))
        else: k('Imprese in programmazione',len({r.get('Impresa') for r in planning if r.get('Impresa')}))
        monday=today-timedelta(days=today.weekday()); days=[monday+timedelta(days=i) for i in range(7)]
        chart('Attività programmate · settimana corrente',{day.strftime('%d/%m'):len(layout_daily(planning,day)) for day in days},'Attività')
        if page=='Layout attività in corso': chart('Localizzazione attività di oggi',{'Localizzate':sum(bool(layout_match(r.get('Area',''),layout)) for r in daily),'Da localizzare':sum(not layout_match(r.get('Area',''),layout) for r in daily)},'Attività')
        else: chart('Attività in archivio per impresa',overview_counts(r.get('Impresa','') for r in planning),'Attività')
        note='Riepilogo della settimana corrente e dello storico del cantiere; i filtri del sinottico o della mappa restano indipendenti. Le X del PDF indicano attività previste, non quantità di lavoratori.'
    elif page in ('Checklist mezzi','Sopralluoghi HSE','Pre-Job Check'):
        checks=[c for r in rows for c in (inspection_rows(r) if page=='Sopralluoghi HSE' else r.get('Controlli',[]))]
        negative={'NO','NON CONFORME'}
        nc=sum(str(c.get('Esito','')).upper() in negative for c in checks)
        k('Schede registrate',len(rows)); k('Controlli registrati',len(checks)); k('Risposte negative',nc)
        if page=='Checklist mezzi': k('Mezzi distinti',len({(company_key(r.get('Impresa','')),str(r.get('Codice','')).strip().casefold()) for r in rows if r.get('Codice')}))
        elif page=='Sopralluoghi HSE': k('Azioni HSE aperte',sum(r.get('Fonte')=='Sopralluogo HSE' and r.get('Stato')!='Chiusa' for r in item['actions']))
        else: k('Pre-Job negativi',sum(r.get('Esito dichiarato')=='Negativo' for r in rows))
        chart('Schede per '+('mese' if monthly else 'giorno'),overview_series(rows,'Data',monthly),'Schede'); chart('Distribuzione risposte registrate',overview_counts(c.get('Esito','') for c in checks),'Controlli')
        note='Gli esiti rappresentano le verifiche registrate, non un giudizio di autorizzazione o un indice di rischio.'
    elif page=='Action Tracker':
        opened=[r for r in rows if r.get('Stato')!='Chiusa']; overdue=[r for r in opened if overview_date(r.get('Scadenza')) and overview_date(r.get('Scadenza'))<today]
        k('Azioni totali',len(rows));k('Non chiuse',len(opened));k('Chiuse',len(rows)-len(opened));k('Scadute non chiuse',len(overdue))
        chart('Azioni per stato',overview_counts(r.get('Stato','') for r in rows),'Azioni');chart('Scadenze azioni non chiuse',overview_series(opened,'Scadenza',monthly),'Azioni')
    elif page in ('Gestionale CSE','Eventi HSE','Toolbox Talk'):
        k('Registrazioni totali',len(rows));k('Imprese coinvolte',len({company_key(r.get('Impresa')) for r in rows if r.get('Impresa')}))
        kinds={'Gestionale CSE':['Verbale coordinamento','Verbale sopralluogo'],'Eventi HSE':['Infortunio','Near miss'],'Toolbox Talk':['Toolbox Talk','Sensibilizzazione']}[page]
        for kind in kinds:k(kind,sum(r.get('Tipo')==kind for r in rows))
        chart('Registrazioni per '+('mese' if monthly else 'giorno'),overview_series(rows,'Data',monthly));chart('Registrazioni per tipologia',overview_counts(r.get('Tipo','') for r in rows))
        if page=='Toolbox Talk':note='Il registro attuale non contiene il numero dei partecipanti: il grafico conta gli incontri, non le persone.'
    elif page in ('Archivio documentale','Amministrazione cantiere','Configurazione'):
        expected=list(dict.fromkeys(['SharePoint','PSC','PEE','Sinottici','Verbali CSE','Checklist','Induction','Eventi HSE']+['POS · '+c for c in item['companies']]+list(item['links'])))
        linked=sum(str(item['links'].get(label,'')).startswith('https://') for label in expected)
        k('Imprese censite',len(item['companies']));k('Referenti compilati',sum(bool(str(v).strip()) for v in item['contacts'].values()));k('Link configurati',linked);k('Link da configurare',len(expected)-linked)
        chart('Copertura collegamenti',{'Configurati':linked,'Da configurare':len(expected)-linked},'Collegamenti');chart('Copertura anagrafica',{'Referenti compilati':sum(bool(str(v).strip()) for v in item['contacts'].values()),'Referenti mancanti':sum(not str(v).strip() for v in item['contacts'].values())},'Referenti')
        note='La presenza di un link non certifica la validità, la revisione o l’accessibilità del documento.'
    else:
        labels={'planning':'Attività pianificate','induction':'Partecipazioni induction','vehicles':'Checklist mezzi','inspections':'Sopralluoghi HSE','cse':'Verbali CSE','actions':'Azioni','events':'Eventi HSE','toolbox':'Toolbox Talk','prejob':'Pre-Job Check'}
        k('Imprese',len(item['companies']));k('Attività pianificate',len(item['planning']));k('Persone distinte in induction',overview_people(item['induction']));k('Azioni non chiuse',sum(r.get('Stato')!='Chiusa' for r in item['actions']))
        chart('Volume registri del cantiere',{label:len(item[key]) for key,label in labels.items()});chart('Azioni per stato',overview_counts(r.get('Stato','') for r in item['actions']),'Azioni')
    return kpis,charts,note


def render_section_overview(page, item, site):
    import plotly.graph_objects as go
    from html import escape
    with st.container(border=True):
        st.subheader('📊 Riepilogo · '+page)
        st.caption('Dati del cantiere selezionato · aggiornamento automatico dopo il salvataggio')
        dated=page in ('Induction','Checklist mezzi','Sopralluoghi HSE','Pre-Job Check','Gestionale CSE','Action Tracker','Eventi HSE','Toolbox Talk')
        monthly=st.radio('Raggruppamento temporale',['Giorni','Mesi'],horizontal=True,key=site+'::overview::'+page)=='Mesi' if dated else False
        kpis,charts,note=overview_data(page,item,TODAY,monthly)
        for col,(label,value) in zip(st.columns(len(kpis)),kpis):col.metric(label,value)
        cols=st.columns(2)
        for i,(title,values,axis) in enumerate(charts):
            with cols[i%2]:
                st.markdown('**'+title+'**')
                if not values or not any(values.values()): st.caption('Nessuna registrazione da visualizzare.')
                else:
                    labels=list(values); nums=list(values.values()); total='TOTALE REGISTRO'
                    fig=go.Figure(go.Bar(x=nums,y=[escape(str(x)) for x in labels],orientation='h',marker_color=['#0f3f5b' if x==total else '#148b88' for x in labels],text=nums,textposition='auto',hovertemplate='%{y}<br>%{x}<extra></extra>'))
                    fig.update_yaxes(autorange='reversed',type='category',title=None,automargin=True)
                    fig.update_xaxes(title=axis,dtick=1 if max(nums)<=10 else None,rangemode='tozero',gridcolor='#e5edf2')
                    fig.update_layout(height=max(250,min(1100,34*len(labels)+100)),paper_bgcolor='white',plot_bgcolor='white',margin=dict(l=8,r=14,t=8,b=35),font=dict(color='#142d46',size=12),showlegend=False)
                    st.plotly_chart(fig,use_container_width=True,key=site+'::overview_plot::'+page+str(i),config={'displaylogo':False,'toImageButtonOptions':{'filename':'riepilogo_'+str(i),'format':'png','scale':2}})
        if note:st.caption(note)
        summary=[{'Indicatore':label,'Valore':value} for label,value in kpis]
        for title,values,axis in charts:summary.extend({'Indicatore':title+' · '+str(label),'Valore':value} for label,value in values.items())
        download('Riepilogo '+page,summary,'overview_'+str(PAGES.index(page)),['Indicatore','Valore'])

overview_slot = st.empty()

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
            df['Lavoratori']=df['Lavoratori'].astype(str)
            df['Fine grafico']=df.Fine+pd.Timedelta(days=1); df['Riga']=df.Area+' · '+df.Attività
            fig=px.timeline(df,x_start='Inizio',x_end='Fine grafico',y='Riga',color='Impresa',custom_data=['Attività','Area','Impresa','Lavoratori','Mezzi','POS','Inizio','Fine'],color_discrete_sequence=['#1666ad','#008c83','#8a6bc0','#d79a29'])
            fig.update_traces(hovertemplate='<b>%{customdata[0]}</b><br>Area: %{customdata[1]}<br>Impresa: %{customdata[2]}<br>Lavoratori: %{customdata[3]}<br>Mezzi: %{customdata[4]}<br>POS: %{customdata[5]}<br>Dal %{customdata[6]|%d/%m} al %{customdata[7]|%d/%m}<extra></extra>')
            fig.update_yaxes(autorange='reversed',title='');fig.update_xaxes(range=[start,end],title='',tickformat='%a %d/%m');fig.update_layout(height=max(330,65*len(df)+130),paper_bgcolor='white',plot_bgcolor='white',legend_title='',margin=dict(l=10,r=10,t=20,b=20));st.plotly_chart(fig,use_container_width=True)
            for i,a in enumerate(df.to_dict('records')):
                for b in df.iloc[i+1:].to_dict('records'):
                    if a['Area']==b['Area'] and a['Impresa']!=b['Impresa'] and max(a['Inizio'],b['Inizio'])<=min(a['Fine'],b['Fine']): st.warning(f"Potenziale sovrapposizione: {a['Area']} · {a['Impresa']} / {b['Impresa']}")
            st.dataframe(df[[c for c in COLS+PLAN_EXTRA+['Lavoratori per data','Esecutrice PDF','Misure coordinamento PDF'] if c in df.columns]].assign(Lavoratori=lambda x:x['Lavoratori'].astype(str)),hide_index=True,use_container_width=True)
        else: st.info('Nessuna attività nel periodo selezionato.')
    selected_rows=[r for r in d['planning'] if (not companies or r['Impresa'] in companies) and r['Inizio']<end and r['Fine']>=start]
    st.download_button('⬇ Scarica sinottico settimanale · formato A3',planning_export(selected_rows,start,end),'sinottico_periodo.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    download('Registro completo sinottici',d['planning'],'planning',COLS+PLAN_EXTRA+['Lavoratori per data']+PDF_META)
    with st.expander('Aggiungi attività'):
        with st.form(site+'::planning'):
            company=company_input(); activity=st.text_input('Attività'); area=st.text_input('Area'); begin=st.date_input('Inizio',ref); finish=st.date_input('Fine',ref); workers=st.number_input('Numero lavoratori',min_value=0,step=1); machines=st.text_input('Mezzi'); pos=st.text_input('Riferimento POS')
            a,b,c=st.columns(3); psc=a.text_input('Riferimento PSC'); equipment=b.text_input('Attrezzature presenti'); ptw=c.text_input('PtW n°')
            a,b=st.columns(2); pre=a.selectbox('Eseguito Pre Job Check',['','Sì','No','N/A']); supervisors=b.text_input('Nominativi preposti presenti sul fronte')
            high=st.multiselect('Attività ad alto rischio',['Lavori a caldo','Lavori in quota','Rischio elettrico','Sollevamenti Complessi','Luoghi Confinati']); prescriptions=st.text_area('Prescrizioni / azioni / richieste CSE')
            st.caption('Il numero lavoratori sopra si applica ai giorni compresi tra inizio e fine. Per modificare i singoli giorni usa il pannello Dettaglio attività salvate.')
            if st.form_submit_button('Salva attività'):
                if not company or not activity.strip() or not area.strip() or finish<begin: st.error('Compilare attività e area; verificare le date.')
                else: d['planning'].append({**dict(zip(COLS,[company,activity.strip(),area.strip(),begin,finish,workers,machines,pos])),**dict(zip(PLAN_EXTRA,[psc,equipment,ptw,pre,supervisors,', '.join(high),prescriptions]))}); persist(); st.rerun()
    with st.expander('📄 Importa sinottico PDF · compilazione automatica',expanded=False):
        st.caption('Formato tabellare di coordinamento PAVING. X = attività prevista senza numero di lavoratori. I campi assenti non sono inventati.')
        pdf_upload=st.file_uploader('Carica il sinottico PDF',type=['pdf'],key=site+'::pdfupload')
        if pdf_upload:
            try:
                pdf_rows=parse_planning_pdf(pdf_upload.getvalue(),pdf_upload.name)
            except Exception as exc:
                st.error('PDF non importabile: '+str(exc));pdf_rows=[]
            if pdf_rows:
                digest=pdf_rows[0]['Hash PDF']
                if any(r.get('Hash PDF')==digest for r in d['planning']):
                    st.info('Questo PDF è già presente nel cantiere. Nessuna duplicazione effettuata.')
                else:
                    st.success(f'{len(pdf_rows)} attività/segmenti riconosciuti. Revisione: {pdf_rows[0]["Revisione PDF"] or "non indicata"}.')
                    preview=pd.DataFrame(pdf_rows)[['Area','Attività','Affidataria PDF','Esecutrice PDF','Inizio','Fine','Lavoratori per data','Mezzi','Preposti','Misure coordinamento PDF']]
                    st.dataframe(preview,hide_index=True,use_container_width=True)
                    if pdf_rows[0]['Totali dichiarati PDF']:
                        st.caption('Totali complessivi dichiarati nel documento (non attribuiti alle singole attività): '+str(pdf_rows[0]['Totali dichiarati PDF']))
                    st.markdown('**Associa le imprese del PDF alle anagrafiche del cantiere**')
                    st.caption('Per righe con più esecutrici, scegli l’impresa di riferimento per i filtri. Tutte le esecutrici originali restano nel registro e nel download A3; la riga non viene duplicata.')
                    mapping={}; labels=list(dict.fromkeys(r['Esecutrice PDF'] for r in pdf_rows))
                    for j,label in enumerate(labels):
                        options=['— Seleziona —']+d['companies']; matching=next((c for c in d['companies'] if company_key(c)==company_key(label)),None)
                        mapping[label]=st.selectbox(label,options,index=options.index(matching) if matching else 0,key=site+'::pdfmap'+digest+str(j))
                    confirmed=st.checkbox('Ho verificato periodo, attività, presenze e associazioni imprese.',key=site+'::pdfconfirm'+digest)
                    if st.button('Importa e salva nel sinottico',type='primary',disabled=not confirmed or any(v=='— Seleziona —' for v in mapping.values()),key=site+'::pdfsave'+digest):
                        if any(r.get('Hash PDF')==digest for r in d['planning']): st.warning('PDF già importato.')
                        else:
                            d['planning'].extend([{**r,'Impresa':mapping[r['Esecutrice PDF']]} for r in pdf_rows]);persist();st.rerun()
                    st.caption('Se manca un’impresa, aggiungila in Amministrazione cantiere e torna qui. Una nuova revisione del PDF viene importata come nuovo documento: verificare eventuali sovrapposizioni prima della conferma.')
    with st.expander('Importa sinottico Excel'):
        buffer=BytesIO();pd.DataFrame(columns=PLAN_IMPORT).to_excel(buffer,index=False);st.download_button('Scarica modello Excel',buffer.getvalue(),'modello_sinottico.xlsx')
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
                    entry=dict(zip(COLS,[matches[0],str(r.Attività).strip(),str(r.Area).strip(),a,b,int(n),'' if pd.isna(r.Mezzi) else str(r.Mezzi),'' if pd.isna(r.POS) else str(r.POS)]))
                    for field in PLAN_EXTRA:
                        if field in frame.columns and not pd.isna(r[field]):entry[field]=str(r[field])
                    overrides={}
                    for j,field in enumerate(PLAN_DAYS):
                        if field not in frame.columns or pd.isna(r[field]):continue
                        value=float(r[field]); day=a-timedelta(days=a.weekday())+timedelta(days=j)
                        if value<0 or not value.is_integer():raise ValueError('Numero lavoratori giornaliero non valido')
                        if a<=day<=b:overrides[str(day)]=int(value)
                    if overrides:entry['Lavoratori per data']=overrides
                    batch.append(entry)
                d['planning'].extend([r for r in batch if r not in d['planning']]);st.success('Importazione completata.');persist();st.rerun()
            except Exception as e:st.error(f'Importazione annullata: {e}')
    with st.expander('✏️ Dettaglio attività salvate · campi sinottico e presenze giornaliere'):
        if d['planning']:
            i=st.selectbox('Attività da integrare',range(len(d['planning'])),format_func=lambda i: str(d['planning'][i]['Attività'])+' · '+str(d['planning'][i]['Area'])+' · '+str(d['planning'][i]['Impresa']),key=site+'::planedit')
            r=d['planning'][i]; week=st.date_input('Settimana da integrare',ref,key=site+'::editweek'); monday=week-timedelta(days=week.weekday())
            with st.form(site+'::planedit'+str(i)+str(monday)):
                values={field:st.text_input(field,str(r.get(field,''))) for field in PLAN_EXTRA}
                daily={}; cols=st.columns(7)
                for j,col in enumerate(cols):
                    day=monday+timedelta(days=j)
                    if r['Inizio']<=day<=r['Fine']:
                        previous=r.get('Lavoratori per data',{}).get(str(day),r['Lavoratori'])
                        daily[str(day)]=col.text_input(PLAN_DAYS[j]+' '+day.strftime('%d/%m'),value=str(previous),help='Numero intero, X se presenza senza numero, oppure vuoto.')
                    else:col.caption(PLAN_DAYS[j]+' — fuori periodo')
                if st.form_submit_button('Salva dettaglio attività'):
                    if any(not (str(v).strip().upper() in ('','X') or re.fullmatch(r'\d+',str(v).strip())) for v in daily.values()): st.error('Indicare un numero intero non negativo, X o lasciare vuoto.')
                    else:
                        daily={k:(int(str(v).strip()) if str(v).strip().isdigit() else str(v).strip().upper()) for k,v in daily.items()}
                        r.update(values);r['Lavoratori per data']={**r.get('Lavoratori per data',{}),**daily};persist();st.rerun()
        else:st.info('Nessuna attività da integrare.')
elif page=='Layout attività in corso':
    render_activity_layout(site,d)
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
    categories=st.multiselect('1 · Lavorazioni specifiche osservate',list(QUESTIONS),key=site+'::hquestion_categories',help='Seleziona le fasi effettive: armatura, casseratura, getto, AT/MT, BT, ecc. Ogni fase ha un proprio questionario.')
    activity_description=st.text_area('Descrizione puntuale delle attività osservate',key=site+'::inspection_description')
    if categories: st.caption('Le categorie generali includono sottosezioni specialistiche; usa N/A motivato per le verifiche non applicabili.')
    custom=st.text_area('Descrizione altre attività / controlli aggiuntivi (una domanda per riga)',key='hquestion_custom') if 'Altro' in categories else ''
    pos=st.text_input('Riferimento POS / procedura')
    if categories:
        st.markdown('### 2 · Lista di riscontro')
        with st.form(site+'::inspection_dynamic'):
            checks=[]
            groups=inspection_groups(categories,custom)
            st.caption(f'{sum(len(q) for _,q in groups[1:])} controlli specifici + {len(GENERAL)} generali')
            for group,questions in groups:
                st.markdown('**'+group+' · '+str(len(questions))+' verifiche**')
                for i,q in enumerate(questions):
                    k='hquestion_'+site+'_'+group+'_'+str(i)+'_'+q
                    st.markdown(q)
                    a,b=st.columns([2,3]);v=a.radio('Esito',['Non verificato','Conforme','Non conforme','N/A'],horizontal=True,key=k,label_visibility='collapsed');n=b.text_input('Note / evidenza / azione proposta',key=k+'_note')
                    checks.append({'Sezione':group,'Controllo':q,'Esito':v,'Note':n,'Azione ID':''})
            notes=st.text_area('Note generali');owner=st.text_input('Responsabile azioni (se non definito: da assegnare)');due=st.date_input('Scadenza azioni',TODAY+timedelta(days=7))
            if st.form_submit_button('💾 Salva sopralluogo e genera azioni',type='primary'):
                if not company or not area.strip() or not inspector.strip() or ('Altro' in categories and not custom.strip()) or any(c['Esito']=='Non verificato' for c in checks): st.error('Completare impresa, area, verificatore, eventuali altri controlli e tutti gli esiti.')
                elif any(c['Esito'] in ('Non conforme','N/A') and not c['Note'].strip() for c in checks): st.error('Descrivere l’evidenza per ogni non conformità e motivare ogni N/A.')
                else:
                    sid=uuid4().hex[:10]; linked=[]
                    for c in checks:
                        if c['Esito']=='Non conforme':
                            aid=uuid4().hex[:10];c['Azione ID']=aid
                            linked.append({'ID':aid,'Fonte':'Sopralluogo HSE','Sopralluogo ID':sid,'Impresa':company,'Area':area,'Descrizione':area+' · '+c['Sezione']+' · '+c['Controllo']+' · '+c['Note'],'Responsabile':owner.strip() or 'Da assegnare','Scadenza':due,'Stato':'Aperta'})
                    d['inspections'].append({'ID':sid,'Impresa':company,'Attività':' / '.join(categories),'Descrizione attività':activity_description,'Area':area,'Data':day,'Verificatore':inspector,'Riferimento POS':pos,'Controlli':checks,'Note':notes});d['actions'].extend(linked)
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

# Populate the top placeholder after forms and persistence, so newly saved data are visible immediately.
with overview_slot.container():
    render_section_overview(page,d,site)
