from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUT = "/Users/vitabarletta/Documents/New project/Albano_Matteo/PLAYBOOK_DOCENTE_SOLUZIONI.docx"
NAVY = RGBColor(8, 27, 42)
BLUE = RGBColor(22, 132, 153)
MUTED = RGBColor(92, 109, 117)
RED = RGBColor(155, 28, 28)
LIGHT = "E8EEF5"

doc = Document()
sec = doc.sections[0]
sec.top_margin = sec.bottom_margin = Inches(1)
sec.left_margin = sec.right_margin = Inches(1)
sec.header_distance = sec.footer_distance = Inches(.492)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Calibri"; normal.font.size = Pt(11); normal.font.color.rgb = NAVY
normal.paragraph_format.space_after = Pt(6); normal.paragraph_format.line_spacing = 1.25
for name, size, before, after, color in [("Heading 1",16,18,10,BLUE),("Heading 2",13,14,7,BLUE),("Heading 3",12,10,5,NAVY)]:
    st=styles[name]; st.font.name="Calibri"; st.font.size=Pt(size); st.font.bold=True; st.font.color.rgb=color
    st.paragraph_format.space_before=Pt(before); st.paragraph_format.space_after=Pt(after); st.paragraph_format.keep_with_next=True
for name in ("List Bullet","List Number"):
    st=styles[name]; st.font.name="Calibri"; st.font.size=Pt(11); st.paragraph_format.left_indent=Inches(.375); st.paragraph_format.first_line_indent=Inches(-.188); st.paragraph_format.space_after=Pt(4); st.paragraph_format.line_spacing=1.25

header=sec.header.paragraphs[0]; header.text="NAVAL CYBER AWARENESS CTF  ·  PLAYBOOK DOCENTE"; header.alignment=WD_ALIGN_PARAGRAPH.RIGHT
for r in header.runs: r.font.name="Calibri"; r.font.size=Pt(8); r.font.color.rgb=MUTED
footer=sec.footer.paragraphs[0]; footer.alignment=WD_ALIGN_PARAGRAPH.CENTER
r=footer.add_run("Albano Matteo  ·  Uso didattico riservato al docente")
r.font.name="Calibri"; r.font.size=Pt(8); r.font.color.rgb=MUTED

def add_p(text="", bold_prefix=None, italic=False):
    p=doc.add_paragraph()
    if bold_prefix and text.startswith(bold_prefix):
        a,b=text.split(bold_prefix,1); p.add_run(bold_prefix).bold=True; p.add_run(b)
    else: p.add_run(text).italic=italic
    return p

def bullet(text): doc.add_paragraph(text, style="List Bullet")
def step(text): doc.add_paragraph(text, style="List Number")
def flag(text):
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(8); p.paragraph_format.space_after=Pt(10)
    pPr=p._p.get_or_add_pPr(); shd=OxmlElement('w:shd'); shd.set(qn('w:fill'),LIGHT); pPr.append(shd)
    r=p.add_run("FLAG CORRETTA  "); r.bold=True; r.font.color.rgb=BLUE
    r=p.add_run(text); r.bold=True; r.font.name="Consolas"; r.font.size=Pt(11)

doc.add_paragraph("PLAYBOOK DOCENTE", style="Subtitle").runs[0].font.color.rgb=BLUE
p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(100); p.paragraph_format.space_after=Pt(12)
r=p.add_run("Naval Cyber Awareness CTF"); r.bold=True; r.font.name="Calibri"; r.font.size=Pt(30); r.font.color.rgb=NAVY
p=doc.add_paragraph("Soluzioni, conduzione e criteri di valutazione"); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
for r in p.runs: r.font.size=Pt(15); r.font.color.rgb=MUTED
p=doc.add_paragraph("Basato sui tre scenari sperimentali e sul contesto della tesi\n“Social Honeypot: rilevamento dei profili malevoli nei social network”")
p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(24)
for r in p.runs: r.font.size=Pt(11); r.font.color.rgb=MUTED
p=doc.add_paragraph("ALBANO MATTEO  ·  A.A. 2025/2026"); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(120)
for r in p.runs: r.bold=True; r.font.size=Pt(10); r.font.color.rgb=BLUE
doc.add_page_break()

doc.add_heading("1. Uso del playbook", level=1)
add_p("Documento riservato al docente/facilitatore. Non distribuirlo insieme alla dashboard studenti: contiene flag, percorsi di soluzione e criteri di osservazione.")
doc.add_heading("Obiettivi formativi", level=2)
for x in ["rafforzare osservazione, analisi e problem solving in un ambiente controllato;","distinguere indicatori osservabili, ipotesi e conclusioni;","riconoscere segnali di phishing, anomalie di dominio e richieste sproporzionate;","collegare l'esercitazione pratica ai concetti di honeypot, social honeypot, T-Pot e machine learning."]: bullet(x)
doc.add_heading("Preparazione della sessione", level=2)
for x in ["Aprire AVVIA_DASHBOARD.command e verificare che la pagina sia raggiungibile.","Consegnare agli studenti soltanto la dashboard, non questo documento.","Chiedere un callsign privo di dati personali non necessari.","Stabilire un tempo indicativo: 10 minuti per scenario 1, 15 per scenario 2, 20 per scenario 3.","Ricordare che tutti i dati sono simulati e che non è consentita alcuna attività su sistemi esterni."]: step(x)
doc.add_heading("Schema di punteggio", level=2)
add_p("Livelli 1–8: 100 + 150 + 200 + 150 + 150 + 200 + 250 + 300 XP. Totale: 1500 XP.")
add_p("Il punteggio e il callsign sono memorizzati esclusivamente nel localStorage del browser. Il pulsante “Azzera sessione” elimina lo stato locale.")

doc.add_page_break()
doc.add_heading("2. Scenario 1 — Awareness Portal", level=1)
add_p("Competenza primaria: osservazione del codice e correlazione di indizi. Difficoltà: facile. Tempo atteso: 5–10 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire gli strumenti sviluppatore del browser oppure visualizzare il sorgente della pagina.","Individuare il commento HTML iniziale: “Prima traccia: AWARENESS”.","Aprire il file “Pacchetto awareness.txt” dal pannello Intelligence Package.","Leggere la seconda traccia: “_COMPLETE_2026}”.","Ricostruire la stringa completa aggiungendo il prefisso e la parentesi aperta previsti dal formato."]: step(x)
flag("FLAG {AWARENESS_COMPLETE_2026}")
doc.add_heading("Indicatori e debrief", level=2)
for x in ["Lo studente esplora prima le risorse evidenti e poi il sorgente.","Distingue contenuto visualizzato e metadati/commenti.","Non modifica i file e non cerca la risposta fuori dall'ambiente.","Debrief: gli elementi nascosti lato client non costituiscono un controllo di sicurezza; sono adatti solo a una challenge didattica."]: bullet(x)
doc.add_heading("Errori frequenti", level=2)
add_p("Invio della sola parola AWARENESS; spazi o maiuscole non coerenti; mancata chiusura della parentesi; ricerca casuale senza annotare le due tracce.")

doc.add_page_break()
doc.add_heading("3. Scenario 2 — Mission Briefing", level=1)
add_p("Competenza primaria: analisi documentale e scoperta di una risorsa non indicizzata. Difficoltà: media. Tempo atteso: 10–15 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire “Mission briefing.txt” e leggere la nota finale sull'indicizzazione.","Aprire robots.txt dalla dashboard.","Rilevare la direttiva Disallow relativa a /public/challenges/scenario-2/mission-ready.txt.","Aprire la pagina diagnostica indicata.","Recuperare la flag riportata nel documento."]: step(x)
flag("NAVAL {mission_ready}")
doc.add_heading("Indicatori e debrief", level=2)
for x in ["Lo studente riconosce robots.txt come indicazione per i crawler, non come controllo di accesso.","Mantiene il percorso esatto della risorsa e verifica la provenienza.","Comprende che una pagina non collegata o esclusa dall'indicizzazione resta pubblicamente accessibile.","Debrief: informazioni sensibili non devono mai essere protette tramite oscuramento o sola esclusione dai motori di ricerca."]: bullet(x)
doc.add_heading("Errori frequenti", level=2)
add_p("Interpretare Disallow come blocco di sicurezza; cercare la flag soltanto nel briefing; modificare maiuscole/minuscole; aggiungere testo non previsto alla flag.")

doc.add_page_break()
doc.add_heading("4. Scenario 3 — Comms Security", level=1)
add_p("Competenza primaria: triage di phishing e correlazione tra alert e log. Difficoltà: media. Tempo atteso: 15–20 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire “Alert sicurezza.txt” e annotare l'event_id PH-017.","Aprire “Registro comunicazioni.log” e cercare l'evento corrispondente.","Confrontare il dominio legittimo navy-training.test con navy-trainlng.test: la lettera i è sostituita dalla l.","Rilevare urgenza artificiale, richiesta di credenziali e URL sospetto.","Leggere l'evidenza associata all'evento PH-017 e inviare la flag."]: step(x)
flag("COMMS {phishing_identified}")
doc.add_heading("Indicatori osservabili", level=2)
for x in ["dominio visivamente simile ma differente;","richiesta di verifica credenziali;","pressione temporale (“entro 10 minuti”);","collegamento esterno non coerente;","correlazione univoca tramite event_id PH-017."]: bullet(x)
doc.add_heading("Debrief", level=2)
add_p("La conclusione non deve basarsi su un solo segnale. È la combinazione di dominio, urgenza, richiesta e correlazione nei log a sostenere la classificazione. Nel mondo reale la risposta includerebbe isolamento del messaggio, segnalazione al SOC, conservazione degli header e verifica fuori banda.")

doc.add_page_break()
doc.add_heading("5. Livello 4 — Password Watch", level=1)
add_p("Competenza primaria: igiene delle credenziali e lettura di un audit. Difficoltà: facile. Tempo atteso: 8–10 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire Credential audit.csv.","Raggruppare le righe per reuse_id.","Individuare R-91, associato allo stesso account su training_portal e mail_gateway.","Aprire Password policy.txt e applicare la remediation prevista."]: step(x)
flag("PASSWORD {rotation_required}")
doc.add_heading("Debrief", level=2)
for x in ["L'audit usa un identificatore di riutilizzo e non espone password in chiaro.","La risposta corretta comprende rotazione e revoca delle sessioni attive.","Una password non va riutilizzata tra servizi; è preferibile un password manager e, dove disponibile, MFA."]: bullet(x)

doc.add_page_break()
doc.add_heading("6. Livello 5 — Social Bot Radar", level=1)
add_p("Competenza primaria: rilevamento di coordinamento su dati raccolti da un social honeypot. Difficoltà: media. Tempo atteso: 12–15 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire Social interactions.csv.","Normalizzare maiuscole, punteggiatura e hashtag.","Confrontare tempi di pubblicazione e anzianità degli account.","Rilevare tre profili nuovi con lo stesso nucleo testuale in 18 secondi.","Classificare il pattern come coordinamento sospetto, non come prova automatica di identità."]: step(x)
flag("BOT {coordination_detected}")
doc.add_heading("Debrief", level=2)
for x in ["La somiglianza del testo da sola non basta.","La combinazione di sincronizzazione, account recenti e ripetizione rafforza l'indicatore.","Il social honeypot raccoglie interazioni controllate utili a costruire dataset di analisi."]: bullet(x)

doc.add_page_break()
doc.add_heading("7. Livello 6 — Honeypot Trace", level=1)
add_p("Competenza primaria: ricostruzione temporale della telemetria. Difficoltà: media. Tempo atteso: 12–15 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire Honeypot events.log.","Ordinare gli eventi per timestamp e raggruppare per session_id.","Seguire HP-204 e SRC-84 attraverso scansione, login fallito e richiesta HTTP.","Individuare la richiesta a /admin/export.","Riportare l'interazione osservata senza attribuirla a una persona o organizzazione."]: step(x)
flag("HONEYPOT {interaction_logged}")
doc.add_heading("Debrief", level=2)
for x in ["L'honeypot produce dati solo quando viene interagito.","Source token e indirizzi tecnici non equivalgono a una attribuzione.","La telemetria va integrata con altre fonti e conservata con timestamp e provenienza."]: bullet(x)

doc.add_page_break()
doc.add_heading("8. Livello 7 — T-Pot Fusion", level=1)
add_p("Competenza primaria: correlazione multi-sensore. Difficoltà: difficile. Tempo atteso: 15–20 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire T-Pot events.csv.","Raggruppare le righe per source_token.","Contare i sensori distinti osservati per ciascun token.","Verificare la finestra temporale inferiore a cinque minuti.","Identificare SRC-77 su Cowrie, Dionaea e Honeytrap tra 14:03:09 e 14:06:58."]: step(x)
flag("TPOT {source_correlated}")
doc.add_heading("Debrief", level=2)
for x in ["T-Pot centralizza dati provenienti da honeypot differenti.","La correlazione aumenta il valore analitico, ma non dimostra automaticamente una causa o una identità.","L'analista deve preservare sorgente, orario e contesto di ogni evento."]: bullet(x)

doc.add_page_break()
doc.add_heading("9. Livello 8 — ML Review", level=1)
add_p("Competenza primaria: interpretazione prudente di un classificatore. Difficoltà: difficile. Tempo atteso: 15–20 minuti.")
doc.add_heading("Percorso di soluzione", level=2)
for x in ["Aprire Model output.csv.","Confrontare malicious_score, feature mancanti e tipo di account.","Individuare U-109: score 0,89, ma 60% di feature mancanti e contesto istituzionale.","Aprire Validation note.txt.","Concludere che il record richiede revisione umana per evitare un falso positivo."]: step(x)
flag("ML {human_review_required}")
doc.add_heading("Debrief", level=2)
for x in ["Uno score probabilistico non è un verdetto.","Dataset incompleti o non aggiornati aumentano falsi positivi e falsi negativi.","La decisione finale deve includere contesto, qualità dei dati e validazione umana."]: bullet(x)

doc.add_page_break()
doc.add_heading("10. Valutazione e raccolta dati", level=1)
doc.add_heading("Rubrica suggerita", level=2)
for x in ["Metodo (0–3): procede in modo ordinato, annota fonti e passaggi.","Osservazione (0–3): individua dettagli tecnici e discrepanze rilevanti.","Correlazione (0–3): collega correttamente indizi, eventi e documenti.","Validazione (0–3): verifica l'ipotesi prima di inviare la flag.","Cyber Awareness (0–3): spiega il rischio e propone una risposta proporzionata."]: bullet(x)
add_p("Punteggio rubric: 0–5 iniziale · 6–9 base · 10–12 competente · 13–15 avanzato.")
doc.add_heading("Dati aggregabili", level=2)
for x in ["tempo per scenario;","numero di risorse consultate;","numero di tentativi di flag;","ordine delle operazioni;","uso o meno dell'hint;","successo/insuccesso e qualità della spiegazione finale."]: bullet(x)
doc.add_heading("Tutela dei partecipanti", level=2)
for x in ["Raccogliere solo dati necessari agli obiettivi didattici.","Usare identificativi pseudonimi o aggregati.","Definire tempi di conservazione e accesso ai risultati.","Evitare attribuzioni automatiche di competenza basate sul solo esito della CTF.","Ottenere le autorizzazioni richieste prima di una sperimentazione formale."]: bullet(x)
doc.add_heading("Collegamento alla tesi", level=2)
add_p("La CTF rende osservabile il comportamento dell'utente in un ambiente controllato, analogamente alla logica di raccolta propria degli honeypot. La dashboard non è un honeypot operativo né una implementazione di T-Pot: è un laboratorio formativo che consente di discutere telemetria, qualità dei dati, rilevamento, falsi positivi, privacy e validazione umana.")

doc.add_page_break()
doc.add_heading("11. Checklist docente", level=1)
for x in ["Dashboard avviata e otto livelli accessibili.","Playbook conservato separatamente.","Tempi e regole comunicati.","Ambiente dichiarato simulato.","Dati raccolti in forma minima e aggregata.","Debrief completato dopo ogni livello.","Sessione locale azzerata prima del partecipante successivo."]: bullet(x)

doc.save(OUT)
print(OUT)
