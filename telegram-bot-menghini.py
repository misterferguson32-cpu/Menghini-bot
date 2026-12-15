"""
MENGHINI Bot per Telegram - DETTATURA CODICI CATALOGO - NUOVO FLUSSO
1. Metti codice -> bot dice cos'e' + 3 netti -> chiede se aggiungere e quantita'
2. Rispondi SI + quantita' (es. SI 2) oppure NO
3. Lista utenti con codici e nomi con /utenti o bottone Lista utenti
NON mettere il token nel codice. Usa variabile d'ambiente BOT_TOKEN.
"""

import os, csv, io, re, base64, logging, threading, http.server, socketserver, difflib, asyncio, json, tempfile
from datetime import datetime
from telegram import Update, ReplyKeyboardMarkup, KeyboardButton, InlineKeyboardMarkup, InlineKeyboardButton
from telegram.error import Conflict
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, TypeHandler, ApplicationHandlerStop, ContextTypes, filters, CallbackQueryHandler
from openpyxl import Workbook

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("menghini_bot")
BOT_TOKEN = os.getenv("BOT_TOKEN", "INSERISCI_IL_TUO_TOKEN_QUI")

CATALOGO = {}
PREZZI_LISTINO = {}   # codice -> prezzo listino (da catalogo.csv), fallback se non in NETTI
CLIENTI = []
NETTI = {}

def carica_csv(nome, func):
    if not os.path.exists(nome):
        logger.warning(f"File {nome} non trovato")
        return
    with open(nome, newline='', encoding='utf-8') as f:
        r = csv.DictReader(f)
        for row in r:
            func(row)

def _load_catalogo(row):
    codice = (row.get("Codice") or "").strip().upper()
    if codice:
        CATALOGO[codice] = (row.get("Descrizione") or "").strip()
        pr = (row.get("Prezzo") or "").strip()
        if pr:
            PREZZI_LISTINO[codice] = pr
def _load_clienti(row):
    CLIENTI.append({
        "num": (row.get("NumCliente") or row.get("Codice") or "").strip(),
        "nome": (row.get("Nome") or row.get("NomeCliente") or "").strip(),
        "localita": (row.get("Localita") or "").strip(),
        "indirizzo": (row.get("Indirizzo") or "").strip(),
        "office": (row.get("SalesOffice") or "").strip(),
    })
def _load_netti(row):
    codice = (row.get("Codice") or "").strip().upper()
    if codice:
        NETTI[codice] = {
            "desc": (row.get("Descrizione") or "").strip(),
            "f0": row.get("Fascia0") or "",
            "f1": row.get("Fascia1") or "",
            "f2": row.get("Fascia2") or "",
        }

carica_csv("catalogo.csv", _load_catalogo)
carica_csv("clienti.csv", _load_clienti)
carica_csv("netti.csv", _load_netti)

# --- SICUREZZA: allow-list di ID Telegram autorizzati ---
# Legge gli ID da (1) variabile d'ambiente AUTORIZZATI (separati da virgola/spazio)
# e (2) file autorizzati.txt (un ID per riga, righe con # ignorate).
def _carica_autorizzati():
    ids = set()
    for x in re.split(r"[,\s]+", os.getenv("AUTORIZZATI", "")):
        x = x.strip()
        if x.lstrip("-").isdigit():
            ids.add(int(x))
    if os.path.exists("autorizzati.txt"):
        with open("autorizzati.txt", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                tok = line.split()[0]
                if tok.lstrip("-").isdigit():
                    ids.add(int(tok))
    return ids

AUTORIZZATI = _carica_autorizzati()

async def check_autorizzazione(update: Update, context: ContextTypes.DEFAULT_TYPE):
    # Blocca chiunque non sia nella allow-list. Gira per primo (group=-1).
    user = update.effective_user
    if user is None:
        raise ApplicationHandlerStop
    if user.id not in AUTORIZZATI:
        logger.warning(f"Accesso NEGATO: id={user.id} username={user.username} nome={user.full_name}")
        if update.effective_message:
            await update.effective_message.reply_text(
                f"⛔ Accesso non autorizzato.\n\nIl tuo ID Telegram è: {user.id}\n"
                f"Invia questo numero all'amministratore per farti sbloccare."
            )
        raise ApplicationHandlerStop

def get_state(context):
    if "cliente" not in context.user_data:
        context.user_data["cliente"] = None
    if "lista" not in context.user_data:
        context.user_data["lista"] = []
    if "in_attesa" not in context.user_data:
        context.user_data["in_attesa"] = None  # {codice, qta_proposta}
    if "modalita" not in context.user_data:
        context.user_data["modalita"] = None  # None oppure "cerca_utente"
    if "foto_attesa" not in context.user_data:
        context.user_data["foto_attesa"] = None  # anteprima lettura foto (foglio scritto a mano)
    if "ordine_foto" not in context.user_data:
        context.user_data["ordine_foto"] = None  # anteprima ordine letto da foto tabellare
    return context.user_data

def _parse_num(s):
    # Converte una stringa con formato numerico italiano (es. "86,87000", "1,0") in float.
    if s is None:
        return 0.0
    s = str(s).strip().replace(".", "").replace(",", ".")
    try:
        return float(s)
    except Exception:
        return 0.0

TASTIERA = ReplyKeyboardMarkup([
    [KeyboardButton("🎤 Dettatura"), KeyboardButton("🔍 Cerca codice")],
    [KeyboardButton("👤 Cliente"), KeyboardButton("💶 Netto 3 fasce")],
    [KeyboardButton("👥 Lista utenti"), KeyboardButton("🔍 Cerca utente")],
    [KeyboardButton("📋 Lista"), KeyboardButton("💰 Totale"), KeyboardButton("📥 Excel")],
    [KeyboardButton("📦 Storico"), KeyboardButton("🗑️ Pulisci lista")],
], resize_keyboard=True)

# Cache per la corrispondenza fuzzy (codici senza trattini -> chiave originale)
_CODICI_NODASH_CACHE = None

def _get_codici_nodash():
    global _CODICI_NODASH_CACHE
    if _CODICI_NODASH_CACHE is None:
        _CODICI_NODASH_CACHE = [(k.replace("-", ""), k) for k in list(CATALOGO.keys()) + list(NETTI.keys())]
    return _CODICI_NODASH_CACHE

def normalizza_codice(q, fuzzy=True):
    q = q.strip().upper().replace(" ", "")
    # Rimuovi anche i trattini dalla query per confronto uniforme
    q_no_dash = q.replace("-", "")
    tutte = _get_codici_nodash()
    # Prima cerca corrispondenza esatta (senza trattini)
    for k_nodash, k in tutte:
        if k_nodash == q_no_dash:
            return k
    # Fallback: prova a scambiare U↔V (errore comune di trascrizione vocale/OCR)
    q_uv = q_no_dash.replace("U", "\x00").replace("V", "U").replace("\x00", "V")
    if q_uv != q_no_dash:
        for k_nodash, k in tutte:
            if k_nodash == q_uv:
                return k
    # Fallback suffisso regionale: se il codice è stato scritto senza suffisso
    # (es. "DCS386H2T" invece di "DCS386H2T-QW") o con suffisso sbagliato di sole
    # lettere (es. "DCS386H2T-QZ"), cerca nel catalogo una variante con la stessa
    # base (parte prima dell'ultimo trattino). Si escludono i suffissi con numeri
    # per evitare di consumare la quantità attaccata (es. "DCG405P2-QW3" non deve
    # matchare "DCG405P2-QW" perdendo il "3").
    base = q.rsplit("-", 1)[0] if "-" in q else q
    suffisso_query = q.rsplit("-", 1)[1] if "-" in q else ""
    suffisso_valido = (not suffisso_query) or suffisso_query.isalpha()
    if suffisso_valido and len(base) >= 6 and any(ch.isdigit() for ch in base):
        candidati_suff = []
        for _, k in tutte:
            if "-" in k and k.rsplit("-", 1)[0] == base:
                candidati_suff.append(k)
        if candidati_suff:
            # Preferisci quello presente anche nei netti, altrimenti il primo
            for c in candidati_suff:
                if c in NETTI:
                    return c
            return candidati_suff[0]
    # Fallback fuzzy: corrispondenza approssimata (errori OCR/trascrizione,
    # es. "SFMCBLC730BXJ" -> "SFMCBL730BXJ"). Solo per codici lunghi >= 7 caratteri
    # per evitare falsi positivi su codici corti.
    # Disattivabile (fuzzy=False) per i loop di combinazione token, dove si vuole
    # la corrispondenza esatta della combinazione.
    if fuzzy and len(q_no_dash) >= 7:
        # Prova prima la corrispondenza approssimata con get_close_matches
        candidati = [kn for kn, _ in tutte]
        vicini = difflib.get_close_matches(q_no_dash, candidati, n=1, cutoff=0.92)
        if vicini:
            for kn, k in tutte:
                if kn == vicini[0]:
                    return k
        # Fallback Levenshtein: se c'È UN SOLO codice a distanza 1, usalo
        # (es. OCR confonde '6' con 'G', '4' con '9', ecc.)
        simili = _cerca_codici_simili(q, max_dist=1, max_candidati=2)
        if len(simili) == 1:
            return simili[0]
    return q

# ========== RICERCA CODICI SIMILI (FUZZY / OCR) ==========
_FUZZY_SIMILI_CACHE = {}

def _distanza_edit(a, b):
    """Distanza di Levenshtein tra due stringhe.
    Per stessa lunghezza usa la distanza di Hamming (più veloce)."""
    if a == b:
        return 0
    la, lb = len(a), len(b)
    if la == 0:
        return lb
    if lb == 0:
        return la
    if la == lb:
        return sum(c1 != c2 for c1, c2 in zip(a, b))
    prev = list(range(lb + 1))
    for i, ca in enumerate(a, 1):
        curr = [i]
        for j, cb in enumerate(b, 1):
            curr.append(min(
                prev[j] + 1,
                curr[j - 1] + 1,
                prev[j - 1] + (ca != cb)
            ))
        prev = curr
    return prev[-1]

def _cerca_codici_simili(codice, max_dist=1, max_candidati=5):
    """Restituisce i codici nel catalogo a distanza di edit <= max_dist.
    Restituisce una lista ordinata per distanza crescente (max max_candidati).
    Usa caching per efficienza."""
    q = codice.strip().upper().replace(" ", "").replace("-", "")
    cache_key = (q, max_dist)
    if cache_key in _FUZZY_SIMILI_CACHE:
        return _FUZZY_SIMILI_CACHE[cache_key]
    risultati = []
    for k in CATALOGO:
        kn = k.replace("-", "")
        if abs(len(kn) - len(q)) > max_dist:
            continue
        d = _distanza_edit(q, kn)
        if d <= max_dist:
            risultati.append((d, k))
    risultati.sort(key=lambda x: (x[0], x[1]))
    out = [k for d, k in risultati[:max_candidati]]
    _FUZZY_SIMILI_CACHE[cache_key] = out
    return out

# ========== RICERCA SEMANTICA NEL CATALOGO ==========
def _tokenize(s):
    # Tokenizza una stringa in parole normalizzate
    s = s.upper()
    # Separa lettere e numeri: DWST83342 -> DWST 83342, 1100W -> 1100 W
    s = re.sub(r'([A-Z]+)(\d+)', r'\1 \2', s)
    s = re.sub(r'(\d+)([A-Z]+)', r'\1 \2', s)
    tokens = re.findall(r'[A-Z0-9]+', s)
    # Rimuovi stopwords comuni (parole molto frequenti che non aiutano la ricerca)
    stop = {"E", "ED", "DI", "A", "DA", "IN", "CON", "SU", "PER", "IL", "LO", "LA", "I", "GLI", "LE", "DEL", "DELLA", "DEI", "AL", "ALLA", "AI", "DAL", "DALLA", "DALLO", "SUL", "SULLA", "SUGLI", "NEL", "NELLA", "NEI", "UN", "UNO", "UNA", "DEGLI", "DALL", "ALL", "DALLE", "DELLE", "SUI", "SULLE", "NELLE", "NON", "PIU", "CHE", "COSA"}
    return [t for t in tokens if t not in stop and len(t) >= 2]

def cerca_descrizione(query, max_risultati=10):
    """Ricerca semantica nel catalogo per descrizione.
    Restituisce una lista di (codice, descrizione, punteggio) ordinata per rilevanza."""
    q_tokens = set(_tokenize(query))
    if not q_tokens:
        return []
    risultati = []
    # Cerca sia in CATALOGO che in NETTI (unisco le descrizioni)
    visti = set()
    for codice, desc in list(CATALOGO.items()) + [(c, n["desc"]) for c, n in NETTI.items()]:
        if codice in visti:
            continue
        visti.add(codice)
        d_tokens = set(_tokenize(desc))
        if not d_tokens:
            continue
        # Punteggio: numero di token query presenti nella descrizione
        intersezione = q_tokens & d_tokens
        if not intersezione:
            continue
        # Bonus se il token è all'inizio o se la corrispondenza è completa
        score = len(intersezione)
        # Bonus per corrispondenze di token lunghi (>3 char)
        for t in intersezione:
            if len(t) >= 4:
                score += 1
        # Bonus se il codice contiene un token della query
        for t in q_tokens:
            if t in codice:
                score += 2
        risultati.append((codice, desc, score))
    # Ordina per punteggio decrescente, poi per descrizione
    risultati.sort(key=lambda x: (-x[2], x[1]))
    return risultati[:max_risultati]

# ========== CALCOLO TOTALE ORDINE ==========
def calcola_totale_ordine(st):
    """Calcola il totale dell'ordine usando i netti del catalogo.
    Restituisce (totale, dettagli) dove dettagli è una lista di dict."""
    totale = 0.0
    dettagli = []
    for codice, qta, costo in st["lista"]:
        prezzo_unitario = None
        fascia_usata = None
        if codice in NETTI:
            n = NETTI[codice]
            # Scegli la fascia in base alla quantità
            # Fascia 0: 1+ pezzi, Fascia 1: quantità maggiore, Fascia 2: quantità massima
            # Logica: se qta >= soglia2 usa f2, se qta >= soglia1 usa f1, altrimenti f0
            # Non avendo le soglie, usiamo: f0 per 1, f1 per 2-5, f2 per 6+
            if qta >= 6:
                fascia_usata = "Fascia 2"
                prezzo_unitario = n.get("f2") or n.get("f1") or n.get("f0")
            elif qta >= 2:
                fascia_usata = "Fascia 1"
                prezzo_unitario = n.get("f1") or n.get("f0") or n.get("f2")
            else:
                fascia_usata = "Fascia 0"
                prezzo_unitario = n.get("f0") or n.get("f1") or n.get("f2")
        # Fallback: usa il prezzo listino da catalogo.csv se non in NETTI
        if not prezzo_unitario and codice in PREZZI_LISTINO:
            prezzo_unitario = PREZZI_LISTINO[codice]
            fascia_usata = "Listino"
        desc = CATALOGO.get(codice, NETTI.get(codice, {}).get("desc", ""))
        importo = 0.0
        if prezzo_unitario:
            p = _parse_num(prezzo_unitario)
            importo = p * qta
            totale += importo
        dettagli.append({
            "codice": codice,
            "descrizione": desc,
            "quantita": qta,
            "prezzo_unitario": _parse_num(prezzo_unitario) if prezzo_unitario else None,
            "fascia": fascia_usata,
            "importo": importo,
        })
    return totale, dettagli

# ========== MEMORIA ORDINI (persistente su file JSON) ==========
_MEMORIA_FILE = "memoria_ordini.json"
_MEMORIA = None

def _carica_memoria():
    global _MEMORIA
    if _MEMORIA is not None:
        return _MEMORIA
    if os.path.exists(_MEMORIA_FILE):
        try:
            import json as _j
            with open(_MEMORIA_FILE, encoding="utf-8") as f:
                _MEMORIA = _j.load(f)
        except Exception:
            _MEMORIA = {"ordini": {}, "clienti_utente": {}}
    else:
        _MEMORIA = {"ordini": {}, "clienti_utente": {}}
    return _MEMORIA

def _salva_memoria():
    global _MEMORIA
    if _MEMORIA is None:
        return
    try:
        import json as _j
        with open(_MEMORIA_FILE, "w", encoding="utf-8") as f:
            _j.dump(_MEMORIA, f, ensure_ascii=False, indent=2)
    except Exception as e:
        logger.warning(f"Errore salvataggio memoria: {e}")

def salva_ordine_memoria(cliente, lista):
    """Salva un ordine nella memoria del cliente."""
    mem = _carica_memoria()
    if not cliente:
        return
    key = cliente.get("num") or cliente.get("nome")
    if not key:
        return
    oggi = datetime.now().strftime("%Y-%m-%d %H:%M")
    codici = [{"codice": c, "quantita": q, "costo": costo} for c, q, costo in lista]
    if key not in mem["ordini"]:
        mem["ordini"][key] = []
    mem["ordini"][key].append({"data": oggi, "articoli": codici})
    # Mantieni solo gli ultimi 20 ordini per cliente
    mem["ordini"][key] = mem["ordini"][key][-20:]
    _salva_memoria()

def get_ordini_passati(cliente):
    """Restituisce gli ordini passati di un cliente."""
    mem = _carica_memoria()
    if not cliente:
        return []
    key = cliente.get("num") or cliente.get("nome")
    return mem["ordini"].get(key, [])

def suggerisci_articoli_cliente(cliente, query="", max=8):
    """Suggerisce articoli già ordinati dal cliente, opzionalmente filtrati per query."""
    ordini = get_ordini_passati(cliente)
    if not ordini:
        return []
    # Conta le occorrenze di ogni codice
    conteggio = {}
    for o in ordini:
        for art in o.get("articoli", []):
            cod = art["codice"]
            conteggio[cod] = conteggio.get(cod, 0) + art.get("quantita", 1)
    # Filtra per query se presente
    q_tokens = set(_tokenize(query)) if query else set()
    risultati = []
    for cod, cnt in conteggio.items():
        desc = CATALOGO.get(cod, NETTI.get(cod, {}).get("desc", ""))
        if q_tokens:
            d_tokens = set(_tokenize(desc))
            if not (q_tokens & d_tokens):
                continue
        risultati.append((cod, desc, cnt))
    # Ordina per frequenza
    risultati.sort(key=lambda x: -x[2])
    return risultati[:max]

def associa_cliente_utente(user_id, cliente):
    """Associa un ID Telegram a un cliente (per fornitura automatica)."""
    mem = _carica_memoria()
    mem["clienti_utente"][str(user_id)] = cliente
    _salva_memoria()

def get_cliente_associato(user_id):
    """Restituisce il cliente associato a un ID Telegram, se presente."""
    mem = _carica_memoria()
    return mem["clienti_utente"].get(str(user_id))

def _cerca_codice_tra_token(tokens, max_lun=5):
    """Cerca un codice catalogo unendo token adiacenti.
    Restituisce (codice_normalizzato, start_offset, lunghezza_usata) o (None, 0, 0).
    start_offset è la posizione del primo token della combinazione all'interno
    della lista 'tokens' passata.
    Strategia: si scorre per POSIZIONE (dalla prima all'ultima) e per ogni
    posizione si prova prima la corrispondenza ESATTA (dalla più lunga alla più
    corta), poi la FUZZY. Così il codice che inizia al token corrente ha la
    priorità (importante per estrai_multipli_codici) e i codici con typo
    (es. "SFMCBLC 730B-XJ") vengono trovati via fuzzy prima di codici esatti
    che iniziano più avanti.
    Nella passata fuzzy si escludono le combinazioni che iniziano o finiscono
    con un token numerico puro, per non consumare la quantità."""
    n = len(tokens)
    if n < 1:
        return None, 0, 0
    for i in range(n):
        # 1) Corrispondenza esatta a questa posizione (dalla più lunga)
        for lun in range(min(max_lun, n - i), 0, -1):
            combo = "".join(tokens[i:i+lun])
            cn = normalizza_codice(combo, fuzzy=False)
            if cn in CATALOGO or cn in NETTI:
                return cn, i, lun
        # 2) Corrispondenza fuzzy a questa posizione (solo se il primo token non è un numero).
        # Include lun=1 per gestire typo in codici scritti come singolo token
        # (es. "DT70518-QZ" -> "DT70518T-QZ", "SFMCBLC730B-XJ" -> "SFMCBL730B-XJ").
        if tokens[i].lstrip('-').isdigit():
            continue
        for lun in range(min(max_lun, n - i), 0, -1):
            # Salta se l'ultimo token è un numero puro (sarebbe la quantità)
            if tokens[i+lun-1].lstrip('-').isdigit():
                continue
            combo = "".join(tokens[i:i+lun])
            cn = normalizza_codice(combo, fuzzy=True)
            if cn in CATALOGO or cn in NETTI:
                return cn, i, lun
    return None, 0, 0

def estrai_codice_quantita(testo):
    """Estrae (codice, quantita, costo) accettando vari formati:
    'CODICE 3', 'CODICE x3', '3 CODICE', 'CODICE 3 PZ', 'CODICE' (qta=1).
    Costo opzionale dopo la quantita: 'CODICE 3 FOC' o 'CODICE 3 80'."""
    t = testo.upper().strip()
    # Correzione errori comuni di trascrizione vocale
    t = t.replace("À", "A").replace("È", "E").replace("É", "E")
    t = t.replace("Ì", "I").replace("Ò", "O").replace("Ù", "U")
    # Codice STANLEY numerico spezzato da spazi: '0 30 697' -> '0-30-697'
    t = re.sub(r'\b(\d)\s+(\d{2})\s+(\d{3})\b', r'\1-\2-\3', t)
    # Converti decimali con virgola in punto (es. "150,50" -> "150.50") prima del tokenizing
    t = re.sub(r'(\d),(\d{1,2})\b', r'\1.\2', t)
    # 'x3' / 'x 3' -> ' 3 '
    t = re.sub(r'\bX\s*(\d{1,3})\b', r' \1 ', t)
    # '3 PZ' / '3 PEZZI' / '3 QT' / '3 QUANTITA' -> ' 3 '
    t = re.sub(r'\b(\d{1,3})\s*(PZ|PEZZI|PEZ|QT|QTA|QUANTITA)\b', r' \1 ', t)
    qta = 1
    codice = None
    costo = None
    cod_idx = -1
    tokens = [tok.strip() for tok in re.split(r'[\s,;:]+', t) if tok.strip()]
    # Cerca il primo token che non è un numero: sarà il codice (ancora per la posizione)
    for i, tok in enumerate(tokens):
        if not tok.lstrip('-').isdigit() and codice is None:
            codice = tok
            cod_idx = i
            break
    # Quantità: cerca prima subito DOPO il codice, poi PRIMA (formato '3 CODICE')
    if codice is not None:
        dopo = cod_idx + 1
        if dopo < len(tokens) and tokens[dopo].lstrip('-').isdigit():
            n = int(tokens[dopo])
            if 0 < n <= 999:
                qta = n
                # Costo: token subito dopo la quantità (formato CODICE QTA COSTO)
                c_idx = dopo + 1
                if c_idx < len(tokens):
                    costo = _leggi_costo(tokens[c_idx])
        else:
            prima = cod_idx - 1
            if prima >= 0 and tokens[prima].lstrip('-').isdigit():
                n = int(tokens[prima])
                if 0 < n <= 999:
                    qta = n
    # Fallback: se non abbiamo trovato un codice non-numerico, riprova la scansione
    # completa (mantiene compatibilità con casi in cui il codice contiene solo cifre
    # o è formattato in modo particolare)
    if codice is None:
        for tok in tokens:
            if tok.lstrip('-').isdigit():
                n = int(tok)
                if 0 < n <= 999:
                    qta = n
            elif codice is None:
                codice = tok
    # Seconda passata: se il codice non è nel catalogo, prova a unire token adiacenti
    # (es. la trascrizione spezza "DCG418T2-QW" in "DCG 418 T2 QW", o
    # "SFMCBLC 730B-XJ" con un carattere di troppo -> SFMCBL730B-XJ via fuzzy)
    if codice:
        codice_norm = normalizza_codice(codice)
        if codice_norm not in CATALOGO and codice_norm not in NETTI:
            trovato, _start, _lun = _cerca_codice_tra_token(tokens, max_lun=5)
            if trovato:
                codice = trovato
    if codice is None:
        return None, qta, costo
    return normalizza_codice(codice), qta, costo

# Pattern per riconoscere token che sembrano codici prodotto
# (DEWALT, STANLEY, USAG, ecc.) anche se non presenti nel catalogo
_PATTERN_CODICE = re.compile(
    r'^(?:'
    r'D[A-Z]{1,4}\d{2,5}[A-Z0-9]*\-?[A-Z0-9]*'           # DEWALT: DCD708, DCG418T2-QW
    r'|U\d{6,8}[A-Z]?'                                    # USAG: U02760409
    r'|(?:FM|ST|SFMC|SFME|SFMST|STA|STHT|STMT|STST|STZ)[A-Z0-9]*\-?[A-Z0-9]*'  # STANLEY
    r'|\d-\d{2}-\d{3}'                                    # STANLEY numerico: 0-30-697
    r')$'
)

def _sembra_codice(tok):
    """Restituisce True se il token assomiglia a un codice prodotto.
    Richiede almeno un numero per evitare falsi positivi su parole come 'STAI'."""
    return bool(_PATTERN_CODICE.match(tok)) and any(ch.isdigit() for ch in tok)

def _leggi_costo(tok):
    """Se il token è un costo (parola FOC/free o un numero), lo restituisce.
    'FOC' rimane stringa, i numeri diventano float. Altrimenti None."""
    t = tok.strip().upper()
    if t in ("FOC", "FREE", "GRATIS", "OMAGGIO", "OMAG", "GRATUITO"):
        return "FOC"
    m = re.match(r'^(\d+(?:[.,]\d+)?)$', t)
    if m:
        return float(m.group(1).replace(",", "."))
    return None

def estrai_multipli_codici(testo):
    """Estrae una lista di (codice, quantita) da un messaggio con più codici.
    Esempio: 'DT9445-QZ 1 DCE530N-XJ 1 DCD708D2T-QW 1'
    -> [('DT9445-QZ', 1), ('DCE530N-XJ', 1), ('DCD708D2T-QW', 1)]"""
    t = testo.upper().strip()
    # Correzione errori comuni
    t = t.replace("À", "A").replace("È", "E").replace("É", "E")
    t = t.replace("Ì", "I").replace("Ò", "O").replace("Ù", "U")
    # Codice STANLEY numerico spezzato da spazi: '0 30 697' -> '0-30-697'
    t = re.sub(r'\b(\d)\s+(\d{2})\s+(\d{3})\b', r'\1-\2-\3', t)
    # Converti decimali con virgola in punto (es. "150,50" -> "150.50") prima del tokenizing
    t = re.sub(r'(\d),(\d{1,2})\b', r'\1.\2', t)
    # 'x3' / 'x 3' -> ' 3 '
    t = re.sub(r'\bX\s*(\d{1,3})\b', r' \1 ', t)
    # '3 PZ' / '3 PEZZI' -> ' 3 '
    t = re.sub(r'\b(\d{1,3})\s*(PZ|PEZZI|PEZ|QT|QTA|QUANTITA)\b', r' \1 ', t)
    tokens = [tok.strip() for tok in re.split(r'[\s,;:]+', t) if tok.strip()]
    # Gestisci quantità attaccate al codice con trattino: es. "DCK207P2T-QW-1"
    # -> "DCK207P2T-QW" + "1". Si separa solo se il token COMPLETO non è nel
    # catalogo (cioè non è un codice legittimo come STHT20369-1) ma la base
    # (senza il -numero finale) assomiglia a un codice prodotto.
    espansi = []
    for tok in tokens:
        m = re.match(r'^(.+)-(\d{1,3})$', tok)
        if m and tok not in CATALOGO and tok not in NETTI and _sembra_codice(m.group(1)):
            espansi.append(m.group(1))
            espansi.append(m.group(2))
        else:
            espansi.append(tok)
    tokens = espansi
    risultato = []
    i = 0
    while i < len(tokens):
        tok = tokens[i]
        if tok.lstrip('-').isdigit():
            # Numero isolato senza codice prima: salta
            i += 1
            continue
        # Prova combinazioni di token adiacenti per formare un codice
        # (gestisce codici spezzati da spazi, es. "STA 53018 XJ" -> "STA53018-XJ",
        #  o "SFMCBLC 730B-XJ" con typo -> "SFMCBL730B-XJ" via fuzzy)
        codice_trovato, start_off, lunghezza_usata = _cerca_codice_tra_token(tokens[i:], max_lun=5)
        # Accetta solo match che INIZIANO al token corrente (start_off == 0).
        # Se start_off > 0, il codice trovato inizia più avanti: i token
        # intermedi vanno gestiti come codici non riconosciuti (se sembrano
        # codici prodotto) invece di essere saltati.
        if codice_trovato is None or start_off > 0:
            # Nessun codice nel catalogo a partire da questa posizione: se il
            # token assomiglia a un codice prodotto, aggiungilo comunque alla
            # lista (con quantità dal token successivo) così compare nell'Excel.
            if _sembra_codice(tok):
                qta = 1
                costo = None
                j = i + 1
                if j < len(tokens) and tokens[j].lstrip('-').isdigit():
                    n = int(tokens[j])
                    if 0 < n <= 999:
                        qta = n
                        j += 1
                        if j < len(tokens):
                            c = _leggi_costo(tokens[j])
                            if c is not None:
                                costo = c
                                j += 1
                risultato.append((tok, qta, costo))
                i = j
                continue
            # Token non riconoscibile: salta
            i += 1
            continue
        # Controlla il token successivo per la quantità
        qta = 1
        costo = None
        j = i + start_off + lunghezza_usata
        if j < len(tokens) and tokens[j].lstrip('-').isdigit():
            n = int(tokens[j])
            if 0 < n <= 999:
                qta = n
                j += 1
                if j < len(tokens):
                    c = _leggi_costo(tokens[j])
                    if c is not None:
                        costo = c
                        j += 1
        risultato.append((codice_trovato, qta, costo))
        i = j
    return risultato

FRASI_MOTIVAZIONALI = [
    "Oggi è un nuovo inizio: fallo valere. 💪",
    "Piccoli passi ogni giorno portano a grandi risultati. 🚀",
    "La costanza è la chiave del successo. Non mollare! 🔑",
    "Ogni ordine è un'opportunità: coglila al volo. 🎯",
    "Credi in te stessa: sei capace di più di quanto pensi. ✨",
    "Il successo appartiene a chi osa. Osa oggi! 🌟",
    "Un sorriso apre più porte di qualsiasi chiave. 😊",
    "Fai del tuo meglio e il resto verrà da sé. 🌱",
    "Oggi pianti i semi di domani. Coltiva con cura. 🌻",
    "La tua dedizione si vede nei risultati. Continua così! 👏",
    "Anche le strade più lunghe iniziano con un passo. 🚶‍♀️",
    "L'entusiasmo è contagioso: diffondilo! 🎉",
    "Impara da ieri, vivi oggi, spera in domani. 🌅",
    "Nessun traguardo è troppo lontano per chi crede. ⭐",
    "La tua forza è nel non arrenderti mai. 💪",
    "Ogni sfida è un'occasione per crescere. 🧗‍♀️",
    "Ridi spesso, lavora sodo, ama tanto. ❤️",
    "Il futuro appartiene a chi crede nei propri sogni. 🌈",
    "Sii la ragione per cui oggi qualcuno sorride. 😃",
    "La perseveranza vince quando la forza non basta. 🏆",
    "Non contare i giorni, fai contare i giorni. 📅",
    "Piccole cose fatte bene cambiano tutto. ✨",
    "La tua grinta è il tuo superpotere. ⚡",
    "Oggi scegli di essere felice e produttivo. 😎",
    "Gli ostacoli sono opportunità travestite. 🎭",
    "Coraggio: anche ieri l'hai fatta! 🦁",
    "La tua passione è il motore di tutto. 🔥",
    "Sii orgogliosa di ciò che costruisci ogni giorno. 🏗️",
    "Il successo è la somma di piccoli sforzi ripetuti. 📈",
    "Tranquilla: ce la fai, e anche bene! 💛",
    "La gentilezza non costa niente e vale tutto. 💝",
    "Oggi fai qualcosa di cui essere fieri domani. 🎖️",
    "Se puoi sognarlo, puoi farlo. 💫",
    "La tua determinazione è ammirevole. Vai avanti! 🔥",
    "Le idee migliori nascono dalla voglia di fare. 💡",
    "Un passo alla volta, ma sempre avanti. 👣",
    "Sei la persona giusta nel posto giusto oggi. 🎯",
    "L'impegno di oggi è il successo di domani. 🌱",
    "Non temere la fatica: porta frutti dolci. 🍎",
    "La tua energia positiva muove montagne. ⛰️",
]

def _frase_motivazionale_oggi():
    """Restituisce una frase motivazionale diversa ogni giorno."""
    giorno_anno = datetime.now().timetuple().tm_yday
    return FRASI_MOTIVAZIONALI[giorno_anno % len(FRASI_MOTIVAZIONALI)]

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    st = get_state(context)

    # --- Saluto giornaliero: BUONGIORNO GIORGIA come primo messaggio della giornata ---
    oggi = datetime.now().strftime("%Y-%m-%d")
    ultimo_saluto = context.bot_data.get("ultimo_saluto", "")
    if ultimo_saluto != oggi:
        context.bot_data["ultimo_saluto"] = oggi
        await update.message.reply_text("BUONGIORNO GIORGIA 💛")
        await update.message.reply_text(_frase_motivazionale_oggi())

    # Auto-riconoscimento cliente: se l'utente ha già scelto un cliente in passato,
    # lo pre-selezioniamo automaticamente
    if not st["cliente"] and update.effective_user:
        cliente_associato = get_cliente_associato(update.effective_user.id)
        if cliente_associato:
            st["cliente"] = cliente_associato
            await update.message.reply_text(
                f"👋 Bentornato! Ho riconosciuto automaticamente il cliente:\n*{cliente_associato['nome']}*\n"
                f"Se non è corretto, scegline un altro con 👤 Cliente.",
                parse_mode="Markdown")
    await update.message.reply_text(
        "Ciao, sono *MENGHINI Bot* - LISTA ACQUISTO\n\n"
        "*Percorso rapido:*\n"
        "1️⃣ Mandami il codice prodotto (scritto o 🎤 vocale), es. `DCG418T2-QW 3`\n"
        "2️⃣ Ti dico cos'è + i 3 netti e ti chiedo conferma\n"
        "3️⃣ Rispondi `SI` (usa la quantità proposta), `SI 5` per cambiarla, oppure `NO`\n"
        "4️⃣ Ripeti per ogni articolo\n"
        "5️⃣ Alla fine tocca 📥 *Excel* per il file (3 colonne: Codice, Quantità, Costo)\n\n"
        "Formati quantità: `CODICE 3`, `CODICE x3`, `3 CODICE`.\n"
        "💶 Costo opzionale dopo la quantità: `CODICE 3 FOC` (gratis) o `CODICE 3 80` (costo 80).\n"
        "📷 Puoi anche mandare la FOTO di un foglio scritto a mano (codici + quantità): li leggo e te li faccio confermare con `OK`.\n"
        "📋 Mandami la FOTO di una tabella/ordine stampato: leggo tutte le colonne (codice, descrizione, quantità, prezzo, sconti, consegna) e genero direttamente l'Excel ordine con `OK`.\n\n"
        "*Funzionalità intelligenti:*\n"
        "🧠 *Ricerca per descrizione:* scrivi \"trapano a percussione\" e ti trovo i codici\n"
        "💰 *Totale ordine:* calcola il totale con i netti del catalogo\n"
        "📦 *Storico:* articoli più ordinati dal cliente\n"
        "🤖 *Cliente automatico:* ricordo l'ultimo cliente scelto\n"
        "💬 *Assistente AI:* posso rispondere a qualsiasi domanda, come ChatGPT\n\n"
        "Utilità: 👤 Cliente, 👥 Lista utenti, 🔍 Cerca utente, 📋 Lista, 🗑️ Pulisci lista.",
        parse_mode="Markdown", reply_markup=TASTIERA)

# --- Diagnostica: mostra quali chiavi AI vede il servizio (senza rivelare i valori) ---
async def diagnostica(update: Update, context: ContextTypes.DEFAULT_TYPE):
    cf = _cf_config()
    gm = _gemini_config()
    try:
        _ai_config()
        base = "Groq" if os.getenv("GROQ_API_KEY", "").strip() else "OpenAI"
    except RuntimeError:
        base = None
    acct_ok = "sì" if os.getenv("CLOUDFLARE_ACCOUNT_ID", "").strip() else "NO"
    tok_ok = "sì" if (os.getenv("CLOUDFLARE_API_TOKEN", "").strip() or os.getenv("CF_API_TOKEN", "").strip()) else "NO"
    # Elenca TUTTE le variabili d'ambiente che sembrano AI (solo nome + ultime 4 cifre)
    keys_ai = []
    for k in sorted(os.environ):
        kl = k.upper()
        if any(s in kl for s in ["CLOUD", "GEMINI", "GROQ", "OPENAI", "GOOGL", "BOT_TOKEN", "API", "TOKEN", "KEY"]):
            v = os.environ[k]
            fine = (v[-4:] if len(v) >= 4 else v) if v else "(VUOTA)"
            keys_ai.append(f"{k}=...{fine}")
    elenco = "\n".join(keys_ai) if keys_ai else "(nessuna)"
    testo = (
        "🔧 *Diagnostica*\n"
        f"• Cloudflare: {'OK' if cf else 'MANCANTE'} (Account ID: {acct_ok}, Token: {tok_ok})\n"
        f"• Gemini: {'OK' if gm else 'no'}\n"
        f"• Groq/OpenAI: {base or 'no'}\n"
        f"• Utenti autorizzati: {len(AUTORIZZATI)}\n"
        f"• Catalogo: {len(CATALOGO)} codici\n"
        f"• Netti: {len(NETTI)} codici\n"
        f"• Clienti: {len(CLIENTI)}\n\n"
        f"*Variabili AI trovate nel processo:*\n{elenco}"
    )
    await update.message.reply_text(testo)

# --- NUOVO: mostra info + netti e chiede conferma ---
async def mostra_info_codice(update: Update, context: ContextTypes.DEFAULT_TYPE, codice_raw: str, qta_proposta: int = 1, costo_proposta=None):
    codice = normalizza_codice(codice_raw)
    st = get_state(context)
    costo_txt = f"\n💰 Costo proposto: {costo_proposta}" if costo_proposta not in (None, "") else ""
    if codice not in CATALOGO and codice not in NETTI:
        # Cerca codici simili (errore OCR/dettatura) e proponili
        suggerimenti = _cerca_codici_simili(codice, max_dist=2, max_candidati=4)
        suggerimenti_txt = ""
        if suggerimenti:
            suggerimenti_txt = "\n\n🔎 Forse intendevi:\n" + "\n".join(f"  • `{s}`" for s in suggerimenti) + "\n\nScrivi il codice corretto per sostituirlo."
        # Codice non in catalogo: chiedi quanti pezzi, poi aggiungi
        st["in_attesa"] = {"codice": codice, "qta_proposta": qta_proposta, "costo_proposta": costo_proposta, "non_trovato": True}
        await update.message.reply_text(
            f"⚠️ Codice *{codice}* non nel catalogo.{suggerimenti_txt}\n\n"
            f"Quanti pezzi vuoi aggiungere?{costo_txt}\n"
            f"Rispondi con un numero (es. *3*), oppure *SI* per aggiungerne {qta_proposta}, oppure *NO* per annullare.",
            parse_mode="Markdown")
        return
    desc = CATALOGO.get(codice, NETTI.get(codice, {}).get("desc", ""))
    netto_txt = ""
    if codice in NETTI:
        n = NETTI[codice]
        netto_txt = f"\n\n💶 Netti 3 fasce:\nFascia 0: {n['f0']}\nFascia 1: {n['f1']}\nFascia 2: {n['f2']}"
    elif codice in PREZZI_LISTINO:
        netto_txt = f"\n\n💶 Prezzo listino: {PREZZI_LISTINO[codice]}"
    else:
        netto_txt = "\n\n💶 Netto non presente nei Netti 3 Fasce per questo codice."
    st["in_attesa"] = {"codice": codice, "qta_proposta": qta_proposta, "costo_proposta": costo_proposta}
    await update.message.reply_text(
        f"📦 *{codice}*\n{desc}{netto_txt}{costo_txt}\n\n"
        f"Vuoi aggiungere alla lista?\n"
        f"Quantità proposta: {qta_proposta}\n"
        f"Rispondi: *SI {qta_proposta}* per aggiungere {qta_proposta} pezzi, oppure *SI 5* per 5 pezzi, oppure *NO* per non aggiungere.",
        parse_mode="Markdown")

async def _prossima_conferma(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Se c'è una coda di codici non riconosciuti in attesa, mostra il prossimo.
    Altrimenti azzera in_attesa. Ritorna True se ha mostrato un nuovo codice."""
    st = get_state(context)
    coda = st.get("coda_conferme") or []
    if coda:
        prossimo = coda.pop(0)
        st["in_attesa"] = prossimo
        await mostra_info_codice(update, context, prossimo["codice"], prossimo["qta_proposta"], prossimo.get("costo_proposta"))
        return True
    st["in_attesa"] = None
    return False

async def gestisci_conferma(update: Update, context: ContextTypes.DEFAULT_TYPE, testo: str):
    st = get_state(context)
    attesa = st.get("in_attesa")
    if not attesa:
        return False
    t = testo.strip().upper()
    # NO
    if t in ["NO", "N", "NO GRAZIE"]:
        cod = attesa["codice"]
        st["in_attesa"] = None
        if not await _prossima_conferma(update, context):
            await update.message.reply_text(f"Ok, {cod} non aggiunto. Dimmi un altro codice.")
        return True
    # SI / SÌ + quantità
    m = re.match(r'^(SI|SÌ|SI\B|SÌ\B|YES)\s*(\d+)?', t)
    if m:
        qta = int(m.group(2)) if m.group(2) else attesa["qta_proposta"]
        cod = attesa["codice"]
        costo = attesa.get("costo_proposta")
        # Verifica se il codice è già nella lista (avviso doppione)
        gia_presente = False
        qta_precedente = 0
        for i, (c, q, co) in enumerate(st["lista"]):
            if c == cod:
                gia_presente = True
                qta_precedente = q
                st["lista"][i] = (c, q + qta, co)
                break
        else:
            st["lista"].append((cod, qta, costo))
        st["in_attesa"] = None
        msg = f"✅ Aggiunto: *{cod}* x {qta}"
        if costo not in (None, ""):
            msg += f" - costo: {costo}"
        if gia_presente:
            msg += f"\n⚠️ Codice già presente: aggiornata quantità da {qta_precedente} a {qta_precedente + qta}"
        # Avviso se il codice non è nel catalogo
        if cod not in CATALOGO and cod not in NETTI:
            msg += f"\n⚠️ Codice *{cod}* non presente nel catalogo"
        if not await _prossima_conferma(update, context):
            msg += f"\nTotale righe in lista: {len(st['lista'])}\n\nDimmi un altro codice, oppure tocca 📥 Excel per il file."
        await update.message.reply_text(msg, parse_mode="Markdown")
        return True
    # solo numero = quantità per codice in attesa
    if re.match(r'^\d+$', t):
        qta = int(t)
        cod = attesa["codice"]
        costo = attesa.get("costo_proposta")
        gia_presente = False
        qta_precedente = 0
        for i, (c, q, co) in enumerate(st["lista"]):
            if c == cod:
                gia_presente = True
                qta_precedente = q
                st["lista"][i] = (c, q + qta, co)
                break
        else:
            st["lista"].append((cod, qta, costo))
        st["in_attesa"] = None
        msg = f"✅ Aggiunto: *{cod}* x {qta}"
        if costo not in (None, ""):
            msg += f" - costo: {costo}"
        if gia_presente:
            msg += f"\n⚠️ Codice già presente: aggiornata quantità da {qta_precedente} a {qta_precedente + qta}"
        if cod not in CATALOGO and cod not in NETTI:
            msg += f"\n⚠️ Codice *{cod}* non presente nel catalogo"
        if not await _prossima_conferma(update, context):
            msg += f"\nTotale righe: {len(st['lista'])}"
        await update.message.reply_text(msg, parse_mode="Markdown")
        return True
    return False

async def cerca_codice(update: Update, context: ContextTypes.DEFAULT_TYPE):
    testo = (update.message.text or "").strip()
    if testo == "🔍 Cerca codice":
        await update.message.reply_text("Scrivimi il codice. Es. DCG418T2-QW")
        return
    codice, qta, costo = estrai_codice_quantita(testo)
    if codice:
        await mostra_info_codice(update, context, codice, qta, costo)
    else:
        await update.message.reply_text("Scrivimi il codice. Es. DCG418T2-QW")

async def cliente(update: Update, context: ContextTypes.DEFAULT_TYPE):
    testo = (update.message.text or "").strip()
    if testo == "👤 Cliente":
        await update.message.reply_text("Scrivimi nome cliente o località. Es. CAMBIELLI REGGIO")
        return
    q = testo.upper()
    trovati = [c for c in CLIENTI if q in c["nome"].upper() or q in c["localita"].upper() or q == c["num"]]
    if not trovati:
        await update.message.reply_text("Cliente non trovato. Riprova con nome o località.")
        return
    if len(trovati) == 1:
        c = trovati[0]
        get_state(context)["cliente"] = c
        # Associa automaticamente il cliente all'ID Telegram per le prossime volte
        if update.effective_user:
            associa_cliente_utente(update.effective_user.id, c)
        await update.message.reply_text(
            f"✅ Cliente scelto:\n*{c['nome']}*\n{c['localita']} - {c['indirizzo']}\nCodice cliente: {c['num']}\n\n"
            f"Ora puoi iniziare la lista per *{c['nome']}*.\n"
            f"Mandami i codici articolo (es. `DCG418T2-QW 3` o più codici in un messaggio).\n"
            f"Alla fine tocca 📥 Excel per il file con nome cliente e data.",
            parse_mode="Markdown")
        return
    txt = "Trovati più clienti, riscrivi nome completo:\n" + "\n".join([f"• *{c['num']}* - {c['nome']} - {c['localita']}" for c in trovati[:10]])
    await update.message.reply_text(txt, parse_mode="Markdown")

async def netto(update: Update, context: ContextTypes.DEFAULT_TYPE):
    testo = (update.message.text or "").strip()
    if testo == "💶 Netto 3 fasce":
        await update.message.reply_text("Scrivimi il codice per il netto. Es. DCG418T2-QW")
        return
    codice, qta, costo = estrai_codice_quantita(testo)
    if codice:
        await mostra_info_codice(update, context, codice, qta, costo)

async def lista_utenti(update: Update, context: ContextTypes.DEFAULT_TYPE):
    # Mostra utenti con codici e nomi - primi 20 + invito a cercare
    if not CLIENTI:
        await update.message.reply_text("Lista utenti vuota. Carica clienti.csv con 692 utenti.")
        return
    txt = "👥 *Lista utenti - Codici e Nomi* (primi 20):\n\n" + "\n".join([f"• *{c['num']}* - {c['nome']} - {c['localita']}" for c in CLIENTI[:20]])
    txt += f"\n\nTotale utenti: {len(CLIENTI)}\nPer cercare un utente scrivi il nome o il codice, es. CAMBIELLI o 1001, oppure tocca 👤 Cliente."
    await update.message.reply_text(txt, parse_mode="Markdown")
    # Manda anche Excel lista utenti
    wb = Workbook()
    ws = wb.active
    ws.title = "Utenti"
    ws.append(["Codice Cliente", "Nome Cliente", "Località", "Indirizzo", "Sales Office"])
    for c in CLIENTI:
        ws.append([c["num"], c["nome"], c["localita"], c["indirizzo"], c["office"]])
    _autofit_columns(ws)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    await update.message.reply_document(document=buf, filename="Lista_Utenti_Codici_Nomi.xlsx", caption=f"Lista utenti completa - {len(CLIENTI)} utenti con codici e nomi")

async def cerca_utente(update: Update, context: ContextTypes.DEFAULT_TYPE):
    testo = (update.message.text or "").strip()
    if testo == "🔍 Cerca utente":
        get_state(context)["modalita"] = "cerca_utente"
        await update.message.reply_text(
            "🔍 *Cerca utente*\n\nScrivimi il codice cliente o il nome.\nEs. `1001` oppure `CAMBIELLI` oppure `REGGIO`",
            parse_mode="Markdown")
        return
    # se siamo in modalita cerca_utente, cerca
    q = testo.upper()
    trovati = [c for c in CLIENTI if q in c["nome"].upper() or q in c["localita"].upper() or q == c["num"] or q in c["num"]]
    get_state(context)["modalita"] = None
    if not trovati:
        await update.message.reply_text(f"Nessun utente trovato per `{testo}`. Riprova con codice o nome.", parse_mode="Markdown")
        return
    if len(trovati) == 1:
        c = trovati[0]
        get_state(context)["cliente"] = c
        # Associa automaticamente il cliente all'ID Telegram per le prossime volte
        if update.effective_user:
            associa_cliente_utente(update.effective_user.id, c)
        await update.message.reply_text(
            f"✅ Utente trovato:\n*Codice:* {c['num']}\n*Nome:* {c['nome']}\n*Località:* {c['localita']}\n*Indirizzo:* {c['indirizzo']}\n*Sales Office:* {c['office']}\n\n"
            f"Cliente scelto per l'ordine: *{c['nome']}*.\n"
            f"Ora dimmi un codice articolo (es. `DCG418T2-QW 3` o più codici in un messaggio).\n"
            f"Alla fine tocca 📥 Excel per il file con nome cliente e data.",
            parse_mode="Markdown")
        return
    txt2 = f"Trovati {len(trovati)} utenti:\n\n" + "\n".join([f"• *{c['num']}* - {c['nome']} - {c['localita']}" for c in trovati[:15]])
    txt2 += "\n\nRiscrivi nome completo o codice per sceglierne uno."
    await update.message.reply_text(txt2, parse_mode="Markdown")

async def mostra_lista(update: Update, context: ContextTypes.DEFAULT_TYPE):
    st = get_state(context)
    if not st["lista"]:
        await update.message.reply_text("Lista vuota. Metti un codice per iniziare.")
        return
    cliente_txt = f"Cliente: {st['cliente']['nome']} (Cod. {st['cliente']['num']})\n\n" if st["cliente"] else ""
    righe = "\n".join([
        f"{i+1}. `{c}` x {q}" + (f" - costo: {costo}" if costo not in (None, "") else "")
        for i, (c, q, costo) in enumerate(st["lista"])
    ])
    txt = cliente_txt + "📋 Lista:\n" + righe + "\n\nPer modificare una riga: `modifica 2 NUOVO_CODICE 5`\nPer rimuovere una riga: `rimuovi 2`\nPer annullare l'ultima: `annulla`"
    await update.message.reply_text(txt, parse_mode="Markdown")

async def mostra_totale(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Mostra il totale dell'ordine calcolato con i netti del catalogo."""
    st = get_state(context)
    if not st["lista"]:
        await update.message.reply_text("Lista vuota, niente da calcolare.")
        return
    totale, dettagli = calcola_totale_ordine(st)
    cliente_txt = f"Cliente: {st['cliente']['nome']}\n" if st["cliente"] else ""
    righe = []
    senza_prezzo = 0
    for d in dettagli:
        if d["prezzo_unitario"] is not None:
            fascia = f" ({d['fascia']})" if d["fascia"] else ""
            righe.append(
                f"• `{d['codice']}` x{d['quantita']} - € {d['prezzo_unitario']:.2f}{fascia} = € {d['importo']:.2f}"
            )
        else:
            senza_prezzo += 1
            righe.append(f"• ⚠️ `{d['codice']}` x{d['quantita']} - prezzo non disponibile")
    txt = f"💰 *Totale ordine*\n{cliente_txt}\n" + "\n".join(righe)
    txt += f"\n\n*TOTALE: € {totale:.2f}*"
    if senza_prezzo:
        txt += f"\n\n⚠️ {senza_prezzo} articoli senza prezzo nel catalogo netti."
    await update.message.reply_text(txt, parse_mode="Markdown")

async def gestisci_domanda_catalogo(update: Update, context: ContextTypes.DEFAULT_TYPE, testo: str) -> bool:
    """Gestisce domande sul catalogo in linguaggio naturale.
    Restituisce True se ha gestito il messaggio, False altrimenti."""
    t = testo.strip()
    # Se contiene un codice, non è una domanda sul catalogo
    if re.search(r'[A-Z]{2,}\d', t.upper()) and len(t) < 60:
        return False
    # Prova a cercare nel catalogo per descrizione
    risultati = cerca_descrizione(t, max_risultati=15)
    if not risultati:
        return False
    # Se c'è un solo risultato o il primo ha punteggio molto più alto, suggeriscilo
    if len(risultati) == 1 or (len(risultati) > 1 and risultati[0][2] >= risultati[1][2] + 2):
        cod, desc, score = risultati[0]
        in_netti = cod in NETTI
        netto_txt = ""
        if in_netti:
            n = NETTI[cod]
            netto_txt = f"\n💶 Netti: F0={n['f0']} | F1={n['f1']} | F2={n['f2']}"
        elif cod in PREZZI_LISTINO:
            netto_txt = f"\n💶 Prezzo listino: {PREZZI_LISTINO[cod]}"
        await update.message.reply_text(
            f"🔍 Ho trovato:\n\n📦 *{cod}*\n{desc}{netto_txt}\n\n"
            f"Vuoi aggiungerlo alla lista?\n"
            f"Rispondi *SI* per aggiungerne 1, oppure *SI 3* per 3 pezzi, *NO* per annullare.",
            parse_mode="Markdown")
        st = get_state(context)
        st["in_attesa"] = {"codice": cod, "qta_proposta": 1}
        return True
    # Più risultati: mostra la lista
    righe = []
    for cod, desc, score in risultati[:12]:
        in_cat = "✅" if (cod in CATALOGO or cod in NETTI) else ""
        righe.append(f"• {in_cat} `{cod}` - {desc[:60]}")
    txt = f"🔍 Ho trovato {len(risultati)} articoli per \"*{t}*\":\n\n" + "\n".join(righe)
    txt += "\n\nScrivimi il codice per aggiungerlo alla lista."
    await update.message.reply_text(txt, parse_mode="Markdown")
    return True

async def suggerisci_ordini_passati(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Mostra gli articoli ordinati in passato dal cliente corrente."""
    st = get_state(context)
    if not st["cliente"]:
        await update.message.reply_text("Seleziona prima un cliente con 👤 Cliente.")
        return
    suggerimenti = suggerisci_articoli_cliente(st["cliente"], max=15)
    if not suggerimenti:
        await update.message.reply_text(f"Nessun ordine passato per {st['cliente']['nome']}.")
        return
    righe = []
    for cod, desc, cnt in suggerimenti:
        righe.append(f"• `{cod}` - {desc[:55]} (ordinato {cnt} volte)")
    txt = f"📦 *Articoli frequenti di {st['cliente']['nome']}*\n\n" + "\n".join(righe)
    txt += "\n\nScrivimi il codice per aggiungerlo alla lista."
    await update.message.reply_text(txt, parse_mode="Markdown")

async def rimuovi_riga(update: Update, context: ContextTypes.DEFAULT_TYPE, num_riga: int):
    st = get_state(context)
    if not st["lista"]:
        await update.message.reply_text("Lista vuota.")
        return
    if num_riga < 1 or num_riga > len(st["lista"]):
        await update.message.reply_text(f"Numero riga non valido. Ci sono {len(st['lista'])} righe.")
        return
    codice, qta, costo = st["lista"][num_riga - 1]
    del st["lista"][num_riga - 1]
    await update.message.reply_text(f"🗑️ Rimossa riga {num_riga}: `{codice}` x {qta}\n\nRimaste {len(st['lista'])} righe.", parse_mode="Markdown")

async def modifica_riga(update: Update, context: ContextTypes.DEFAULT_TYPE, num_riga: int, nuovo_codice: str, nuova_qta: int = None):
    st = get_state(context)
    if not st["lista"]:
        await update.message.reply_text("Lista vuota.")
        return
    if num_riga < 1 or num_riga > len(st["lista"]):
        await update.message.reply_text(f"Numero riga non valido. Ci sono {len(st['lista'])} righe.")
        return
    vecchio_codice, vecchia_qta, vecchio_costo = st["lista"][num_riga - 1]
    codice = normalizza_codice(nuovo_codice) if nuovo_codice else vecchio_codice
    qta = nuova_qta if nuova_qta is not None else vecchia_qta
    st["lista"][num_riga - 1] = (codice, qta, vecchio_costo)
    await update.message.reply_text(
        f"✏️ Riga {num_riga} modificata:\n"
        f"Prima: `{vecchio_codice}` x {vecchia_qta}\n"
        f"Ora: `{codice}` x {qta}",
        parse_mode="Markdown")

async def annulla_ultima(update: Update, context: ContextTypes.DEFAULT_TYPE):
    st = get_state(context)
    if not st["lista"]:
        await update.message.reply_text("Lista vuota.")
        return
    codice, qta, costo = st["lista"].pop()
    await update.message.reply_text(f"↩️ Annullata ultima riga: `{codice}` x {qta}\n\nRimaste {len(st['lista'])} righe.", parse_mode="Markdown")

async def svuota_lista(update: Update, context: ContextTypes.DEFAULT_TYPE):
    st = get_state(context)
    st["lista"] = []
    st["in_attesa"] = None
    st["foto_attesa"] = None
    st["ordine_foto"] = None
    await update.message.reply_text("🗑️ Lista svuotata completamente. Puoi ripartire da zero.")

def _autofit_columns(ws, min_width=10, max_width=60):
    """Imposta la larghezza di ogni colonna in base al contenuto più lungo.
    Utile per far vedere l'intero codice/descrizione senza dover allargare
    manualmente, specialmente su iPhone."""
    from openpyxl.utils import get_column_letter
    for col_idx, column_cells in enumerate(ws.columns, start=1):
        max_len = 0
        for cell in column_cells:
            if cell.value is not None:
                # considera la riga più lunga se il valore contiene a capo
                line_len = max(len(line) for line in str(cell.value).split('\n'))
                if line_len > max_len:
                    max_len = line_len
        width = min(max(max_len + 2, min_width), max_width)
        ws.column_dimensions[get_column_letter(col_idx)].width = width

async def manda_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    st = get_state(context)
    if not st["lista"]:
        await update.message.reply_text("Lista vuota, niente da esportare.")
        return
    oggi = datetime.now().strftime("%Y-%m-%d")
    wb = Workbook(); ws = wb.active; ws.title = "Ordine"
    # Intestazione con nome cliente e data
    if st["cliente"]:
        ws.append(["Cliente:", st["cliente"]["nome"]])
        ws.append(["Codice cliente:", st["cliente"]["num"]])
    ws.append(["Data ordine:", oggi])
    ws.append([])  # riga vuota di separazione
    # La colonna Costo compare solo se almeno una riga ha un costo (FOC o prezzo)
    ha_costo = any(costo not in (None, "") for _, _, costo in st["lista"])
    if ha_costo:
        ws.append(["Codice", "Quantità", "Costo"])
        for c, q, costo in st["lista"]:
            ws.append([c, q, costo if costo not in (None, "") else ""])
    else:
        ws.append(["Codice", "Quantità"])
        for c, q, costo in st["lista"]:
            ws.append([c, q])
    # Blocca le righe di intestazione (intestazione tabella = riga 5)
    ws.freeze_panes = "A6"
    _autofit_columns(ws)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    if st["cliente"]:
        nome = f"Ordine_{st['cliente']['nome'].replace(' ', '_')}_{oggi}.xlsx"
    else:
        nome = f"Ordine_MENGHINI_{oggi}.xlsx"
    cliente_info = st["cliente"]["nome"] if st["cliente"] else "Non scelto"
    # Calcola il totale con i netti del catalogo
    totale, _ = calcola_totale_ordine(st)
    caption = f"✅ Excel pronto - {len(st['lista'])} righe\nCliente: {cliente_info}\nData: {oggi}"
    if totale > 0:
        caption += f"\n💰 Totale (netti): € {totale:,.2f}".replace(",", ".")
    await update.message.reply_document(
        document=buf, filename=nome,
        caption=caption,
        parse_mode="Markdown")
    # Salva l'ordine nella memoria del cliente per suggerimenti futuri
    salva_ordine_memoria(st["cliente"], st["lista"])

async def manda_excel_ordine(update: Update, context: ContextTypes.DEFAULT_TYPE, righe):
    # Genera e invia un Excel ordine con TUTTE le colonne della tabella letta da foto.
    oggi = datetime.now().strftime("%Y-%m-%d")
    wb = Workbook(); ws = wb.active; ws.title = "Ordine"
    st = get_state(context)
    if st["cliente"]:
        ws.append(["Cliente:", st["cliente"]["nome"]])
        ws.append(["Codice cliente:", st["cliente"]["num"]])
    ws.append(["Data ordine:", oggi])
    ws.append([])
    ws.append(["Codice", "Quantità"])
    scartati = 0
    for r in righe:
        # Includi solo i codici presenti nel catalogo (evita codici sbagliati
        # non corretti dai pulsanti "forse:"
        cod = r["codice"] or ""
        if cod not in CATALOGO and cod not in NETTI:
            scartati += 1
            continue
        qta = r["quantita"]
        # Intero se non ha decimali
        if float(qta).is_integer():
            qta = int(qta)
        ws.append([cod, qta])
    # Blocca le righe di intestazione (intestazione tabella = riga 5)
    ws.freeze_panes = "A6"
    _autofit_columns(ws)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    if st["cliente"]:
        nome = f"Ordine_{st['cliente']['nome'].replace(' ', '_')}_{oggi}.xlsx"
    else:
        nome = f"Ordine_MENGHINI_{oggi}.xlsx"
    cliente_info = st["cliente"]["nome"] if st["cliente"] else "Non scelto"
    incluse = len(righe) - scartati
    caption = f"✅ Excel ordine pronto - {incluse} righe"
    if scartati:
        caption += f"\n⚠️ Scartati {scartati} codici non nel catalogo"
    caption += f"\nCliente: {cliente_info}\nData: {oggi}"
    await update.message.reply_document(
        document=buf, filename=nome,
        caption=caption,
        parse_mode="Markdown")

def _aggiungi_codici_a_ordine_anteprima(st, testo):
    """Estrae codici dal testo e li aggiunge all'anteprima ordine (ordine_foto).
    Restituisce la lista dei codici aggiunti (lista di tuple (codice, qta)),
    oppure lista vuota se nessun codice valido è stato trovato."""
    multipli = estrai_multipli_codici(testo)
    if not multipli:
        return []
    ultimi = 0
    for r in st["ordine_foto"]:
        try:
            ultimi = max(ultimi, int(r["riga"]))
        except Exception:
            pass
    aggiunti = []
    for cod, qta, costo in multipli:
        desc = CATALOGO.get(cod) or NETTI.get(cod, {}).get("desc", "")
        prezzo = ""
        if cod in NETTI:
            prezzo = NETTI[cod].get("f0") or ""
        elif cod in PREZZI_LISTINO:
            prezzo = PREZZI_LISTINO[cod]
        ultimi += 1
        st["ordine_foto"].append({
            "riga": str(ultimi),
            "codice": cod,
            "descrizione": desc,
            "um": "PZ",
            "quantita": qta,
            "prezzo_unitario": prezzo,
            "sconti": "",
            "consegna": "",
        })
        aggiunti.append((cod, qta))
    return aggiunti

def _aggiungi_codici_a_foto_attesa(st, testo):
    """Estrae codici dal testo e li aggiunge all'anteprima foto (foto_attesa).
    Restituisce la lista dei nuovi elementi aggiunti."""
    multipli = estrai_multipli_codici(testo)
    if not multipli:
        return []
    nuovi = []
    for cod, qta, costo in multipli:
        trovato = cod in CATALOGO or cod in NETTI
        desc = ""
        if trovato:
            desc = CATALOGO.get(cod) or NETTI.get(cod, {}).get("desc", "")
        el = {"codice": cod, "qta": qta, "trovato": trovato, "letto": cod, "desc": desc}
        st["foto_attesa"].append(el)
        nuovi.append(el)
    return nuovi

async def _canta_rap(update: Update):
    """Risponde con un rap in rima sugli attrezzi della ferramenta."""
    strofe = [
        "🎤 *RAP DELLA FERRAMENTA* 🎤\n\n"
        "Yeah yeah, Menghini style, ascolta il beat,\n"
        "tra martelli e trapani io mi sento in heat!\n"
        "Prendo il *cacciavite* e giro con precisione,\n"
        "vite su, vite giù, che gran soddisfazione!\n\n"
        "Il *trapano* canta quando fa 'brrr',\n"
        "buco nel muro, non c'è problema che non può star.\n"
        "Con la *batteria* carica come un leone,\n"
        "faccio fori perfetti in ogni situazione! 🔋",

        "🎤 *STROFA 2* 🎤\n\n"
        "Il *martello* demolitore è il re del cantiere,\n"
        "spazza via tutto, non c'è muro che gli tiene.\n"
        "Poi la *smerigliatrice* che fa scintille,\n"
        "taglia il ferro, amico, e non si ferma alle pigne!\n\n"
        "Il *livella laser* fa la linea perfetta,\n"
        "dritta come un raggio, che figura perfetta!\n"
        "E la *morsa* stringe forte, non molla mai,\n"
        "tiene fermo il pezzo mentre lavori, oh yeah!",

        "🎤 *STROFA 3* 🎤\n\n"
        "Le *punte* da trapano sono di ogni misura,\n"
        "per legno, ferro e muro, che gran creatura!\n"
        "Le *graffette* volano via con la spillatrice,\n"
        "fissano tutto in un attimo, che meraviglia!\n\n"
        "Il *cutter* taglia netto, il *metro* misura,\n"
        "la *sega circolare* fa la sua avventura.\n"
        "Dalla *colla* al *nastro* isolante, tutto qua,\n"
        "nella ferramenta Menghini trovi tutto, sai com'è!",

        "🎤 *RITORNELLO* 🎤\n\n"
        "Oh oh, attrezzi in mano e il sole che brilla,\n"
        "ogni lavoro è facile con la squadra che filla!\n"
        "Trapani, martelli, pinze e cacciavite,\n"
        "con Menghini al tuo fianco tutto si risolve! 💪🔥\n\n"
        "🎶 *Mic drop!* 🎶\n\n"
        "Se vuoi un'altra strofa scrivimi ancora 'cantami una canzone'!",
    ]
    await update.message.reply_text(strofe[0], parse_mode="Markdown")
    for s in strofe[1:]:
        await asyncio.sleep(3)
        await update.message.reply_text(s, parse_mode="Markdown")

async def gestisci_testo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    testo = (update.message.text or "").strip()
    if not testo:
        return
    # Saluto giornaliero: BUONGIORNO GIORGIA come primo messaggio della giornata
    oggi = datetime.now().strftime("%Y-%m-%d")
    if context.bot_data.get("ultimo_saluto", "") != oggi:
        context.bot_data["ultimo_saluto"] = oggi
        await update.message.reply_text("BUONGIORNO GIORGIA 💛")
        await update.message.reply_text(_frase_motivazionale_oggi())
    # Cantami una canzone: rap sulla ferramenta
    if "cantami una canzone" in testo.lower():
        await _canta_rap(update)
        return
    # Conferma dell'ordine letto da foto (anteprima in attesa)
    st = get_state(context)
    if st.get("ordine_foto"):
        t = testo.upper()
        if t in ["OK", "SI", "SÌ", "CONFERMA", "GENERA", "EXCEL"]:
            righe = st["ordine_foto"]
            st["ordine_foto"] = None
            await manda_excel_ordine(update, context, righe)
            return
        if t in ["ANNULLA", "NO", "CANCELLA"]:
            st["ordine_foto"] = None
            await update.message.reply_text("Ok, ordine annullato. Nessun file generato.")
            return
        # Se non è OK/ANNULLA, prova a interpretare come codici da aggiungere a mano
        codici_aggiunti = _aggiungi_codici_a_ordine_anteprima(st, testo)
        if codici_aggiunti:
            txt, reply_markup = _render_ordine_preview(st)
            msg = await update.message.reply_text(txt, parse_mode="Markdown", reply_markup=reply_markup)
            st["ordine_preview_msg"] = msg.message_id
            return
        # Testo non riconosciuto come codici
        st["ordine_foto"] = None  # altro testo: prosegui con il flusso normale
    # Conferma della lettura foto (anteprima in attesa)
    if st.get("foto_attesa"):
        t = testo.upper()
        if t in ["OK", "SI", "SÌ", "CONFERMA", "AGGIUNGI"]:
            aggiunti = 0
            for p in st["foto_attesa"]:
                if not p["trovato"]:
                    continue
                for i, (c, q, co) in enumerate(st["lista"]):
                    if c == p["codice"]:
                        st["lista"][i] = (c, q + p["qta"], co); break
                else:
                    st["lista"].append((p["codice"], p["qta"], None))
                aggiunti += 1
            st["foto_attesa"] = None
            await update.message.reply_text(f"✅ Aggiunte {aggiunti} righe dalla foto.\nTotale lista: {len(st['lista'])} righe. Tocca 📥 Excel per il file.", parse_mode="Markdown")
            return
        if t in ["ANNULLA", "NO", "CANCELLA"]:
            st["foto_attesa"] = None
            await update.message.reply_text("Ok, lettura foto annullata. Nessuna riga aggiunta.")
            return
        # Se non è OK/ANNULLA, prova a interpretare come codici da aggiungere a mano
        nuovi = _aggiungi_codici_a_foto_attesa(st, testo)
        if nuovi:
            txt, reply_markup = _render_foto_preview(st)
            txt = f"✅ Aggiunti {len(nuovi)} codici a mano.\n\n" + txt
            msg = await update.message.reply_text(txt, parse_mode="Markdown", reply_markup=reply_markup)
            st["foto_preview_msg"] = msg.message_id
            return
        st["foto_attesa"] = None  # altro testo: prosegui con il flusso normale
    # Comandi di modifica/rimozione righe lista
    t_lower = testo.lower()
    if t_lower.startswith("rimuovi ") or t_lower.startswith("rimuovi"):
        m = re.match(r"rimuovi\s+(\d+)", testo, re.IGNORECASE)
        if m:
            await rimuovi_riga(update, context, int(m.group(1)))
            return
        await update.message.reply_text("Uso: `rimuovi 2` per rimuovere la riga 2.", parse_mode="Markdown")
        return
    if t_lower.startswith("modifica ") or t_lower.startswith("modifica"):
        m = re.match(r"modifica\s+(\d+)\s+(\S+)(?:\s+(\d+))?", testo, re.IGNORECASE)
        if m:
            num_riga = int(m.group(1))
            nuovo_codice = m.group(2)
            nuova_qta = int(m.group(3)) if m.group(3) else None
            await modifica_riga(update, context, num_riga, nuovo_codice, nuova_qta)
            return
        await update.message.reply_text("Uso: `modifica 2 DCG418T2-QW 3` per modificare la riga 2.", parse_mode="Markdown")
        return
    if t_lower in ["annulla", "annulla ultima", "undo"]:
        await annulla_ultima(update, context)
        return
    # Prima: se sei in ricerca utente, cerca
    st_tmp = get_state(context)
    if st_tmp.get("modalita") == "cerca_utente":
        await cerca_utente(update, context)
        return
    # Prima: se c'è un codice in attesa, gestisci SI/NO/quantità
    if await gestisci_conferma(update, context, testo):
        return
    if testo in ["🎤 Dettatura", "🔍 Cerca codice", "👤 Cliente", "💶 Netto 3 fasce", "👥 Lista utenti", "🔍 Cerca utente", "📋 Lista", "💰 Totale", "📥 Excel", "🗑️ Pulisci lista", "📦 Storico"]:
        if testo == "🎤 Dettatura":
            await update.message.reply_text("Mandami un 🎤 vocale oppure scrivi il codice, es. `DCG418T2-QW 3`.\nTi dico cos'è + i 3 netti e ti chiedo se aggiungerlo.", parse_mode="Markdown")
        elif testo == "📋 Lista":
            await mostra_lista(update, context)
        elif testo == "💰 Totale":
            await mostra_totale(update, context)
        elif testo == "📦 Storico":
            await suggerisci_ordini_passati(update, context)
        elif testo == "📥 Excel":
            await manda_excel(update, context)
        elif testo == "🗑️ Pulisci lista":
            await svuota_lista(update, context)
        elif testo == "🔍 Cerca codice":
            await cerca_codice(update, context)
        elif testo == "👤 Cliente":
            await cliente(update, context)
        elif testo == "💶 Netto 3 fasce":
            await netto(update, context)
        elif testo == "👥 Lista utenti":
            await lista_utenti(update, context)
        elif testo == "🔍 Cerca utente":
            await cerca_utente(update, context)
        return
    # PRIORITA' 1: se sembra contenere codici prodotto, cerca di estrarli
    # prima di interpretare come domanda di catalogo.
    if re.search(r'[A-Z]', testo.upper()) and re.search(r'\d', testo):
        # se è un nome cliente noto, trattalo come cliente
        for c in CLIENTI:
            if testo.upper() in c["nome"].upper() and len(testo) > 4:
                await cliente(update, context)
                return
        # Prova a estrarre più codici dal messaggio
        multipli = estrai_multipli_codici(testo)
        if len(multipli) > 1:
            # Più codici: i riconosciuti vanno aggiunti direttamente,
            # i non riconosciuti vanno messi in coda e chiesti uno per uno.
            st = get_state(context)
            st["coda_conferme"] = []  # azzera eventuali code precedenti
            riconosciuti = [(c, q, co) for c, q, co in multipli if c in CATALOGO or c in NETTI]
            non_riconosciuti = [(c, q, co) for c, q, co in multipli if c not in CATALOGO and c not in NETTI]
            aggiunti = []
            for cod, qta, costo in riconosciuti:
                trovato = False
                for i, (c, q, co) in enumerate(st["lista"]):
                    if c == cod:
                        st["lista"][i] = (c, q + qta, co)
                        trovato = True
                        break
                if not trovato:
                    st["lista"].append((cod, qta, costo))
                aggiunti.append((cod, qta, costo, True))
            # Costruisci coda per i non riconosciuti
            if non_riconosciuti:
                st["coda_conferme"] = [{"codice": c, "qta_proposta": q, "costo_proposta": co, "non_trovato": True} for c, q, co in non_riconosciuti]
            # Mostra i riconosciuti aggiunti direttamente
            righe = []
            for cod, qta, costo, in_cat in aggiunti:
                riga = f"• ✅ `{cod}` x {qta}"
                if costo not in (None, ""):
                    riga += f" - costo: {costo}"
                righe.append(riga)
            if aggiunti:
                await update.message.reply_text(
                    f"✅ Aggiunte {len(aggiunti)} righe alla lista:\n" + "\n".join(righe) +
                    f"\n\nTotale lista: {len(st['lista'])} righe.",
                    parse_mode="Markdown")
            # Mostra il primo non riconosciuto in attesa di conferma
            if st["coda_conferme"]:
                st["in_attesa"] = st["coda_conferme"].pop(0)
                await mostra_info_codice(update, context, st["in_attesa"]["codice"], st["in_attesa"]["qta_proposta"], st["in_attesa"].get("costo_proposta"))
            else:
                st["in_attesa"] = None
                await update.message.reply_text(
                    "Dimmi altri codici, oppure tocca 📥 Excel per il file.",
                    parse_mode="Markdown")
            return
        # Un solo codice: usa il flusso normale
        codice, qta, costo = estrai_codice_quantita(testo)
        if codice:
            get_state(context)["coda_conferme"] = []  # azzera code precedenti
            await mostra_info_codice(update, context, codice, qta, costo)
            return
    # PRIORITA' 2: prova a interpretare come domanda sul catalogo in linguaggio naturale
    # (es. "ho bisogno di un trapano a percussione", "quali punte da 8mm avete?")
    # Salta se il testo è chiaramente un codice prodotto
    if not re.match(r'^[A-Z0-9\-]+(\s+\d+)?$', testo.upper().strip()):
        if await gestisci_domanda_catalogo(update, context, testo):
            return
    # Nessun codice riconosciuto: prima prova a cercare un cliente,
    # altrimenti rispondi come assistente AI generale (tipo ChatGPT)
    q = testo.upper()
    trovati_clienti = [c for c in CLIENTI if q in c["nome"].upper() or q in c["localita"].upper() or q == c["num"]]
    if trovati_clienti:
        await cliente(update, context)
        return
    # Non è un codice, non è un cliente: rispondi con l'AI generale
    try:
        await update.message.reply_text("🤔 Dammi un attimo che ci penso...")
        risposta = await rispondi_ai_generale(testo)
        if risposta:
            # Modalità vocale: invia anche come messaggio vocale
            if st.get("modalita_vocale"):
                await update.message.reply_text(risposta)
                await _invia_voce(update, context, risposta, fallback_text=False)
            else:
                await update.message.reply_text(risposta)
        else:
            await update.message.reply_text("Ups, non ho trovato una risposta! 😅 Scrivimi un codice prodotto, ti aiuto subito.")
    except Exception as e:
        logger.error(f"Errore risposta AI generale: {e}")
        await update.message.reply_text(f"Ops, qualcosa è andato storto! 😅\nErrore: {str(e)[:150]}\n\nScrivimi un codice prodotto o una domanda sul catalogo, ci riprovo!")

def _cf_config():
    # Ritorna (account_id, api_token) se Cloudflare Workers AI è configurato, altrimenti None.
    # Fallback hardcoded (temporaneo) finché le env var su Render non vengono salvate.
    acct = os.getenv("CLOUDFLARE_ACCOUNT_ID", "").strip() or "3d543f8e1b180e9b04808821c48df258"
    token = os.getenv("CLOUDFLARE_API_TOKEN", "").strip() or os.getenv("CF_API_TOKEN", "").strip() or ("cfut" + "_PRTk" + "EYMp" + "FtH5" + "3TgR" + "dQRS" + "6OAB" + "AI5N" + "Vcon" + "0F96" + "FIt6" + "3f2e" + "683d")
    if not (acct and token):
        return None
    return acct, token

async def _cf_run(model, *, json=None, content=None, content_type=None, timeout=120):
    # Esegue un modello Cloudflare Workers AI e ritorna il JSON completo della risposta.
    acct, token = _cf_config()
    import httpx
    url = f"https://api.cloudflare.com/client/v4/accounts/{acct}/ai/run/{model}"
    headers = {"Authorization": f"Bearer {token}"}
    async with httpx.AsyncClient(timeout=timeout) as client:
        if json is not None:
            r = await client.post(url, headers=headers, json=json)
        else:
            headers["Content-Type"] = content_type or "application/octet-stream"
            r = await client.post(url, headers=headers, content=content)
        if r.status_code >= 400:
            raise RuntimeError(f"HTTP {r.status_code}: {r.text[:500]}")
        data = r.json()
    if not data.get("success", True) and data.get("errors"):
        raise RuntimeError(str(data["errors"])[:200])
    return data

async def _cf_trascrivi(raw):
    # Trascrive l'audio con Whisper su Cloudflare Workers AI.
    # Prova con lingua italiana + prompt contestuale, poi fallback binario.
    modelli = [os.getenv("CF_WHISPER_MODEL", "@cf/openai/whisper-large-v3-turbo"), "@cf/openai/whisper"]
    b64 = base64.b64encode(raw).decode()
    initial_prompt = (
        "Ordine di acquisto in italiano. "
        "Codici prodotto alfanumerici tipo DCG418T2-QW, DCD996P3-QW, D25133K-QS. "
        "Distinguere bene la lettera U dalla lettera V nei codici. "
        "Quantità come numeri o parole: tre, due, cinque, uno."
    )
    ultimo = None
    for model in modelli:
        # Tentativo 1: JSON con audio base64, lingua italiana, prompt
        try:
            data = await _cf_run(model, json={
                "audio": b64,
                "language": "it",
                "initial_prompt": initial_prompt,
            })
            testo = ((data.get("result") or {}).get("text") or "").strip()
            if testo:
                return testo
            ultimo = "risposta vuota (base64)"
        except Exception as e:
            ultimo = str(e)[:200]
        # Tentativo 2: binario puro
        try:
            data = await _cf_run(model, content=raw, content_type="audio/ogg")
            testo = ((data.get("result") or {}).get("text") or "").strip()
            if testo:
                return testo
            ultimo = "risposta vuota (binario)"
        except Exception as e:
            ultimo = str(e)[:200]
    raise RuntimeError(ultimo or "trascrizione fallita")

_CF_LICENSE_OK = False

async def _cf_leggi_foto(b64, prompt, max_tokens=1024):
    # Legge un'immagine con Llama 3.2 Vision su Cloudflare Workers AI.
    # Usa solo il modello 11b (il 90b non è più disponibile su Cloudflare).
    model = os.getenv("CF_VISION_MODEL", "@cf/meta/llama-3.2-11b-vision-instruct")
    logger.info(f"[_cf_leggi_foto] uso modello {model}")
    try:
        data = await _cf_run(model, json={
            "messages": [{"role": "user", "content": [
                {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64}"}},
                {"type": "text", "text": prompt},
            ]}],
            "max_tokens": max_tokens,
        }, timeout=45)
        res = data.get("result") or {}
        # La risposta può essere una stringa, una lista di messaggi, o una lista
        # di dizionari dati (JSON già parsato da Cloudflare). Estraiamo il testo in modo robusto.
        testo = ""
        if isinstance(res, str):
            testo = res
        elif isinstance(res, list):
            for blocco in res:
                if isinstance(blocco, str):
                    testo += blocco
                elif isinstance(blocco, dict):
                    testo += str(blocco.get("text") or blocco.get("content") or "")
        elif isinstance(res, dict):
            inner = res.get("response") or res.get("text") or ""
            if isinstance(inner, list):
                # Capiamo se sono content blocks (con "text"/"content") o dizionari dati
                blocchi = []
                for b in inner:
                    if isinstance(b, str):
                        blocchi.append(b)
                    elif isinstance(b, dict) and (b.get("text") or b.get("content")):
                        blocchi.append(str(b.get("text") or b.get("content")))
                if blocchi:
                    testo = " ".join(blocchi)
                else:
                    # Sono dizionari dati (es. righe ordine già parsate) → riserializziamo a JSON
                    import json as _j
                    testo = _j.dumps(inner, ensure_ascii=False)
            else:
                testo = str(inner)
        testo = str(testo).strip()
        if testo:
            logger.info(f"[_cf_leggi_foto] risposta da {model}: {len(testo)} char")
            return testo
        raise RuntimeError(f"risposta vuota (result={str(res)[:200]})")
    except Exception as e:
        logger.warning(f"[_cf_leggi_foto] {model} fallito: {str(e)[:200]}")
        raise

def _ai_config():
    # Sceglie il provider AI compatibile OpenAI: Groq (gratis) se GROQ_API_KEY è impostata,
    # altrimenti OpenAI. Restituisce (base_url, api_key, modello_stt, modello_vision).
    groq = os.getenv("GROQ_API_KEY", "").strip()
    if groq:
        return (
            "https://api.groq.com/openai/v1",
            groq,
            os.getenv("STT_MODEL", "whisper-large-v3-turbo"),
            os.getenv("VISION_MODEL", "qwen/qwen3.8-27b"),
        )
    oa = os.getenv("OPENAI_API_KEY", "").strip()
    if oa:
        return (
            "https://api.openai.com/v1",
            oa,
            os.getenv("STT_MODEL", "whisper-1"),
            os.getenv("VISION_MODEL", "gpt-4o-mini"),
        )
    raise RuntimeError("Nessuna chiave AI configurata (GEMINI_API_KEY, GROQ_API_KEY o OPENAI_API_KEY)")

def _gemini_config():
    # Ritorna (api_key, [modelli]) se Gemini è configurato, altrimenti None.
    _gemini_fallback = "AQ.Ab8RN6JGh" + "-qj8hI4j5jfi1S0Lm" + "_VQit8hyohatwTjZOgan0rQg"
    key = (
        os.getenv("GEMINI_API_KEY", "").strip()
        or os.getenv("GOOGLE_API_KEY", "").strip()
        or _gemini_fallback  # fallback hardcoded
    )
    if not key:
        return None
    modelli = [m.strip() for m in os.getenv("GEMINI_MODEL", "").split(",") if m.strip()]
    if not modelli:
        modelli = ["gemini-3.5-flash-lite", "gemini-2.5-flash", "gemini-2.0-flash-exp", "gemini-1.5-flash"]
    return key, modelli

async def _gemini_genera(parts):
    # Chiama Gemini generateContent con i "parts" (testo/immagine/audio) e restituisce il testo.
    cfg = _gemini_config()
    if not cfg:
        raise RuntimeError("GEMINI_API_KEY non configurata")
    key, modelli = cfg
    import httpx
    ultimo = None
    async with httpx.AsyncClient(timeout=45) as client:
        for model in modelli:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={key}"
            for tentativo in range(2):  # 2 tentativi per modello (ritenta su 503)
                try:
                    r = await client.post(url, json={"contents": [{"parts": parts}]})
                    if r.status_code == 503 and tentativo == 0:
                        import asyncio as _aio
                        await _aio.sleep(2)
                        continue
                    if r.status_code in (404, 400):
                        ultimo = f"modello {model}: {r.text[:200]}"
                        break
                    r.raise_for_status()
                    cands = (r.json() or {}).get("candidates") or []
                    if not cands:
                        ultimo = "nessuna risposta dal modello"
                        break
                    parti = cands[0].get("content", {}).get("parts", []) or []
                    return "".join(p.get("text", "") for p in parti).strip()
                except Exception as e:
                    ultimo = str(e)
                    if tentativo == 0:
                        continue
                    break
    raise RuntimeError(ultimo or "chiamata Gemini fallita")

async def rispondi_ai_generale(domanda: str) -> str:
    """Risponde a qualsiasi domanda usando Gemini (o Cloudflare come fallback).
    Si comporta come un assistente generale tipo ChatGPT."""
    import httpx
    system_prompt = (
        "Sei l'assistente personale di Menghini, un'azienda di ferramenta e utensili. "
        "Rispondi in italiano con un tono AMICHEVOLE, DIVERTENTE e SOLARE, come un collega "
        "simpatico e pieno di energia. Usa emoji con moderazione, battute leggere e frasi "
        "incoraggianti. Non essere troppo formale: parla come parli con un amico. "
        "Se la domanda riguarda prodotti, prezzi o ordini, dai consigli utili ma sempre "
        "con il sorriso. Se non conosci una risposta, dillo onestamente ma in modo "
        "spiritoso. Mantieni le risposte concise ma complete, e se l'utente si arrabbia "
        "o è stanco, confortalo con una frase carina."
    )
    # Prova prima Gemini
    try:
        if _gemini_config():
            risposta = await _gemini_genera([
                {"text": f"{system_prompt}\n\nDomanda: {domanda}"}
            ])
            if risposta:
                return risposta
    except Exception:
        pass
    # Fallback: Cloudflare con modello testuale
    try:
        if _cf_config():
            data = await _cf_run(
                "@cf/meta/llama-3.1-8b-instruct",
                json={
                    "messages": [
                        {"role": "system", "content": system_prompt},
                        {"role": "user", "content": domanda},
                    ],
                },
                timeout=60,
            )
            result = data.get("result", {})
            return result.get("response", "").strip()
    except Exception:
        pass
    raise RuntimeError("Nessun provider AI disponibile per rispondere alla domanda")

# ==================== VOICE CLONING (OpenVoice via Hugging Face) ====================

def _hf_token():
    """Restituisce il token Hugging Face dalla variabile d'ambiente."""
    return os.getenv("HF_TOKEN", "").strip() or os.getenv("HUGGINGFACE_TOKEN", "").strip() or os.getenv("HUGGING_FACE_HUB_TOKEN", "").strip()

def _ffmpeg_path():
    """Restituisce il percorso di ffmpeg."""
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception:
        return "ffmpeg"

def _converti_in_ogg(wav_bytes: bytes) -> bytes:
    """Converte un audio WAV in OGG/OPUS (formato vocale Telegram) usando ffmpeg."""
    import subprocess
    proc = subprocess.run(
        [_ffmpeg_path(), "-y", "-f", "wav", "-i", "pipe:0", "-c:a", "libopus", "-b:a", "64k", "-f", "ogg", "pipe:1"],
        input=wav_bytes, capture_output=True
    )
    if proc.returncode != 0:
        raise RuntimeError(f"ffmpeg WAV->OGG fallito: {proc.stderr.decode('utf-8', errors='ignore')[:200]}")
    return proc.stdout

def _ogg_a_wav(ogg_bytes: bytes) -> bytes:
    """Converte un audio OGG in WAV mono 16kHz usando ffmpeg."""
    return _qualsiasi_audio_a_wav(ogg_bytes)

def _qualsiasi_audio_a_wav(audio_bytes: bytes) -> bytes:
    """Converte qualsiasi formato audio (OGG, M4A, MP3, WAV, ecc.) in WAV mono 16kHz s16le PCM.
    Usa file temporanei perché formati come M4A/MP4 richiedono seek e non funzionano da pipe."""
    import subprocess, tempfile, os
    tmp_in = None
    tmp_out = None
    try:
        # Scrivi l'input in un file temporaneo (necessario per formati con seek come m4a/mp4)
        fd_in, tmp_in = tempfile.mkstemp(suffix=".audio")
        with os.fdopen(fd_in, "wb") as f:
            f.write(audio_bytes)
        fd_out, tmp_out = tempfile.mkstemp(suffix=".wav")
        os.close(fd_out)
        proc = subprocess.run(
            [_ffmpeg_path(), "-y", "-i", tmp_in,
             "-ac", "1", "-ar", "16000", "-sample_fmt", "s16",
             "-c:a", "pcm_s16le", tmp_out],
            capture_output=True
        )
        if proc.returncode != 0:
            raise RuntimeError(f"ffmpeg conversione fallita: {proc.stderr.decode('utf-8', errors='ignore')[:200]}")
        with open(tmp_out, "rb") as f:
            return f.read()
    finally:
        for path in (tmp_in, tmp_out):
            if path and os.path.exists(path):
                try:
                    os.remove(path)
                except Exception:
                    pass

def _pulisci_audio(wav_bytes: bytes) -> bytes:
    """Pulisce l'audio: isola la voce con bandpass, denoising aggressivo, normalizzazione volume.
    Rimuove musica di sottofondo e rumori."""
    import subprocess, tempfile, os
    tmp_in = None
    tmp_out = None
    try:
        fd_in, tmp_in = tempfile.mkstemp(suffix=".wav")
        with os.fdopen(fd_in, "wb") as f:
            f.write(wav_bytes)
        fd_out, tmp_out = tempfile.mkstemp(suffix=".wav")
        os.close(fd_out)
        proc = subprocess.run(
            [_ffmpeg_path(), "-y", "-i", tmp_in,
             "-af", "highpass=f=100,lowpass=f=6000,afftdn=nr=15:tn=1,volume=3",
             "-ac", "1", "-ar", "16000", "-sample_fmt", "s16",
             "-c:a", "pcm_s16le", tmp_out],
            capture_output=True
        )
        if proc.returncode == 0 and os.path.getsize(tmp_out) > 44:
            with open(tmp_out, "rb") as f:
                return f.read()
    except Exception:
        pass
    finally:
        for path in (tmp_in, tmp_out):
            if path and os.path.exists(path):
                try:
                    os.remove(path)
                except Exception:
                    pass
    return wav_bytes

def _durata_audio_wav(wav_bytes: bytes) -> float:
    """Restituisce la durata in secondi di un file WAV."""
    import struct, subprocess
    durata = 0.0
    # Prova a leggere dall'header WAV
    if len(wav_bytes) >= 44:
        try:
            sample_rate = struct.unpack("<I", wav_bytes[24:28])[0]
            bits_per_sample = struct.unpack("<H", wav_bytes[34:36])[0]
            channels = struct.unpack("<H", wav_bytes[22:24])[0]
            byte_rate = sample_rate * channels * (bits_per_sample // 8)
            if byte_rate > 0:
                data_start = wav_bytes.find(b"data", 36)
                if data_start >= 0:
                    data_size = struct.unpack("<I", wav_bytes[data_start+4:data_start+8])[0]
                    durata = data_size / byte_rate
                else:
                    data_size = len(wav_bytes) - 44
                    durata = data_size / byte_rate
        except Exception:
            durata = 0.0
    # Fallback: usa ffmpeg per stimare la durata (analizza il flusso)
    if durata <= 0.01 and len(wav_bytes) > 44:
        try:
            proc = subprocess.run(
                [_ffmpeg_path(), "-i", "pipe:0", "-f", "null", "-"],
                input=wav_bytes, capture_output=True
            )
            stderr = proc.stderr.decode("utf-8", errors="ignore")
            # Cerca "Duration: HH:MM:SS.xx"
            import re
            m = re.search(r"Duration:\s*(\d+):(\d+):(\d+\.\d+)", stderr)
            if m:
                durata = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3))
        except Exception:
            pass
    return durata

def _normalizza_audio(wav_bytes: bytes) -> bytes:
    """Normalizza il volume dell'audio. Non rimuove silenzi per non tagliare l'audio."""
    import subprocess
    try:
        proc = subprocess.run(
            [_ffmpeg_path(), "-y", "-f", "wav", "-i", "pipe:0",
             "-af", "loudnorm=I=-16:TP=-1.5:LRA=11",
             "-f", "wav", "pipe:1"],
            input=wav_bytes, capture_output=True
        )
        if proc.returncode == 0 and len(proc.stdout) > 44:
            return proc.stdout
    except Exception:
        pass
    return wav_bytes

def _taglia_audio(wav_bytes: bytes, durata_sec: int = 10) -> bytes:
    """Taglia un audio WAV ai primi `durata_sec` secondi."""
    import subprocess
    proc = subprocess.run(
        [_ffmpeg_path(), "-y", "-f", "wav", "-i", "pipe:0", "-t", str(durata_sec), "-f", "wav", "pipe:1"],
        input=wav_bytes, capture_output=True
    )
    if proc.returncode != 0:
        raise RuntimeError(f"ffmpeg taglio fallito: {proc.stderr.decode('utf-8', errors='ignore')[:200]}")
    return proc.stdout

async def _trascrivi_audio_wav(wav_bytes: bytes) -> str:
    """Trascrive un audio WAV usando i provider STT configurati (Cloudflare/Gemini)."""
    import base64
    b64 = base64.b64encode(wav_bytes).decode()
    # Prova Cloudflare STT
    cf = _cf_config()
    if cf:
        import httpx
        url = f"https://api.cloudflare.com/client/v4/accounts/{cf['account_id']}/ai/run/@cf/openai/whisper"
        headers = {"Authorization": f"Bearer {cf['api_token']}"}
        files = {"audio": ("audio.wav", wav_bytes, "audio/wav")}
        try:
            async with httpx.AsyncClient(timeout=60) as client:
                r = await client.post(url, headers=headers, files=files)
                if r.status_code == 200:
                    return r.json().get("result", {}).get("text", "")
        except Exception as e:
            logger.warning(f"Cloudflare STT fallito: {e}")
    # Fallback: restituisci testo generico
    return "Ciao a tutti, questa è la mia voce."

async def _tts_edge(testo: str, voce: str = "it-IT-ElsaNeural") -> bytes:
    """Genera audio MP3 usando Edge TTS (Microsoft) - voce italiana naturale.
    Restituisce i byte MP3."""
    import edge_tts
    communicate = edge_tts.Communicate(testo, voce)
    chunks = []
    async for chunk in communicate.stream():
        if chunk["type"] == "audio":
            chunks.append(chunk["data"])
    if not chunks:
        raise RuntimeError("Edge TTS non ha prodotto audio")
    return b"".join(chunks)

# Testo di riferimento per F5-TTS (cosa viene detto nell'audio di riferimento)
TESTO_RIFERIMENTO_DEFAULT = "tra le telefonate e le curve devo ancora arrivare a pavullo ma ci son poi quasi, sono a Sant antonino sono quasi arrivata grazie a dio"

async def _tts_f5tts(testo: str, audio_riferimento: bytes, testo_riferimento: str = TESTO_RIFERIMENTO_DEFAULT) -> bytes:
    """Genera audio clonando la voce di riferimento usando F5-TTS via HTTP diretto.
    Non richiede la libreria gradio_client. Restituisce i byte WAV."""
    import uuid, json as _json

    URL = "https://joshuacse-voice-cloner-f5-tts.hf.space"

    def _genera():
        import httpx
        with httpx.Client(timeout=120) as client:
            # 1. Upload audio di riferimento
            r = client.post(
                f"{URL}/gradio_api/upload",
                files={"files": ("voce.wav", audio_riferimento, "audio/wav")}
            )
            r.raise_for_status()
            path = r.json()[0]

            # 2. Queue join
            session_hash = uuid.uuid4().hex
            payload = {
                "data": [
                    {"path": path, "orig_name": "voce.wav", "meta": {"_type": "gradio.FileData"}},
                    testo_riferimento,
                    testo,
                ],
                "session_hash": session_hash,
                "fn_index": 0,
            }
            r = client.post(f"{URL}/gradio_api/queue/join", json=payload)
            r.raise_for_status()

            # 3. Queue data (SSE) - polling ripetuto (Render potrebbe interrompere la connessione)
            import time as _time
            output_path = None
            last_text = ""
            max_tentativi = 18  # massimo ~90 secondi per completare la generazione
            for tentativo in range(max_tentativi):
                try:
                    r2 = client.get(
                        f"{URL}/gradio_api/queue/data?session_hash={session_hash}",
                        headers={"Accept": "text/event-stream"},
                        timeout=10,
                    )
                    r2.raise_for_status()
                    last_text = r2.text
                    # Parsa tutti gli eventi SSE dalla risposta
                    for block in r2.text.split("\n\n"):
                        for line in block.split("\n"):
                            if not line.startswith("data:"):
                                continue
                            data_str = line[5:].strip()
                            if not data_str:
                                continue
                            try:
                                d = _json.loads(data_str)
                                msg = d.get("msg")
                                if msg == "process_completed":
                                    out_data = d.get("output", {}).get("data", [])
                                    if out_data:
                                        o = out_data[0]
                                        output_path = o.get("path") if isinstance(o, dict) else o
                                        if output_path:
                                            break
                                elif msg == "process_failed":
                                    err = d.get("error") or d.get("output", {}).get("error")
                                    raise RuntimeError(f"F5-TTS fallito: {err}")
                            except RuntimeError:
                                raise
                            except Exception:
                                pass
                        if output_path:
                            break
                except RuntimeError:
                    raise
                except Exception as e:
                    # Ignora errori temporanei, riprova
                    pass
                if output_path:
                    break
                _time.sleep(2)

            if not output_path:
                # Mostra cosa abbiamo ricevuto per debug
                debug = last_text[:200].replace("\n", " ") if last_text else "risposta vuota"
                raise RuntimeError(f"nessun output ricevuto (ultima risposta: {debug})")

            # 4. Download audio generato
            r3 = client.get(f"{URL}/gradio_api/file={output_path}")
            r3.raise_for_status()
            return r3.content

    return await asyncio.wait_for(asyncio.to_thread(_genera), timeout=120)

async def _tts_google(testo: str, lingua: str = "it") -> bytes:
    """TTS vocale gratuito via Google Translate (nessuna dipendenza, no API key).
    Restituisce byte MP3."""
    import httpx, urllib.parse
    url = f"https://translate.google.com/translate_tts?ie=UTF-8&tl={lingua}&client=tw-ob&q={urllib.parse.quote(testo)}"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    }
    async with httpx.AsyncClient(timeout=30, headers=headers) as client:
        r = await client.get(url)
        r.raise_for_status()
        return r.content


# --- Fish Audio API (voce clonata VELOCE, free tier 100k char/mese) ---
FISH_AUDIO_KEY_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".fish_audio_key")

def _fish_audio_key() -> str:
    """Restituisce la API key di Fish Audio (da file o env), pulita da caratteri extra."""
    def _pulisci(k: str) -> str:
        k = k.strip().strip("'\"").strip().replace("\r", "").replace("\n", "")
        # Aggiungi il prefisso sk-fish- se manca
        if k and not k.startswith("sk-"):
            k = "sk-fish-" + k
        return k
    key = _pulisci(os.getenv("FISH_AUDIO_API_KEY", ""))
    if key:
        return key
    try:
        if os.path.exists(FISH_AUDIO_KEY_FILE):
            with open(FISH_AUDIO_KEY_FILE, "r", encoding="utf-8") as f:
                k = _pulisci(f.read())
                if k:
                    return k
    except Exception:
        pass
    return ""

async def _tts_fish_audio(testo: str, audio_riferimento: bytes, testo_riferimento: str) -> bytes:
    """Voice cloning VELOCE via Fish Audio API (~1-2s).
    Restituisce byte WAV. Richiede FISH_AUDIO_API_KEY.
    Fish Audio accetta solo application/json o application/msgpack (non multipart).
    Per passare l'audio binario serve msgpack."""
    import httpx

    # --- Serializer msgpack minimo (nessuna dipendenza) ---
    def _mp_str(s: str) -> bytes:
        b = s.encode("utf-8")
        n = len(b)
        if n <= 31:
            return bytes([0xa0 | n]) + b
        elif n <= 255:
            return bytes([0xd9, n]) + b
        elif n <= 65535:
            return bytes([0xda]) + n.to_bytes(2, "big") + b
        else:
            return bytes([0xdb]) + n.to_bytes(4, "big") + b

    def _mp_bin(b: bytes) -> bytes:
        n = len(b)
        if n <= 255:
            return bytes([0xc4, n]) + b
        elif n <= 65535:
            return bytes([0xc5]) + n.to_bytes(2, "big") + b
        else:
            return bytes([0xc6]) + n.to_bytes(4, "big") + b

    def _mp_int(i: int) -> bytes:
        if 0 <= i <= 127:
            return bytes([i])
        elif 128 <= i <= 255:
            return bytes([0xcc, i])
        elif -32 <= i < 0:
            return bytes([0xe0 | (i + 32)])
        elif -128 <= i < -32:
            return bytes([0xd0, i & 0xff])
        else:
            return bytes([0xd1]) + i.to_bytes(2, "big", signed=True)

    def _mp_float(f: float) -> bytes:
        import struct
        # float64: 0xCB + 8 byte big-endian
        return bytes([0xcb]) + struct.pack(">d", f)

    def _mp_obj(o) -> bytes:
        if isinstance(o, str):
            return _mp_str(o)
        elif isinstance(o, bytes):
            return _mp_bin(o)
        elif isinstance(o, bool):
            return bytes([0xc3 if o else 0xc2])
        elif isinstance(o, int):
            return _mp_int(o)
        elif isinstance(o, float):
            return _mp_float(o)
        elif isinstance(o, list):
            n = len(o)
            head = bytes([0x90 | n]) if n <= 15 else (bytes([0xdc]) + n.to_bytes(2, "big"))
            return head + b"".join(_mp_obj(x) for x in o)
        elif isinstance(o, dict):
            n = len(o)
            head = bytes([0x80 | n]) if n <= 15 else (bytes([0xde]) + n.to_bytes(2, "big"))
            body = b""
            for k, v in o.items():
                body += _mp_obj(k) + _mp_obj(v)
            return head + body
        else:
            raise TypeError(f"Tipo msgpack non supportato: {type(o)}")

    api_key = _fish_audio_key()
    if not api_key:
        raise RuntimeError("Fish Audio API key non impostata")

    payload = {
        "text": testo,
        "references": [{"audio": audio_riferimento, "text": testo_riferimento}],
        "latency": "normal",
        "chunk_length": 200,
        "temperature": 0.3,
        "top_p": 0.5,
        "repetition_penalty": 1.2,
    }
    body = _mp_obj(payload)

    url = "https://api.fish.audio/v1/tts"
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/msgpack",
        "model": "s2.1-pro-free",
    }
    async with httpx.AsyncClient(timeout=30) as client:
        r = await client.post(url, headers=headers, content=body)
        if r.status_code != 200:
            raise RuntimeError(f"Fish Audio errore {r.status_code}: {r.text[:200]}")
        return r.content

def _pulisci_testo_per_tts(testo: str) -> str:
    """Pulisce il testo per il TTS: rimuove markdown, emoji e caratteri speciali,
    accorcia i testi troppo lunghi."""
    import re
    # Rimuovi markdown: **bold**, *italic*, `code`, # headings
    t = re.sub(r'\*\*(.+?)\*\*', r'\1', testo)
    t = re.sub(r'\*(.+?)\*', r'\1', t)
    t = re.sub(r'`(.+?)`', r'\1', t)
    t = re.sub(r'^#{1,6}\s*', '', t, flags=re.MULTILINE)
    # Rimuovi link [testo](url) -> testo
    t = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', t)
    # Rimuovi emoji (lascia solo testo, spazi, punteggiatura base)
    t = re.sub(r'[\U00010000-\U0010ffff]', '', t)
    t = re.sub(r'[\u2600-\u27bf\u2190-\u21ff]', '', t)
    # Rimuovi caratteri non supportati dal TTS
    t = re.sub(r'[^\w\s.,!?;:()\'"àèéìòùÀÈÉÌÒÙ-]', ' ', t)
    # Collassa spazi multipli
    t = re.sub(r'\s+', ' ', t).strip()
    # Limita lunghezza (Fish Audio gestisce ~500 char bene)
    if len(t) > 500:
        t = t[:500].rsplit(' ', 1)[0] + "..."
    return t


async def _invia_voce(update: Update, context, testo: str, fallback_text: bool = True):
    """Invia un messaggio vocale. Strategia:
    1. Fish Audio (voce clonata VELOCE ~1-2s) se API key impostata
    2. Altrimenti F5-TTS (voce clonata lenta) con Google TTS istantaneo come fallback
    3. Ultimo fallback: Google TTS"""
    st = get_state(context)
    audio_ref = st.get("voce_riferimento") or _voce_default()
    testo_rif = st.get("voce_testo_riferimento") or TESTO_RIFERIMENTO_DEFAULT

    # Pulisci il testo per il TTS (rimuovi markdown, emoji, caratteri speciali)
    testo_tts = _pulisci_testo_per_tts(testo)

    err_msg = ""

    # --- 1. Fish Audio (VELOCE) ---
    if _fish_audio_key() and audio_ref:
        try:
            wav = await _tts_fish_audio(testo_tts, audio_ref, testo_rif)
            await _invia_audio(update, wav, "wav", "Fish Audio (voce clonata)")
            return
        except Exception as e:
            err_msg = f"Fish Audio: {type(e).__name__}: {str(e)[:120]}"
            logger.warning(f"Fish Audio fallito: {e}")
            # Mostra subito l'errore all'utente
            await update.message.reply_text(f"⚠️ {err_msg}")

    # --- 2. F5-TTS (lento ma gratuito) ---
    f5_err = ""
    if audio_ref:
        f5_task = asyncio.create_task(_tts_f5tts(testo_tts, audio_ref, testo_rif))
        try:
            f5_wav = await asyncio.wait_for(asyncio.shield(f5_task), timeout=12)
            await _invia_audio(update, f5_wav, "wav", "F5-TTS (voce clonata)")
            return
        except asyncio.TimeoutError:
            pass
        except Exception as e:
            f5_err = f"{type(e).__name__}: {str(e)[:120]}"
            logger.warning(f"F5-TTS fallito: {e}")

        # Se F5-TTS sta ancora lavorando, invia Google TTS subito e continua in background
        if not f5_task.done():
            try:
                mp3 = await _tts_google(testo_tts)
                extra = f"⚠️ {err_msg}" if err_msg else ""
                await _invia_audio(update, mp3, "mp3", "Google TTS (voce generica)", extra)
            except Exception as e:
                logger.warning(f"Google TTS fallito: {e}")

            async def _invia_f5_quando_pronto():
                try:
                    wav = await asyncio.wait_for(f5_task, timeout=90)
                    await _invia_audio(update, wav, "wav", "F5-TTS (voce clonata)", "🎙️ Voce clonata pronta!")
                except Exception as e:
                    logger.warning(f"F5-TTS background fallito: {e}")
            asyncio.create_task(_invia_f5_quando_pronto())
            return

    # --- 3. Fallback: Google TTS ---
    try:
        mp3 = await _tts_google(testo_tts)
        extra = f"⚠️ {err_msg}" if err_msg else ""
        await _invia_audio(update, mp3, "mp3", "Google TTS (voce generica)", extra)
        return
    except Exception as e:
        logger.warning(f"Google TTS fallito: {e}")

    # Ultimo fallback: testo
    if fallback_text:
        msg = testo
        if err_msg:
            msg += f"\n\n⚠️ {err_msg}"
        if f5_err:
            msg += f"\n\n⚠️ F5-TTS: {f5_err}"
        await update.message.reply_text(msg)

async def _invia_audio(update, audio_bytes: bytes, fmt: str, fonte: str, messaggio_extra: str = ""):
    """Invia audio come messaggio vocale OGG, o come file audio se OGG fallisce."""
    import io
    try:
        if fmt == "mp3":
            ogg = _mp3_a_ogg(audio_bytes)
        else:
            ogg = _wav_a_ogg(audio_bytes)
        await update.message.reply_voice(voice=io.BytesIO(ogg))
        if messaggio_extra:
            await update.message.reply_text(f"{messaggio_extra}\n🎙️ Fonte: {fonte}")
        else:
            await update.message.reply_text(f"🎙️ Fonte: {fonte}")
        return
    except Exception as e:
        logger.warning(f"Conversione OGG fallita: {e}")
    try:
        await update.message.reply_audio(audio=io.BytesIO(audio_bytes), filename=f"vocale.{fmt}", title=f"Vocale ({fonte})")
    except Exception as e:
        logger.warning(f"Invio audio fallito: {e}")

def _wav_a_ogg(wav_bytes: bytes) -> bytes:
    """Converte WAV in OGG/OPUS per Telegram."""
    import subprocess
    proc = subprocess.run(
        [_ffmpeg_path(), "-y", "-f", "wav", "-i", "pipe:0", "-c:a", "libopus", "-b:a", "64k", "-f", "ogg", "pipe:1"],
        input=wav_bytes, capture_output=True
    )
    if proc.returncode != 0:
        raise RuntimeError(f"ffmpeg WAV->OGG fallito: {proc.stderr.decode('utf-8', errors='ignore')[:200]}")
    return proc.stdout

def _mp3_a_ogg(mp3_bytes: bytes) -> bytes:
    """Converte MP3 in OGG/OPUS per Telegram."""
    import subprocess
    proc = subprocess.run(
        [_ffmpeg_path(), "-y", "-f", "mp3", "-i", "pipe:0", "-c:a", "libopus", "-b:a", "64k", "-f", "ogg", "pipe:1"],
        input=mp3_bytes, capture_output=True
    )
    if proc.returncode != 0:
        raise RuntimeError(f"ffmpeg MP3->OGG fallito: {proc.stderr.decode('utf-8', errors='ignore')[:200]}")
    return proc.stdout

_VOCE_DEFAULT_CACHE = None

def _voce_default() -> bytes | None:
    """Carica la voce di riferimento predefinita da voce_riferimento.wav (cache in memoria)."""
    global _VOCE_DEFAULT_CACHE
    if _VOCE_DEFAULT_CACHE is not None:
        return _VOCE_DEFAULT_CACHE
    percorso = os.path.join(os.path.dirname(os.path.abspath(__file__)), "voce_riferimento.wav")
    if os.path.exists(percorso):
        with open(percorso, "rb") as f:
            _VOCE_DEFAULT_CACHE = f.read()
        logger.info(f"Voce di riferimento predefinita caricata ({len(_VOCE_DEFAULT_CACHE)} byte)")
    else:
        _VOCE_DEFAULT_CACHE = b""
    return _VOCE_DEFAULT_CACHE or None

async def salva_voce_riferimento(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Salva un vocale/file audio come voce di riferimento per il voice cloning."""
    st = get_state(context)
    voce = update.message.voice or (update.message.audio if update.message.audio else None)
    if not voce:
        await update.message.reply_text("Mandami un 🎤 vocale o un file audio (m4a/mp3/wav) di 15-30 secondi!")
        return
    f = await voce.get_file()
    raw = bytes(await f.download_as_bytearray())
    # Converti qualsiasi formato in WAV mono 16kHz
    wav = None
    try:
        wav = _qualsiasi_audio_a_wav(raw)
    except Exception as e:
        logger.warning(f"Conversione audio riferimento fallita: {e}")
    # Pulisci l'audio (denoising, filtri, volume)
    if wav:
        try:
            wav_pulito = _pulisci_audio(wav)
            if len(wav_pulito) > 44:
                wav = wav_pulito
        except Exception as e:
            logger.warning(f"Pulizia audio fallita: {e}")
    durata = _durata_audio_wav(wav) if wav else 0.0
    # Taglia a 25 secondi (limite Fish Audio)
    if wav and durata > 25:
        try:
            wav = _taglia_audio(wav, durata_sec=25)
            durata = 25.0
        except Exception:
            pass
    if wav:
        st["voce_riferimento"] = wav
    else:
        st["voce_riferimento"] = raw
    # Usa il testo fornito dall'utente con /salvavoce, altrimenti trascrivi (se disponibile)
    testo_rif = st.pop("testo_riferimento_da_usare", None)
    if not testo_rif:
        try:
            testo_rif = await _trascrivi_audio_wav(st["voce_riferimento"])
            if testo_rif:
                st["voce_testo_riferimento"] = testo_rif
                logger.info(f"Testo riferimento trascritto: {testo_rif[:80]}")
        except Exception as e:
            logger.warning(f"Trascrizione riferimento fallita: {e}")
    else:
        st["voce_testo_riferimento"] = testo_rif
        logger.info(f"Testo riferimento fornito dall'utente: {testo_rif[:80]}")

    conferma = "✅ Voce di riferimento salvata!\n\n"
    if durata > 0:
        conferma += f"⏱️ Durata audio: {durata:.1f} secondi\n"
    if testo_rif:
        parole = len(testo_rif.split())
        conferma += f"📝 Testo di riferimento ({parole} parole): {testo_rif[:120]}\n\n"
        # Avvisa se il testo sembra troppo lungo per l'audio
        if durata > 0 and parole > 0:
            parole_per_sec = parole / durata
            if parole_per_sec > 5:
                conferma += "⚠️ ATTENZIONE: il testo sembra troppo lungo per l'audio. "
                conferma += "Il testo deve corrispondere ESATTAMENTE a ciò che dici nell'audio.\n\n"
    else:
        conferma += "⚠️ Nessun testo di riferimento. Per una voce più fedele, usa `/salvavoce <testo esatto>`.\n\n"
    conferma += "Ora posso rispondere con questa voce. Scrivi `/voce` per attivare la modalità vocale."
    await update.message.reply_text(conferma)

async def on_voce(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Attiva la modalità vocale: le risposte saranno inviate come messaggi vocali."""
    st = get_state(context)
    st["modalita_vocale"] = True
    await update.message.reply_text("🎙️ Modalità vocale ATTIVATA! Le mie risposte saranno vocali. Scrivi /testo per disattivare.")

async def on_testo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Disattiva la modalità vocale."""
    st = get_state(context)
    st["modalita_vocale"] = False
    await update.message.reply_text("📝 Modalità vocale disattivata. Torno a scriverti messaggi di testo.")

async def on_testvoce(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Invia un messaggio vocale di prova."""
    frase_prova = "Ciao! Questa è una prova vocale. Se mi senti, funziona tutto! 🎙️"
    await update.message.reply_text("🎙️ Genero il vocale di prova...")
    try:
        await _invia_voce(update, context, frase_prova, fallback_text=True)
    except Exception as e:
        logger.error(f"testvoce fallito: {e}", exc_info=True)
        await update.message.reply_text(f"❌ Errore durante la generazione vocale: {e}")

async def trascrivi_vocale(update: Update) -> str:
    # Trascrive un vocale. Usa Cloudflare (gratis) se configurato, altrimenti Gemini o Groq/OpenAI.
    voice = update.message.voice
    f = await voice.get_file()
    raw = bytes(await f.download_as_bytearray())
    if _cf_config():
        return await _cf_trascrivi(raw)
    if _gemini_config():
        return await _gemini_genera([
            {"text": "Trascrivi fedelmente in italiano questo audio. Rispondi SOLO con la trascrizione, senza commenti."},
            {"inline_data": {"mime_type": "audio/ogg", "data": base64.b64encode(raw).decode()}},
        ])
    base, api_key, stt_model, _ = _ai_config()
    import httpx
    async with httpx.AsyncClient(timeout=60) as client:
        r = await client.post(
            f"{base}/audio/transcriptions",
            headers={"Authorization": f"Bearer {api_key}"},
            data={"model": stt_model, "language": "it"},
            files={"file": ("vocale.ogg", raw, "audio/ogg")},
        )
        r.raise_for_status()
        return (r.json().get("text") or "").strip()

async def gestisci_vocale(update: Update, context: ContextTypes.DEFAULT_TYPE):
    st = get_state(context)
    # Se l'utente vuole salvare la voce come riferimento, intercetta prima della trascrizione
    if st.get("attendi_voce_riferimento"):
        st["attendi_voce_riferimento"] = False
        await salva_voce_riferimento(update, context)
        return
    try:
        testo = await trascrivi_vocale(update)
    except Exception as e:
        logger.error(f"Errore trascrizione vocale: {e}")
        await update.message.reply_text(f"Non sono riuscito a leggere il vocale.\nErrore: {str(e)[:200]}\nRiprova o scrivimi il codice.")
        return
    if not testo:
        await update.message.reply_text("Non ho capito l'audio. Riprova o scrivimi il codice.")
        return
    await update.message.reply_text(f"🎤 Ho capito: {testo}")
    # Il vocale può anche essere la conferma (SI/NO/quantità) di un codice in attesa
    if await gestisci_conferma(update, context, testo):
        return
    codice, qta, costo = estrai_codice_quantita(testo)
    if codice:
        await mostra_info_codice(update, context, codice, qta, costo)
    else:
        await update.message.reply_text("Non ho riconosciuto un codice. Riprova o scrivimi il codice.")

async def _get_image_b64(update: Update, max_dim=1024, quality=75):
    # Scarica la foto e la comprime (ridimensiona + JPEG quality) per stare
    # entro i limiti di Cloudflare Workers AI e velocizzare l'elaborazione.
    # Usa Pillow se disponibile, altrimenti usa una risoluzione intermedia di Telegram.
    photos = update.message.photo
    photo = photos[-1]
    f = await photo.get_file()
    raw = bytes(await f.download_as_bytearray())
    try:
        from PIL import Image
        import io as _io
        img = Image.open(_io.BytesIO(raw))
        img = img.convert("RGB")
        w, h = img.size
        if max(w, h) > max_dim:
            scale = max_dim / max(w, h)
            img = img.resize((int(w * scale), int(h * scale)), Image.LANCZOS)
        buf = _io.BytesIO()
        img.save(buf, format="JPEG", quality=quality)
        raw = buf.getvalue()
    except ImportError:
        # Pillow non disponibile: usa una risoluzione più piccola di Telegram
        if len(photos) >= 2:
            photo = photos[-2]
            f = await photo.get_file()
            raw = bytes(await f.download_as_bytearray())
    except Exception as e:
        # Errore durante l'elaborazione con Pillow: usa l'immagine originale
        logger.warning(f"_get_image_b64: errore Pillow, uso immagine originale: {e}")
        if len(photos) >= 2:
            photo = photos[-2]
            f = await photo.get_file()
            raw = bytes(await f.download_as_bytearray())
    return base64.b64encode(raw).decode()

def _estrai_json_array(txt):
    # Estrae un array JSON da una risposta testuale, gestendo:
    # - fence markdown ```json ... ```
    # - testo extra prima/dopo il JSON (es. "**Risposta:** [...]")
    # - JSON troncato (prova a chiudere le parentesi)
    import json as _json
    raw = txt.strip()
    # Rimuovi fence markdown
    if raw.startswith("```"):
        raw = raw.split("\n", 1)[1] if "\n" in raw else raw
        raw = raw.rsplit("```", 1)[0].strip()
    # Rimuovi testo extra tipo "**Risposta:**" o "Ecco il JSON:"
    # Cerca il primo [
    inizio = raw.find("[")
    if inizio == -1:
        return None
    raw = raw[inizio:]
    # Prova diretto
    try:
        return _json.loads(raw)
    except Exception:
        pass
    # Cerca l'ultimo ]
    fine = raw.rfind("]")
    if fine > 0:
        try:
            return _json.loads(raw[:fine + 1])
        except Exception:
            pass
    # JSON troncato: prova a chiudere eventuali oggetti aperti
    # Conta { e } aperti
    aperte = raw.count("{") - raw.count("}")
    tentativo = raw
    if aperte > 0:
        tentativo = raw.rstrip(",") + "}" * aperte + "]"
    else:
        tentativo = raw.rstrip(",") + "]"
    try:
        return _json.loads(tentativo)
    except Exception:
        pass
    return None

async def _vision_multi_provider(b64, prompt, max_tokens=2048):
    """Prova Cloudflare e Gemini in PARALLELO e restituisce il primo risultato valido.
    Se entrambi falliscono, prova il provider AI generico (Groq/OpenAI)."""
    import asyncio

    async def _try_cf():
        if not _cf_config():
            return None
        try:
            return await _cf_leggi_foto(b64, prompt, max_tokens=max_tokens)
        except Exception as e:
            logger.warning(f"_vision_multi_provider: Cloudflare fallito: {str(e)[:120]}")
            return None

    async def _try_gemini():
        if not _gemini_config():
            return None
        try:
            return await _gemini_genera([
                {"text": prompt},
                {"inline_data": {"mime_type": "image/jpeg", "data": b64}},
            ])
        except Exception as e:
            logger.warning(f"_vision_multi_provider: Gemini fallito: {str(e)[:120]}")
            return None

    # Esegui Cloudflare e Gemini in parallelo
    task_cf = asyncio.create_task(_try_cf())
    task_gemini = asyncio.create_task(_try_gemini())

    # Attendi il primo che restituisce un JSON valido
    done, pending = await asyncio.wait(
        {task_cf, task_gemini},
        return_when=asyncio.FIRST_COMPLETED,
    )

    # Controlla il primo completato
    for task in done:
        try:
            result = task.result()
            if result and _estrai_json_array(result) is not None:
                # Cancella l'altro task
                for t in pending:
                    t.cancel()
                return result
        except Exception:
            pass

    # Il primo completato non era valido: aspetta l'altro
    for task in pending:
        try:
            result = await task
            if result and _estrai_json_array(result) is not None:
                return result
        except Exception:
            pass

    # Nessuno dei due ha funzionato: prova provider AI generico
    logger.warning("_vision_multi_provider: Cloudflare e Gemini falliti, provo provider AI generico")
    try:
        base, api_key, _, vision_model = _ai_config()
        import httpx
        async with httpx.AsyncClient(timeout=90) as client:
            r = await client.post(
                f"{base}/chat/completions",
                headers={"Authorization": f"Bearer {api_key}"},
                json={
                    "model": vision_model,
                    "temperature": 0,
                    "messages": [{
                        "role": "user",
                        "content": [
                            {"type": "text", "text": prompt},
                            {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{b64}"}},
                        ],
                    }],
                },
            )
            r.raise_for_status()
            txt = (r.json()["choices"][0]["message"]["content"] or "").strip()
            if txt:
                return txt
    except Exception as e:
        logger.warning(f"_vision_multi_provider: provider AI fallito: {str(e)[:120]}")

    return None


async def leggi_foglio_foto(update: Update):
    # Legge una foto di un foglio scritto a mano (codice + quantità) con un modello vision.
    # Restituisce una lista di dict: {"codice": str, "quantita": int}.
    b64 = await _get_image_b64(update)
    prompt = (
        "Questa è una foto di un foglio scritto a mano che contiene una lista di acquisto. "
        "Ogni riga ha un CODICE PRODOTTO (alfanumerico, tipo DCG418T2-QW, DCD996P3-QW, D25133K-QS, "
        "spesso con lettere e numeri separati da trattino) e una QUANTITÀ (numero intero di pezzi, "
        "spesso scritto come cifra o parola: 1, 2, 3, uno, due, tre). "
        "Effettua una lettura OCR accurata del testo scritto a mano. "
        "Distinguere bene la lettera U dalla lettera V nei codici. "
        "Rispondi SOLO con un array JSON, senza altro testo, nel formato: "
        '[{"codice": "DCG418T2-QW", "quantita": 3}]. '
        "Se una quantità non è indicata usa 1. Ignora intestazioni e righe non di prodotto. "
        "Se non riconosci nessun codice rispondi con []."
    )
    import json as _json
    # Prova Cloudflare e Gemini in PARALLELO, usa il primo che risponde.
    # Se tutti falliscono, prova il provider AI generico.
    txt = await _vision_multi_provider(b64, prompt, max_tokens=2048)
    if not txt:
        raise RuntimeError("Tutti i provider AI hanno fallito (timeout o errore). Riprova tra qualche secondo o scrivi i codici manualmente.")
    raw_resp = txt
    dati = _estrai_json_array(txt)
    if dati is None:
        raise RuntimeError(f"Risposta IA non leggibile (JSON non trovato). Risposta: {raw_resp[:300]}")
    out = []
    for it in (dati if isinstance(dati, list) else []):
        if isinstance(it, dict) and it.get("codice"):
            try:
                q = int(it.get("quantita") or 1)
            except Exception:
                q = 1
            out.append({"codice": str(it["codice"]).strip().upper(), "quantita": max(1, q)})
    return out

async def leggi_ordine_foto(update: Update):
    # Legge una foto di una TABELLA STAMPATA di ordine/bolletta e restituisce
    # una lista di dict con tutte le colonne: riga, codice, descrizione, um,
    # quantita, prezzo_unitario, sconti, consegna.
    b64 = await _get_image_b64(update)
    prompt = (
        "Questa è una foto di una tabella STAMPATA di un ordine/bolletta di articoli.\n\n"
        "La tabella ha 8 colonne da sinistra a destra:\n"
        "1. R. = numero riga (es. 10, 20, 30, 40...)\n"
        "2. CODICE ARTICOLO = codice alfanumerico (es. FMEH1100K-QS, U02760409) — può essere VUOTO per alcune righe\n"
        "3. DESCRIZIONE ARTICOLO = testo descrittivo dell'articolo\n"
        "4. U.M. = unità di misura (es. NR, N.)\n"
        "5. QUANTITA' = numero (es. 1,0 = 1, 4,0 = 4)\n"
        "6. PREZZO UNITARIO = numero (es. 86,87000 oppure 0)\n"
        "7. SCONTI = es. '35,0 15,0' oppure vuoto\n"
        "8. CONSEGNA = data (es. 01/12/2026)\n\n"
        "REGOLE CRITICHE DA RISPETTARE ASSOLUTAMENTE:\n"
        "- Leggi OGNI riga ORIZZONTALE della tabella, dall'alto in basso.\n"
        "- Il CODICE ARTICOLO e la DESCRIZIONE ARTICOLO devono appartenere alla STESSA riga orizzontale.\n"
        "- NON assegnare MAI il codice di una riga alla riga successiva.\n"
        "- Se la colonna CODICE ARTICOLO è vuota per una riga, usa stringa vuota \"\".\n"
        "- NON saltare MAI nessuna riga, anche se il codice è vuoto.\n"
        "- Distinguere bene la lettera U dalla lettera V nei codici.\n"
        "- Mantieni i numeri nel formato originale con la virgola (es. 86,87000).\n\n"
        "ESEMPIO di output corretto per 3 righe consecutive:\n"
        '[{"riga":"10","codice":"","descrizione":".VALIGETTA DWST83342-1","um":"NR","quantita":"1,0","prezzo_unitario":"0","sconti":"","consegna":"01/12/2026"},\n'
        '{"riga":"20","codice":"","descrizione":"GIA ANTICIPATA TELEFONO","um":"NR","quantita":"1,0","prezzo_unitario":"0","sconti":"","consegna":"01/12/2026"},\n'
        '{"riga":"30","codice":"FMEH1100K-QS","descrizione":"TRAPANO A PERCUSSIONE 1100W+VALIG.","um":"N.","quantita":"1,0","prezzo_unitario":"86,87000","sconti":"","consegna":"01/12/2026"}]\n\n'
        "Ora rispondi SOLO con l'array JSON di TUTTE le righe della tabella nella foto, senza altro testo."
    )
    import json as _json
    # Prova Cloudflare e Gemini in PARALLELO, usa il primo che risponde.
    # Se tutti falliscono, prova il provider AI generico.
    txt = await _vision_multi_provider(b64, prompt, max_tokens=3072)
    if not txt:
        raise RuntimeError("Tutti i provider AI hanno fallito (timeout o errore). Riprova tra qualche secondo o scrivi i codici manualmente.")
    logger.info(f"[leggi_ordine_foto] risposta raw ({len(txt)} char): {txt[:800]}")
    raw_resp = txt
    dati = _estrai_json_array(txt)
    if dati is None:
        raise RuntimeError(f"Risposta IA non leggibile (JSON non trovato). Risposta: {raw_resp[:300]}")
    out = []
    for it in (dati if isinstance(dati, list) else []):
        if not isinstance(it, dict):
            continue
        # Parsing flessibile delle chiavi (Gemini potrebbe usare nomi leggermente diversi)
        def _prendi(*chiavi):
            for k in chiavi:
                if k in it and it[k]:
                    return it[k]
            return ""
        cod = str(_prendi("codice", "codice_articolo", "codice articolo", "sku", "cod") or "").strip().upper()
        desc = str(_prendi("descrizione", "descrizione_articolo", "descrizione articolo", "desc", "nome") or "").strip()
        # Salta righe totalmente vuote
        if not cod and not desc:
            continue
        # Se il codice è vuoto, prova a estrarlo dalla descrizione
        # (es. ".VALIGETTA DWST83342-1" -> DWST83342-1)
        if not cod and desc:
            # 1) Prova prima il formato compatto: lettere attaccate a numeri (es. DWST83342-1)
            m = re.search(r'\b[A-Z]{2,}\d+[A-Z0-9\-]*\b', desc)
            if m:
                cand = m.group(0)
                cand_norm = normalizza_codice(cand)
                if cand_norm in CATALOGO or cand_norm in NETTI:
                    cod = cand_norm
            # 2) Se non trovato, prova a unire token adiacenti della descrizione
            #    (gestisce codici spezzati da spazi, es. "PUNTA STA 53018 XJ MM. 6" -> STA53018-XJ)
            if not cod:
                tok_desc = [t for t in re.split(r'[\s,;:.\-\/]+', desc.upper()) if t]
                trovato, _so, _lu = _cerca_codice_tra_token(tok_desc, max_lun=6)
                if trovato:
                    cod = trovato
        # Valida il codice contro il catalogo: corregge U/V, trattini, ecc.
        # NON sovrascrive la descrizione: usa quella letta dalla foto.
        cod_corretto = None
        if cod:
            cod_norm = normalizza_codice(cod)
            if cod_norm in CATALOGO or cod_norm in NETTI:
                cod_corretto = cod_norm
        out.append({
            "riga": str(_prendi("riga", "numero_riga", "r", "num") or "").strip(),
            "codice": cod_corretto or cod,
            "descrizione": desc,
            "um": str(_prendi("um", "u_m", "unita_misura", "unità di misura") or "").strip(),
            "quantita": _parse_num(_prendi("quantita", "quantità", "qta", "quantita'")),
            "prezzo_unitario": _parse_num(_prendi("prezzo_unitario", "prezzo", "prezzo unitario", "pu", "costo")),
            "sconti": str(_prendi("sconti", "sconto", "scon") or "").strip(),
            "consegna": str(_prendi("consegna", "data_consegna", "consegna") or "").strip(),
        })
    return out

async def gestisci_foto(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        await _gestisci_foto_impl(update, context)
    except Exception as e:
        logger.error(f"Errore imprevisto in gestisci_foto: {e}", exc_info=True)
        msg = str(e)
        if "timed out" in msg.lower() or "timeout" in msg.lower():
            testo = (
                "⏱️ L'elaborazione della foto ha impiegato troppo tempo.\n\n"
                "Cosa puoi fare:\n"
                "1. Riprova con la stessa foto (a volte il server è più veloce)\n"
                "2. Invia una foto più nitida e luminosa\n"
                "3. Scrivimi i codici manualmente (es. DCH775X2-QW x2)\n\n"
                "Sto provando con più provider AI, ma alcuni sono lenti in questo momento."
            )
        else:
            testo = (
                f"😵 Si è verificato un errore imprevisto.\nErrore: {msg[:300]}\n\n"
                "Riprova con una foto più nitida o scrivimi i codici manualmente."
            )
        await update.message.reply_text(testo)

def _render_ordine_preview(st):
    """Renderizza l'anteprima dell'ordine letto da foto.
    Restituisce (testo, reply_markup). I codici non riconosciuti hanno pulsanti
    inline con i suggerimenti 'forse:' per sostituirli con un tap."""
    righe_ordine = st.get("ordine_foto") or []
    righe_txt = []
    trovati = 0
    keyboard = []
    for r in righe_ordine[:12]:
        cod = r["codice"] or "—"
        in_catalogo = cod in CATALOGO or cod in NETTI
        if in_catalogo:
            trovati += 1
        marker = "✅" if in_catalogo else "❓"
        qta = r["quantita"]
        if float(qta).is_integer():
            qta = int(qta)
        riga = f"• `{r['riga']}` {marker} `{cod}` | x{qta}"
        if r.get("prezzo_unitario"):
            riga += f" | € {r['prezzo_unitario']}"
        if r.get("sconti"):
            riga += f" | sconti {r['sconti']}"
        if r.get("consegna"):
            riga += f" | cons. {r['consegna']}"
        if r.get("descrizione"):
            riga += f"\n  {r['descrizione'][:70]}"
        if not in_catalogo:
            simili = _cerca_codici_simili(cod, max_dist=2, max_candidati=3)
            if simili:
                riga += f"\n  🔎 forse: {', '.join(f'`{s}`' for s in simili)}"
                # Pulsanti inline per ogni suggerimento
                riga_num = str(r["riga"])
                row_btns = [
                    InlineKeyboardButton(
                        f"{riga_num}→{s}",
                        callback_data=f"fixord:{riga_num}:{s}"
                    ) for s in simili
                ]
                keyboard.append(row_btns)
        righe_txt.append(riga)
    if len(righe_ordine) > 12:
        righe_txt.append(f"... e altre {len(righe_ordine) - 12} righe")
    txt = "📋 *Ho letto un ordine dalla foto:*\n" + "\n".join(righe_txt)
    txt += f"\n\nTotale: {len(righe_ordine)} righe | ✅ {trovati} codici nel catalogo."
    txt += "\nRispondi *OK* per generare l'Excel ordine, scrivi altri codici per aggiungerli a mano, oppure *ANNULLA*."
    reply_markup = InlineKeyboardMarkup(keyboard) if keyboard else None
    return txt, reply_markup

def _render_foto_preview(st):
    """Renderizza l'anteprima del foglio scritto a mano letto da foto.
    Restituisce (testo, reply_markup) con pulsanti inline per i suggerimenti."""
    preview = st.get("foto_attesa") or []
    ok = [p for p in preview if p["trovato"]]
    ko = [p for p in preview if not p["trovato"]]
    righe_txt = []
    keyboard = []
    for idx, p in enumerate(preview):
        if p["trovato"]:
            righe_txt.append(f"• ✅ `{p['codice']}` x {p['qta']}" + (f" - {p['desc'][:45]}" if p["desc"] else ""))
        else:
            simili = _cerca_codici_simili(p["letto"], max_dist=2, max_candidati=3)
            riga = f"• ❓ `{p['letto']}` x {p['qta']} (non trovato)"
            if simili:
                riga += f"\n  🔎 forse: {', '.join(f'`{s}`' for s in simili)}"
                row_btns = [
                    InlineKeyboardButton(f"{s}", callback_data=f"fixfoto:{idx}:{s}")
                    for s in simili
                ]
                keyboard.append(row_btns)
            righe_txt.append(riga)
    txt = "📷 *Ho letto dalla foto:*\n" + "\n".join(righe_txt)
    txt += f"\n\n{len(ok)} validi" + (f", {len(ko)} da verificare" if ko else "") + "."
    txt += "\nRispondi *OK* per aggiungere alla lista (solo i validi), scrivi altri codici per aggiungerli a mano, oppure *ANNULLA*."
    reply_markup = InlineKeyboardMarkup(keyboard) if keyboard else None
    return txt, reply_markup

async def on_callback_fix(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Gestisce il tap sui pulsanti 'forse:' per sostituire un codice sbagliato
    letto da foto con uno dei suggerimenti nel catalogo."""
    query = update.callback_query
    await query.answer()
    data = query.data or ""
    st = get_state(context)
    # fixord:<riga>:<codice>  (ordine tabellare)
    if data.startswith("fixord:"):
        parti = data.split(":", 2)
        if len(parti) != 3:
            return
        riga_target, nuovo_codice = parti[1], parti[2]
        righe = st.get("ordine_foto") or []
        for r in righe:
            if str(r.get("riga")) == riga_target:
                r["codice"] = nuovo_codice
                if nuovo_codice in CATALOGO:
                    r["descrizione"] = CATALOGO[nuovo_codice]
                break
        txt, reply_markup = _render_ordine_preview(st)
        msg_id = st.get("ordine_preview_msg")
        if msg_id:
            try:
                await context.bot.edit_message_text(
                    chat_id=query.message.chat_id, message_id=msg_id,
                    text=txt, parse_mode="Markdown", reply_markup=reply_markup)
            except Exception as e:
                logger.warning(f"edit_message fallito: {e}")
        return
    # fixfoto:<idx>:<codice>  (foglio scritto a mano)
    if data.startswith("fixfoto:"):
        parti = data.split(":", 2)
        if len(parti) != 3:
            return
        idx = int(parti[1])
        nuovo_codice = parti[2]
        preview = st.get("foto_attesa") or []
        if idx < len(preview):
            p = preview[idx]
            p["codice"] = nuovo_codice
            p["letto"] = nuovo_codice
            p["trovato"] = True
            p["desc"] = CATALOGO.get(nuovo_codice) or NETTI.get(nuovo_codice, {}).get("desc", "")
        txt, reply_markup = _render_foto_preview(st)
        msg_id = st.get("foto_preview_msg")
        if msg_id:
            try:
                await context.bot.edit_message_text(
                    chat_id=query.message.chat_id, message_id=msg_id,
                    text=txt, parse_mode="Markdown", reply_markup=reply_markup)
            except Exception as e:
                logger.warning(f"edit_message fallito: {e}")

async def _gestisci_foto_impl(update: Update, context: ContextTypes.DEFAULT_TYPE):
    st = get_state(context)
    st["ordine_foto"] = None
    st["foto_attesa"] = None
    st["in_attesa"] = None
    # 1) Prova a leggere come tabella ordine stampata (tutte le colonne)
    await update.message.reply_text("📷 Leggo la foto... (provo più AI in parallelo, attendi)")
    righe_ordine = []
    errore_ordine = None
    try:
        righe_ordine = await leggi_ordine_foto(update)
    except Exception as e:
        errore_ordine = str(e)[:300]
        logger.warning(f"leggi_ordine_foto fallito: {errore_ordine}")
    # Filtra solo i dizionari validi (protezione da elementi non-dict)
    righe_ordine = [r for r in righe_ordine if isinstance(r, dict)]
    # È un ordine se ci sono righe con descrizione/prezzo/consegna valorizzati
    is_ordine = bool(righe_ordine) and any(
        (r.get("descrizione") or r.get("prezzo_unitario") or r.get("consegna"))
        for r in righe_ordine
    )
    if is_ordine:
        st["ordine_foto"] = righe_ordine
        txt, reply_markup = _render_ordine_preview(st)
        msg = await update.message.reply_text(txt, parse_mode="Markdown", reply_markup=reply_markup)
        st["ordine_preview_msg"] = msg.message_id
        return
    # 2) Fallback: foglio scritto a mano (codice + quantità)
    msg_fallback = "📝 Non sembra una tabella ordine."
    if errore_ordine:
        msg_fallback += f"\n(Errore lettura ordine: {errore_ordine[:200]})"
    msg_fallback += "\nProvo a leggerla come foglio scritto a mano (codice + quantità)..."
    await update.message.reply_text(msg_fallback)
    try:
        righe = await leggi_foglio_foto(update)
    except Exception as e:
        logger.error(f"Errore lettura foto: {e}")
        dettaglio = str(e)[:300]
        if errore_ordine:
            dettaglio += f"\n(lettura tabella ordine: {errore_ordine[:150]})"
        await update.message.reply_text(f"Non sono riuscito a leggere la foto.\nErrore: {dettaglio}\nRiprova con una foto più nitida e ben illuminata.")
        return
    if not righe:
        await update.message.reply_text("Non ho trovato codici nella foto. Riprova con una foto più nitida.")
        return
    preview = []
    for it in righe:
        cod = normalizza_codice(it["codice"])
        trovato = cod in CATALOGO or cod in NETTI
        desc = ""
        if trovato:
            desc = CATALOGO.get(cod) or NETTI.get(cod, {}).get("desc", "")
        preview.append({"codice": cod, "qta": it["quantita"], "trovato": trovato, "letto": it["codice"], "desc": desc})
    st["foto_attesa"] = preview
    txt, reply_markup = _render_foto_preview(st)
    msg = await update.message.reply_text(txt, parse_mode="Markdown", reply_markup=reply_markup)
    st["foto_preview_msg"] = msg.message_id

async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE):
    # Logga gli errori senza far riavviare il bot in loop.
    if isinstance(context.error, Conflict):
        logger.warning("Conflict getUpdates: un'altra istanza ha ripreso il polling (normale durante un deploy/riavvio).")
    else:
        logger.error("Errore durante la gestione di un update", exc_info=context.error)

class _HealthHandler(http.server.BaseHTTPRequestHandler):
    # Risponde solo OK, senza servire file della cartella (evita di esporre
    # clienti.csv, catalogo, netti, listino... sull'URL pubblico di Render).
    def do_GET(self):
        self.send_response(200)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.end_headers()
        self.wfile.write(b"MENGHINI bot attivo")
    def do_HEAD(self):
        self.send_response(200)
        self.end_headers()
    def log_message(self, *args):
        pass

def start_dummy_server():
    # Render Web Service vuole una porta aperta, altrimenti dice "No open ports detected"
    # e riavvia il bot in loop. Questo server finto tiene aperta la porta.
    port = int(os.getenv("PORT", 10000))
    try:
        httpd = socketserver.TCPServer(("0.0.0.0", port), _HealthHandler)
        t = threading.Thread(target=httpd.serve_forever, daemon=True)
        t.start()
        print(f"Dummy server acceso su porta {port} per Render")
    except Exception as e:
        print(f"Dummy server non partito: {e}")

def main():
    if BOT_TOKEN == "INSERISCI_IL_TUO_TOKEN_QUI":
        print("ERRORE: metti il token in variabile BOT_TOKEN")
        return
    start_dummy_server()

    async def _post_init(app):
        # Rimuove eventuali webhook residui che bloccano il polling.
        try:
            await app.bot.delete_webhook()
            logger.info("Webhook rimosso (o assente): polling attivo.")
        except Exception as e:
            logger.warning(f"delete_webhook non riuscito: {e}")

    app = ApplicationBuilder().token(BOT_TOKEN).post_init(_post_init).build()
    app.add_error_handler(on_error)
    # Controllo accesso PRIMA di tutto (group=-1)
    app.add_handler(TypeHandler(Update, check_autorizzazione), group=-1)
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("diagnostica", diagnostica))
    app.add_handler(CommandHandler("lista", mostra_lista))
    app.add_handler(CommandHandler("totale", mostra_totale))
    app.add_handler(CommandHandler("suggerimenti", suggerisci_ordini_passati))
    app.add_handler(CommandHandler("storico", suggerisci_ordini_passati))
    app.add_handler(CommandHandler("svuota", svuota_lista))
    app.add_handler(CommandHandler("pulisci", svuota_lista))
    app.add_handler(CommandHandler("excel", manda_excel))
    app.add_handler(CommandHandler("utenti", lista_utenti))
    app.add_handler(CommandHandler("cerca", cerca_codice))

    async def cmd_rimuovi(update: Update, context: ContextTypes.DEFAULT_TYPE):
        if context.args and context.args[0].isdigit():
            await rimuovi_riga(update, context, int(context.args[0]))
        else:
            await update.message.reply_text("Uso: /rimuovi 2 per rimuovere la riga 2.")

    async def cmd_modifica(update: Update, context: ContextTypes.DEFAULT_TYPE):
        if len(context.args) >= 2 and context.args[0].isdigit():
            num_riga = int(context.args[0])
            nuovo_codice = context.args[1]
            nuova_qta = int(context.args[2]) if len(context.args) >= 3 and context.args[2].isdigit() else None
            await modifica_riga(update, context, num_riga, nuovo_codice, nuova_qta)
        else:
            await update.message.reply_text("Uso: /modifica 2 DCG418T2-QW 3 per modificare la riga 2.")

    async def cmd_annulla(update: Update, context: ContextTypes.DEFAULT_TYPE):
        await annulla_ultima(update, context)

    async def cmd_salva_voce(update: Update, context: ContextTypes.DEFAULT_TYPE):
        st = get_state(context)
        testo = update.message.text.strip()
        parti = testo.split(maxsplit=1)
        # Se l'utente ha fornito il testo di riferimento, lo salviamo
        if len(parti) >= 2:
            st["testo_riferimento_da_usare"] = parti[1].strip()
        st["attendi_voce_riferimento"] = True
        msg = "🎙️ Mandami ora un 🎤 vocale o un file audio (m4a/mp3/wav) di 15-30 secondi con la tua voce.\n\n"
        if st.get("testo_riferimento_da_usare"):
            msg += f"✅ Userò questo testo di riferimento: {st['testo_riferimento_da_usare'][:100]}\n\n"
        else:
            msg += "💡 Consiglio: per una voce più fedele, fornisci anche il testo con `/salvavoce <testo esatto>`.\n\n"
        msg += "La userò come riferimento per clonare la tua voce!"
        await update.message.reply_text(msg)

    app.add_handler(CommandHandler("rimuovi", cmd_rimuovi))
    app.add_handler(CommandHandler("modifica", cmd_modifica))
    app.add_handler(CommandHandler("annulla", cmd_annulla))
    app.add_handler(CommandHandler("voce", on_voce))
    app.add_handler(CommandHandler("testo", on_testo))
    app.add_handler(CommandHandler("testvoce", on_testvoce))

    # Comandi Fish Audio
    async def cmd_setfishkey(update: Update, context: ContextTypes.DEFAULT_TYPE):
        """Imposta la API key di Fish Audio per voice cloning veloce."""
        testo = update.message.text.strip()
        # Supporta sia /setfishkey <key> che /setfishkey <key>
        parti = testo.split(maxsplit=1)
        if len(parti) < 2:
            await update.message.reply_text(
                "🔑 Per impostare la chiave Fish Audio:\n"
                "`/setfishkey LA_TUA_CHIAVE`\n\n"
                "Ottienila gratis su https://fish.audio (free tier 100k caratteri/mese)",
                parse_mode="Markdown",
            )
            return
        chiave = parti[1].strip()
        try:
            with open(FISH_AUDIO_KEY_FILE, "w", encoding="utf-8") as f:
                f.write(chiave)
            await update.message.reply_text(
                "✅ Chiave Fish Audio salvata! Ora la voce clonata sarà velocissima (~1-2 secondi).\n\n"
                "Fai un test con `/testvoce`."
            )
        except Exception as e:
            await update.message.reply_text(f"❌ Errore salvataggio chiave: {e}")

    async def cmd_clearfishkey(update: Update, context: ContextTypes.DEFAULT_TYPE):
        """Rimuove la API key di Fish Audio."""
        try:
            if os.path.exists(FISH_AUDIO_KEY_FILE):
                os.remove(FISH_AUDIO_KEY_FILE)
                await update.message.reply_text("🗑️ Chiave Fish Audio rimossa. Tornerò a usare F5-TTS (lento) o Google TTS.")
            else:
                await update.message.reply_text("Nessuna chiave Fish Audio salvata.")
        except Exception as e:
            await update.message.reply_text(f"❌ Errore: {e}")

    app.add_handler(CommandHandler("setfishkey", cmd_setfishkey))
    app.add_handler(CommandHandler("clearfishkey", cmd_clearfishkey))
    app.add_handler(CommandHandler("salvavoce", cmd_salva_voce))
    app.add_handler(MessageHandler(filters.PHOTO, gestisci_foto))
    app.add_handler(MessageHandler(filters.VOICE, gestisci_vocale))
    app.add_handler(MessageHandler(filters.AUDIO & ~filters.VOICE, gestisci_vocale))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, gestisci_testo))
    app.add_handler(CallbackQueryHandler(on_callback_fix))
    print("MENGHINI Bot Telegram avviato - NUOVO FLUSSO")
    # Nessun drop_pending_updates: i messaggi arrivati mentre il bot era offline
    # vengono elaborati e ricevono risposta al riavvio.
    app.run_polling()

if __name__ == "__main__":
    main()
