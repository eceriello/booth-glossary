"""Language code handling and a small heuristic language guesser."""
import re, unicodedata

ALIASES = {
 'en': 'en eng english inglese anglais ingles inglés englisch',
 'fr': 'fr fre fra french français francais francese francés frances französisch',
 'it': 'it ita italian italiano italien italienisch',
 'es': 'es sp spa esp spanish español espanol spagnolo espagnol spanisch',
 'de': 'de ger deu german deutsch tedesco allemand alemán',
 'nl': 'nl dut nld dutch nederlands olandese néerlandais',
 'pt': 'pt por portuguese português portugues portoghese portugais',
 'ru': 'ru rus russian russo russe русский',
 'ca': 'ca cat catalan català catalano',
 'gl': 'gl glg galician galego',
 'ro': 'ro ron rum romanian română rumeno roumain',
 'la': 'la lat latin latino',
 'el': 'el gr ell greek greco grec', 'da': 'da dan danish danese', 'fi': 'fi fin finnish finlandese',
 'sv': 'sv swe swedish svedese', 'cs': 'cs cz cze czech ceco', 'et': 'et est estonian',
 'hu': 'hu hun hungarian ungherese', 'lv': 'lv lav latvian', 'lt': 'lt lit lithuanian',
 'mt': 'mt mlt maltese', 'pl': 'pl pol polish polacco', 'sk': 'sk slk slovak', 'sl': 'sl slv slovenian sloveno',
 'bg': 'bg bul bulgarian bulgaro', 'ga': 'ga gle irish', 'hr': 'hr hrv croatian croato',
}
ROLE_ALIASES = {
 'note': 'note notes nota definizione definition définition definicion definición ref reference remarks comment comments commento context contesto explanation',
 'cat': 'category categoria catégorie categorie domain dominio domaine subject topic',
 'gender': 'genre gender genere',
 'abbr': 'acr acronym acronyms abbr abbreviation sigla acronimo',
 'skip': '# n° no. nr id num',
}
_TOK = {}
for code, words in ALIASES.items():
    for w in words.split(): _TOK[w] = code
for role, words in ROLE_ALIASES.items():
    for w in words.split(): _TOK.setdefault(w, role)

LANG_NAMES = {'en':'English','fr':'Français','it':'Italiano','es':'Español','de':'Deutsch','nl':'Nederlands',
 'pt':'Português','ru':'Русский','ca':'Català','gl':'Galego','ro':'Română','la':'Latina','el':'Ελληνικά',
 'da':'Dansk','fi':'Suomi','sv':'Svenska','cs':'Čeština','et':'Eesti','hu':'Magyar','lv':'Latviešu',
 'lt':'Lietuvių','mt':'Malti','pl':'Polski','sk':'Slovenčina','sl':'Slovenščina','bg':'Български','ga':'Gaeilge','hr':'Hrvatski'}

def header_token(cell):
    """Map a header cell to a language code / role, or None."""
    if cell is None: return None
    s = str(cell).strip().lower().strip(' :.-_*()[]')
    if not s or len(s) > 30: return None
    if s in _TOK: return _TOK[s]
    s2 = re.split(r'[\s/(\-]', s)[0]
    if s2 in _TOK and len(s.split()) <= 3: return _TOK[s2]
    return None

STOP = {
 'en': 'the of and to for with in on by from is are this that an or be as at not',
 'fr': 'le la les des du de et en une un pour sur au aux par dans est qui que se ne pas ou avec',
 'it': 'il lo la le gli i di del della dei delle degli e per con un una che nel nella al alla da sul non è ed',
 'es': 'el la los las de del y en un una para con por que se al es o no su',
 'de': 'der die das und von für mit im den dem des ein eine zu auf ist nicht oder',
 'pt': 'o a os as de do da dos das e em um uma para com por que no na ao não',
 'nl': 'de het een van en voor met op in is niet te bij',
}
STOP = {k: set(v.split()) for k, v in STOP.items()}
SUFFIX = {
 'en': ['tion', 'ing', 'ness', 'ship', 'ment', 'ity', 'ers', 'ed', 'ly', 'al', 'ance', 'ence', 'ive', 'ous', 'th', 'w', 'y', 'k', 'ies'],
 'fr': ['tion', 'ment', 'ité', 'eur', 'eux', 'ée', 'ées', 'és', 'ique', 'aire', 'ance', 'ence', 'eau', 'aux', 'oire', 'ois'],
 'it': ['zione', 'zioni', 'ità', 'mente', 'are', 'ere', 'ire', 'ato', 'ata', 'ati', 'ate', 'tore', 'trice', 'ico', 'ica', 'ici', 'iche', 'o', 'i', 'e', 'a'],
 'es': ['ción', 'ciones', 'dad', 'mente', 'ado', 'ada', 'idos', 'ar', 'er', 'ir', 'os', 'as', 'o'],
 'de': ['ung', 'keit', 'heit', 'schaft', 'en', 'er', 'lich', 'isch'],
 'pt': ['ção', 'ções', 'dade', 'mente', 'ado', 'ada', 'ão'],
 'nl': ['heid', 'ing', 'en', 'lijk'],
}
CHARS = {'fr': 'éèêëçœâîôû', 'it': 'àèìòù', 'es': 'ñáíóú¿¡', 'de': 'äöüß', 'pt': 'ãõçáâêó', 'nl': ''}

def guess(texts, candidates=('en', 'fr', 'it', 'es', 'de', 'pt', 'nl')):
    """Guess the language of a list of short strings. Returns (code, confidence)."""
    joined = ' '.join(t for t in texts if t)[:20000]
    if not joined.strip(): return None, 0
    cyr = len(re.findall(r'[Ѐ-ӿ]', joined)); grk = len(re.findall(r'[Ͱ-Ͽ]', joined))
    lat = len(re.findall(r'[A-Za-zÀ-ÿ]', joined))
    if cyr > lat: return 'ru', 1.0
    if grk > lat: return 'el', 1.0
    low = joined.lower()
    words = re.findall(r"[a-zà-ÿœß']+", low)
    score = {c: 0.0 for c in candidates}
    for w in words:
        for c in candidates:
            if w in STOP.get(c, ()): score[c] += 2
            for suf in SUFFIX.get(c, ()):
                if len(w) > len(suf) + 2 and w.endswith(suf): score[c] += 0.6 / (1 + SUFFIX[c].index(suf) * 0.05); break
    for c in candidates:
        for ch in CHARS.get(c, ''): score[c] += low.count(ch) * 1.5
    if 'it' in score:  # Italian words end in vowels almost always
        v = sum(1 for w in words if w[-1] in 'aeiou'); score['it'] += v * 0.5 - (len(words) - v) * 0.3
    if 'en' in score:
        score['en'] += low.count(' the ') * 2 + len(re.findall(r'\b\w+ing\b', low))
    best = sorted(score.items(), key=lambda kv: -kv[1])
    tot = sum(max(v, 0) for v in score.values()) or 1
    return best[0][0], best[0][1] / tot

def norm(s):
    s = unicodedata.normalize('NFD', s.lower())
    s = ''.join(ch for ch in s if unicodedata.category(ch) != 'Mn')
    return re.sub(r'[^\w]+', ' ', s).strip()
