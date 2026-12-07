import io
import re
from collections import Counter, defaultdict
import pdfplumber
_SEMBRA_F24_RE = re.compile('cod(?:ice|\\.)\\s*tributo|quietanza\\s+di\\s+versamento|modello\\s+di\\s+pagamento', re.IGNORECASE)
_ALTRO_MODELLO_RE = re.compile('\\bF24\\s*(?:SEMPLIFICATO|ELIDE|ACCISE)\\b|\\bSEMPLIFICATO\\b|\\bELEMENTI IDENTIFICATIVI\\b', re.IGNORECASE)
TOLLERANZA = 1.5
MIN_ANCORE = 8
MAX_SCARTO = 2.5
MIN_CASELLE = 0.5
_modello = None

def _bianche(page):

    def bianco(c):
        c = tuple(c) if isinstance(c, (tuple, list)) else (c,)
        if any((not isinstance(v, (int, float)) for v in c)):
            return False
        return len(c) in (1, 3) and all((abs(v - 1) < 0.01 for v in c)) or (len(c) == 4 and all((abs(v) < 0.01 for v in c)))
    return [(r['x0'], r['top'], r['x1'], r['bottom']) for r in page.rects if r.get('fill') and bianco(r.get('non_stroking_color'))]

def _byte(x):
    return bytes(x.to_py()) if hasattr(x, 'to_py') else x

def _centro(o):
    return ((o['x0'] + o['x1']) / 2, (o['top'] + o['bottom']) / 2)

def prepara(modello_pdf: bytes):
    global _modello
    with pdfplumber.open(io.BytesIO(_byte(modello_pdf))) as pdf:
        parole = pdf.pages[0].extract_words()
        caselle = _bianche(pdf.pages[0])
        caratteri, tutte = (defaultdict(list), set())
        for p in pdf.pages:
            for c in p.chars:
                if c['text'].strip():
                    x, y = _centro(c)
                    caratteri[c['text'], int(x // TOLLERANZA), int(y // TOLLERANZA)].append((x, y))
            tutte |= {w['text'] for w in p.extract_words()}
    quante = Counter((w['text'] for w in parole))
    ancore = {w['text']: _centro(w) for w in parole if quante[w['text']] == 1 and len(w['text']) >= 4 and (not re.search('\\d', w['text']))}
    parole_modello = {t for t in tutte if len(t) >= 2 and (not re.search('\\d', t))}
    _modello = (ancore, dict(caratteri), parole_modello, caselle)

def _retta(coppie):
    n = len(coppie)
    mx = sum((p for p, _ in coppie)) / n
    my = sum((m for _, m in coppie)) / n
    var = sum(((p - mx) ** 2 for p, _ in coppie))
    a = sum(((p - mx) * (m - my) for p, m in coppie)) / var if var else 1.0
    return (a, my - a * mx)

def _calibra(parole):
    ancore = _modello[0]
    quante = Counter((w['text'] for w in parole))
    coppie = [(_centro(w), ancore[w['text']]) for w in parole if w['text'] in ancore and quante[w['text']] == 1]
    while True:
        if len(coppie) < MIN_ANCORE:
            return None
        ax, bx = _retta([(p[0], m[0]) for p, m in coppie])
        ay, by = _retta([(p[1], m[1]) for p, m in coppie])
        scarti = [max(abs(ax * p[0] + bx - m[0]), abs(ay * p[1] + by - m[1])) for p, m in coppie]
        tenute = [c for c, s in zip(coppie, scarti) if s <= MAX_SCARTO]
        if len(tenute) == len(coppie):
            break
        coppie = tenute
    if not 0.5 < ax < 2 or not 0.5 < ay < 2:
        return None
    return (ax, bx, ay, by, len(coppie), round(max(scarti), 2))

def _sposta(diff):
    diff.sort()
    meglio, voti, j = (0.0, 0, 0)
    for k, d in enumerate(diff):
        while diff[j] < d - 1:
            j += 1
        if k - j + 1 > voti:
            voti, meglio = (k - j + 1, sum(diff[j:k + 1]) / (k - j + 1))
    return meglio

def _calibra_caselle(page):
    modello, pagina = (_modello[3], _bianche(page))
    if not pagina:
        return None
    dx = _sposta([b[i] - a[i] for a in modello for b in pagina for i in (0, 2) if abs(b[i] - a[i]) < 40])
    dy = _sposta([b[i] - a[i] for a in modello for b in pagina for i in (1, 3) if abs(b[i] - a[i]) < 40])
    uguali = sum((any((abs(b[0] - a[0] - dx) <= 1 and abs(b[2] - a[2] - dx) <= 1 for b in pagina)) for a in modello))
    if uguali < MIN_CASELLE * len(modello):
        return None
    return (1.0, -dx, 1.0, -dy, uguali, 0.0)

def _del_modello(testo, x, y):
    gx, gy = (int(x // TOLLERANZA), int(y // TOLLERANZA))
    return any((abs(x - mx) <= TOLLERANZA and abs(y - my) <= TOLLERANZA for i in (gx - 1, gx, gx + 1) for j in (gy - 1, gy, gy + 1) for mx, my in _modello[1].get((testo, i, j), ())))

def leggi(dati: bytes, avanza=None) -> dict:
    try:
        pdf = pdfplumber.open(io.BytesIO(_byte(dati)))
    except Exception as e:
        return {'errore': type(e).__name__, 'pagine': []}
    pagine = []
    with pdf:
        for n, page in enumerate(pdf.pages, start=1):
            if avanza:
                avanza(n, len(pdf.pages))
            try:
                testo = page.extract_text() or ''
                if not testo.strip():
                    pagine.append({'tipo': 'scansione'})
                elif 'QUIETANZA DI VERSAMENTO' in testo and 'PROTOCOLLO TELEMATICO' in testo:
                    pagine.append({'tipo': 'quietanza'})
                elif _ALTRO_MODELLO_RE.search(testo):
                    pagine.append({'tipo': 'altro_modello'})
                else:
                    parole = page.extract_words(return_chars=True)
                    cal, come = (_calibra_caselle(page), 'caselle')
                    if not cal:
                        cal, come = (_calibra(parole), 'scritte')
                    if not cal:
                        pagine.append({'tipo': 'impaginazione' if _SEMBRA_F24_RE.search(testo) else 'non_f24'})
                    else:
                        ax, bx, ay, by, n, scarto = cal
                        etichette = {(c['text'], c['x0'], c['top']) for w in parole if w['text'] in _modello[2] for c in w['chars']}
                        car = []
                        for c in page.chars:
                            if not c['text'].strip():
                                continue
                            x, y = _centro(c)
                            segnato = int((c['text'], c['x0'], c['top']) in etichette)
                            x, y = (ax * x + bx, ay * y + by)
                            if not _del_modello(c['text'], x, y):
                                car.append([c['text'], round(ax * c['x0'] + bx, 2), round(ax * c['x1'] + bx, 2), round(y, 2), round(ay * (c['bottom'] - c['top']), 2), segnato, c.get('fontname', '').split('+')[-1]])
                        pagine.append({'tipo': 'f24', 'caratteri': car, 'come': come, 'ancore': n, 'scarto': scarto, 'scala': round((ax + ay) / 2, 4)})
            except Exception as e:
                pagine.append({'tipo': 'errore', 'errore': type(e).__name__})
            finally:
                page.close()
    return {'pagine': pagine}
