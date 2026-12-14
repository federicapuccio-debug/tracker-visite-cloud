"""Prepara i caricamenti del tracker visite PDV a piccoli pezzi (da dicembre 2026).

Lo strumento del database (claude-artifacts db_write) vuole i dati scritti nella chiamata,
non un file: per non ricaricare ogni volta tutta la produzione, si manda solo quello che
e' cambiato rispetto all'ultimo caricamento riuscito.

Come sta il documento portafogli/<cbe> nel database:
- i campi fissi (nome, mese, negozi senza produzione, target, pesi, patto): quando cambiano
  il documento si riscrive intero (set), altrimenti si toccano solo i giorni cambiati;
- "p": {cdc: {giorno: [fisso, mobile, energia]}}, la produzione, aggiornata giorno per giorno
  con op "merge". La pagina somma "p" alla vecchia "prod" dentro i negozi (fino al 4/12).

Uso (dalla cartella cruscotto realtime, dopo visite_dati.py):
  python tracker_push.py prepara           -> scrive "tracker push\\lotto_N.json" (le ops da mandare)
  python tracker_push.py fatto N           -> dopo una db_write riuscita del lotto N
  python tracker_push.py versione PATH V   -> corregge la versione di un documento (es. dopo un rifiuto);
                                              al prossimo 'prepara' quel documento si riscrive intero
  python tracker_push.py versioni VERSIONI -> dopo un rifiuto: tutte le versioni lette dal database
                                              (stesso formato di sotto), poi 'prepara' riscrive tutto
  python tracker_push.py tutto VERSIONI    -> senza memoria dei caricamenti (giro nel cloud): un "set"
                                              intero per ogni documento; VERSIONI e' un file JSON
                                              {"portafogli/<cbe>": versione, "meta/stato": versione}
                                              letto dal database (documento assente = nuovo)
"""
import json
import sys
from datetime import date, timedelta
from pathlib import Path

BASE = Path(__file__).resolve().parent
DATI = BASE / "visite dati"
DIR = BASE / "tracker push"
STATO = DIR / "stato.json"
ATTESA = DIR / "attesa.json"
MAX_OPS = 40
MAX_BYTE = 30000
GIORNI_PRIMA_DEL_MESE = 10   # le visite di fine mese guardano fino a 7 giorni dopo


def carica(p, vuoto):
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else vuoto


def salva(p, x):
    p.write_text(json.dumps(x, ensure_ascii=False, sort_keys=True), encoding="utf-8")


def statico(doc):
    d = {k: v for k, v in doc.items() if k not in ("prod", "p")}
    d["negozi"] = [{k: v for k, v in n.items() if k != "prod"} for n in doc["negozi"]]
    return d


def con_prod(stat, prod):
    """Documento da scrivere: i campi fissi e la produzione in "p". Nota: solo la pagina dal 4/12
    in poi legge "p"; una versione condivisa piu' vecchia mostra zero (va riappuntata l'ultima)."""
    return dict(stat, p=prod)


def chiave(x):
    return json.dumps(x, ensure_ascii=False, sort_keys=True)


def prepara():
    DIR.mkdir(exist_ok=True)
    for f in DIR.glob("lotto_*.json"):
        f.unlink()
    st = carica(STATO, {"versioni": {}, "base": {}, "p": {}, "statico": {}, "meta": None})
    stato_file = json.loads((DATI / "_stato.json").read_text(encoding="utf-8"))
    ug = date.fromisoformat(stato_file["ultimo_giorno"])
    dal = (ug.replace(day=1) - timedelta(days=GIORNI_PRIMA_DEL_MESE)).isoformat()

    ops, nuovi = [], {}
    for f in sorted(DATI.glob("*.json")):
        if f.name.startswith("_"):
            continue
        doc = json.loads(f.read_text(encoding="utf-8"))
        cbe = doc["cbe"]
        path = "portafogli/" + cbe
        stat = statico(doc)
        prod = {n["cdc"]: {g: v for g, v in n.get("prod", {}).items() if g >= dal} for n in doc["negozi"]}
        prod = {c: g for c, g in prod.items() if g}
        if path not in st["versioni"]:
            ops.append({"op": "set", "path": path, "data": con_prod(stat, prod)})
            nuovi[path] = {"cbe": cbe, "base": {}, "p": prod, "statico": chiave(stat)}
            continue
        base = st["base"].get(cbe, {})
        p_db = st["p"].get(cbe, {})
        if chiave(stat) != st["statico"].get(cbe):
            # cambiano target, patto o negozi: si riscrive tutto il documento (set), cosi' non restano campi vecchi
            ops.append({"op": "set", "path": path, "ifVersion": st["versioni"][path], "data": con_prod(stat, prod)})
            nuovi[path] = {"cbe": cbe, "base": {}, "p": prod, "statico": chiave(stat)}
            continue
        data = {}
        cambi = {}
        for cdc, giorni in prod.items():
            for g, v in giorni.items():
                if p_db.get(cdc, {}).get(g, base.get(cdc, {}).get(g)) != v:
                    cambi.setdefault(cdc, {})[g] = v
        for cdc, giorni in p_db.items():
            for g in giorni:
                if g < dal or g not in prod.get(cdc, {}):
                    cambi.setdefault(cdc, {})[g] = {"__delete__": True}
        for cdc, giorni in base.items():   # un giorno sparito dal report: in pagina deve tornare a zero
            for g in giorni:
                if g >= dal and g not in prod.get(cdc, {}) and g not in p_db.get(cdc, {}) and any(giorni[g]):
                    cambi.setdefault(cdc, {})[g] = [0, 0, 0]
        if cambi:
            data["p"] = cambi
        if not data:
            continue
        nuovo_p = {c: dict(gg) for c, gg in p_db.items()}
        for cdc, giorni in cambi.items():
            for g, v in giorni.items():
                if isinstance(v, dict):
                    nuovo_p.get(cdc, {}).pop(g, None)
                else:
                    nuovo_p.setdefault(cdc, {})[g] = v
        nuovo_p = {c: gg for c, gg in nuovo_p.items() if gg}
        ops.append({"op": "merge", "path": path, "ifVersion": st["versioni"][path], "data": data})
        nuovi[path] = {"cbe": cbe, "base": base, "p": nuovo_p, "statico": chiave(stat)}

    if chiave(stato_file) != chiave(st.get("meta")):
        op = {"op": "set", "path": "meta/stato", "data": stato_file}
        if "meta/stato" in st["versioni"]:
            op["ifVersion"] = st["versioni"]["meta/stato"]
        ops.append(op)
        nuovi["meta/stato"] = {"meta": stato_file}

    lotti = dividi(ops)
    attesa = {}
    for i, l in enumerate(lotti, 1):
        (DIR / ("lotto_%d.json" % i)).write_text(json.dumps(l, ensure_ascii=False), encoding="utf-8")
        attesa[str(i)] = {op["path"]: nuovi[op["path"]] for op in l}
    salva(ATTESA, attesa)
    stampa(lotti, stato_file)


def dividi(ops):
    lotti, cur, byte = [], [], 0
    for op in ops:
        b = len(json.dumps(op, ensure_ascii=False))
        if cur and (len(cur) >= MAX_OPS or byte + b > MAX_BYTE):
            lotti.append(cur)
            cur, byte = [], 0
        cur.append(op)
        byte += b
    if cur:
        lotti.append(cur)
    return lotti


def stampa(lotti, stato_file):
    if not lotti:
        print("Niente da caricare: il tracker ha gia' i dati dell'invio del %s." % stato_file["ultimo_invio"])
    else:
        print("Invio %s: %d lotti da caricare, in ordine:" % (stato_file["ultimo_invio"], len(lotti)))
        for i, l in enumerate(lotti, 1):
            p = DIR / ("lotto_%d.json" % i)
            print("  %s  (%d ops, %d byte)" % (p, len(l), p.stat().st_size))


def fatto(n):
    st = carica(STATO, {"versioni": {}, "base": {}, "p": {}, "statico": {}, "meta": None})
    attesa = carica(ATTESA, {})
    if n not in attesa:
        sys.exit("Lotto %s sconosciuto: rilancia 'prepara'." % n)
    for path, x in attesa.pop(n).items():
        st["versioni"][path] = st["versioni"].get(path, 0) + 1
        if path == "meta/stato":
            st["meta"] = x["meta"]
        else:
            st["base"][x["cbe"]] = x["base"]
            st["p"][x["cbe"]] = x["p"]
            st["statico"][x["cbe"]] = x["statico"]
    salva(STATO, st)
    salva(ATTESA, attesa)
    f = DIR / ("lotto_%s.json" % n)
    if f.exists():
        f.unlink()
    print("Lotto %s registrato." % n)


def versione(path, v):
    st = carica(STATO, {"versioni": {}, "base": {}, "p": {}, "statico": {}, "meta": None})
    st["versioni"][path] = int(v)
    # qualcun altro (es. il giro nel cloud) ha scritto il documento: al prossimo giro si riscrive intero
    if path == "meta/stato":
        st["meta"] = None
    else:
        st["statico"].pop(path.split("/", 1)[1], None)
    salva(STATO, st)
    print("%s -> versione %s (al prossimo 'prepara' si riscrive intero)" % (path, v))


def versioni(file_versioni):
    """Dopo che qualcun altro (il giro nel cloud) ha scritto il tracker: prende tutte le versioni
    lette dal database e al prossimo 'prepara' riscrive interi i documenti."""
    ver = json.loads(Path(file_versioni).read_text(encoding="utf-8"))
    st = carica(STATO, {"versioni": {}, "base": {}, "p": {}, "statico": {}, "meta": None})
    for path, v in ver.items():
        st["versioni"][path] = int(v)
        if path == "meta/stato":
            st["meta"] = None
        else:
            st["statico"].pop(path.split("/", 1)[1], None)
    salva(STATO, st)
    print("Versioni aggiornate per %d documenti: al prossimo 'prepara' si riscrivono interi." % len(ver))


def tutto(file_versioni):
    DIR.mkdir(exist_ok=True)
    for f in DIR.glob("lotto_*.json"):
        f.unlink()
    ver = json.loads(Path(file_versioni).read_text(encoding="utf-8"))
    stato_file = json.loads((DATI / "_stato.json").read_text(encoding="utf-8"))
    ug = date.fromisoformat(stato_file["ultimo_giorno"])
    dal = (ug.replace(day=1) - timedelta(days=GIORNI_PRIMA_DEL_MESE)).isoformat()
    ops = []
    for f in sorted(DATI.glob("*.json")):
        if f.name.startswith("_"):
            continue
        doc = json.loads(f.read_text(encoding="utf-8"))
        prod = {n["cdc"]: {g: v for g, v in n.get("prod", {}).items() if g >= dal} for n in doc["negozi"]}
        ops.append({"op": "set", "path": "portafogli/" + doc["cbe"], "data": con_prod(statico(doc), {c: g for c, g in prod.items() if g})})
    ops.append({"op": "set", "path": "meta/stato", "data": stato_file})
    for op in ops:
        if op["path"] in ver:
            op["ifVersion"] = int(ver[op["path"]])
    lotti = dividi(ops)
    for i, l in enumerate(lotti, 1):
        (DIR / ("lotto_%d.json" % i)).write_text(json.dumps(l, ensure_ascii=False), encoding="utf-8")
    stampa(lotti, stato_file)


if __name__ == "__main__":
    a = sys.argv[1:]
    if a[:1] == ["prepara"]:
        prepara()
    elif a[:1] == ["fatto"] and len(a) == 2:
        fatto(a[1])
    elif a[:1] == ["versione"] and len(a) == 3:
        versione(a[1], a[2])
    elif a[:1] == ["versioni"] and len(a) == 2:
        versioni(a[1])
    elif a[:1] == ["tutto"] and len(a) == 2:
        tutto(a[1])
    else:
        sys.exit(__doc__)
