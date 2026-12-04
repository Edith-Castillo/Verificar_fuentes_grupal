#!/usr/bin/env python3
"""APA 7 Verificador: revisa citas y referencias, verifica DOI/URL/contenido y genera informe + .docx corregido."""
import re, html, argparse, difflib, os, urllib.request, urllib.parse, urllib.error
from pathlib import Path
import contenido
from contenido import norm, VEREDICTOS

NAME = r"[A-ZÁÉÍÓÚÑ][\w'’\-áéíóúñü]*(?:\s(?:de|del|la|las|los|van|von|der)\s[A-ZÁÉÍÓÚÑ][\w'’\-áéíóúñü]*)?"
YEAR = r"(?:\d{4}[a-z]?|s\.\s?f\.|n\.\s?d\.)"
LOC = r"(?:,\sp{1,2}\.\s?[\d\-–]+)?"
NARR = re.compile(rf"({NAME}(?:(?:,\s{NAME})*\s(?:y|&|and)\s{NAME}|\set\sal\.?)?)\s\(({YEAR}){LOC}\)")
PAREN = re.compile(rf"\(([^()]*?{YEAR}[^()]*)\)")
SEG = re.compile(rf"^(?:p\.\sej\.,\s|e\.g\.,\s|véase\s|cf\.\s)?({NAME}.*?),?\s({YEAR}){LOC}$")
REF = re.compile(rf"^(?P<auth>.+?)\s\((?P<year>{YEAR})(?:,[^)]*)?\)\.\s*(?P<rest>.+)$")
HEAD = re.compile(r"^\s*(referencias(?: bibliográficas)?|references|bibliograf[ií]a)\s*$", re.I)
STOP = re.compile(r"^\s*(anexos?|ap[eé]ndices?|appendix|appendices)\b", re.I)
PAGES = re.compile(r"(?<=[\s,])(\d{1,5})-(\d{1,5})(?=\.(?:\s|$))")
APOYO = ("journal-article", "book", "monograph")

# ---------- Lectura ----------
def iter_paragraphs(doc):
    from docx.text.paragraph import Paragraph
    from docx.oxml.ns import qn
    return [Paragraph(p, doc._body) for p in doc.element.body.iter(qn("w:p"))]  # incluye tablas

def read_paragraphs(path):
    p = Path(path)
    if p.suffix.lower() == ".docx":
        from docx import Document
        return [(q.text, "".join(r.text for r in q.runs if r.italic), i) for i, q in enumerate(iter_paragraphs(Document(str(p))))]
    return [(l, None, i) for i, l in enumerate(p.read_text(encoding="utf-8").splitlines())]

def split_doc(paras):
    for i, (t, _, _) in enumerate(paras):
        if HEAD.match(t):
            refs = []
            for x in paras[i + 1:]:
                if STOP.match(x[0]): break
                if x[0].strip(): refs.append(x)
            return paras[:i], refs
    return paras, []

# ---------- Citas en el texto ----------
def _names(a): return [re.sub(r"\s+et al\.?$", "", n.strip()) for n in re.split(r",\s*|\s+(?:y|&|and)\s+", a) if n.strip() and not n.strip().startswith("et al")]

def fix_authors(a, narrative, lang):
    names = _names(a)
    if "et al" in a or len(names) >= 3: return names[0] + " et al."
    if len(names) == 2:
        return f"{names[0]} {'y' if lang == 'es' else ('and' if narrative else '&')} {names[1]}"
    return names[0] if names else a

def check_authors(a, narrative, lang):
    errs, names = [], _names(a)
    if re.search(r"et al(?!\.)", a): errs.append("«et al» sin punto final (debe ser «et al.»).")
    if len(names) >= 3 and "et al" not in a: errs.append("Tres o más autores: APA 7 exige «Primer autor et al.» desde la primera cita.")
    if lang == "es" and "&" in a: errs.append("Se usa «&»; en español APA 7 usa «y» entre autores.")
    if lang == "en" and narrative and "&" in a: errs.append("En cita narrativa se usa «and», no «&».")
    if lang == "en" and not narrative and re.search(r"\sand\s", a): errs.append("En cita entre paréntesis se usa «&», no «and».")
    return errs

def extract_units(body, lang):
    units = []
    for t, _, idx in body:
        sents = re.split(r"(?<=[.!?])\s+", t)
        sent_of = lambda raw: next((s for s in sents if raw in s), t)[:350]
        for m in NARR.finditer(t):
            a, y, raw = m.group(1), m.group(2), m.group(0)
            errs = check_authors(a, True, lang)
            units.append(dict(idx=idx, raw=raw, fixed=fix_authors(a, True, lang) + raw[len(a):] if errs else raw, errs=errs,
                              keys=[(norm(re.match(NAME, a).group(0)), y)], sent=sent_of(raw)))
        for m in PAREN.finditer(t):
            inner, errs_all, keys = m.group(1), [], []
            for s in [x.strip() for x in m.group(1).split(";")]:
                sm = SEG.match(s)
                if not sm: continue
                a, y = sm.group(1), sm.group(2)
                e = check_authors(a, False, lang)
                if not re.search(rf",\s{re.escape(y)}", s): e.append("Falta la coma entre autor y año.")
                keys.append((norm(re.match(NAME, a).group(0)), y))
                if e:
                    errs_all += e
                    inner = inner.replace(s, s[:sm.start(1)] + f"{fix_authors(a, False, lang)}, {y}" + s[sm.end(2):])
            if keys: units.append(dict(idx=idx, raw=m.group(0), fixed=f"({inner})", errs=errs_all, keys=keys, sent=sent_of(m.group(0))))
    return units

# ---------- Referencias ----------
def fix_reference(s, lang):
    """Correcciones puramente formales (no cambian datos bibliográficos)."""
    s = s.strip()
    s = re.sub(r"\b(?:DOI|doi)\s*:?\s*(10\.\S+)", r"https://doi.org/\1", s)
    s = re.sub(r"https?://(?:dx\.)?doi\.org/", "https://doi.org/", s)
    s = re.sub(r"(?i)\b(?:Recuperado de|Retrieved from|Disponible en|Available at)\s*:?\s*", "", s)
    s = re.sub(r"(https?://\S+?)\.$", r"\1", s)
    s = re.sub(rf"\(({YEAR})\)\s*(?=[A-ZÁÉÍÓÚÑ¿¡])", r"(\1). ", s)
    s = PAGES.sub(r"\1–\2", s)
    if lang == "es": s = s.replace(", & ", " y ").replace(" & ", " y ").replace(", y ", " y ")
    return s

def analyze_reference(raw, ital, lang):
    errs, info = [], {}
    m = REF.match(raw.strip())
    if not m:
        errs.append("Falta el punto después del paréntesis del año: «(año).»" if re.search(r"\(\d{4}[a-z]?\)\s*\S", raw)
                    else "Estructura no reconocida: debe ser «Autor, I. (año). Título…» con el año entre paréntesis.")
        y = re.search(r"\((\d{4}[a-z]?)\)", raw)
        info.update(auth=raw.split(",")[0], year=y.group(1) if y else None, title="")
    else:
        auth, year, rest = m.group("auth"), m.group("year"), m.group("rest")
        info.update(auth=auth, year=year, title=rest.split(". ")[0].rstrip("."))
        if "," in auth and not re.match(rf"^{NAME},\s(?:[A-ZÁÉÍÓÚÑ]\.\s?){{1,4}}", auth):
            errs.append("Autor sin formato «Apellido, I.» (¿nombre completo en lugar de iniciales?).")
        if lang == "es" and " & " in auth: errs.append("Se usa «&»; en español APA 7 usa «y» antes del último autor.")
        if lang == "en" and re.search(r",\sy\s", auth): errs.append("En inglés se usa «&» antes del último autor.")
        w = [x for x in info["title"].split()[1:] if len(x) > 3]
        if len(info["title"].split()) > 4 and w and sum(x[0].isupper() for x in w) / len(w) > 0.6:
            errs.append("El título parece en Title Case; APA 7 usa mayúscula solo inicial (tipo oración) en títulos de artículos y libros.")
    if re.search(r"(?i)\bdoi\s*:", raw): errs.append("DOI con prefijo «doi:»; debe ser URL https://doi.org/…")
    if re.search(r"https?://dx\.doi\.org|http://doi\.org", raw): errs.append("DOI con formato antiguo; usar https://doi.org/…")
    if re.search(r"(?i)recuperado de|retrieved from|disponible en", raw): errs.append("«Recuperado de/Retrieved from» ya no se usa en APA 7.")
    if re.search(r"https?://\S+\.$", raw): errs.append("Punto final después del DOI/URL (APA 7 no lo lleva).")
    if PAGES.search(raw): errs.append("Rango de páginas con guion corto: APA 7 usa raya corta (–), p. ej. 45–60.")
    if ital is not None and not ital.strip(): errs.append("No se detectó cursiva (revista/libro y volumen deben ir en cursiva).")
    doi = contenido_doi(raw)
    info["doi"] = doi
    urls = [u.rstrip(".,;)") for u in re.findall(r"https?://\S+", raw) if "doi.org" not in u]
    info["url"] = urls[0] if urls else None
    if not info["doi"] and not info["url"]: errs.append("Sin DOI ni URL: no se puede localizar la fuente (APA 7 los exige si existen).")
    info["errs"] = errs
    return info

def contenido_doi(raw):
    d = re.search(r"10\.\d{4,9}/[^\s]+", raw)
    return d.group(0).rstrip(".,;)") if d else None

def italicize_journal(text):
    """Cursivas para artículos con patrón «Autor (año). Título. Revista, vol(núm), págs.»; None si no se reconoce."""
    m = REF.match(text)
    if not m: return None
    head, _, tail = m.group("rest").partition(". ")
    j = re.match(r"^(?P<j>[^.]+?),\s(?P<v>\d+)(?P<t>(?:\(\d+\))?,\s.+)$", tail)
    if not j: return None
    pre = text[:text.index(m.group("rest"))]
    return f"{pre}{head}. *{j.group('j')}, {j.group('v')}*{j.group('t')}"

# ---------- Verificación en línea ----------
def similar(a, b): return difflib.SequenceMatcher(None, norm(a), norm(b)).ratio()

def verify_reference(info):
    res = dict(status="⛔ Sin DOI ni URL: no verificable", detail=[], meta=None, page=None, kind="sin_fuente", disc=[])
    try:
        if info.get("doi"):
            doi = urllib.parse.quote(info["doi"], safe="/")
            meta = None
            try:
                meta = contenido.http_json(f"https://api.crossref.org/works/{doi}")["message"]
            except urllib.error.HTTPError as e:
                if e.code != 404: raise
                try:
                    reg = contenido.http_json(f"https://doi.org/api/handles/{doi}").get("responseCode") == 1
                except urllib.error.HTTPError as e2:
                    if e2.code != 404: raise
                    reg = False
                res.update(status="⚠️ DOI registrado fuera de Crossref (p. ej. DataCite)" if reg else "❌ El DOI no existe",
                           kind="doi_other" if reg else "doi_404")
            if meta:
                ct = (meta.get("title") or [""])[0]
                cy = str((meta.get("issued", {}).get("date-parts") or [[None]])[0][0])
                fam = norm((meta.get("author") or [{}])[0].get("family", ""))
                if info.get("title") and similar(info["title"], ct) < 0.85: res["disc"].append(f"título registrado: «{ct}»")
                if info.get("year") and not info["year"].startswith(cy): res["disc"].append(f"año citado {info['year']} ≠ año registrado {cy}")
                if fam and fam not in norm(info.get("auth", "")): res["disc"].append(f"primer autor registrado: {meta['author'][0].get('family')}")
                res.update(meta=meta, kind="doi_disc" if res["disc"] else "doi_ok",
                           status="⚠️ DOI existe pero con discrepancias" if res["disc"] else "✅ DOI existe y coincide con la referencia")
        elif info.get("title"):
            q = urllib.parse.quote(f"{info['title']} {info.get('auth', '')}")
            items = contenido.http_json(f"https://api.crossref.org/works?query.bibliographic={q}&rows=1")["message"]["items"]
            if items and similar(info["title"], (items[0].get("title") or [""])[0]) > 0.9:
                res.update(status="⚠️ Sin DOI; posible DOI encontrado (confirmar)", kind="sin_doi_sug", meta=items[0], detail=[f"https://doi.org/{items[0]['DOI']}"])
            else:
                res.update(status="⚠️ Sin DOI y sin coincidencia clara en Crossref", kind="sin_doi")
        if info.get("url"):
            pg = contenido.fetch_page(info["url"])
            res["page"] = pg; res["detail"].append("URL: " + pg["estado"])
            if res["kind"] in ("sin_fuente", "sin_doi"): res.update(kind="url", status="🌐 " + pg["estado"])
    except Exception as e:
        res.update(status="🔌 Sin conexión o error de consulta", kind="red", detail=[type(e).__name__])
    return res

def apa_from_crossref(m, lang):
    if m.get("type") not in APOYO or not m.get("author"): return None
    ini = lambda g: " ".join(p[0] + "." for p in re.split(r"[\s\-]+", g.strip()) if p)
    au = [f"{a['family']}, {ini(a['given'])}" if a.get("given") and a.get("family") else a.get("family") or a.get("name", "") for a in m["author"]]
    conj = "y" if lang == "es" else "&"
    if len(au) > 20: A = ", ".join(au[:19]) + ", . . . " + au[-1]
    elif len(au) > 1: A = ", ".join(au[:-1]) + (f" {conj} " if lang == "es" else f", {conj} ") + au[-1]
    else: A = au[0]
    y = (m.get("issued", {}).get("date-parts") or [[None]])[0][0]
    if not y: return None
    t = contenido.limpiar((m.get("title") or [""])[0]).rstrip(".")
    cont = contenido.limpiar((m.get("container-title") or [""])[0])
    doi = f"https://doi.org/{m['DOI']}"
    if m["type"] == "journal-article":
        vol = m.get("volume", ""); iss = f"({m['issue']})" if m.get("issue") else ""
        pg = m.get("page", "").replace("-", "–")
        return f"{A} ({y}). {t}. *{cont}{', ' + vol if vol else ''}*{iss}{', ' + pg if pg else ''}. {doi}"
    return f"{A} ({y}). *{t}*. {m.get('publisher', '')}. {doi}"

# ---------- Decisión sobre cada referencia ----------
def decidir(p, lang, offline):
    raw, ver, kind = p["raw"], p["ver"], p["ver"].get("kind")
    mech = fix_reference(raw, lang)
    pend, notas, propuesta = [], [], None
    new, action = mech, ("edit" if mech != raw else "none")
    if not REF.match(mech):
        new, action = raw, "none"; pend.append("estructura no reconocida: no se modificó el texto de la referencia")
    else:
        cr = apa_from_crossref(ver["meta"], lang) if kind == "doi_ok" else None
        if kind == "doi_ok" and not cr: pend.append(f"tipo de fuente «{ver['meta'].get('type')}» no se regenera automáticamente (los datos sí coinciden con Crossref)")
        if cr: new, action = cr, "rebuild"
        plain = new.replace("*", "")
        rem = [e for e in analyze_reference(plain, p["ital"], lang)["errs"] if "cursiva" not in e]
        pend += [e.split(":")[0].split(" (")[0].rstrip(".") if "Title Case" not in e else "revisar mayúsculas del título (APA 7: tipo oración; no se cambia automáticamente)" for e in rem]
        if not (p["ital"] or "").strip() and action != "rebuild":
            star = italicize_journal(new)
            if star: new, action = star, "rebuild"
            else: pend.append("cursivas: no se pudieron aplicar automáticamente (revista/libro y volumen)")
    if offline: notas.append("no verificada en línea (modo sin conexión)")
    elif kind == "doi_disc":
        pend.append("el DOI no coincide con la referencia (" + "; ".join(ver["disc"]) + ")")
        propuesta = apa_from_crossref(ver["meta"], lang)
    elif kind == "doi_404": pend.append("el DOI no existe: verificar la fuente")
    elif kind == "doi_other": pend.append("DOI registrado fuera de Crossref: verificar manualmente")
    elif kind == "red": pend.append("no se pudo verificar (sin conexión o error de consulta)")
    elif kind == "sin_doi_sug": pend.append("posible DOI " + ver["detail"][0] + " (no aplicado; confirmar manualmente)")
    pg = ver.get("page")
    if pg and not offline:
        if not pg["ok"]: pend.append("URL: " + re.sub(r"^\S+\s", "", pg["estado"]))
        elif contenido.coincide_titulo(p.get("title", ""), pg) is False: pend.append("la página de la URL no menciona el título citado")
    for c in p.get("contenido", []):
        if c["veredicto"] == "no_respalda": pend.append("el contenido de la fuente NO respalda lo citado (ver sección 4)"); break
    pend = list(dict.fromkeys(pend))
    estado = "manual" if pend else ("corregida" if new != raw else "sin_cambios")
    return dict(action=action, new_text=new, pend=pend, notas=notas, estado=estado, final_plain=new.replace("*", ""), propuesta=propuesta)

# ---------- Informe ----------
def _tok(t): return re.findall(r"\s+|\w+|[^\w\s]", t)

class Report:
    def __init__(self): self.md, self.h = [], []
    def _em(self, e): return re.sub(r"\*(.+?)\*", r"<em>\1</em>", e)
    def add(self, kind, text):
        e = self._em(html.escape(text))
        md = {"h1": f"# {text}", "h2": f"## {text}", "h3": f"### {text}", "p": text, "li": f"- {text}",
              "err": f"> 🔴 **ERROR:** {text}", "warn": f"> 🟠 **ATENCIÓN:** {text}", "ok": f"✅ **Corrección:** {text}", "orig": f"`{text}`"}[kind]
        hh = {"h1": f"<h1>{e}</h1>", "h2": f"<h2>{e}</h2>", "h3": f"<h3>{e}</h3>", "p": f"<p>{e}</p>", "li": f"<li>{e}</li>",
              "err": f"<div class='err'>🔴 <b>ERROR:</b> {e}</div>", "warn": f"<div class='warn'>🟠 <b>ATENCIÓN:</b> {e}</div>",
              "ok": f"<div class='ok'>✅ <b>Corrección:</b> {e}</div>", "orig": f"<code>{html.escape(text)}</code>"}[kind]
        self.md.append(md + "\n"); self.h.append(hh)
    def diff(self, old, new):
        om, oh, nm, nh = [], [], [], []
        a, b = _tok(old), _tok(new)
        for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            x, y = "".join(a[i1:i2]), "".join(b[j1:j2])
            if tag == "equal": om.append(x); nm.append(y); oh.append(html.escape(x)); nh.append(html.escape(y)); continue
            if x: om.append(f"~~{x}~~"); oh.append(f"<del>{html.escape(x)}</del>")
            if y: nm.append(f"**{y}**"); nh.append(f"<ins>{html.escape(y)}</ins>")
        self.md.append(f"**Elemento incorrecto:** {''.join(om)}\n\n**Debe quedar así:** {''.join(nm)}\n")
        self.h.append(f"<div class='diff'>❌ <b>Elemento incorrecto:</b> {''.join(oh)}<br>✅ <b>Debe quedar así:</b> {self._em(''.join(nh))}</div>")
    def table(self, header, rows):
        self.md.append("| " + " | ".join(header) + " |\n|" + "---|" * len(header) + "\n" + "\n".join("| " + " | ".join(str(c).replace("|", "/") for c in r) + " |" for r in rows) + "\n")
        self.h.append("<table><tr>" + "".join(f"<th>{html.escape(c)}</th>" for c in header) + "</tr>" +
                      "".join("<tr>" + "".join(f"<td>{html.escape(str(c))}</td>" for c in r) + "</tr>" for r in rows) + "</table>")
    def html_doc(self):
        css = ("body{font-family:system-ui;max-width:920px;margin:1.5rem auto;padding:0 1rem;color:#222}.err{background:#fde2e2;border-left:5px solid #c00;padding:.5rem;margin:.3rem 0}"
               ".warn{background:#fff3cd;border-left:5px solid #e69500;padding:.5rem;margin:.3rem 0}.ok{background:#e0f5e4;border-left:5px solid #2a8a3e;padding:.5rem;margin:.3rem 0}"
               ".diff{background:#f7f7f7;padding:.5rem;margin:.3rem 0;border-radius:4px}del{background:#ffb3b3;text-decoration:line-through}ins{background:#b3f0c0;text-decoration:none;font-weight:600}"
               "code{background:#eee;padding:.3rem;display:block;margin:.4rem 0;white-space:pre-wrap}table{border-collapse:collapse;width:100%}td,th{border:1px solid #ccc;padding:4px;font-size:.88rem;vertical-align:top}")
        return f"<meta charset=utf-8><style>{css}</style>" + "\n".join(self.h)
    def markdown(self): return "\n".join(self.md)
    def count(self, kind): return sum(1 for x in self.h if x.startswith(f"<div class='{kind}'"))
    def save(self, base):
        Path(base + ".md").write_text(self.markdown(), encoding="utf-8"); Path(base + ".html").write_text(self.html_doc(), encoding="utf-8")

# ---------- Flujo principal ----------
def generar_informe(archivo, lang="es", offline=False, api_key=None, modelo=contenido.MODELO, progreso=None):
    prog = progreso or (lambda f, m: None)
    paras = read_paragraphs(archivo)
    body, refs_raw = split_doc(paras)
    units = extract_units(body, lang)
    refs = []
    for k, (t, ital, idx) in enumerate(refs_raw):
        prog(0.05 + 0.5 * k / max(1, len(refs_raw)), f"Verificando referencia {k + 1} de {len(refs_raw)}…")
        info = analyze_reference(t, ital, lang); info.update(raw=t.strip(), idx=idx, ital=ital, contenido=[])
        info["ver"] = verify_reference(info) if not offline else dict(status="⏸️ Omitida (modo sin conexión)", detail=[], meta=None, page=None, kind="offline", disc=[])
        refs.append(info)
    keys = [norm(p["raw"]) for p in refs]
    refkeys = [(norm(p["auth"]), p["year"] or "", i) for i, p in enumerate(refs, 1)]
    match = lambda k: [r for r in refkeys if (r[0].startswith(k[0]) or k[0].startswith(r[0])) and r[1] == k[1]]
    used, sin_ref = set(), []
    for u in units:
        u["ok"] = all(match(k) for k in u["keys"])
        for k in u["keys"]:
            mt = match(k)
            if mt: used.add(mt[0][2])
            elif k not in sin_ref: sin_ref.append(k)
    # contenido: ¿la fuente respalda lo citado?
    for n, p in enumerate(refs, 1):
        sents = list(dict.fromkeys(u["sent"] for u in units for k in u["keys"] if match(k) and match(k)[0][2] == n))[:3]
        if not sents: continue
        prog(0.55 + 0.35 * n / max(1, len(refs)), f"Contrastando contenido de la referencia {n}…")
        if offline: p["contenido"] = [dict(sent=s, veredicto="offline", justificacion="", fragmento="", metodo="-", origen="") for s in sents]; continue
        texto, origen = contenido.obtener_texto(p, p["ver"])
        for s in sents:
            p["contenido"].append({**contenido.juzgar(s, p, texto, origen, api_key, modelo), "sent": s, "origen": origen})
    for p in refs: p["dec"] = decidir(p, lang, offline)
    order_ok = keys == sorted(keys)
    R = Report(); R.add("h1", "Informe de verificación APA 7.ª edición")
    if not refs: R.add("err", "No se encontró la sección «Referencias» (título en una línea aparte).")
    # 1. Errores -> corrección
    R.add("h2", "1. Errores detectados (resaltados) y su corrección")
    R.add("p", "Primero se muestra el original con sus errores; después, qué elemento estaba mal y cómo debe quedar. Nada se modifica en silencio.")
    R.add("h3", "1.1 Citas en el texto")
    hay = False
    for u in units:
        if not u["errs"]: continue
        hay = True; R.add("orig", u["raw"])
        for e in u["errs"]: R.add("err", e)
        R.diff(u["raw"], u["fixed"])
        R.add("ok", u["fixed"]) if u["ok"] else R.add("warn", "Cita sin referencia correspondiente: la corrección NO se aplica en el Word hasta resolverlo (revisión manual).")
    if not hay: R.add("p", "Sin errores de formato en las citas detectadas.")
    R.add("h3", "1.2 Lista de referencias")
    for i, p in enumerate(refs, 1):
        d = p["dec"]; errs = list(p["errs"]) + [f"Datos que no coinciden con la fuente: {x}" for x in p["ver"].get("disc", [])]
        if not (errs or d["new_text"] != p["raw"] or d["pend"]): continue
        R.add("p", f"Referencia {i}"); R.add("orig", p["raw"])
        for e in errs: R.add("err", e)
        if d["new_text"] != p["raw"]: R.diff(p["raw"], d["new_text"]); R.add("ok", d["new_text"])
        for x in d["pend"]: R.add("warn", "Pendiente de revisión manual: " + x)
        if d["propuesta"]: R.add("p", "Propuesta según Crossref (NO aplicada; confirme con la fuente): " + d["propuesta"])
    if not order_ok: R.add("err", "La lista no estaba en orden alfabético: se reordena en el Word corregido.")
    # 2. Verificación
    R.add("h2", "2. Estado de verificación de cada fuente")
    R.table(["#", "Fuente", "Estado", "Detalle"], [[i, p["doi"] or p["url"] or p["raw"][:45], p["ver"]["status"],
            "; ".join(p["ver"]["disc"] + p["ver"]["detail"])] for i, p in enumerate(refs, 1)])
    R.add("p", "«DOI existe y coincide» significa que el DOI está registrado y que título, año y primer autor concuerdan con lo citado.")
    # 3. Concordancia
    R.add("h2", "3. Concordancia entre citas y referencias")
    prob = 0
    for k in sin_ref:
        prob += 1; near = [r for r in refkeys if r[0].startswith(k[0]) or k[0].startswith(r[0])]
        R.add("err", f"Cita «{k[0]}, {k[1]}» sin referencia correspondiente" + (f" (existe una referencia del mismo autor con año {near[0][1]}: revisar el año)." if near else "."))
    for r in refkeys:
        if r[2] not in used: prob += 1; R.add("err", f"Referencia {r[2]} («{refs[r[2] - 1]['raw'][:60]}…») no se cita en el texto.")
    if not prob: R.add("p", "Todas las citas tienen referencia y viceversa.")
    # 4. Contenido
    R.add("h2", "4. ¿La fuente respalda lo que se le atribuye?")
    R.add("warn", ("Verificación semántica con IA sobre el texto disponible de cada fuente (resumen o página web). Si solo hay resumen, el veredicto es limitado." if api_key else
                   "Sin clave de IA: solo hay una heurística léxica, que NO confirma respaldo. Active la verificación con IA para un juicio semántico; en cualquier caso, la decisión final es suya."))
    rev = []
    for i, p in enumerate(refs, 1):
        if not p["contenido"]: continue
        R.add("p", f"Referencia {i}: {p['raw'][:100]}")
        for c in p["contenido"]:
            R.add("li", f"Texto del trabajo: «{c['sent']}»")
            R.add("li", f"{VEREDICTOS[c['veredicto']]} — {c['justificacion']} [{c['metodo']}]")
            if c["fragmento"]: R.add("li", f"Fragmento de la fuente: «{c['fragmento']}»")
            if c["veredicto"] != "respalda": rev.append((i, c["veredicto"]))
    # 5. Final
    R.add("h2", "5. Citas y referencias corregidas")
    R.add("h3", "Citas en el texto (corregidas)")
    cor = [u for u in units if u["errs"] and u["ok"]]
    [R.add("li", f"{u['raw']} → {u['fixed']}") for u in cor] if cor else R.add("p", "Ninguna cita requirió corrección aplicable.")
    R.add("h3", "Lista de referencias (orden alfabético; sangría francesa se aplica en el Word)")
    for p in sorted(refs, key=lambda p: norm(p["dec"]["final_plain"])):
        R.add("p", p["dec"]["new_text"] + (f"  ⚠️ [REVISIÓN MANUAL: {'; '.join(p['dec']['pend'])}]" if p["dec"]["pend"] else ""))
    # 6. Resumen
    R.add("h2", "6. Resumen de modificaciones")
    res = dict(
        refs_corregidas=[(i, p["raw"], p["dec"]["new_text"]) for i, p in enumerate(refs, 1) if p["dec"]["estado"] == "corregida"],
        refs_sin_cambios=[(i, p["raw"]) for i, p in enumerate(refs, 1) if p["dec"]["estado"] == "sin_cambios"],
        refs_manual=[(i, p["raw"], p["dec"]["pend"]) for i, p in enumerate(refs, 1) if p["dec"]["estado"] == "manual"],
        cit_corregidas=[(u["raw"], u["fixed"]) for u in cor],
        cit_sin_cambios=sum(1 for u in units if not u["errs"] and u["ok"]),
        cit_manual=[(u["raw"], "sin referencia correspondiente" + ("; con errores de formato: " + " ".join(u["errs"]) if u["errs"] else "")) for u in units if not u["ok"]],
        rev_contenido=rev, orden_corregido=not order_ok)
    R.add("p", f"Referencias: {len(res['refs_corregidas'])} corregidas · {len(res['refs_sin_cambios'])} sin cambios · {len(res['refs_manual'])} con revisión manual pendiente.")
    R.add("p", f"Citas en el texto: {len(res['cit_corregidas'])} corregidas · {res['cit_sin_cambios']} sin cambios · {len(res['cit_manual'])} con revisión manual pendiente.")
    for i, raw, new in res["refs_corregidas"]: R.add("li", f"Referencia {i} corregida: {raw[:80]}…")
    for i, raw, pend in res["refs_manual"]: R.add("li", f"Referencia {i} — REVISIÓN MANUAL: " + "; ".join(pend))
    for raw, why in res["cit_manual"]: R.add("li", f"Cita {raw} — REVISIÓN MANUAL: {why}")
    prog(1.0, "Listo")
    return dict(R=R, units=units, refs=refs, resumen=res, lang=lang, offline=offline)

def main():
    ap = argparse.ArgumentParser(description="Verificador APA 7")
    ap.add_argument("archivo"); ap.add_argument("--lang", choices=["es", "en"], default="es")
    ap.add_argument("--offline", action="store_true"); ap.add_argument("--out-dir", default=".")
    ap.add_argument("--modelo", default=contenido.MODELO)
    a = ap.parse_args()
    res = generar_informe(a.archivo, a.lang, a.offline, os.environ.get("ANTHROPIC_API_KEY"), a.modelo)
    out = Path(a.out_dir); out.mkdir(parents=True, exist_ok=True)
    res["R"].save(str(out / "informe_apa7"))
    from docx_writer import generar_docx
    data, fallos = generar_docx(a.archivo, res)
    dest = out / "Documento_Corregido_APA7.docx"
    if dest.resolve() == Path(a.archivo).resolve(): dest = out / "Documento_Corregido_APA7_nuevo.docx"
    dest.write_bytes(data)
    print(f"Informe: {out}/informe_apa7.md|html · Documento corregido: {dest} (el original no se modifica)")
    for f in fallos: print("  ⚠️", f)

if __name__ == "__main__":
    main()
