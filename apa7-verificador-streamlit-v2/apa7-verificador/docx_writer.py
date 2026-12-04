"""Genera una copia corregida del documento Word, conservando formato; nunca modifica el original."""
import io, copy, difflib
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_COLOR_INDEX, WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from apa7_checker import iter_paragraphs
from contenido import norm

def unwrap_hyperlinks(par):
    for h in par._p.findall(qn("w:hyperlink")):
        parent, i = h.getparent(), h.getparent().index(h)
        for ch in list(h): parent.insert(i, ch); i += 1
        parent.remove(h)

def run_text_change(par, new):
    """Edita el texto del párrafo conservando el formato de cada run (solo toca las partes que cambian)."""
    runs = par.runs
    texts = [r.text for r in runs]; old = "".join(texts)
    if old == new: return True
    if not runs: return False
    bounds, pos = [], 0
    for t in texts: bounds.append((pos, pos + len(t))); pos += len(t)
    def locate(p):
        return next((k for k, (a, b) in enumerate(bounds) if a <= p < b), len(runs) - 1)
    out = list(texts)
    for tag, i1, i2, j1, j2 in reversed(difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes()):
        if tag == "equal": continue
        ins = new[j1:j2]
        if i1 == i2:
            k = locate(i1 - 1) if i1 > 0 else 0
            off = i1 - bounds[k][0]; out[k] = out[k][:off] + ins + out[k][off:]
        else:
            k1, k2 = locate(i1), locate(i2 - 1)
            a1 = i1 - bounds[k1][0]
            out[k1] = out[k1][:a1] + ins + (out[k1][i2 - bounds[k1][0]:] if k1 == k2 else "")
            if k1 != k2:
                for k in range(k1 + 1, k2): out[k] = ""
                out[k2] = out[k2][i2 - bounds[k2][0]:]
    for r, t, o in zip(runs, out, texts):
        if t != o: r.text = t
    return True

def rebuild_paragraph(par, starred):
    """Reescribe el párrafo; los segmentos entre *asteriscos* van en cursiva. Conserva fuente/tamaño del primer run."""
    base = par.runs[0]._r.find(qn("w:rPr")) if par.runs else None
    base = copy.deepcopy(base) if base is not None else None
    for ch in list(par._p):
        if ch.tag != qn("w:pPr"): par._p.remove(ch)
    for i, seg in enumerate(starred.split("*")):
        if not seg: continue
        r = par.add_run(seg)
        if base is not None: r._r.insert(0, copy.deepcopy(base))
        r.italic = (i % 2 == 1)

def add_marker(par, texto):
    r = par.add_run(f" [REVISIÓN MANUAL: {texto}]")
    r.font.highlight_color = WD_COLOR_INDEX.YELLOW; r.font.color.rgb = RGBColor(0xC0, 0, 0); r.bold = True; r.italic = False

def formato_referencia(par, doble):
    pf = par.paragraph_format
    pf.left_indent, pf.first_line_indent = Cm(1.27), Cm(-1.27)       # sangría francesa APA 7
    pf.space_before = pf.space_after = Pt(0)
    if doble: pf.line_spacing = 2.0
    par.alignment = WD_ALIGN_PARAGRAPH.LEFT

def _abrir(path):
    p = Path(path)
    if p.suffix.lower() == ".docx": return Document(str(p))           # solo lectura: el original no se toca
    d = Document()
    for line in p.read_text(encoding="utf-8").splitlines(): d.add_paragraph(line)
    return d

def generar_docx(path_original, res, doble_espacio=True):
    """Devuelve (bytes_del_docx_corregido, lista_de_avisos). No escribe sobre el original."""
    doc, fallos = _abrir(path_original), []
    paras = iter_paragraphs(doc)
    # 1) Citas en el texto (solo las que tienen referencia correspondiente)
    por_par = {}
    for u in res["units"]:
        if u["errs"] and u["ok"] and u["raw"] != u["fixed"]: por_par.setdefault(u["idx"], []).append(u)
    for idx, us in por_par.items():
        par = paras[idx]; unwrap_hyperlinks(par)
        txt = "".join(r.text for r in par.runs); new = txt
        for u in us:
            if u["raw"] in new: new = new.replace(u["raw"], u["fixed"])
            else: fallos.append(f"No se pudo aplicar en el Word la cita «{u['raw']}» (texto fragmentado); corríjala manualmente por «{u['fixed']}».")
        run_text_change(par, new)
    # 2) Referencias
    refs, pars = res["refs"], []
    for p in refs:
        par = paras[p["idx"]]; d = p["dec"]; pars.append(par)
        if d["action"] != "none" or d["pend"]: unwrap_hyperlinks(par)
        if d["action"] == "rebuild": rebuild_paragraph(par, d["new_text"])
        elif d["action"] == "edit": run_text_change(par, d["new_text"])
        if d["pend"]: add_marker(par, "; ".join(d["pend"]))
        formato_referencia(par, doble_espacio)
    # 3) Orden alfabético
    if pars:
        elems, claves = [x._p for x in pars], [norm(p["dec"]["final_plain"]) for p in refs]
        parent = elems[0].getparent()
        if all(e.getparent() is parent for e in elems):
            orden = sorted(range(len(elems)), key=lambda i: claves[i])
            if orden != list(range(len(elems))):
                slots = sorted(parent.index(e) for e in elems)
                for e in elems: parent.remove(e)
                for s, i in zip(slots, orden): parent.insert(s, elems[i])
        else: fallos.append("Las referencias están en distintos contenedores: no se pudieron reordenar automáticamente.")
    bio = io.BytesIO(); doc.save(bio)
    return bio.getvalue(), fallos
