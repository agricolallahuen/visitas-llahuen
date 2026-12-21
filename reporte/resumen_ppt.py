"""Resumen de visitas en PowerPoint para un rango de fechas (por ejemplo, las últimas dos semanas).

Sigue la metodología y el contenido del resumen semanal (resumen_semanal.py): puntos clave, zonas y
productores visitados, casos sin visita presencial, eventos y actividades, gráficos, reclamos,
problemas detectados, oportunidades para Ventas, agenda no realizada o pendiente y detalle por
productor con fotos (una general del predio y luego las de reclamo). Usa el diseño Llahuen del
reporte mensual (reporte_mensual.py).

Uso:  DESDE=2026-12-07 HASTA=2026-12-20 python reporte/resumen_ppt.py
      (sin DESDE/HASTA: las dos últimas semanas, de lunes a domingo, hasta hoy)
"""
import os
import sys
from collections import Counter, OrderedDict
from datetime import date, datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reporte_mensual as M  # noqa: E402
from reporte_mensual import (  # noqa: E402
    BLANCO, CREMA, CREMA_OSC, GRIS, GRIS_CLARO, MESES, MSO_ANCHOR, MSO_SHAPE, PP_ALIGN, ROJO, ROSA, TEXTO,
    TZ, VERDE, VERDE_CLARO, VERDE_MED, VERDE_OSC, AMARILLO, H, W, Deck, Inches, Pt, RGBColor, caption,
    corta, estado_visita, fd, fcorta, logo_bytes, logo_sitio, migrar, sitio_img, variedad_oport, qn)
from resumen_semanal import FOTO_GENERAL, FOTOS_PROBLEMA, destino_txt, rend_txt  # noqa: E402


def fotos_detalle(vs, n=6):
    """Fotos del detalle por productor: 1 general del predio, hasta 2 de reclamo o problemas,
    y luego apariencia de planta y de fruta (hasta 2 de cada una); se completa con las demás."""
    fs = [f for v in vs for f in v["fotos"] if f.get("id")]
    orden = lambda f: not f.get("desc")  # noqa: E731
    cat = lambda f: (f.get("cat") or "").lower()  # noqa: E731
    general = sorted([f for f in fs if f.get("cat") == FOTO_GENERAL], key=orden)[:1]
    reclamo = sorted([f for f in fs if f.get("cat") == "Reclamo" or f.get("cat") in FOTOS_PROBLEMA], key=orden)[:2]
    planta = sorted([f for f in fs if "apariencia" in cat(f) and "planta" in cat(f)], key=orden)[:2]
    fruta = sorted([f for f in fs if "fruta" in cat(f)], key=orden)[:2]
    sel, vistos = [], set()
    for f in general + reclamo + planta + fruta + sorted(fs, key=orden):
        if f["id"] not in vistos:
            sel.append(f)
            vistos.add(f["id"])
    return sel[:n]


def largo(d):
    return f"{d.day} de {MESES[d.month - 1]} de {d.year}"


def tabla(D, s, x, y, w, filas, anchos, size=9.5, alto_fila=0.3):
    """Tabla con encabezado verde, como en el resumen semanal."""
    t = s.shapes.add_table(len(filas), len(anchos), Inches(x), Inches(y), Inches(w),
                           Inches(alto_fila * len(filas))).table
    st = t._tbl.tblPr.find(qn("a:tableStyleId"))
    if st is not None:
        st.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"
    tot = sum(anchos)
    for j, a in enumerate(anchos):
        t.columns[j].width = Inches(w * a / tot)
    t.first_row = False
    t.horz_banding = False
    for i, fila in enumerate(filas):
        for j, txt in enumerate(fila):
            cel = t.cell(i, j)
            cel.fill.solid()
            cel.fill.fore_color.rgb = VERDE if i == 0 else (BLANCO if i % 2 else GRIS_CLARO)
            cel.margin_left = cel.margin_right = Inches(0.07)
            cel.margin_top = cel.margin_bottom = Inches(0.04)
            cel.vertical_anchor = MSO_ANCHOR.TOP
            tf = cel.text_frame
            tf.word_wrap = True
            r = tf.paragraphs[0].add_run()
            r.text = str(txt if txt not in (None, "") else "—")
            r.font.size, r.font.name = Pt(size), M.FONT
            r.font.bold = i == 0
            r.font.color.rgb = BLANCO if i == 0 else TEXTO
    return t


def paginar(D, titulo, sub, cab, filas, anchos, por_hoja, size=9.5, largo_celda=None):
    """Una o más diapositivas con la misma tabla, de a `por_hoja` filas."""
    if largo_celda:
        filas = [[corta(c, largo_celda[j]) if largo_celda[j] else c for j, c in enumerate(f)] for f in filas]
    for k in range(0, max(len(filas), 1), por_hoja):
        s = D.slide()
        parte = f" ({k // por_hoja + 1}/{(len(filas) - 1) // por_hoja + 1})" if len(filas) > por_hoja else ""
        D.marco(s, titulo + parte, sub)
        tabla(D, s, 0.6, 1.6, 12.1, [cab] + filas[k:k + por_hoja], anchos, size)


def construir(desde, hasta, hoy):
    docs = [migrar(d) for d in M.cargar_docs() if not d.get("ejemplo")]
    en = lambda v: desde.isoformat() <= str(v.get("fecha", ""))[:10] <= hasta.isoformat()  # noqa: E731
    eventos = sorted([v for v in docs if v.get("ev") and not v.get("prog") and en(v)],
                     key=lambda v: (v.get("fecha", ""), v.get("nombre", "")))
    sem = sorted([v for v in docs if not v.get("prog") and not v.get("ev") and en(v)],
                 key=lambda v: (v.get("fecha", ""), v.get("cliente", "")))
    ag = [a for a in docs if a.get("prog") and en(a)]
    pres = [v for v in sem if not v.get("caso")]
    casos = [v for v in sem if v.get("caso")]
    productores = OrderedDict()
    for v in pres:
        productores.setdefault((v.get("cliente") or "Sin nombre").strip(), []).append(v)
    regiones = Counter(v.get("region") or "Sin región" for v in pres)
    reclamos = [(v, d) for v in sem for d in v["destacados"] if d.get("tipo") == "Reclamo"]
    oport = [(v, d) for v in sem for d in v["destacados"] if d.get("tipo") == "Oportunidad"]
    riesgos = [(v, d) for v in sem for d in v["destacados"] if d.get("tipo") == "Riesgo"]
    rango = f"Del {largo(desde)} al {largo(hasta)}"

    # fotos: detalle por productor (general + reclamo) y eventos
    fotos_sel = {n: fotos_detalle(vs) for n, vs in productores.items()}
    ev_fotos = {e["id"]: sorted([f for f in e["fotos"] if f.get("id")], key=lambda f: not f.get("desc"))[:3]
                for e in eventos}
    ids = {f["id"] for fs in list(fotos_sel.values()) + list(ev_fotos.values()) for f in fs}

    logo = logo_sitio() or logo_bytes()
    img_campo, img_plantas, img_atardecer = sitio_img("campo"), sitio_img("plantas"), sitio_img("atardecer")
    D = Deck(logo)
    D.fotos = M.cargar_fotos(ids)
    ROSA_TXT = RGBColor(0xFF, 0xC9, 0xCC)

    # 1. portada
    s = D.slide(VERDE)
    D.foto_fondo(s, img_campo, 0.70)
    if logo:
        D.rect(s, 0.6, 0.6, 2.6, 1.75, CREMA, MSO_SHAPE.ROUNDED_RECTANGLE, 0.08)
        D.imagen(s, logo, 0.78, 0.72, h=1.5)
    D.racimo(s, 9.4, 0.55, 0.78, fondo_claro=False)
    D.etiqueta(s, 0.6, 3.0, 9, "Resumen de visitas · últimas dos semanas", ROSA_TXT, 12)
    D.texto(s, 0.6, 3.4, 8.6, 1.9, "Visitas a productores", 44, BLANCO, True)
    D.texto(s, 0.6, 4.45, 8.6, 0.5, "Postventa y atención a clientes estratégicos", 20, VERDE_MED)
    D.texto(s, 0.6, 6.4, 8.6, 0.7, [rango, f"Generado el {fd(hoy.isoformat())} desde la app Visitas Llahuen"], 12, VERDE_MED)

    # 2. cifras + puntos clave
    s = D.slide(CREMA)
    D.marco(s, "Las dos semanas en cifras", rango)
    kpis = [(len(pres), "visitas", VERDE), (len(productores), "productores", VERDE), (len(regiones), "regiones", VERDE),
            (len(reclamos), "reclamos", ROJO), (len(oport), "oportunidades", ROJO), (len(eventos), "eventos", ROJO)]
    for i, (n, et, col) in enumerate(kpis):
        f, c = divmod(i, 3)
        x, y = 0.6 + c * 2.0, 1.75 + f * 1.75
        D.texto(s, x, y, 1.9, 0.95, str(n), 54, col, True)
        D.etiqueta(s, x + 0.03, y + 0.98, 1.95, et, GRIS, 10)
    claves = []
    if reclamos:
        ab = [x for x in reclamos if x[1].get("estado") != "Resuelto"]
        claves.append(f"{len(reclamos)} reclamo(s) registrados; {len(ab)} siguen abiertos o en gestión.")
    crit = sorted({v.get("cliente") for v in pres if estado_visita(v) in ("Crítico", "Regular")})
    if crit:
        claves.append("Plantaciones en estado Regular o Crítico: " + ", ".join(crit) + ".")
    fito = [v for v in pres if v.get("fito") == "Problema"]
    if fito:
        claves.append(f"{len(fito)} visita(s) con problema fitosanitario detectado.")
    if oport:
        claves.append(f"{len(oport)} oportunidad(es) comercial(es) para derivar a Ventas.")
    if casos:
        claves.append(f"{len(casos)} caso(s) registrados sin visita presencial (no se cuentan como visitas).")
    if eventos:
        claves.append(f"{len(eventos)} evento(s) o actividad(es): " +
                      ", ".join(f"{e.get('nombre') or 'Sin nombre'} ({e.get('tipoEvento') or 'Evento'})" for e in eventos) + ".")
    if regiones:
        r0 = regiones.most_common(1)[0]
        claves.append(f"Región con más visitas: {r0[0]} ({r0[1]}).")
    if not sem and not eventos:
        claves = ["No hay visitas registradas en la app para estas dos semanas."]
    D.rect(s, 6.75, 1.55, 6.0, 5.1, BLANCO, MSO_SHAPE.ROUNDED_RECTANGLE, 0.04)
    D.etiqueta(s, 7.0, 1.75, 5.5, "Puntos clave", VERDE, 11)
    D.texto(s, 7.0, 2.2, 5.5, 4.3, [[("•  ", ROJO, True), (corta(c, 230), TEXTO, False)] for c in claves],
            12 if len(claves) <= 5 else 11, espacio=7)

    # 3. zonas y productores visitados
    if pres:
        filas = [[fd(v.get("fecha")), v.get("cliente", ""), " / ".join(x for x in [v.get("region"), v.get("comuna")] if x),
                  v.get("tipo", ""), ", ".join(v["variedades"]) or "—", estado_visita(v) or "—"] for v in pres]
        paginar(D, "Zonas y productores visitados", rango,
                ["Fecha", "Productor", "Región / comuna", "Tipo", "Variedades", "Estado"],
                filas, [1.5, 3.0, 2.8, 1.8, 3.0, 1.2], 12, 10, [0, 45, 40, 25, 60, 0])
    if casos:
        filas = [[fd(v.get("fecha")), v.get("cliente", ""), v.get("medio") or "—",
                  "; ".join(f"{d.get('tipo')}: {d.get('texto') or ''}" for d in v["destacados"]) or "—"] for v in casos]
        paginar(D, "Casos sin visita presencial", "Reclamos, riesgos u oportunidades registrados en la app sin ir al predio",
                ["Fecha", "Productor", "Medio", "Registro"], filas, [1.5, 3.0, 1.8, 7.0], 9, 10, [0, 45, 25, 260])

    # 4. eventos y actividades (2 por diapositiva, con fotos al lado)
    for k in range(0, len(eventos), 2):
        s = D.slide()
        D.marco(s, "Eventos y actividades", "No son visitas a productor")
        for i, e in enumerate(eventos[k:k + 2]):
            y0 = 1.55 + i * 2.6
            D.rect(s, 0.6, y0, 12.1, 2.45, GRIS_CLARO, MSO_SHAPE.ROUNDED_RECTANGLE, 0.05)
            D.texto(s, 0.85, y0 + 0.18, 5.6, 0.4, corta(e.get("nombre") or "Evento", 55), 15, TEXTO, True)
            lugar = " / ".join(z for z in [e.get("lugar"), e.get("region")] if z) or "Lugar no indicado"
            extra = f" · {e.get('asistentes')} asistentes" if e.get("asistentes") else ""
            D.texto(s, 0.85, y0 + 0.58, 5.6, 0.3, f"{fd(e.get('fecha'))} · {e.get('tipoEvento') or 'Evento'} · {corta(lugar, 40)}{extra}", 10, GRIS)
            txt = [[(et + ": ", VERDE, True), (corta(val, 260), TEXTO, False)] for et, val in
                   [("Comentarios", e.get("notas")), ("Destacados", e.get("puntos")), ("Oportunidades", e.get("oportunidades"))] if val]
            D.texto(s, 0.85, y0 + 0.95, 5.6, 1.4, txt or "Sin comentarios.", 10, TEXTO, espacio=3)
            fs = ev_fotos.get(e["id"], [])
            for j, f in enumerate(fs):
                x = 6.7 + j * 1.98
                D.foto_redonda(s, f["id"], x, y0 + 0.18, 1.85, 1.6)
                D.texto(s, x, y0 + 1.83, 1.85, 0.55, corta(f.get("desc") or "", 50), 8.5, GRIS)
            if not fs:
                D.texto(s, 6.7, y0 + 1.0, 5.8, 0.3, "Sin fotos registradas", 11, GRIS, align=PP_ALIGN.CENTER)

    # 5. gráficos: visitas por región y por semana
    if pres:
        s = D.slide(CREMA)
        D.marco(s, "Gráficos", "Visitas por región y por semana")
        reg = regiones.most_common()
        D.etiqueta(s, 0.6, 1.6, 6, "Visitas por región", VERDE, 11)
        D.barras(s, 0.6, 1.95, 6.2, min(4.6, 0.55 * len(reg) + 0.9), [r for r, _ in reg], [n for _, n in reg], VERDE)
        sem_c = OrderedDict()
        d = desde - timedelta(days=desde.weekday())
        while d <= hasta:
            fin = d + timedelta(days=6)
            sem_c[f"{fcorta(d.isoformat())} – {fcorta(fin.isoformat())}"] = sum(
                1 for v in pres if d.isoformat() <= str(v.get("fecha"))[:10] <= fin.isoformat())
            d += timedelta(days=7)
        D.etiqueta(s, 7.2, 1.6, 5.5, "Visitas por semana", VERDE, 11)
        D.barras(s, 7.2, 1.95, 5.5, 0.9 * len(sem_c) + 0.8, list(sem_c), list(sem_c.values()), ROJO)
        est = Counter(estado_visita(v) for v in pres if estado_visita(v))
        if est:
            D.etiqueta(s, 7.2, 4.35, 5.5, "Estado general de las plantaciones", VERDE, 11)
            D.texto(s, 7.2, 4.75, 5.5, 1.5, [[(f"{k}: ", M.EST_COL[k], True), (str(est[k]) + " visita(s)", TEXTO, False)]
                                             for k in M.ESTADOS if est.get(k)], 13, espacio=4)

    # 6. reclamos
    filas = []
    for v, d in reclamos:
        repo = f"{d.get('repoCant') or 0} pl. {d.get('repoVar') or ''}".strip() if d.get("repo") else "—"
        filas.append([v.get("cliente", ""), d.get("categoria", ""), d.get("texto", ""), repo, d.get("estado", "")])
    if filas:
        paginar(D, "Reclamos", rango, ["Productor", "Categoría", "Detalle", "Reposición", "Estado"],
                filas, [2.8, 2.0, 6.0, 2.0, 1.6], 8, 10, [45, 30, 300, 40, 20])
    else:
        s = D.slide()
        D.marco(s, "Reclamos", rango)
        D.texto(s, 0.6, 3.3, 12.1, 0.5, "Sin reclamos registrados en estas dos semanas.", 18, GRIS, align=PP_ALIGN.CENTER)

    # 7. problemas detectados en plantaciones
    probs = []
    for v in sem:
        items = []
        if v.get("fito") in ("Problema", "Observación"):
            items.append(f"Fitosanitario ({v['fito']}): {v.get('fitoDetalle') or 'sin detalle'}")
        for n, e in v["evalVar"].items():
            for k, l in (e.get("lotes") or {}).items():
                if l.get("fito") in ("Problema", "Observación") or l.get("estado") in ("Regular", "Crítico"):
                    t = ", ".join(x for x in [l.get("estado"), l.get("fito"), l.get("fitoD")] if x)
                    items.append(f"{n}{'' if k == '0' else ' (' + k + ')'}: {t}")
        items += [f"Riesgo: {d.get('texto')}" for vv, d in riesgos if vv is v]
        if items:
            probs.append([f"{v.get('cliente', '')} · {v.get('region') or ''}", " · ".join(items)])
    if probs:
        paginar(D, "Problemas detectados en plantaciones", rango, ["Productor", "Problema / observación"],
                probs, [3.2, 9.0], 8, 10, [60, 420])

    # 8. oportunidades para Ventas
    if oport:
        filas = [[v.get("cliente", ""), variedad_oport(v, d), d.get("sub", ""), d.get("texto", ""), d.get("estado", "")]
                 for v, d in oport]
        paginar(D, "Oportunidades para Ventas", rango, ["Productor", "Variedad", "Tipo", "Detalle", "Estado"],
                filas, [2.8, 2.0, 2.2, 5.6, 1.6], 8, 10, [45, 35, 35, 260, 20])

    # 9. agenda: no realizadas o pendientes
    pend = sorted([a for a in ag if a.get("estado") == "no_realizada"
                   or (a.get("estado") == "pendiente" and str(a.get("fecha", ""))[:10] <= hoy.isoformat())],
                  key=lambda a: a.get("fecha", ""))
    if pend:
        filas = []
        for a in pend:
            if a.get("estado") == "no_realizada":
                sit = f"No realizada: {a.get('motivoNo') or ''} {a.get('detalleNo') or ''}".strip()
                if a.get("reprogFecha"):
                    sit += f". Reprogramada al {fd(a['reprogFecha'])}"
            else:
                sit = "Pendiente (sin marcar)"
            filas.append([fd(a.get("fecha")), a.get("cliente", ""), a.get("motivo", ""), sit])
        paginar(D, "Agenda: no realizadas o pendientes", rango, ["Fecha", "Cliente / actividad", "Motivo", "Situación"],
                filas, [1.5, 3.2, 2.8, 4.8], 10, 10, [0, 50, 40, 150])

    # 10. detalle por productor (una diapositiva por productor)
    for nombre, vs in productores.items():
        s = D.slide()
        D.marco(s, corta(nombre, 44), " · ".join(x for x in [vs[-1].get("comuna"), vs[-1].get("region")] if x),
                titulo_extra=" · detalle")
        D.pastilla(s, 11.65, 0.55, estado_visita(vs[-1]))
        pars = []
        for v in vs:
            pars.append([(f"{fd(v.get('fecha'))} · {v.get('tipo') or 'Visita'}", VERDE, True),
                         ((" · Predio " + v["predio"]) if v.get("predio") else "", GRIS, False)])
            if v["variedades"]:
                det = []
                for n in v["variedades"]:
                    e = v["evalVar"].get(n) or {}
                    lot = (e.get("lotes") or {}).values()
                    fp = sorted({l.get("fplant") for l in lot if l.get("fplant")})
                    fc = sorted({l.get("cosecha") for l in lot if l.get("cosecha")})
                    det.append(n + (f" ({e['estado']})" if e.get("estado") else "")
                               + (f", plant. {', '.join(fcorta(x) for x in fp)}" if fp else "")
                               + (f", cosecha {', '.join(fcorta(x) for x in fc)}" if fc else "")
                               + (f", rend. {rend_txt(e)}" if rend_txt(e) else ""))
                pars.append([("Variedades: ", TEXTO, True), (corta("; ".join(det), 450), TEXTO, False)])
            if destino_txt(v):
                pars.append([("Destino: ", TEXTO, True), (destino_txt(v), TEXTO, False)])
            if estado_visita(v):
                pars.append([("Estado general: ", TEXTO, True), (estado_visita(v) + (f" · Etapa: {v['etapa']}" if v.get("etapa") else ""), TEXTO, False)])
            pars.append([("Manejo agronómico: ", TEXTO, True),
                         (corta(v["manejo"], 500) if str(v.get("manejo") or "").strip() else "Sin registro", TEXTO, False)])
            for d in v["destacados"]:
                pars.append([(f"{d.get('tipo')}: ", ROJO, True), (corta(d.get("texto"), 480), TEXTO, False)])
            if v.get("notas"):
                pars.append([("Notas: ", TEXTO, True), (corta(v["notas"], 650), TEXTO, False)])
            if v.get("recomendaciones"):
                pars.append([("Recomendaciones: ", TEXTO, True), (corta(v["recomendaciones"], 400), TEXTO, False)])
            if v.get("proxima"):
                pars.append([("Próxima visita: ", TEXTO, True), (fd(v["proxima"]), TEXTO, False)])
        nlin = sum(1 + len("".join(t for t, _, _ in p)) // 76 for p in pars) * (1.0 if len(vs) == 1 else 1.05)
        D.rect(s, 0.6, 1.55, 6.0, 5.15, GRIS_CLARO, MSO_SHAPE.ROUNDED_RECTANGLE, 0.03)
        D.texto(s, 0.82, 1.72, 5.56, 4.85, pars, 12.5 if nlin <= 17 else (11.5 if nlin <= 21 else (10.5 if nlin <= 26 else (9.5 if nlin <= 31 else 8.5))), espacio=4)
        fs = fotos_sel[nombre]
        if fs:
            for i, f in enumerate(fs[:6]):
                r, c = divmod(i, 3)
                x, y = 6.85 + c * 1.98, 1.55 + r * 2.6
                D.foto_redonda(s, f["id"], x, y, 1.86, 1.95)
                cap = " · ".join(z for z in [f.get("cat"), f.get("variedad")] if z)
                D.texto(s, x, y + 2.0, 1.86, 0.58, [[(corta(cap, 40), TEXTO, True)]] + ([[(corta(f["desc"], 45), GRIS, False)]] if f.get("desc") else []), 8.5)
        else:
            D.texto(s, 6.85, 3.8, 5.85, 0.4, "Sin fotos registradas en la app", 13, GRIS, align=PP_ALIGN.CENTER)

    # cierre
    s = D.slide(VERDE)
    D.foto_fondo(s, img_atardecer or img_campo, 0.72)
    D.racimo(s, 8.6, 1.0, 1.0, fondo_claro=False)
    D.texto(s, 0.6, 2.2, 8.0, 1.3, "¡Muchas gracias!", 60, BLANCO, True)
    D.texto(s, 0.6, 3.55, 7.6, 1.0, [[("Seguimos acompañando a nuestros productores ", VERDE_MED, False),
                                      ("en cada temporada.", ROSA_TXT, True)]], 20)
    if logo:
        D.rect(s, 0.6, 5.3, 2.3, 1.6, CREMA, MSO_SHAPE.ROUNDED_RECTANGLE, 0.08)
        D.imagen(s, logo, 0.78, 5.42, h=1.36)
    D.etiqueta(s, 3.2, 5.95, 6, "Postventa y atención a clientes estratégicos", VERDE_MED, 11)
    D.texto(s, 3.2, 6.3, 6, 0.3, "www.llahuen.com", 12, BLANCO)

    nombre = f"Resumen_visitas_Llahuen_{desde.isoformat()}_al_{hasta.isoformat()}.pptx"
    D.p.save(nombre)
    M.achicar_pptx(nombre)
    return nombre, D.n


if __name__ == "__main__":
    hoy = date.fromisoformat(os.environ["HOY"]) if os.environ.get("HOY") else datetime.now(TZ).date()
    hasta = date.fromisoformat(os.environ["HASTA"]) if os.environ.get("HASTA") else hoy
    desde = date.fromisoformat(os.environ["DESDE"]) if os.environ.get("DESDE") else \
        hasta - timedelta(days=hasta.weekday()) - timedelta(days=7)
    archivo, n = construir(desde, hasta, hoy)
    print(f"Presentación generada: {archivo} ({n} diapositivas)")
