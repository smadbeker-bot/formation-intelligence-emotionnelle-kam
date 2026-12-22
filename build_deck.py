#!/usr/bin/env python3
"""Génère la présentation PowerPoint de la formation IA émotionnelle pour les KAM pharma."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn, nsdecls
from lxml import etree

INK = RGBColor(0x1A, 0x1A, 0x1D)
SOFT = RGBColor(0x5C, 0x5C, 0x66)
ACCENT = RGBColor(0x5E, 0x77, 0x4E)
PAPER = RGBColor(0xFF, 0xFF, 0xFF)
TINT = RGBColor(0xE5, 0xE9, 0xE3)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT = "Calibri"

SW, SH = Inches(13.333), Inches(7.5)

prs = Presentation()
prs.slide_width = SW
prs.slide_height = SH
BLANK = prs.slide_layouts[6]

FOOTER = "Intelligence émotionnelle · KAM pharmaceutique"


def set_transition(slide, kind="fade", spd="med"):
    """Ajoute une transition PowerPoint à la diapositive."""
    sld = slide._element
    for el in sld.findall(qn("p:transition")):
        sld.remove(el)
    trans = etree.SubElement(sld, qn("p:transition"))
    trans.set("spd", spd)
    etree.SubElement(trans, qn("p:" + kind))
    clr = sld.find(qn("p:clrMapOvr"))
    if clr is not None:
        clr.addnext(trans)


def set_click_fades(slide, shape_ids, dur=500):
    """Ajoute une animation d'entrée (fondu au clic) pour chaque forme."""
    sld = slide._element
    for el in sld.findall(qn("p:timing")):
        sld.remove(el)
    if not shape_ids:
        return
    nid = 3
    clicks = []
    for sid in shape_ids:
        a, b, c, d, e = nid, nid + 1, nid + 2, nid + 3, nid + 4
        nid += 5
        clicks.append(f"""
        <p:par>
          <p:cTn id="{a}" fill="hold">
            <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
            <p:childTnLst>
              <p:par>
                <p:cTn id="{b}" fill="hold">
                  <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="{c}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
                        <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                        <p:childTnLst>
                          <p:set>
                            <p:cBhvr>
                              <p:cTn id="{d}" dur="1" fill="hold">
                                <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                              </p:cTn>
                              <p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl>
                              <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                            </p:cBhvr>
                            <p:to><p:strVal val="visible"/></p:to>
                          </p:set>
                          <p:animEffect transition="in" filter="fade">
                            <p:cBhvr>
                              <p:cTn id="{e}" dur="{dur}"/>
                              <p:tgtEl><p:spTgt spid="{sid}"/></p:tgtEl>
                            </p:cBhvr>
                          </p:animEffect>
                        </p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
              </p:par>
            </p:childTnLst>
          </p:cTn>
        </p:par>""")
    xml = f"""<p:timing {nsdecls("p")}>
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst>{''.join(clicks)}</p:childTnLst>
                </p:cTn>
                <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
                <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
              </p:seq>
            </p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
    </p:timing>"""
    sld.append(parse_xml(xml))


def txbox(slide, x, y, w, h, text, size=18, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    lines = text.split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        run = p.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
        run.font.name = FONT
    return tb


def rect(slide, x, y, w, h, fill, line=None):
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
    shp.shadow.inherit = False
    return shp


def footer(slide, page):
    rect(slide, Inches(0), SH - Inches(0.45), SW, Inches(0.45), TINT)
    txbox(slide, Inches(0.6), SH - Inches(0.37), Inches(8), Inches(0.3), FOOTER, size=10, color=SOFT)
    txbox(slide, SW - Inches(1.4), SH - Inches(0.37), Inches(0.8), Inches(0.3), str(page), size=10, color=SOFT, align=PP_ALIGN.RIGHT)


def title_slide(title, subtitle, page):
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, SW, SH, TINT)
    rect(s, 0, 0, Inches(0.35), SH, ACCENT)
    txbox(s, Inches(1.0), Inches(1.6), Inches(10.8), Inches(2.2), title, size=40, color=INK, bold=True, anchor=MSO_ANCHOR.BOTTOM)
    rect(s, Inches(1.0), Inches(4.15), Inches(1.6), Inches(0.07), ACCENT)
    txbox(s, Inches(1.0), Inches(4.45), Inches(10.5), Inches(1.0), subtitle, size=18, color=SOFT)
    txbox(s, SW - Inches(1.6), SH - Inches(0.6), Inches(1.0), Inches(0.3), str(page), size=10, color=SOFT, align=PP_ALIGN.RIGHT)
    set_transition(s, "fade")
    return s


def section_slide(title, subtitle, page):
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, SW, SH, ACCENT)
    rect(s, Inches(0.9), Inches(2.9), Inches(1.2), Inches(0.08), WHITE)
    txbox(s, Inches(0.9), Inches(1.7), Inches(11.5), Inches(1.1), title, size=38, color=WHITE, bold=True, anchor=MSO_ANCHOR.BOTTOM)
    txbox(s, Inches(0.9), Inches(3.25), Inches(11.0), Inches(0.9), subtitle, size=18, color=TINT)
    txbox(s, SW - Inches(1.6), SH - Inches(0.6), Inches(1.0), Inches(0.3), str(page), size=10, color=TINT, align=PP_ALIGN.RIGHT)
    set_transition(s, "push")
    return s


def content_slide(title, page):
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, SW, SH, PAPER)
    txbox(s, Inches(0.7), Inches(0.45), Inches(12.0), Inches(0.8), title, size=30, color=INK, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    rect(s, Inches(0.7), Inches(1.32), Inches(1.1), Inches(0.06), ACCENT)
    footer(s, page)
    set_transition(s, "fade")
    return s


def add_bullets(slide, items, x=Inches(0.75), y=Inches(1.75), w=Inches(11.8), h=Inches(4.9), size=17):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    first = True
    for it in items:
        # it = (kind, text) with kind in bullet/number/plain/bold
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(10)
        p.line_spacing = 1.05
        kind, text = it
        if kind == "number":
            run = p.add_run(); run.text = text
            run.font.size = Pt(size); run.font.color.rgb = INK; run.font.name = FONT
        elif kind in ("bullet", "bold", "plain"):
            if kind == "bullet":
                run = p.add_run(); run.text = "•  "
                run.font.size = Pt(size); run.font.color.rgb = ACCENT; run.font.bold = True; run.font.name = FONT
            run = p.add_run(); run.text = text
            run.font.size = Pt(size); run.font.color.rgb = INK; run.font.name = FONT
            run.font.bold = (kind == "bold")
        elif kind == "note":
            run = p.add_run(); run.text = text
            run.font.size = Pt(size - 3); run.font.color.rgb = SOFT; run.font.name = FONT
            run.font.italic = True
    return tb


def add_table(slide, rows, col_widths=None, x=Inches(0.75), y=Inches(1.7), w=Inches(11.8), row_h=Inches(0.62), size=15):
    nrows, ncols = len(rows), len(rows[0])
    gf = slide.shapes.add_table(nrows, ncols, x, y, w, row_h * nrows)
    table = gf.table
    # remove default style banding look by setting fills manually
    if col_widths:
        total = sum(col_widths)
        for i, cw in enumerate(col_widths):
            table.columns[i].width = Emu(int(w * cw / total))
    for r in range(nrows):
        table.rows[r].height = row_h
        for c in range(ncols):
            cell = table.cell(r, c)
            cell.margin_left = Inches(0.14)
            cell.margin_right = Inches(0.1)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = ACCENT
            else:
                cell.fill.fore_color.rgb = TINT if r % 2 == 0 else PAPER
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = rows[r][c]
            run.font.size = Pt(size)
            run.font.name = FONT
            run.font.bold = (r == 0)
            run.font.color.rgb = WHITE if r == 0 else INK
    return gf


def two_columns(slide, left_title, left_items, right_title, right_items, page):
    footer(slide, page)
    colw = Inches(5.7)
    boxes = []
    for idx, (ct, items) in enumerate(((left_title, left_items), (right_title, right_items))):
        cx = Inches(0.7) + idx * Inches(6.25)
        rect(slide, cx, Inches(1.7), colw, Inches(0.55), TINT)
        txbox(slide, cx + Inches(0.15), Inches(1.76), colw - Inches(0.3), Inches(0.43), ct, size=17, color=ACCENT, bold=True, anchor=MSO_ANCHOR.MIDDLE)
        boxes.append(add_bullets(slide, items, x=cx + Inches(0.1), y=Inches(2.45), w=colw - Inches(0.2), h=Inches(4.2), size=14))
    return boxes


# ----------------------------------------------------------------------------
page = 1

# 1. Couverture
title_slide(
    "Intelligence émotionnelle pour les KAM du secteur pharmaceutique",
    "Formation 2 jours · Plan détaillé · 14 h en présentiel + 2 suivis à distance",
    page,
)
page += 1

# 2. Section cadre
section_slide("Cadre et objectifs", "Public, format et compétences cibles", page); page += 1

# 3. Cadre général
s = content_slide("Cadre général", page); page += 1
tb = add_bullets(s, [
    ("bullet", "Public : KAM et responsables grands comptes du secteur pharmaceutique"),
    ("bullet", "Effectif : 8 à 12 participants"),
    ("bullet", "Durée : 2 jours (14 h) + 2 séances de suivi de 1 h 30 (à 3 et 8 semaines)"),
    ("bullet", "Rythme : 30 % d'apports, 70 % de pratique"),
    ("bullet", "Animateur : formateur en compétences relationnelles + co-animateur du secteur"),
    ("bullet", "Prérequis : aucun, remplir l'auto-évaluation avant le jour 1"),
])
set_click_fades(s, [tb.shape_id])

# 4. Objectifs
s = content_slide("Objectifs pédagogiques", page); page += 1
tb = add_bullets(s, [
    ("note", "À la fin de la formation, le participant saura :"),
    ("number", "1.  Nommer ses émotions et ses déclencheurs de stress (refus, comité, objectifs, réglementation)"),
    ("number", "2.  Appliquer 2 techniques de régulation : respiration, recadrage, pause"),
    ("number", "3.  Décoder les signaux émotionnels d'un interlocuteur ou d'un comité d'achat"),
    ("number", "4.  Gérer un client mécontent, méfiant ou pressé, sans perdre le lien ni l'éthique"),
    ("number", "5.  Dire non à une demande non conforme tout en gardant la relation"),
    ("number", "6.  Construire un plan personnel de progression sur 8 semaines"),
])
set_click_fades(s, [tb.shape_id])

# 5. Section jour 1
section_slide("Jour 1 — Connaissance de soi et régulation", "Comprendre ses émotions, retrouver son calme", page); page += 1

# 6. Jour 1 matin
s = content_slide("Jour 1 — Matin", page); page += 1
gf = add_table(s, [
    ["Horaire", "Séquence"],
    ["09:00", "Accueil, cadre, tour de table"],
    ["09:30", "Brise-glace : ma dernière émotion client"],
    ["10:15", "Module 1 : comprendre l'intelligence émotionnelle"],
    ["11:30", "Module 2 : mes déclencheurs de stress"],
    ["12:30", "Déjeuner"],
], col_widths=[1.2, 6.0], row_h=Inches(0.68), size=16)
set_click_fades(s, [gf.shape_id])

# 7. Jour 1 après-midi
s = content_slide("Jour 1 — Après-midi", page); page += 1
gf = add_table(s, [
    ["Horaire", "Séquence"],
    ["13:30", "Module 3 : réguler ses émotions (respiration 4-7-8, recadrage, pause, ancrage)"],
    ["15:15", "Mise en situation 1 : le médecin qui refuse la visite (filmé)"],
    ["16:30", "Débriefing collectif"],
    ["16:45", "Bilan du jour 1 et engagement du soir"],
], col_widths=[1.2, 6.0], row_h=Inches(0.78), size=16)
set_click_fades(s, [gf.shape_id])

# 8. Section jour 2
section_slide("Jour 2 — Empathie, relation et négociation", "Comprendre l'autre, gérer le non, garder l'éthique", page); page += 1

# 9. Jour 2 matin
s = content_slide("Jour 2 — Matin", page); page += 1
gf = add_table(s, [
    ["Horaire", "Séquence"],
    ["09:00", "Retour d'expérience de la veille"],
    ["09:15", "Module 4 : empathie et écoute active (reformulation, questions ouvertes, non-verbal)"],
    ["10:45", "Mise en situation 2 : le comité d'achat hospitalier"],
    ["12:15", "Déjeuner"],
], col_widths=[1.2, 6.0], row_h=Inches(0.78), size=16)
set_click_fades(s, [gf.shape_id])

# 10. Jour 2 après-midi
s = content_slide("Jour 2 — Après-midi", page); page += 1
gf = add_table(s, [
    ["Horaire", "Séquence"],
    ["13:15", "Module 5 : négocier avec émotion, dire non avec éthique"],
    ["14:15", "Mise en situation 3 : pression commerciale et éthique"],
    ["15:30", "Plan personnel sur 8 semaines"],
    ["16:15", "Évaluation à chaud et clôture"],
], col_widths=[1.2, 6.0], row_h=Inches(0.78), size=16)
set_click_fades(s, [gf.shape_id])

# 11. Section mises en situation
section_slide("Mises en situation et exercices", "70 % de pratique, jeux de rôle filmés et débriefings", page); page += 1

# 12. MS 1 et 2
s = content_slide("Mises en situation 1 et 2", page); page += 1
boxes = two_columns(
    s,
    "1 — Le médecin rebuté",
    [
        ("bullet", "Contexte : 3 minutes obtenues, médecin qui coupe la parole"),
        ("bullet", "Objectif : garder son calme, aller à l'essentiel"),
        ("bullet", "Résultat attendu : obtenir un prochain rendez-vous"),
        ("bullet", "Débriefing : émotions ressenties, technique utile"),
        ("bullet", "Format : trios (KAM, client, observateur)"),
    ],
    "2 — Le comité d'achat",
    [
        ("bullet", "Contexte : dispositif médical, prix, preuve clinique, logistique"),
        ("bullet", "Rôles : KAM, acheteur, médecin, pharmacien"),
        ("bullet", "Objectif : décoder les émotions, répondre à chacun, obtenir un délai"),
        ("bullet", "Débriefing : signaux non verbaux, ajustement du discours"),
        ("bullet", "Format : jeu de rôle filmé"),
    ],
    page,
)
set_click_fades(s, [b.shape_id for b in boxes])

# 13. MS 3 + exercices
s = content_slide("Mise en situation 3 et exercices", page); page += 1
boxes = two_columns(
    s,
    "3 — Le non éthique",
    [
        ("bullet", "Contexte : demande d'argument non validé ou de remise hors cadre"),
        ("bullet", "Objectif : dire non avec empathie, proposer une alternative conforme"),
        ("bullet", "Débriefing : effet de la peur de perdre le compte sur la décision"),
        ("bullet", "Format : jeu de rôle puis débat"),
    ],
    "Exercices d'échauffement",
    [
        ("bullet", "Écoute active : reformuler sans conseiller, en binômes"),
        ("bullet", "Régulation : respiration 4-7-8 avant chaque jeu de rôle"),
        ("bullet", "Ancrage : nommer l'émotion, puis choisir sa réponse"),
        ("bullet", "Retour filmé : observation par un tiers"),
    ],
    page,
)
set_click_fades(s, [b.shape_id for b in boxes])

# 14. Section évaluation
section_slide("Évaluation avant / après", "Auto-évaluation, questionnaire à chaud, indicateurs à 8 semaines", page); page += 1

# 15. Auto 1/2
s = content_slide("Auto-évaluation avant / après (1/2)", page); page += 1
tb = add_bullets(s, [
    ("note", "Chaque item est noté de 1 (pas du tout) à 5 (tout à fait), avant le jour 1, après le jour 2, puis à 8 semaines."),
    ("number", "1.  Je nomme mes émotions dans une situation difficile"),
    ("number", "2.  Je reconnais mes déclencheurs de stress au travail"),
    ("number", "3.  Je garde mon calme quand un client refuse ou contredit"),
    ("number", "4.  J'utilise une technique concrète pour me réguler avant une réunion"),
    ("number", "5.  Je repère les émotions de mon interlocuteur sans interpréter trop vite"),
], size=18)
set_click_fades(s, [tb.shape_id])

# 16. Auto 2/2
s = content_slide("Auto-évaluation avant / après (2/2)", page); page += 1
tb = add_bullets(s, [
    ("number", "6.  Je reformule et j'écoute avant de convaincre"),
    ("number", "7.  Je gère un client mécontent sans perdre le lien"),
    ("number", "8.  Je sais dire non à une demande non conforme avec empathie"),
    ("number", "9.  Je rebondis après un échec de négociation"),
    ("number", "10.  Je garde l'équilibre entre objectifs commerciaux et éthique"),
    ("note", "Bilan : comparaison des scores avant / après, puis entretien individuel de 20 minutes. Cible : +8 points sur 50."),
], size=18)
set_click_fades(s, [tb.shape_id])

# 17. Questionnaire / indicateurs
s = content_slide("Questionnaire à chaud et indicateurs à 8 semaines", page); page += 1
two_columns(
    s,
    "À chaud (fin du jour 2)",
    [
        ("bullet", "Note globale de la formation (1 à 5)"),
        ("bullet", "Utilité des mises en situation (1 à 5)"),
        ("bullet", "Clarté de l'animateur (1 à 5)"),
        ("bullet", "Ce que j'applique dès lundi"),
        ("bullet", "Ce qui manque"),
    ],
    "À 8 semaines (à distance)",
    [
        ("bullet", "Évaluation manager : 5 items observables (calme, écoute, refus, éthique, rebond)"),
        ("bullet", "Au moins 1 technique utilisée par semaine"),
        ("bullet", "Satisfaction client interne avant / après"),
        ("bullet", "Entretien individuel de 20 minutes"),
        ("bullet", "Ajustement du plan personnel"),
    ],
    page,
)

# 18. Matériel
s = content_slide("Matériel et engagement final", page); page += 1
tb = add_bullets(s, [
    ("bullet", "Salle modulable, caméra ou smartphone pour filmer les jeux de rôle (accord du groupe)"),
    ("bullet", "Fiches de situation, grilles d'observation, questionnaires imprimés"),
    ("bullet", "Plan personnel : 1 objectif, 1 situation cible, 1 technique, 1 indicateur"),
    ("bullet", "Suivi à 3 semaines et à 8 semaines"),
    ("bullet", "Cible : +8 points sur 50 à l'auto-évaluation"),
])
set_click_fades(s, [tb.shape_id])

# 19. Merci
title_slide("Merci", "Passons à l'action : votre plan personnel sur 8 semaines", page)

out = "formation-intelligence-emotionnelle-kam.pptx"
prs.save(out)
print("Saved", out, "slides:", len(prs.slides))
