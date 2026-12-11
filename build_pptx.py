#!/usr/bin/env python3
"""Génère la présentation PowerPoint sur La Marseillaise."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Emu, Inches, Pt

BLEU = RGBColor(0x00, 0x20, 0x60)
BLEU_FONCE = RGBColor(0x00, 0x14, 0x40)
ROUGE = RGBColor(0xC8, 0x10, 0x2E)
BLANC = RGBColor(0xFF, 0xFF, 0xFF)
GRIS = RGBColor(0x40, 0x40, 0x40)
GRIS_CLAIR = RGBColor(0xF2, 0xF4, 0xF8)

LARGEUR, HAUTEUR = Inches(13.333), Inches(7.5)
REFRAIN = "Refrain : Aux armes, citoyens !  Formez vos bataillons !  Marchons, marchons !  Qu'un sang impur abreuve nos sillons !"

prs = Presentation()
prs.slide_width = LARGEUR
prs.slide_height = HAUTEUR
VIDE = prs.slide_layouts[6]


def bandeau_tricolore(slide, y=Inches(0.0), h=Inches(0.18)):
    tiers = Emu(int(LARGEUR / 3))
    for i, couleur in enumerate((BLEU, BLANC, ROUGE)):
        forme = slide.shapes.add_shape(1, Emu(int(tiers) * i), y, tiers, h)
        forme.fill.solid()
        forme.fill.fore_color.rgb = couleur
        forme.line.fill.background()


def fond_uni(slide, couleur):
    forme = slide.shapes.add_shape(1, 0, 0, LARGEUR, HAUTEUR)
    forme.fill.solid()
    forme.fill.fore_color.rgb = couleur
    forme.line.fill.background()
    forme.shadow.inherit = False
    slide.shapes._spTree.remove(forme._element)
    slide.shapes._spTree.insert(2, forme._element)


def boite_texte(slide, x, y, w, h, texte, taille=18, couleur=GRIS, gras=False,
                italique=False, alignement=PP_ALIGN.LEFT, police="Calibri",
                interligne=1.0, ancrage=MSO_ANCHOR.TOP):
    boite = slide.shapes.add_textbox(x, y, w, h)
    boite.text_frame.word_wrap = True
    boite.text_frame.vertical_anchor = ancrage
    lignes = texte.split("\n")
    for i, ligne in enumerate(lignes):
        p = boite.text_frame.paragraphs[0] if i == 0 else boite.text_frame.add_paragraph()
        p.text = ligne
        p.alignment = alignement
        p.line_spacing = interligne
        p.space_after = Pt(4)
        for run in p.runs:
            run.font.size = Pt(taille)
            run.font.color.rgb = couleur
            run.font.bold = gras
            run.font.italic = italique
            run.font.name = police
    return boite


def image_ajustee(slide, chemin, x, y, w_max, h_max):
    """Insère l'image centrée dans la zone (x, y, w_max, h_max) sans déformation."""
    from PIL import Image
    with Image.open(chemin) as im:
        iw, ih = im.size
    ratio = iw / ih
    zone = w_max / h_max
    if ratio > zone:
        w = w_max
        h = Emu(int(w_max / ratio))
    else:
        h = h_max
        w = Emu(int(h_max * ratio))
    x2 = Emu(int(x + (w_max - w) / 2))
    y2 = Emu(int(y + (h_max - h) / 2))
    return slide.shapes.add_picture(chemin, x2, y2, w, h)


def cadre_image(slide, chemin, x, y, w, h, legende=None):
    fond = slide.shapes.add_shape(1, x, y, w, h)
    fond.fill.solid()
    fond.fill.fore_color.rgb = BLANC
    fond.line.color.rgb = RGBColor(0xD0, 0xD0, 0xD8)
    fond.line.width = Pt(1)
    fond.shadow.inherit = False
    image_ajustee(slide, chemin, Emu(int(x) + Inches(0.08), 0) if False else x + Emu(73152), y + Emu(73152),
                  w - Emu(146304), h - Emu(146304) - (Inches(0.35) if legende else 0))
    if legende:
        boite_texte(slide, x, y + h - Inches(0.38), w, Inches(0.32), legende,
                    taille=11, couleur=GRIS, italique=True, alignement=PP_ALIGN.CENTER)


def titre_diapo(slide, texte, sous_titre=None):
    bandeau_tricolore(slide)
    boite_texte(slide, Inches(0.6), Inches(0.35), Inches(12.1), Inches(0.9), texte,
                taille=32, couleur=BLEU_FONCE, gras=True, police="Georgia")
    if sous_titre:
        boite_texte(slide, Inches(0.6), Inches(1.05), Inches(12.1), Inches(0.5), sous_titre,
                    taille=16, couleur=ROUGE, italique=True)


def diapo_couplet(num, titre, texte, note=None):
    slide = prs.slides.add_slide(VIDE)
    fond_uni(slide, BLANC)
    bandeau_tricolore(slide)
    boite_texte(slide, Inches(0.6), Inches(0.35), Inches(12.1), Inches(0.8), titre,
                taille=30, couleur=BLEU_FONCE, gras=True, police="Georgia")
    if num == 1:
        boite_texte(slide, Inches(2.2), Inches(1.15), Inches(8.9), Inches(4.6), texte,
                    taille=22, couleur=GRIS, alignement=PP_ALIGN.CENTER, interligne=1.15,
                    ancrage=MSO_ANCHOR.MIDDLE)
    else:
        boite_texte(slide, Inches(2.2), Inches(1.1), Inches(8.9), Inches(4.8), texte,
                    taille=21, couleur=GRIS, alignement=PP_ALIGN.CENTER, interligne=1.15,
                    ancrage=MSO_ANCHOR.MIDDLE)
    bande = slide.shapes.add_shape(1, Inches(1.0), Inches(6.15), Inches(11.3), Inches(0.55))
    bande.fill.solid()
    bande.fill.fore_color.rgb = GRIS_CLAIR
    bande.line.color.rgb = RGBColor(0xD8, 0xDC, 0xE4)
    bande.shadow.inherit = False
    boite_texte(slide, Inches(1.1), Inches(6.18), Inches(11.1), Inches(0.5), REFRAIN,
                taille=14, couleur=BLEU, italique=True, alignement=PP_ALIGN.CENTER,
                ancrage=MSO_ANCHOR.MIDDLE)
    if note:
        boite_texte(slide, Inches(0.6), Inches(6.85), Inches(12.1), Inches(0.45), note,
                    taille=12, couleur=GRIS, italique=True, alignement=PP_ALIGN.CENTER)
    return slide


def puces(slide, x, y, w, h, lignes, taille=18, interligne=1.1):
    boite = slide.shapes.add_textbox(x, y, w, h)
    boite.text_frame.word_wrap = True
    for i, (gras_txt, reste) in enumerate(lignes):
        p = boite.text_frame.paragraphs[0] if i == 0 else boite.text_frame.add_paragraph()
        p.line_spacing = interligne
        p.space_after = Pt(8)
        if gras_txt:
            r1 = p.add_run()
            r1.text = gras_txt
            r1.font.bold = True
            r1.font.size = Pt(taille)
            r1.font.color.rgb = BLEU_FONCE
        r2 = p.add_run()
        r2.text = reste
        r2.font.size = Pt(taille)
        r2.font.color.rgb = GRIS
    return boite


A = "assets/"

# 1 — Titre
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLEU_FONCE)
bandeau_tricolore(s)
image_ajustee(s, A + "pils_tableau.jpg", Inches(8.1), Inches(1.1), Inches(4.7), Inches(5.3))
boite_texte(s, Inches(0.8), Inches(2.1), Inches(7.0), Inches(1.6), "La Marseillaise",
            taille=60, couleur=BLANC, gras=True, police="Georgia")
boite_texte(s, Inches(0.8), Inches(3.5), Inches(7.0), Inches(1.2),
            "Du « Chant de guerre pour l'armée du Rhin »\nà l'hymne national français",
            taille=22, couleur=RGBColor(0xF0, 0xE6, 0xC8), italique=True)
boite_texte(s, Inches(0.8), Inches(5.6), Inches(7.0), Inches(1.0),
            "Rouget de Lisle, Strasbourg, nuit du 25 au 26 avril 1792",
            taille=15, couleur=RGBColor(0xB8, 0xC4, 0xE0))
boite_texte(s, Inches(8.1), Inches(6.5), Inches(4.7), Inches(0.4),
            "Isidore Pils, Rouget de Lisle chantant La Marseillaise",
            taille=11, couleur=RGBColor(0xB8, 0xC4, 0xE0), italique=True, alignement=PP_ALIGN.CENTER)

# 2 — Sommaire
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "Sommaire")
puces(s, Inches(1.2), Inches(1.6), Inches(10.8), Inches(5.4), [
    ("La naissance du chant ", "— Strasbourg, avril 1792"),
    ("Rouget de Lisle ", "— l'auteur du chant de guerre pour l'armée du Rhin"),
    ("De Strasbourg à Paris ", "— pourquoi « La Marseillaise » ?"),
    ("Les 7 couplets ", "— texte de la version officielle (1792-1795)"),
    ("Chronologie ", "— du chant révolutionnaire à l'hymne national"),
    ("Les versions ", "— Berlioz (1830), Gainsbourg (1979), version officielle (1887)…"),
], taille=22, interligne=1.3)

# 3 — La naissance du chant
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "La naissance du chant", "Strasbourg, 25-26 avril 1792")
puces(s, Inches(0.7), Inches(1.7), Inches(6.6), Inches(5.3), [
    ("20 avril 1792 : ", "la France déclare la guerre à l'Autriche."),
    ("25 avril : ", "le maire de Strasbourg, le baron de Dietrich, reçoit des officiers de l'armée du Rhin, dont le capitaine du génie Rouget de Lisle."),
    ("Il lui demande ", "d'écrire un chant de guerre ; Rouget de Lisle compose dans la nuit, rue de la Mésange."),
    ("26 avril : ", "Dietrich déchiffre et chante l'œuvre chez lui, au clavecin sa femme Sybille."),
    ("29 avril : ", "première exécution publique, place d'Armes, lors d'une parade."),
    ("Titre initial : ", "« Chant de guerre pour l'armée du Rhin dédié au maréchal Luckner »."),
], taille=17)
cadre_image(s, A + "rouget_strasbourg.jpg", Inches(7.7), Inches(1.7), Inches(5.0), Inches(4.6),
            "La maison du 81 Grand'rue à Strasbourg où le chant fut composé")
boite_texte(s, Inches(0.6), Inches(7.0), Inches(12.1), Inches(0.4),
            "Source : Wikipédia, « La Marseillaise » — section Création",
            taille=11, couleur=GRIS_CLAIR, italique=True)

# 4 — Rouget de Lisle
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "Claude Joseph Rouget de Lisle (1760-1836)", "Le créateur des paroles et de la musique")
cadre_image(s, A + "rouget_portrait.jpg", Inches(0.8), Inches(1.7), Inches(4.6), Inches(5.2),
            "Portrait de Claude Joseph Rouget de Lisle")
puces(s, Inches(6.0), Inches(1.8), Inches(6.6), Inches(5.2), [
    ("Capitaine du génie ", "en garnison à Strasbourg depuis mai 1791."),
    ("Poète et compositeur amateur : ", "il avait déjà fourni des chants à la ville, notamment pour la fête de la Constitution (1791)."),
    ("La musique n'est pas signée ", "— son attribution est débattue : parentés évoquées avec l'oratorio Esther de Grisons (1784-1787), avec Pleyel, Navoigille…"),
    ("Le texte s'inspire ", "d'une affiche de la Société des amis de la Constitution de Strasbourg : « Aux armes citoyens… il faut combattre, vaincre ou mourir »."),
    ("Il dédie son chant ", "au maréchal Luckner, commandant de l'armée du Rhin."),
], taille=17)

# 5 — De Strasbourg à Paris
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "De Strasbourg à Paris : un nom, une légende", "Marseille, juillet 1792")
puces(s, Inches(0.7), Inches(1.7), Inches(6.6), Inches(5.2), [
    ("23 juin 1792 : ", "le docteur François Mireur publie le chant à Marseille sous le titre « Chant de guerre des armées aux frontières »."),
    ("Juillet : ", "les fédérés marseillais l'adoptent comme chant de marche vers Paris."),
    ("30 juillet 1792 : ", "entrée triomphale des volontaires marseillais aux Tuileries — la foule parisienne baptise le chant « La Marseillaise »."),
    ("14 juillet 1795 : ", "la Convention en fait le chant national."),
    ("Un hymne mondial : ", "adapté par les révolutionnaires de tous pays — hymne des bolcheviks en 1917, chanté en Espagne (1931), en Chine (1935), au Chili d'Allende…"),
], taille=17)
cadre_image(s, A + "beraud.jpg", Inches(7.7), Inches(1.7), Inches(5.0), Inches(4.9),
            "Jean Béraud, « La Marseillaise », 1880")

# 6 — Structure des paroles
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "Les paroles : structure du texte")
puces(s, Inches(1.0), Inches(1.6), Inches(11.3), Inches(5.4), [
    ("Six couplets écrits par Rouget de Lisle ", "en avril 1792, plus un refrain."),
    ("Le 7ᵉ couplet, dit « couplet des enfants », ", "est ajouté en octobre 1792 lors de l'« Offrande à la liberté » de Gossec à l'Opéra ; l'Élysée indique que son auteur reste inconnu (paternités revendiquées par Louis Du Bois et l'abbé Pessonneaux)."),
    ("Le 8ᵉ couplet, ", "à caractère religieux, est supprimé par le ministre de la Guerre Joseph Servan dès 1792 — la version complète compte jusqu'à quinze couplets."),
    ("Seul le 1ᵉʳ couplet ", "est chanté lors des événements officiels ; aux commémorations, le 6ᵉ et le couplet des enfants s'y ajoutent souvent."),
    ("Sur le manuscrit autographe, ", "le refrain est noté « Marchez, qu'un sang impur… » (2ᵉ personne) ; la version officielle retient « Marchons, marchons ! » (1ʳᵉ personne), imposée par la tradition orale."),
], taille=18)

# 7 — Refrain
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLEU_FONCE)
bandeau_tricolore(s, y=Inches(7.32))
boite_texte(s, Inches(1.0), Inches(1.3), Inches(11.3), Inches(0.9), "Le refrain",
            taille=36, couleur=BLANC, gras=True, police="Georgia", alignement=PP_ALIGN.CENTER)
boite_texte(s, Inches(1.5), Inches(2.6), Inches(10.3), Inches(3.6),
            "Aux armes, citoyens !\nFormez vos bataillons !\nMarchons, marchons !\nQu'un sang impur\nAbreuve nos sillons !",
            taille=32, couleur=RGBColor(0xF0, 0xE6, 0xC8), alignement=PP_ALIGN.CENTER, interligne=1.25)

# 8-14 — Couplets
COUPLETS = [
    ("Couplet 1", "Allons, enfants de la Patrie,\nLe jour de gloire est arrivé !\nContre nous de la tyrannie\nL'étendard sanglant est levé. (bis)\nEntendez-vous dans les campagnes\nMugir ces féroces soldats ?\nIls viennent jusque dans vos bras\nÉgorger vos fils, vos compagnes !",
     "Seul couplet chanté lors des événements officiels."),
    ("Couplet 2", "Que veut cette horde d'esclaves,\nDe traîtres, de rois conjurés ?\nPour qui ces ignobles entraves,\nCes fers dès longtemps préparés ? (bis)\nFrançais, pour nous, ah ! quel outrage !\nQuels transports il doit exciter !\nC'est nous qu'on ose méditer\nDe rendre à l'antique esclavage !", None),
    ("Couplet 3", "Quoi ! des cohortes étrangères\nFeraient la loi dans nos foyers !\nQuoi ! ces phalanges mercenaires\nTerrasseraient nos fiers guerriers ? (bis)\nGrand Dieu ! par des mains enchaînées\nNos fronts sous le joug se ploieraient !\nDe vils despotes deviendraient\nLes maîtres de nos destinées !", None),
    ("Couplet 4", "Tremblez, tyrans ! et vous, perfides,\nL'opprobre de tous les partis,\nTremblez ! vos projets parricides\nVont enfin recevoir leurs prix ! (bis)\nTout est soldat pour vous combattre,\nS'ils tombent, nos jeunes héros,\nLa terre en produit de nouveaux,\nContre vous tout prêts à se battre !", None),
    ("Couplet 5", "Français, en guerriers magnanimes,\nPortez ou retenez vos coups !\nÉpargnez ces tristes victimes,\nÀ regret s'armant contre nous. (bis)\nMais ces despotes sanguinaires,\nMais ces complices de Bouillé,\nTous ces tigres qui, sans pitié,\nDéchirent le sein de leur mère !", None),
    ("Couplet 6", "Amour sacré de la Patrie,\nConduis, soutiens nos bras vengeurs.\nLiberté, Liberté chérie,\nCombats avec tes défenseurs ! (bis)\nSous nos drapeaux que la victoire\nAccoure à tes mâles accents,\nQue tes ennemis expirants\nVoient ton triomphe et notre gloire !",
     "Souvent chanté lors des commémorations, avec le couplet des enfants."),
    ("Couplet 7 — « couplet des enfants »", "Nous entrerons dans la carrière\nQuand nos aînés n'y seront plus,\nNous y trouverons leur poussière\nEt la trace de leurs vertus. (bis)\nBien moins jaloux de leur survivre\nQue de partager leur cercueil,\nNous aurons le sublime orgueil\nDe les venger ou de les suivre !",
     "Ajouté en octobre 1792 (représentation de l'« Offrande à la liberté » de Gossec à l'Opéra) ; auteur inconnu selon l'Élysée."),
]
for titre, texte, note in COUPLETS:
    diapo_couplet(COUPLETS.index((titre, texte, note)) + 1, titre, texte, note)

# 15 — Chronologie
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "Chronologie : du chant de guerre à l'hymne national")
puces(s, Inches(0.9), Inches(1.55), Inches(11.6), Inches(5.6), [
    ("14 juillet 1795 : ", "décret de la Convention — chant national."),
    ("1804 : ", "sous l'Empire, Napoléon ne l'interdit pas mais lui préfère le Chant du départ."),
    ("Restauration : ", "abandonnée ; on lui préfère Vive Henri IV. Interdite dans les lieux publics sous le Second Empire."),
    ("1830 : ", "reprise par les insurgés des Trois Glorieuses ; nouvelle orchestration d'Hector Berlioz, dédiée à Rouget de Lisle."),
    ("14 février 1879 : ", "la IIIᵉ République en fait de nouveau l'hymne national."),
    ("1887 : ", "le ministère de la Guerre adopte la « version officielle » ; 1911 : apprentissage obligatoire à l'école."),
    ("1940-1944 : ", "Vichy lui préfère « Maréchal, nous voilà ! » ; interdite en zone occupée (17 juillet 1941), reprise par la Résistance."),
    ("1946 et 1958 : ", "les Constitutions de la IVᵉ et de la Vᵉ République la confirment (article 2)."),
], taille=17)

# 16 — Version Berlioz
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "Les versions : Hector Berlioz (1830)")
cadre_image(s, A + "berlioz.jpg", Inches(0.8), Inches(1.7), Inches(4.4), Inches(5.2),
            "Hector Berlioz (1803-1869)")
puces(s, Inches(5.8), Inches(1.9), Inches(6.8), Inches(5.2), [
    ("1830 : ", "après la révolution des Trois Glorieuses, Berlioz compose une nouvelle orchestration de La Marseillaise (H 51A)."),
    ("Pour solistes, deux chœurs et orchestre ", "— une version monumentale, qu'il dédie à Rouget de Lisle lui-même."),
    ("Régulièrement interprétée depuis ", "lors de concerts et cérémonies."),
    ("Mais Louis-Philippe impose ", "un chant plus modéré, La Parisienne d'Auber — La Marseillaise restera interdite dans les lieux publics sous le Second Empire."),
], taille=18)

# 17 — Version Gainsbourg
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "Les versions : Serge Gainsbourg (1979)")
cadre_image(s, A + "gainsbourg.jpg", Inches(0.8), Inches(1.7), Inches(5.2), Inches(5.2),
            "Serge Gainsbourg, 1981 (photo : Claude Truong-Ngoc)")
puces(s, Inches(6.5), Inches(1.9), Inches(6.2), Inches(5.2), [
    ("« Aux armes et cætera » (1979) : ", "adaptation reggae de La Marseillaise, titre phare de l'album du même nom."),
    ("Enregistré à Kingston (Jamaïque), ", "janvier 1979, aux studios Dynamic Sounds, avec Sly Dunbar et Robbie Shakespeare et les choristes de Bob Marley (les I Threes)."),
    ("Polémique : ", "accusé d'insulter la République, Gainsbourg reçoit des menaces de mort ; à Strasbourg, face aux paras qui sifflent le concert, il monte seul en scène et chante l'hymne « pour lui rendre son sens révolutionnaire d'origine »."),
    ("Succès : ", "premier disque d'or de sa carrière ; ~300 000 albums vendus ; le reggae entre en France."),
], taille=17)

# 18 — Version officielle actuelle
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLANC)
titre_diapo(s, "La version officielle actuelle")
cadre_image(s, A + "manuscrit.jpg", Inches(0.8), Inches(1.7), Inches(5.4), Inches(4.9),
            "Partition de La Marseillaise (premières mesures)")
puces(s, Inches(6.6), Inches(1.8), Inches(6.1), Inches(5.3), [
    ("1887 : ", "le ministère de la Guerre fixe la « version officielle », en prévision du centenaire de la Révolution."),
    ("1974 : ", "Valéry Giscard d'Estaing fait ralentir le tempo pour retrouver le rythme originel — « qu'elle ressemble moins à une marche militaire »."),
    ("Usage officiel : ", "seul le 1ᵉʳ couplet est exécuté lors des événements ; le 6ᵉ et le couplet des enfants s'ajoutent aux commémorations."),
    ("2020-2024 : ", "réarrangement de Victor Le Masne, joué depuis la clôture des JO de Tokyo et lors des cérémonies de Paris 2024 : « les aspérités martiales ont été enlevées, mais la mélodie reste la même »."),
], taille=17)

# 19 — Sources
s = prs.slides.add_slide(VIDE)
fond_uni(s, BLEU_FONCE)
bandeau_tricolore(s, y=Inches(7.32))
boite_texte(s, Inches(0.9), Inches(1.1), Inches(11.5), Inches(0.9), "Sources et crédits",
            taille=34, couleur=BLANC, gras=True, police="Georgia")
boite_texte(s, Inches(0.9), Inches(2.3), Inches(11.5), Inches(4.6),
            "Contenu d'après l'article Wikipédia « La Marseillaise » :\nhttps://fr.wikipedia.org/wiki/La_Marseillaise\n\nVersions : article Wikipédia « Aux armes et cætera (chanson) ».\n\nImages : Wikimedia Commons —\n• Isidore Pils, Rouget de Lisle chantant La Marseillaise (tableau)\n• Portrait de Claude Joseph Rouget de Lisle\n• Hector Berlioz (BNF / Gallica)\n• Serge Gainsbourg, photo Claude Truong-Ngoc, CC BY-SA\n• Maison natale du chant, Strasbourg (81 Grand'rue)\n• Jean Béraud, La Marseillaise, 1880\n• Partition de La Marseillaise (premières mesures)",
            taille=15, couleur=RGBColor(0xD8, 0xE0, 0xF0), interligne=1.2)

prs.save("la_marseillaise.pptx")
print(f"OK — {len(prs.slides.__iter__.__self__._sldIdLst)} diapositives")
