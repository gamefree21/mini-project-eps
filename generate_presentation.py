"""
BlackBerry - Mini Projet EPS
Université de Jijel 2025/2026 | M1 IA
Étudiant : ABDALLAH MOHAMMED RAMZI

Generates a 30-slide PowerPoint presentation on BlackBerry history.
Run: pip install python-pptx && python generate_presentation.py
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def add_background(slide, r, g, b):
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(r, g, b)

def add_title_shape(slide, text, left, top, width, height, font_size=32, bold=True, color=(255,255,255), alignment=PP_ALIGN.LEFT):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = RGBColor(*color)
    p.alignment = alignment
    return tf

def add_bullet_points(slide, bullets, left, top, width, height, font_size=18, color=(255,255,255), spacing=Pt(6)):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = bullet
        p.font.size = Pt(font_size)
        p.font.color.rgb = RGBColor(*color)
        p.space_after = spacing
        p.level = 0
    return tf

def add_accent_bar(slide, left, top, width, height, color=(0, 200, 150)):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(*color)
    shape.line.fill.background()

# Colors
DARK_BG = (15, 15, 35)
ACCENT = (0, 180, 140)
WHITE = (255, 255, 255)
LIGHT_GRAY = (200, 200, 210)
DARK_TEXT = (30, 30, 60)
SECTION_BG = (0, 140, 110)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

slides_content = [
    # Slide 1 - Title
    {
        "type": "title",
        "bg": DARK_BG,
        "title": "BlackBerry",
        "subtitle": "L'histoire complète d'un pionnier du smartphone",
        "footer": "Mini Projet EPS — Université de Jijel 2025/2026\nM1 Intelligence Artificielle\nÉtudiant : ABDALLAH MOHAMMED RAMZI"
    },
    # Slide 2 - Table of Contents
    {
        "type": "toc",
        "bg": DARK_BG,
        "title": "Plan de la Présentation",
        "items": [
            "1. Introduction",
            "2. Fondation de RIM (1984)",
            "3. Les débuts : pagers et communication sans fil",
            "4. Naissance de BlackBerry (1999)",
            "5. Premiers appareils emblématiques",
            "6. Le système BlackBerry OS",
            "7. L'âge d'or (2003-2007)",
            "8. BlackBerry et le monde des entreprises",
            "9. La sécurité BlackBerry",
            "10. BlackBerry Messenger (BBM)",
            "11. L'arrivée de l'iPhone (2007)",
            "12. La concurrence Android",
            "13. Tentatives de riposte : Storm & Torch",
            "14. Acquisition de QNX (2010)",
            "15. BlackBerry 10 OS",
        ],
        "items2": [
            "16. Les appareils BB10 : Z10, Q10",
            "17. Le rebranding : de RIM à BlackBerry",
            "18. BlackBerry Passport & Classic",
            "19. Le déclin des ventes",
            "20. Transition vers Android : BlackBerry Priv",
            "21. Fin de la fabrication hardware",
            "22. BlackBerry KEYone & KEY2",
            "23. Fin du support des OS BlackBerry",
            "24. QNX dans l'automobile",
            "25. BlackBerry Cybersécurité (Cylance)",
            "26. BlackBerry IoT & logiciels",
            "27. Impact culturel de BlackBerry",
            "28. Leçons de l'histoire BlackBerry",
            "29. BlackBerry aujourd'hui et demain",
            "30. Conclusion & Références",
        ]
    },
    # Slide 3 - Introduction
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "1. Introduction",
        "bullets": [
            "BlackBerry est une ligne de téléphones intelligents créée par Mike Lazaridis.",
            "D'abord connu sous le nom de RIM (Research In Motion), fondé en 1984.",
            "Le nom « BlackBerry » vient de la ressemblance du clavier avec les drupes de la mûre.",
            "BlackBerry a révolutionné la communication mobile professionnelle.",
            "Pionnier du push email, de la messagerie instantanée et de la sécurité mobile.",
            "Cette présentation retrace l'histoire complète de BlackBerry,",
            "  de sa fondation à sa transformation en entreprise de cybersécurité."
        ]
    },
    # Slide 4 - Foundation of RIM
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "2. Fondation de RIM (1984)",
        "bullets": [
            "Research In Motion (RIM) fondé en 1984 à Waterloo, Ontario, Canada.",
            "Cofondateurs : Mike Lazaridis et Douglas Fregin.",
            "Jim Balsillie rejoint l'entreprise en 1992 comme co-CEO.",
            "Activité initiale : automatisation industrielle et technologie de codes-barres.",
            "Expertise précoce dans la transmission de données sans fil.",
            "Travail pionnier avec le réseau Mobitex pour la communication sans fil.",
            "Vision : rendre l'information accessible partout, à tout moment."
        ]
    },
    # Slide 5 - Early Days
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "3. Les Débuts : Pagers et Communication Sans Fil",
        "bullets": [
            "Années 1990 : RIM se concentre sur les technologies de radiomessagerie.",
            "1996 : Lancement de l'Inter@ctive Pager 900 — premier bipeur bidirectionnel.",
            "Permettait l'envoi et la réception de messages sans fil.",
            "Technologie de compression de données innovante.",
            "Partenariats avec des opérateurs de réseaux sans fil nord-américains.",
            "Établissement de la réputation de fiabilité et de sécurité.",
            "Ces innovations posèrent les bases du futur BlackBerry."
        ]
    },
    # Slide 6 - Birth of BlackBerry
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "4. Naissance de BlackBerry (1999)",
        "bullets": [
            "1999 : Lancement du BlackBerry 850 — le premier appareil BlackBerry.",
            "Bipeur bidirectionnel avec clavier QWERTY complet.",
            "Fonctionnalités : email, agenda, carnet d'adresses.",
            "Conçu principalement pour les professionnels et les entreprises.",
            "Le nom « BlackBerry » suggéré par la firme de branding Lexicon.",
            "Connexion constante au serveur d'email — concept révolutionnaire.",
            "Début de l'ère du « push email » mobile."
        ]
    },
    # Slide 7 - Iconic Devices
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "5. Premiers Appareils Emblématiques",
        "bullets": [
            "BlackBerry 957 (2000) : Premier avec un grand écran et Java.",
            "BlackBerry 5810 (2002) : Premier à intégrer téléphone + email.",
            "BlackBerry 6210 (2003) : Premier téléphone complet autonome.",
            "BlackBerry 7210 (2003) : Premier écran couleur.",
            "BlackBerry 7100 (2004) : Design plus compact, clavier SureType.",
            "Chaque modèle apportait des innovations significatives.",
            "Le clavier physique QWERTY est devenu la signature de la marque."
        ]
    },
    # Slide 8 - BlackBerry OS
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "6. Le Système BlackBerry OS",
        "bullets": [
            "BlackBerry OS : système d'exploitation propriétaire de RIM.",
            "Optimisé pour la communication et la gestion de données.",
            "Interface utilisateur centrée sur le clavier physique.",
            "Gestion multitâche efficace malgré des ressources limitées.",
            "Intégration native du push email via BlackBerry Enterprise Server (BES).",
            "Support des applications Java ME (J2ME).",
            "Versions successives : BlackBerry OS 3.x à 7.1 (dernière version classique)."
        ]
    },
    # Slide 9 - Golden Age
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "7. L'Âge d'Or (2003–2007)",
        "bullets": [
            "BlackBerry domine le marché des smartphones en Amérique du Nord.",
            "2006 : Lancement du BlackBerry Pearl 8100 — premier avec appareil photo.",
            "2007 : BlackBerry Curve 8300 — l'un des plus vendus de l'histoire.",
            "Près de 50% de parts de marché aux États-Unis en 2007.",
            "Adopté massivement par les entreprises, gouvernements et célébrités.",
            "Le surnom « CrackBerry » reflète la nature addictive de l'appareil.",
            "Capitalisation boursière de RIM dépasse 80 milliards de dollars."
        ]
    },
    # Slide 10 - Enterprise
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "8. BlackBerry et le Monde des Entreprises",
        "bullets": [
            "BlackBerry Enterprise Server (BES) : solution de gestion de flotte mobile.",
            "Synchronisation temps réel des emails, contacts et calendrier.",
            "Administration centralisée des politiques de sécurité.",
            "Chiffrement de bout en bout des communications.",
            "Adopté par les banques, cabinets d'avocats et agences gouvernementales.",
            "Le Président Obama était un utilisateur emblématique de BlackBerry.",
            "Standard de facto pour la communication mobile professionnelle."
        ]
    },
    # Slide 11 - Security
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "9. La Sécurité BlackBerry",
        "bullets": [
            "La sécurité : avantage compétitif principal de BlackBerry.",
            "Chiffrement AES-256 pour toutes les communications.",
            "Infrastructure dédiée de serveurs relais (NOC — Network Operations Center).",
            "Toutes les données transitaient par les serveurs sécurisés de BlackBerry.",
            "Certifications de sécurité gouvernementales (FIPS, Common Criteria).",
            "Controverses : certains pays exigeaient l'accès aux données chiffrées.",
            "Cette réputation de sécurité reste un héritage fort de la marque."
        ]
    },
    # Slide 12 - BBM
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "10. BlackBerry Messenger (BBM)",
        "bullets": [
            "BBM lancé en 2005 — service de messagerie instantanée propriétaire.",
            "Précurseur de WhatsApp, iMessage et Telegram.",
            "Fonctionnalités : messages texte, groupes, partage de fichiers.",
            "Système de PIN unique pour chaque utilisateur BlackBerry.",
            "Indicateurs de livraison (D) et de lecture (R) — une première mondiale.",
            "BBM est devenu un phénomène culturel, surtout chez les jeunes.",
            "Ouvert à iOS et Android en 2013, fermé définitivement en 2019."
        ]
    },
    # Slide 13 - iPhone Arrives
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "11. L'Arrivée de l'iPhone (2007)",
        "bullets": [
            "Janvier 2007 : Steve Jobs présente l'iPhone d'Apple.",
            "Écran tactile capacitif, interface entièrement nouvelle.",
            "App Store (2008) : écosystème d'applications révolutionnaire.",
            "BlackBerry sous-estime initialement la menace de l'iPhone.",
            "Mike Lazaridis : « Ce n'est pas possible qu'il fonctionne aussi bien. »",
            "L'iPhone redéfinit les attentes des consommateurs.",
            "Début du déclin progressif de BlackBerry sur le marché grand public."
        ]
    },
    # Slide 14 - Android Competition
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "12. La Concurrence Android",
        "bullets": [
            "2008 : Google lance Android avec le HTC Dream (T-Mobile G1).",
            "Android : système ouvert adopté par de nombreux fabricants.",
            "Samsung, HTC, LG, Motorola proposent des smartphones Android variés.",
            "L'écosystème Android grandit rapidement grâce au Google Play Store.",
            "BlackBerry se retrouve pris en tenaille entre iOS et Android.",
            "Parts de marché de BlackBerry en chute libre après 2010.",
            "La diversité de choix Android accélère la migration des utilisateurs."
        ]
    },
    # Slide 15 - Storm & Torch
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "13. Tentatives de Riposte : Storm & Torch",
        "bullets": [
            "BlackBerry Storm (2008) : premier BlackBerry à écran tactile.",
            "Écran « SurePress » (clic physique) — réception mitigée.",
            "Bugs logiciels nombreux, critiques négatives.",
            "BlackBerry Bold 9000 (2008) : succès auprès des professionnels.",
            "BlackBerry Torch 9800 (2010) : écran tactile + clavier coulissant.",
            "Tentative de combiner le meilleur des deux mondes.",
            "Ces appareils n'ont pas réussi à inverser la tendance du déclin."
        ]
    },
    # Slide 16 - QNX Acquisition
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "14. Acquisition de QNX (2010)",
        "bullets": [
            "Avril 2010 : RIM acquiert QNX Software Systems.",
            "QNX : micro-noyau temps réel créé en 1980 à l'Université de Waterloo.",
            "Utilisé dans les systèmes embarqués critiques (automobile, médical, défense).",
            "Architecture robuste, sécurisée et hautement fiable.",
            "RIM voit en QNX la base de son futur système d'exploitation mobile.",
            "Premier produit QNX de RIM : BlackBerry PlayBook (tablette, 2011).",
            "QNX devient le fondement de BlackBerry 10 OS."
        ]
    },
    # Slide 17 - BB10 OS
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "15. BlackBerry 10 OS",
        "bullets": [
            "Janvier 2013 : Lancement officiel de BlackBerry 10.",
            "Système d'exploitation entièrement nouveau basé sur le micro-noyau QNX.",
            "Interface gestuelle fluide — pas de bouton physique « Home ».",
            "BlackBerry Hub : centre de notifications unifié pour tous les messages.",
            "BlackBerry Balance : séparation travail/personnel sur un même appareil.",
            "Support des applications Android (portées via runtime).",
            "Système moderne mais arrivé trop tard face à iOS et Android."
        ]
    },
    # Slide 18 - BB10 Devices
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "16. Les Appareils BB10 : Z10, Q10",
        "bullets": [
            "BlackBerry Z10 (2013) : premier smartphone BlackBerry 10, tout tactile.",
            "Écran 4.2 pouces, processeur dual-core, 2 Go de RAM.",
            "BlackBerry Q10 (2013) : clavier QWERTY physique + BlackBerry 10.",
            "Le Q10 visait les fans fidèles du clavier BlackBerry.",
            "Ventes initiales encourageantes mais rapidement en déclin.",
            "BlackBerry Z30 (2013) : écran plus grand (5 pouces), batterie améliorée.",
            "Malgré la qualité, ces appareils n'ont pas reconquis le marché."
        ]
    },
    # Slide 19 - Rebranding
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "17. Le Rebranding : de RIM à BlackBerry",
        "bullets": [
            "Janvier 2013 : Research In Motion change officiellement de nom.",
            "L'entreprise s'appelle désormais BlackBerry Limited.",
            "Objectif : unifier la marque — entreprise et produits sous un même nom.",
            "Nouveau logo et nouvelle identité visuelle.",
            "Changement de ticker boursier : RIMM → BBRY.",
            "Tentative de renouveau et de simplification de l'image de marque.",
            "Ce rebranding accompagne le lancement de BlackBerry 10."
        ]
    },
    # Slide 20 - Passport & Classic
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "18. BlackBerry Passport & Classic",
        "bullets": [
            "BlackBerry Passport (2014) : design audacieux avec écran carré 4.5".",
            "Clavier physique tactile servant aussi de trackpad.",
            "Orienté productivité : idéal pour lire documents et feuilles de calcul.",
            "BlackBerry Classic (2014) : retour aux sources avec trackpad + clavier.",
            "Le Classic rappelait les modèles Bold emblématiques.",
            "Réception positive des fans mais ventes insuffisantes.",
            "Derniers grands appareils sous BlackBerry 10 OS."
        ]
    },
    # Slide 21 - Decline
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "19. Le Déclin des Ventes",
        "bullets": [
            "2011 : Panne mondiale des services BlackBerry pendant 3 jours.",
            "Parts de marché : de 50% (2007) à moins de 1% (2016).",
            "Manque d'applications tierces par rapport à iOS et Android.",
            "Les développeurs abandonnent la plateforme BlackBerry.",
            "Pertes financières massives : des milliards de dollars.",
            "Licenciements massifs : de 20 000 à environ 3 000 employés.",
            "Plusieurs tentatives de restructuration et changements de direction."
        ]
    },
    # Slide 22 - BlackBerry Priv
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "20. Transition vers Android : BlackBerry Priv",
        "bullets": [
            "Novembre 2015 : Lancement du BlackBerry Priv.",
            "Premier smartphone BlackBerry sous Android.",
            "« Priv » = Privacy (vie privée) + Privilege.",
            "Écran tactile coulissant révélant un clavier physique.",
            "Accès au Google Play Store et toutes les apps Android.",
            "Sécurité renforcée : noyau Linux durci, DTEK monitoring.",
            "Ventes décevantes malgré de bonnes critiques techniques."
        ]
    },
    # Slide 23 - End of Hardware
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "21. Fin de la Fabrication Hardware",
        "bullets": [
            "Septembre 2016 : BlackBerry annonce la fin de la fabrication en interne.",
            "Stratégie de licence : d'autres fabricants produisent des téléphones BlackBerry.",
            "TCL Communication obtient la licence pour la plupart des marchés.",
            "BlackBerry se concentre sur les logiciels et la sécurité.",
            "Décision stratégique majeure : abandonner le hardware.",
            "Le CEO John Chen orchestre cette transformation.",
            "Fin d'une ère de plus de 15 ans de fabrication de smartphones."
        ]
    },
    # Slide 24 - KEYone & KEY2
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "22. BlackBerry KEYone & KEY2",
        "bullets": [
            "BlackBerry KEYone (2017) : fabriqué par TCL, Android + clavier physique.",
            "Clavier avec lecteur d'empreintes digitales intégré.",
            "BlackBerry KEY2 (2018) : version améliorée avec double caméra.",
            "KEY2 LE (2018) : version allégée plus abordable.",
            "Ces appareils ciblaient un marché niche de fans fidèles.",
            "Février 2020 : TCL annonce la fin de sa licence BlackBerry.",
            "Dernier chapitre des smartphones physiques BlackBerry."
        ]
    },
    # Slide 25 - OS Shutdown
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "23. Fin du Support des OS BlackBerry",
        "bullets": [
            "4 janvier 2022 : BlackBerry met fin au support de ses OS legacy.",
            "BlackBerry OS 7.1 et versions antérieures : fin de service.",
            "BlackBerry 10 OS : fin de service.",
            "BlackBerry PlayBook OS 2.1 : fin de service.",
            "Les appareils ne peuvent plus passer d'appels ni envoyer de SMS.",
            "Fin définitive de l'ère des téléphones BlackBerry classiques.",
            "Des millions d'anciens appareils deviennent obsolètes."
        ]
    },
    # Slide 26 - QNX Automotive
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "24. QNX dans l'Automobile",
        "bullets": [
            "QNX est devenu le leader mondial des OS embarqués automobiles.",
            "Présent dans plus de 235 millions de véhicules (2024).",
            "Utilisé par BMW, Mercedes, Audi, Toyota, Ford, GM et d'autres.",
            "Systèmes d'infodivertissement, tableaux de bord numériques.",
            "ADAS (systèmes avancés d'aide à la conduite).",
            "QNX Hypervisor : consolidation de plusieurs systèmes sur une puce.",
            "La division QNX est le joyau de BlackBerry aujourd'hui."
        ]
    },
    # Slide 27 - Cybersecurity
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "25. BlackBerry Cybersécurité (Cylance)",
        "bullets": [
            "2019 : BlackBerry acquiert Cylance pour 1,4 milliard de dollars.",
            "Cylance : pionnier de la cybersécurité basée sur l'IA.",
            "CylancePROTECT : protection endpoint par intelligence artificielle.",
            "CylanceOPTICS : détection et réponse aux menaces (EDR).",
            "BlackBerry Spark : plateforme de sécurité unifiée pour entreprises.",
            "Approche préventive plutôt que réactive face aux cybermenaces.",
            "BlackBerry se repositionne comme leader en cybersécurité."
        ]
    },
    # Slide 28 - IoT & Software
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "26. BlackBerry IoT & Logiciels",
        "bullets": [
            "BlackBerry IVY : plateforme de données véhicule intelligente (avec AWS).",
            "BlackBerry AtHoc : système d'alerte de crise pour organisations.",
            "BlackBerry UEM : gestion unifiée des terminaux mobiles.",
            "SecuSUITE : communications vocales ultra-sécurisées.",
            "BlackBerry Jarvis : analyse de sécurité pour logiciels embarqués.",
            "Revenus logiciels en croissance régulière.",
            "Transformation réussie d'entreprise hardware vers software."
        ]
    },
    # Slide 29 - Cultural Impact
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "27. Impact Culturel de BlackBerry",
        "bullets": [
            "« CrackBerry » : terme reflétant l'addiction aux appareils BlackBerry.",
            "Symbole de statut professionnel dans les années 2000.",
            "Utilisé par des présidents, PDG, célébrités du monde entier.",
            "BBM a créé une culture de messagerie instantanée mobile.",
            "Film « BlackBerry » (2023) : retrace l'histoire de l'entreprise.",
            "BlackBerry a démocratisé l'email mobile et changé le travail.",
            "Héritage : a posé les fondations du smartphone moderne."
        ]
    },
    # Slide 30 - Lessons
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "28. Leçons de l'Histoire BlackBerry",
        "bullets": [
            "Innovation continue : ne jamais se reposer sur ses succès.",
            "Adaptation au marché : écouter les changements des consommateurs.",
            "Écosystème : l'importance des développeurs et des applications.",
            "Disruption : même les leaders peuvent être dépassés rapidement.",
            "Pivot stratégique : savoir se réinventer (hardware → software).",
            "Sécurité comme valeur fondamentale durable.",
            "La technologie évolue — les entreprises doivent évoluer avec elle."
        ]
    },
    # Slide 31 - Today & Future (we'll merge into 30)
    {
        "type": "content",
        "bg": DARK_BG,
        "title": "29. BlackBerry Aujourd'hui et Demain",
        "bullets": [
            "BlackBerry Limited : entreprise de logiciels et cybersécurité.",
            "QNX : dominant dans l'automobile et l'IoT industriel.",
            "Cylance/Spark : solutions de cybersécurité basées sur l'IA.",
            "Partenariats majeurs : Amazon (AWS), Baidu, Qualcomm.",
            "Focus sur les véhicules autonomes et la mobilité connectée.",
            "Potentiel dans la sécurité des villes intelligentes (Smart Cities).",
            "BlackBerry a survécu en se réinventant complètement."
        ]
    },
    # Slide 32 - Conclusion (actual slide 30)
    {
        "type": "conclusion",
        "bg": DARK_BG,
        "title": "30. Conclusion & Références",
        "bullets": [
            "BlackBerry : de l'invention du smartphone à la cybersécurité.",
            "Une histoire riche d'innovations, de succès et de défis.",
            "Le micro-noyau QNX reste un pilier technologique mondial.",
            "La sécurité et la fiabilité : ADN permanent de BlackBerry.",
            "L'histoire de BlackBerry offre des leçons essentielles en technologie.",
        ],
        "references": [
            "Wikipedia — BlackBerry : https://fr.wikipedia.org/wiki/BlackBerry",
            "Wikipedia — BlackBerry Limited : https://en.wikipedia.org/wiki/BlackBerry_Limited",
            "CBC — RIM Timeline : https://www.cbc.ca/news2/interactives/timeline-rim/",
            "Electronics Notes — History of BlackBerry : https://www.electronics-notes.com/",
        ],
        "footer": "Merci de votre attention !\nUniversité de Jijel — M1 IA — EPS 2025/2026\nÉtudiant : ABDALLAH MOHAMMED RAMZI"
    }
]

for idx, s in enumerate(slides_content):
    slide_layout = prs.slide_layouts[6]  # Blank
    slide = prs.slides.add_slide(slide_layout)
    add_background(slide, *s["bg"])

    if s["type"] == "title":
        # Accent bar
        add_accent_bar(slide, Inches(0.8), Inches(2.0), Inches(1.5), Pt(6), ACCENT)
        # Title
        add_title_shape(slide, s["title"], Inches(0.8), Inches(2.2), Inches(11), Inches(1.5),
                       font_size=54, bold=True, color=WHITE)
        # Subtitle
        add_title_shape(slide, s["subtitle"], Inches(0.8), Inches(3.5), Inches(11), Inches(1.0),
                       font_size=24, bold=False, color=LIGHT_GRAY)
        # Footer
        add_title_shape(slide, s["footer"], Inches(0.8), Inches(5.2), Inches(11), Inches(1.5),
                       font_size=16, bold=False, color=LIGHT_GRAY)

    elif s["type"] == "toc":
        add_accent_bar(slide, Inches(0.5), Inches(0.3), Inches(0.15), Inches(0.8), ACCENT)
        add_title_shape(slide, s["title"], Inches(0.8), Inches(0.3), Inches(11), Inches(0.8),
                       font_size=36, bold=True, color=WHITE)
        # Two columns
        add_bullet_points(slide, s["items"], Inches(0.8), Inches(1.3), Inches(5.5), Inches(5.5),
                         font_size=15, color=LIGHT_GRAY, spacing=Pt(4))
        add_bullet_points(slide, s["items2"], Inches(6.8), Inches(1.3), Inches(5.5), Inches(5.5),
                         font_size=15, color=LIGHT_GRAY, spacing=Pt(4))

    elif s["type"] == "content":
        add_accent_bar(slide, Inches(0.5), Inches(0.3), Inches(0.15), Inches(0.8), ACCENT)
        add_title_shape(slide, s["title"], Inches(0.8), Inches(0.3), Inches(11), Inches(0.8),
                       font_size=36, bold=True, color=WHITE)
        add_accent_bar(slide, Inches(0.8), Inches(1.2), Inches(11.5), Pt(2), ACCENT)
        add_bullet_points(slide, s["bullets"], Inches(0.8), Inches(1.5), Inches(11.5), Inches(5.2),
                         font_size=20, color=LIGHT_GRAY, spacing=Pt(10))

    elif s["type"] == "conclusion":
        add_accent_bar(slide, Inches(0.5), Inches(0.3), Inches(0.15), Inches(0.8), ACCENT)
        add_title_shape(slide, s["title"], Inches(0.8), Inches(0.3), Inches(11), Inches(0.8),
                       font_size=36, bold=True, color=WHITE)
        add_accent_bar(slide, Inches(0.8), Inches(1.2), Inches(11.5), Pt(2), ACCENT)
        add_bullet_points(slide, s["bullets"], Inches(0.8), Inches(1.4), Inches(11.5), Inches(2.5),
                         font_size=20, color=LIGHT_GRAY, spacing=Pt(8))
        # References
        add_title_shape(slide, "Références :", Inches(0.8), Inches(3.8), Inches(11), Inches(0.5),
                       font_size=22, bold=True, color=ACCENT)
        add_bullet_points(slide, s["references"], Inches(0.8), Inches(4.3), Inches(11.5), Inches(1.8),
                         font_size=16, color=LIGHT_GRAY, spacing=Pt(4))
        # Footer
        add_title_shape(slide, s["footer"], Inches(0.8), Inches(6.0), Inches(11), Inches(1.2),
                       font_size=16, bold=False, color=LIGHT_GRAY, alignment=PP_ALIGN.CENTER)

    # Add slide number
    add_title_shape(slide, f"{idx + 1} / {len(slides_content)}", Inches(11.5), Inches(7.0),
                   Inches(1.5), Inches(0.4), font_size=12, bold=False, color=LIGHT_GRAY,
                   alignment=PP_ALIGN.RIGHT)

prs.save("BlackBerry_Presentation_30_Slides.pptx")
print("Presentation generated successfully: BlackBerry_Presentation_30_Slides.pptx")
print(f"Total slides: {len(slides_content)}")