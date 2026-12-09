# Audit des PPT avec ou sans image (Projet SNA)

Application Tkinter qui contrôle les PPT « cas d'analyse » des lignes traitées par l'IA.
Elle dit si chaque PPT contient une image ou s'il est **vierge**, puis exporte les ID imm
concernés en Excel ou en CSV. Le paramétrage, le fonctionnement et le design sont ceux
d'**audit_validation_finale** : même dossier racine (local ou SharePoint), même saisie des
communes et des ID, même journal, même fenêtre de rapport.

```
<racine>[/DepLAPOSTE]/Dep<XX>/<commune>/audit_*.xlsx
<racine>[/DepLAPOSTE]/Dep<XX>/<commune>/analyse/cas_analyse_<ID erreur>.pptx
```

## Quels PPT sont audités

Dans l'onglet **« Audit »** de chaque fichier audit, une ligne est **ciblée** quand :

| Colonne | Valeur exigée |
|---|---|
| `CDP` | `IA BABAYAGA` |
| `Auditeur` | `IA BABAYAGA` |

La comparaison **tient compte de la casse** : `IA Babayaga` ne compte pas. Seuls les espaces
en début et en fin de cellule sont ignorés, puisqu'ils ne se voient pas.

Le PPT d'une ligne est `cas_analyse_<ID erreur>.pptx`, comme dans bp_app. Plusieurs ID imm
peuvent partager un ID erreur, donc un même PPT. Il n'est alors lu qu'une fois, et son
résultat vaut pour chacune de ses lignes.

**Colonnes en double.** Certains fichiers audit ont deux colonnes « Auditeur » (AI
`Auditeur`, renseignée, et AX `auditeur`, vide) et deux « Audit ». L'outil retient la
**première** colonne dont l'en-tête est identique au libellé configuré. À défaut, il prend
la première égale en ignorant la casse et les espaces. Une lettre de colonne (`AI`) est
aussi acceptée.

## Avec image ou vierge ?

Seules les **diapositives** sont examinées : les logos des masques ne comptent pas.

| Statut | Signification |
|---|---|
| 🖼️ **Avec image** | au moins une vraie image (ou une image liée) |
| ⬜ **Sans image (vierge)** | aucune image, ou seulement le **cadre photo vide** du modèle |
| ❓ **PPT introuvable** | aucun `cas_analyse_<ID erreur>.pptx` (les verrous `~$…` sont ignorés) |
| ❌ **PPT illisible** | fichier corrompu, sans diapositive, ou au format `.ppt` 97-2003 |
| ∅ **Sans ID erreur** | ligne ciblée sans ID erreur : impossible de nommer son PPT |

Le modèle de bp_app (`pptx_template_vierge.pptx`) contient déjà un cadre photo, rempli
d'une image **entièrement blanche**. Un PPT généré sans photo contient donc bien une
image, mais vide. Une image est considérée comme vide dans trois cas :

- c'est l'image du modèle (empreinte connue) ;
- elle est unie (une seule couleur, à la compression JPEG près) ;
- elle est entièrement transparente.

Mesuré sur 7 706 PPT réels : 27 ont le cadre blanc, 7 679 une vraie vue satellite, aucun
cas ambigu. Une image que l'outil ne sait pas décoder (EMF, SVG…) compte comme une vraie
image : un PPT n'est jamais déclaré vierge sans avoir été examiné.

## Déroulé dans l'interface

1. **Dossier racine**
   - `📁 Dossier local (parcourir)` : le dossier choisi est mémorisé.
   - `🌐 Lien SharePoint (version serveur)` : par défaut, le dossier racine de bp_app
     (`…/Etude Cible/audit_SNA`). Le lien `:p:/r/…` de bp_app, l'adresse du dossier et la
     barre d'adresse du navigateur sont tous acceptés.
   - Case **📮 Communes La Poste** : tout est cherché sous `<racine>/DepLAPOSTE/`. Elle
     vaut pour la détection, les fichiers audit, les PPT et les liens d'ouverture.
     Changer cette case vide la liste des communes.
2. **Communes** : `🔍 Détecter toutes les communes`, `✏️ Renseigner…` (codes INSEE),
   `🎯 ID erreur…` ou `🆔 ID imm…` (audit limité aux ID collés ou chargés d'un fichier
   txt, csv ou xlsx). Comme dans audit_validation_finale, l'utilisateur ne choisit jamais
   de département.
   - **Formats d'ID imm reconnus** : `ID-<insee><suite>` (`ID-58006000005V` → 58006) et
     l'identifiant ARCEP `IMB/<insee>/<…>/<…>` (`IMB/04112/X/04L6` → 04112, segment entre
     le premier et le deuxième `/`). Casse et espaces autour des `/` sont tolérés.
   - Une valeur sans code INSEE lisible (ex. `SC-BAT-00LYL`) est signalée puis ignorée :
     sa commune ne peut pas être déduite. Il faut alors ajouter la commune à la main.
   - Un ID imm peut porter l'INSEE d'une commune voisine de celle dont le fichier audit le
     contient (24 cas sur 7 769 lignes réelles). L'outil le cherche dans la commune de son
     INSEE ; s'il n'y est pas, l'avertissement le rappelle.
3. **Audit et rapport** : `▶ Lancer l'audit` (journal en temps réel, `■ Arrêter`), puis le
   rapport s'ouvre. `⚙️ Règle et colonnes` règle les libellés des colonnes, la valeur
   attendue, l'onglet, la ligne d'en-tête et le sous-dossier des PPT (`analyse`).

   - Case **🔎 Contrôler seulement les colonnes « CDP » et « Auditeur »** : aucun PPT
     n'est listé ni lu, seul le fichier audit de chaque commune est ouvert (bien plus
     rapide). Voir [Contrôle CDP / Auditeur seul](#contrôle-cdp--auditeur-seul).

La configuration (source, lien, La Poste, case de contrôle, communes, réglages) est
conservée d'un lancement à l'autre dans `config_check_ppts.json`.

## Contrôle CDP / Auditeur seul

Case cochée, **toutes** les lignes du fichier audit qui portent un ID imm ou un ID erreur
sont reprises, chacune avec un **état de traitement** :

| État de traitement | Condition (casse comprise, espaces de bord ignorés) |
|---|---|
| `IA BABAYAGA` | « CDP » = `IA BABAYAGA` **et** « Auditeur » = `IA BABAYAGA` |
| `NON IA` | tous les autres cas ; le Détail donne la valeur en cause (ex. `Auditeur « IA Babayaga »`) |

La valeur attendue est celle de `⚙️ Règle et colonnes`. Les saisies d'ID (`🎯 ID erreur…`,
`🆔 ID imm…`) limitent aussi ce contrôle.

- **Rapport** : tuiles *IA BABAYAGA* / *NON IA*, colonnes du même nom par commune,
  colonne « État de traitement » et filtre *IA BABAYAGA* / *NON IA* sur les lignes. La
  copie porte sur les ID imm « IA BABAYAGA ». Il n'y a pas de PPT à ouvrir.
- **Exports** (`controle_ia_<date>.xlsx` / `.csv`) : le CSV et l'onglet **IA BABAYAGA**
  contiennent les lignes « IA BABAYAGA » avec **toutes les colonnes du fichier audit**.
  Le classeur ajoute **Synthèse**, **Toutes les lignes** (IA BABAYAGA et NON IA) et
  **Communes**. Une ligne exportée commence par `Dép. · Commune · ID imm · ID erreur ·
  Ligne · Analyse nombre de Logement · CDP · Auditeur · État de traitement · Fichier
  audit`.

## Rapport

- **Tuiles** : communes auditées, lignes ciblées, avec image, vierges,
  introuvables / illisibles, avec une barre de répartition.
- **Tableau des communes** : Dép., Commune, Lignes, PPT, Avec image, Vierges, Manquants,
  État. Il est triable, avec une recherche (commune, ID imm ou ID erreur) et un filtre par
  état.
- **Sélectionnez une commune** : une ligne par ID imm ciblé, avec **ID imm, ID erreur,
  Ligne, Analyse nombre de Logement, CDP, Auditeur, Statut PPT** et Détail. Un filtre permet de n'afficher que les
  vierges, les PPT avec image ou les manquants.
  - **Un clic sur une ligne ouvre son PPT** : PowerPoint pour un dossier local,
    PowerPoint Online via le lien `:p:/r/…?web=1` de bp_app pour SharePoint.
  - La case « Ouvrir le PPT au clic » coupe ce comportement. `Entrée` ou `▶ Ouvrir le
    PPT` ouvrent la ligne sélectionnée, et `📄 Fichier audit` ouvre l'Excel.
- **Copie des ID imm à PPT vierge** : pour la commune sélectionnée, pour les communes
  affichées, ou pour les lignes sélectionnées (`Ctrl+C`). Le séparateur est au choix.

## Exports

| Format | Contenu |
|---|---|
| `📊 Excel` (.xlsx) | Quatre onglets, tous avec en-têtes figés, filtres et statuts colorés : **Synthèse** (source, règle, indicateurs), **PPT vierges** (toutes les colonnes), **Lignes auditées** (toutes les lignes ciblées, quel que soit le statut) et **Communes**. |
| `📑 CSV` | Les lignes à **PPT vierge**, avec toutes les colonnes. Séparateur `;`, UTF-8 avec BOM : le fichier s'ouvre directement dans Excel. |

Une ligne exportée contient d'abord `Dép. · Commune · ID imm · ID erreur · Ligne · Analyse nombre de Logement · CDP ·
Auditeur · Statut PPT · Détail · Lien PPT · Fichier audit`, puis **toutes les colonnes du
fichier audit**. D'une commune à l'autre, ces colonnes sont alignées par leur libellé. Un
en-tête en double porte sa lettre : `auditeur (AX)`.

## SharePoint

La connexion est celle d'audit_validation_finale. `🔗 Se connecter` ouvre Microsoft Edge
sur un profil réservé à l'outil (`%LOCALAPPDATA%\CheckEmptyPpts\navigateur`), où l'on
s'identifie normalement. L'outil interroge ensuite l'API SharePoint avec cette session :
les connexions suivantes se font sans fenêtre. Si le poste ne joint pas SharePoint
directement (proxy, inspection SSL), les appels passent par la page ouverte dans Edge.
`🚪 Oublier` efface la session. Sans Edge ni Chrome, l'outil tente l'accès WebDAV.

**Lecture des PPT par plages.** Chaque PPT pèse environ 2,1 Mo, car le modèle embarque
tous ses masques. L'outil n'en télécharge que la fin de l'archive, la diapositive et
l'image du cadre, grâce à l'en-tête HTTP `Range` : **2 requêtes et environ 130 Ko par
PPT au lieu de 2 Mo**, soit environ 16 fois moins. Si le serveur ignore `Range`, le
fichier est lu en entier, sans erreur.

**Gros volumes et coupures réseau.** Une requête qui échoue pour une raison passagère
(réseau ou DNS coupé, VPN, délai dépassé, limitation de débit SharePoint 429 avec
`Retry-After`, erreurs 5xx) est relancée jusqu'à 6 fois en environ 1 min 40. Si le
serveur reste injoignable, l'audit **se met en pause** : SharePoint est sondé toutes les
15 s, et les communes interrompues sont relancées dès que le réseau revient. Un échec
réseau n'est jamais compté comme un PPT « illisible ». Après 15 min de coupure, les
communes restantes sont marquées « non auditées », et l'outil propose de les relancer
en fin d'audit ; leurs résultats sont alors ajoutés au rapport existant. La liste des
communes et des fichiers n'est lue qu'une fois par audit.

**Connexion « par le navigateur » sur des milliers de communes.** Les requêtes passent
alors par l'onglet SharePoint d'Edge.

- Au plus 6 requêtes partent à la fois.
- L'onglet n'est jamais mis en veille, ni ralenti, même dans une fenêtre réduite.
- « TypeError: Failed to fetch » est une **coupure** : la requête est relancée, puis
  l'audit se met en pause.
- Après 3 échecs d'affilée, l'onglet est rechargé, au plus une fois toutes les 30 s.
- Un onglet en erreur (`chrome-error://`, onglet vide) est renvoyé vers SharePoint.

Si le navigateur est fermé, ou si la session expire (session vérifiée 3 fois, à 10 s
d'écart) :

- l'audit s'arrête proprement ;
- les communes restantes sont marquées « non auditées : session SharePoint perdue — à
  relancer » ;
- après « 🔗 Se connecter », l'outil propose de les relancer et ajoute leurs résultats au
  rapport.

Un refus d'accès sur un seul dossier (droits) ne concerne que cette commune.

Si l'antivirus ou OneDrive tient un instant le fichier de configuration, son enregistrement
est réessayé.

**Erreurs imprévues.** Une erreur inattendue ne fige plus l'outil : elle est affichée
dans le journal (« ❌ Erreur imprévue… ») et sa trace complète est ajoutée à
`erreurs_check_ppts.log`, à côté de `config_check_ppts.json`. C'est ce fichier qu'il faut
transmettre en cas de souci.

L'outil ne fait que **lire** : il n'écrit jamais sur SharePoint. L'accès conditionnel de
l'organisation (« téléchargement interdit depuis cet appareil ») est signalé une seule
fois, avec la marche à suivre.

## Installation et lancement

```powershell
py -3.14 -m venv .venv
.venv\Scripts\python -m pip install openpyxl pillow pytest
.venv\Scripts\python main.py
```

Pillow permet de reconnaître une image unie quelconque. Sans lui, seul le cadre blanc du
modèle de bp_app est reconnu.

## Structure

```
check_empty_ppts/
├── main.py                      # point d'entrée
├── cep/
│   ├── constantes.py            #   SP_BASE, Dep<XX>, DepLAPOSTE, analyse/, nommage des PPT, IA BABAYAGA
│   ├── chemins.py, config.py    #   config_check_ppts.json
│   ├── erreurs.py               #   journal des erreurs imprévues (erreurs_check_ppts.log)
│   ├── models/                  #   ColonnesCible (règle de ciblage) · SourceAudit · LigneCible,
│   │                            #   AnalysePpt, AuditCommune, RapportAudit, StatutPpt
│   ├── services/                #   logique métier, sans Tkinter
│   │   ├── arborescence.py      #     chemins locaux / serveur, option La Poste, lien « :p:/r … ?web=1 »
│   │   ├── acces.py             #     même interface : dossier local / WebDAV ou API SharePoint
│   │   ├── detection.py         #     saisie et vérification des communes et des ID
│   │   ├── identifiants.py      #     ID erreur / ID imm (ID-…, IMB/…) → commune
│   │   ├── lecture_excel.py     #     onglet « Audit » en un passage (repli openpyxl), en-têtes en double
│   │   ├── lecture_rapide.py    #     lecture XML en flux (reprise de complete_excel_files)
│   │   ├── analyse_ppt.py       #     image ou vierge (cadre vide du modèle, image unie)
│   │   ├── lecture_distante.py  #     fichier SharePoint lu par plages HTTP
│   │   ├── sharepoint.py        #     connexion (navigateur, repli WebDAV)
│   │   ├── sharepoint_rest.py   #     API SharePoint en lecture
│   │   ├── navigateur.py        #     Edge piloté (profil dédié)
│   │   ├── import_liste.py      #     communes / ID depuis txt, csv, xlsx
│   │   ├── audit.py             #     orchestration (threads communes + threads PPT)
│   │   └── export.py            #     écriture XLSX / CSV, ouverture des fichiers et liens
│   ├── views/                   #   presentation.py (formats, états) · rapport_tableur.py (XLSX, CSV)
│   └── ui/                      #   Tkinter : application.py · fenetre_rapport.py · composants.py · theme.py
└── tests/                       # pytest : PPT, lecture Excel, audit local, faux SharePoint, exports, interface
```

## Tests

```powershell
.venv\Scripts\python -m pytest
```

Les tests couvrent :

- la détection d'image : photo, cadre blanc, aucune image, image liée, image transparente,
  format non décodable, le vrai modèle de bp_app ;
- la règle de ciblage, casse comprise, et les colonnes « Auditeur » en double ;
- le repli openpyxl, qui donne le même résultat que la lecture rapide ;
- l'audit de bout en bout : PPT partagés, PPT manquant, verrou `~$`, ligne sans ID erreur,
  PPT rangé dans le dossier de la commune, La Poste, ID saisis hors règle ou absents ;
- un **faux serveur SharePoint** : même résultat qu'en local, liens `:p:/r`, lecture par
  plages, serveur sans `Range`, téléchargement interdit ;
- un **audit de 4 000 communes** par un faux relais navigateur, avec des coupures
  « Failed to fetch » en plein audit : aucune commune en échec, aucun PPT « illisible » ;
  navigateur fermé en cours d'audit : communes restantes « à relancer » ;
- les exports et la configuration ;
- l'interface pilotée : détection, audit, rapport, clic sur une ligne qui ouvre le PPT,
  filtre, copie, exports.

Sur le jeu réel `Desktop/AUDIT_PPTS` (747 communes, 7 706 PPT), l'audit prend **9 s** en
local et trouve :

- 4 652 lignes ciblées ;
- 4 600 PPT avec image ;
- 16 PPT vierges ;
- 27 PPT introuvables ;
- 9 lignes sans ID erreur.

## Limites

- Le format `.ppt` (PowerPoint 97-2003) n'est pas lu : il est signalé « PPT illisible ».
- Les replis « via Excel » d'audit_validation_finale ne sont pas repris, puisqu'Excel
  n'ouvre pas les PPT. Sans navigateur ni WebDAV, synchronisez la bibliothèque OneDrive
  et choisissez « Dossier local ».
- Le rapport est une photographie : relancez l'audit après avoir complété des PPT.
