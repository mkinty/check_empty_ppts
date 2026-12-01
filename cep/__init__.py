"""Audit des PPT « cas d'analyse » : avec image, ou vierges ?

Pour chaque fichier audit d'une commune, les lignes dont **CDP** et **Auditeur**
valent exactement « IA BABAYAGA » (casse comprise) désignent un PPT à
contrôler :

    <racine>[/DepLAPOSTE]/Dep<XX>/<commune>/audit_*.xlsx
    <racine>[/DepLAPOSTE]/Dep<XX>/<commune>/analyse/cas_analyse_<ID erreur>.pptx

Le PPT est ouvert et classé : **avec image**, **vierge** (aucune image, ou le
cadre photo du modèle resté vide), **introuvable** ou **illisible**.

Le package est découpé en couches indépendantes, comme audit_validation_finale :

    cep.constantes → arborescence (Dep<XX>, DepLAPOSTE, analyse), nommage des PPT
    cep.chemins    → emplacement des fichiers de configuration
    cep.config     → chargement / sauvegarde des réglages
    cep.models     → structures de données (colonnes, source, résultats, rapport)
    cep.services   → logique métier, sans aucune dépendance à l'interface
    cep.views      → rendu du rapport (formats partagés, classeur Excel, CSV)
    cep.ui         → interface graphique Tkinter
"""

__version__ = "1.0.0"
