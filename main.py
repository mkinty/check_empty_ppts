"""
Point d'entrée — Audit des PPT avec / sans image (Projet SNA)

Pour chaque commune, les lignes du fichier audit dont « CDP » et « Auditeur »
valent « IA BABAYAGA » désignent un PPT ``analyse/cas_analyse_<ID erreur>.pptx`` :
l'outil dit s'il contient une image ou s'il est vierge, puis exporte les ID imm
à PPT vierge (Excel, CSV).

Usage :
    python main.py
"""

from cep.ui.application import Application


def main() -> None:
    Application().mainloop()


if __name__ == "__main__":
    main()
