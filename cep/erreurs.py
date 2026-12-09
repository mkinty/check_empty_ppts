"""Journal des erreurs imprévues : l'outil ne s'arrête plus en silence.

Toute exception non rattrapée (fil de l'interface Tk, threads de travail, programme
principal) est écrite avec sa trace dans ``erreurs_check_ppts.log`` (à côté de la
configuration), puis signalée dans l'interface. C'est ce fichier qu'il faut regarder
(ou transmettre) quand « l'outil se plante ».
"""

from __future__ import annotations

from datetime import datetime
import os
import sys
import threading
import traceback

from . import chemins

_VERROU = threading.Lock()
TAILLE_MAX = 2_000_000          # au-delà, le journal repart de zéro (gardé en .1)


def consigner(exc: BaseException | None = None, contexte: str = "", trace: str | None = None) -> str:
    """Écrit l'erreur dans le journal ; renvoie un résumé d'une ligne. Ne lève jamais."""
    if trace is None:
        trace = "".join(traceback.format_exception(exc)) if exc is not None else traceback.format_exc()
    resume = f"{type(exc).__name__}: {exc}" if exc is not None else trace.strip().splitlines()[-1]
    try:
        with _VERROU:
            if os.path.exists(chemins.JOURNAL_ERREURS) and os.path.getsize(chemins.JOURNAL_ERREURS) > TAILLE_MAX:
                os.replace(chemins.JOURNAL_ERREURS, chemins.JOURNAL_ERREURS + ".1")
            with open(chemins.JOURNAL_ERREURS, "a", encoding="utf-8") as f:
                f.write(f"\n=== {datetime.now():%Y-%m-%d %H:%M:%S} — {contexte or 'erreur'} "
                        f"(thread {threading.current_thread().name}) ===\n{trace}")
    except Exception:  # noqa: BLE001 — le journal ne doit jamais faire planter l'outil
        pass
    return resume


def installer(signaler=None) -> None:
    """Branche le journal sur les exceptions non rattrapées (programme et threads).
    ``signaler(résumé)`` : affichage dans l'interface (appelé depuis n'importe quel thread)."""
    precedent_sys = sys.excepthook

    def crochet_sys(type_, valeur, tb):
        resume = consigner(valeur, "exception non rattrapée", "".join(traceback.format_exception(type_, valeur, tb)))
        if signaler:
            signaler(resume)
        precedent_sys(type_, valeur, tb)

    def crochet_thread(args):
        if args.exc_type is SystemExit:
            return
        resume = consigner(args.exc_value, f"thread {getattr(args.thread, 'name', '?')}",
                           "".join(traceback.format_exception(args.exc_type, args.exc_value, args.exc_traceback)))
        if signaler:
            signaler(resume)

    sys.excepthook = crochet_sys
    threading.excepthook = crochet_thread
