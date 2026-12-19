#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
===============================================================================
 NPS -> Oneteam : robot de reporting automatique
===============================================================================

A LANCER SUR VOTRE PC WINDOWS (la ou vivent la session SSO Qualtrics et Oneteam).

Ce que fait le script :
  1. Ouvre UNE fois un navigateur (profil persistant) sur le dashboard Qualtrics.
     Vous vous connectez en SSO la 1re fois -> la session est memorisee.
     La page reste ouverte toute la journee.
  2. Scheduler interne (fuseau Africa/Casablanca) :
       - Rapport "matinal" une fois par jour (par defaut 08:00) :
            J-1 / MTD (mois en cours) / Semaine en cours
            x  Global + Wave 1 + Wave 2 + Wave 3
            -> NPS par vague (global) + NPS par agent.
       - Mise a jour "horaire" chaque heure de 08:00 a 19:00 :
            NPS du jour (global) + NPS par agent.
  3. Pour chaque envoi : remplit une maquette Excel (.xlsx), en exporte une
     image (capture), et la poste dans Oneteam (canal "NPS Daily").

Extraction fiable : on utilise le menu "..." -> "Afficher les donnees" de chaque
widget (table paginee complete), donc on recupere TOUS les agents / commentaires.

-------------------------------------------------------------------------------
INSTALLATION (une seule fois) :
    py -m pip install -r requirements.txt
    py -m playwright install chromium

PREMIER LANCEMENT (calibrage + login SSO) :
    py nps_bot.py --inspect
      -> connectez-vous en SSO dans la fenetre, puis le script vous montre ce
         qu'il detecte. Ajustez si besoin la section SELECTORS plus bas.

TESTS MANUELS :
    py nps_bot.py --once-hourly      (une mise a jour horaire tout de suite)
    py nps_bot.py --once-morning     (un rapport matinal complet tout de suite)

EN PRODUCTION (laisser tourner toute la journee) :
    py nps_bot.py --run
===============================================================================
"""

from __future__ import annotations

import argparse
import datetime as dt
import logging
import os
import re
import sys
import time
import traceback
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

# ----------------------------------------------------------------------------
# Fuseau horaire (Maroc). zoneinfo est inclus dans Python >= 3.9.
# ----------------------------------------------------------------------------
try:
    from zoneinfo import ZoneInfo
    TZ = ZoneInfo("Africa/Casablanca")
except Exception:  # pragma: no cover - fallback si tzdata absent
    TZ = dt.timezone(dt.timedelta(hours=1))  # Maroc = UTC+1 (approx.)

# ----------------------------------------------------------------------------
# Imports "lourds" rendus optionnels : le fichier compile meme hors Windows.
# Les vrais imports echouent uniquement a l'execution si non installes.
# ----------------------------------------------------------------------------
try:
    from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
    HAS_PLAYWRIGHT = True
except Exception:
    HAS_PLAYWRIGHT = False
    PWTimeout = Exception  # type: ignore

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except Exception:
    HAS_OPENPYXL = False


# ===========================================================================
#  CONFIG  -  ajustez ces valeurs selon votre environnement
# ===========================================================================
@dataclass
class Config:
    # --- Qualtrics ---------------------------------------------------------
    dashboard_url: str = (
        "https://leroymerlinglobal.qualtrics.com/reporting-dashboard/web/"
        "6298ae8c01215500110b3b39/pages/"
        "Page_4f410c1e-0662-41c1-af13-6752c54c0c26/view"
    )
    # Dossier de profil Chromium persistant (garde la session SSO).
    user_data_dir: str = str(Path.home() / ".nps_oneteam" / "chromium_profile")
    headless: bool = False  # SSO -> on garde la fenetre visible
    nav_timeout_ms: int = 60_000
    # Temps d'attente apres un changement de filtre (rechargement du widget)
    settle_seconds: float = 3.5

    # --- Filtres enregistres (menu "NPS - Rabat v" en haut a gauche) -------
    saved_filter_global: str = "NPS - Rabat"
    saved_filters_waves: dict[str, str] = field(default_factory=lambda: {
        "Wave 1": "Wave 1",
        "Wave 2": "Wave 2",
        "Wave 3": "Wave 3",
    })
    # Site AGENT a rapporter : la GRANDE jauge melange tous les sites
    # (RABAT + VRV + WSQ). Le vrai NPS Rabat est la ligne 'RABAT' du tableau
    # "Indicateurs cles par site". On lit donc le NPS sur cette ligne.
    site_agent_value: str = "RABAT"
    prefer_site_nps: bool = True   # True : NPS = ligne site ; repli = jauge

    # --- Libelles du menu "Date" ------------------------------------------
    date_label_yesterday: str = "Hier"          # J-1
    date_label_mtd: str = "Ce mois-ci"          # MTD
    date_label_week: str = "Cette semaine"      # Semaine en cours
    date_label_today: str = "Aujourd'hui"       # Journee en cours (horaire)

    # --- Titres des widgets (tels qu'affiches sur le dashboard) -----------
    widget_nps_gauge: str = "NPS"                               # jauge principale
    widget_agents: str = "Indicateurs clés par collaborateur"  # table par agent
    widget_comments: str = "Commentaires clients"              # retours clients

    # --- Annuaire agents (LDAP -> Nom, Prenom, Vague) ---------------------
    agents_csv: str = str(Path(__file__).resolve().parent / "agents.csv")

    # --- Commentaires ------------------------------------------------------
    # Nb max de commentaires lus dans le panneau.
    comments_limit: int = 60
    # Ouvrir "Afficher l'enregistrement complet" pour recuperer l'agent (LDAP)
    # et le verbatim complet. Borne par comments_deep_limit (couteux).
    comments_deep: bool = True
    comments_deep_limit: int = 15

    # --- Planification (heures locales Maroc) -----------------------------
    morning_hour: int = 8          # heure du rapport matinal
    morning_minute: int = 0
    hourly_start: int = 8          # 1re mise a jour horaire
    hourly_end: int = 19           # derniere mise a jour horaire (incluse)
    poll_seconds: int = 20         # frequence de verification de l'horloge

    # --- Sorties -----------------------------------------------------------
    # Dossier "reports" cree a cote du script (facile a retrouver).
    out_dir: str = str(Path(__file__).resolve().parent / "reports")

    # --- Oneteam (envoi) ---------------------------------------------------
    # Mettre a True pour tenter l'envoi auto dans Oneteam (focus fenetre +
    # collage image + Entree). Si False : l'image est copiee dans le presse-
    # papier + enregistree, et vous collez avec Ctrl+V dans le canal.
    oneteam_autosend: bool = True
    # Sous-chaine du titre de la fenetre Oneteam (adapter si besoin).
    oneteam_window_title: str = "Ever"
    # Nom du canal cible (pour rappel/notification ; la selection du canal
    # n'est pas automatisee : gardez le canal "NPS Daily" ouvert dans Oneteam).
    oneteam_channel: str = "NPS Daily"
    # Petite pause avant collage (laisser la fenetre prendre le focus).
    oneteam_focus_pause: float = 1.2
    # Si False : focalise la fenetre + colle l'image mais N'APPUIE PAS sur
    # Entree (vous verifiez que l'image est dans le bon canal puis validez
    # vous-meme). Sert au premier test "a blanc" de l'envoi clavier/souris.
    oneteam_send_enter: bool = True
    # --- Ciblage du clic dans la fenetre Oneteam (EverTeam via Citrix) -----
    # Positions exprimees en FRACTION de la fenetre (0..1), donc robustes a la
    # taille. Mesurees sur une fenetre EverTeam ~985x785.
    # Zone de saisie du message (ou l'on clique avant de coller) :
    oneteam_input_rel_x: float = 0.50
    oneteam_input_rel_y: float = 0.84
    # Bouton d'envoi (l'avion en papier bleu, en bas a droite) :
    oneteam_send_rel_x: float = 0.93
    oneteam_send_rel_y: float = 0.90
    # Citrix est lent : attente apres Ctrl+V pour laisser l'image s'uploader.
    oneteam_paste_wait: float = 3.5
    # Valider en cliquant le bouton d'envoi plutot qu'avec la touche Entree.
    oneteam_click_send_button: bool = False
    # Apres l'envoi, remettre la souris ou elle etait + rendre le focus a la
    # fenetre qui etait active : moins d'interruption quand on travaille.
    oneteam_restore_mouse: bool = True
    oneteam_restore_focus: bool = True
    # Fiabilite : maximiser la fenetre Oneteam avant l'envoi -> geometrie
    # constante, donc le clic sur la zone de saisie atterrit toujours au bon
    # endroit (sinon un 2e envoi echoue si la fenetre a bouge/retreci entre-temps).
    oneteam_maximize_before_send: bool = True
    # Capture d'ecran de diagnostic apres collage et apres envoi (reports\) :
    # permet de VOIR si l'image est bien arrivee dans le canal en cas d'echec.
    oneteam_debug_screenshot: bool = True
    # Titres de fenetres a NE JAMAIS prendre pour Oneteam (ex. la console du
    # robot s'intitule "Robot NPS - Oneteam ..." et contient donc "Oneteam").
    oneteam_window_exclude: tuple[str, ...] = (
        "robot nps", "nps_bot", "python", "cmd.exe", "powershell",
        "invite de commande", "terminal", "windows powershell",
        "tableau de bord xm", "qualtrics",
    )

    def __post_init__(self) -> None:
        Path(self.out_dir).mkdir(parents=True, exist_ok=True)
        Path(self.user_data_dir).mkdir(parents=True, exist_ok=True)


CFG = Config()


# ===========================================================================
#  SELECTORS  -  reglage fin du DOM (ajustez apres un "--inspect")
# ===========================================================================
# On privilegie des locateurs par TEXTE (robustes aux changements de classes).
SELECTORS = {
    # Element present uniquement quand le dashboard est charge (detection login).
    "ready_marker_text": "Vue détaillée Foundever",
    # Pilule/bouton du filtre Date (on clique dessus pour ouvrir le menu).
    "date_pill_text": "Date",
    # Dropdown des filtres enregistres (haut gauche).
    "saved_filter_button_text": "NPS - Rabat",
    # Dans le menu Date : le selecteur de periode affiche "Ce mois-ci v".
    "date_period_select_hint": "Ce mois-ci",
    # Menu "..." d'un widget : bouton d'options.
    "widget_more_aria": "Options",          # aria-label possible
    "widget_more_text": "...",              # fallback texte
    # Entree du menu contextuel d'un widget.
    "show_data_text": "Afficher les données",
    # Modale "Afficher les donnees".
    "modal_next_text": "",                  # bouton suivant (souvent une fleche)
    "modal_close_aria": "Close",
    # --- Commentaires clients ---
    # Entree du menu "..." d'un commentaire.
    "comment_full_record_text": "Afficher l'enregistrement complet",
    # Titre de la modale "Registre complet".
    "full_record_title": "Registre complet",
    # Bouton de fermeture de "Registre complet".
    "full_record_close_text": "Clôturer",
    # Dans "Registre complet" : libelle de la ligne qui contient le LDAP agent.
    "record_agent_label": "Nom AGENT",
    # Libelle du verbatim (reponse ouverte). Adapter apres --inspect si besoin.
    "record_verbatim_label": "Q5",
}


# ===========================================================================
#  LOGGING
# ===========================================================================
LOG_PATH = Path(CFG.out_dir) / "nps_bot.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(LOG_PATH, encoding="utf-8"),
    ],
)
log = logging.getLogger("nps_bot")


def now_tz() -> dt.datetime:
    return dt.datetime.now(TZ)


def deaccent(s: str) -> str:
    """Enleve les accents pour comparer les libelles de maniere robuste."""
    repl = (
        ("é", "e"), ("è", "e"), ("ê", "e"), ("ë", "e"),
        ("à", "a"), ("â", "a"), ("î", "i"), ("ï", "i"),
        ("ô", "o"), ("ö", "o"), ("ù", "u"), ("û", "u"), ("ü", "u"),
        ("ç", "c"), ("É", "E"), ("È", "E"), ("À", "A"),
    )
    for a, b in repl:
        s = s.replace(a, b)
    return s


def parse_number(txt: str | None) -> float | None:
    """Extrait le premier nombre (gere virgule decimale et %, espaces)."""
    if not txt:
        return None
    t = txt.strip().replace(" ", " ").replace("%", "")
    m = re.search(r"-?\d+(?:[.,]\d+)?", t)
    if not m:
        return None
    try:
        return float(m.group(0).replace(",", "."))
    except ValueError:
        return None


# --- Recherche de texte insensible aux accents et a la casse (XPath) --------
# Tables de pliage (meme longueur) pour XPath translate().
_TR_SRC = "ABCDEFGHIJKLMNOPQRSTUVWXYZÀÂÄÉÈÊËÎÏÔÖÙÛÜÇàâäéèêëîïôöùûüç"
_TR_DST = "abcdefghijklmnopqrstuvwxyzaaaeeeeiioouuucaaaeeeeiioouuuc"
_FOLD = str.maketrans(_TR_SRC, _TR_DST)


def fold(s: str | None) -> str:
    """Minuscule + sans accents (cote Python)."""
    return (s or "").translate(_FOLD)


def _xp_translate() -> str:
    return f'translate(normalize-space(.),"{_TR_SRC}","{_TR_DST}")'


def xpath_leaf_contains(needle: str) -> str:
    """XPath : element le plus interne contenant `needle` (accents/casse ignores)."""
    f = fold(needle)
    t = _xp_translate()
    return (f'xpath=//*[contains({t},"{f}")]'
            f'[not(.//*[contains({t},"{f}")])]')


def xpath_any_contains(needle: str) -> str:
    f = fold(needle)
    return f'xpath=//*[contains({_xp_translate()},"{f}")]'


def xpath_leaf_equals(needle: str) -> str:
    """XPath : element le plus interne dont le texte EGALE `needle` (accents/casse)."""
    f = fold(needle)
    t = _xp_translate()
    return f'xpath=//*[{t}="{f}"][not(.//*[{t}="{f}"])]'


# ===========================================================================
#  ANNUAIRE AGENTS (LDAP -> Nom, Prenom, Vague)
# ===========================================================================
@dataclass
class AgentInfo:
    ldap: str
    nom: str
    prenom: str
    wave: str

    @property
    def display(self) -> str:
        nom = self.nom.strip()
        prenom = self.prenom.strip()
        full = f"{nom} {prenom}".strip()
        return full if full else self.ldap


class AgentDirectory:
    """Charge agents.csv et resout un LDAP en Nom/Prenom/Vague."""

    def __init__(self, csv_path: str) -> None:
        self._by_ldap: dict[str, AgentInfo] = {}
        self._load(csv_path)

    def _load(self, csv_path: str) -> None:
        import csv
        p = Path(csv_path)
        if not p.exists():
            log.warning("Annuaire agents introuvable: %s (affichage LDAP brut).",
                        csv_path)
            return
        try:
            with p.open(encoding="utf-8-sig", newline="") as f:
                reader = csv.DictReader(f)
                for row in reader:
                    ldap = (row.get("ldap") or "").strip()
                    if not ldap or ldap.startswith("#"):
                        continue
                    self._by_ldap[ldap] = AgentInfo(
                        ldap=ldap,
                        nom=(row.get("nom") or "").strip(),
                        prenom=(row.get("prenom") or "").strip(),
                        wave=str(row.get("wave") or "").strip(),
                    )
            log.info("Annuaire agents charge : %d agents.", len(self._by_ldap))
        except Exception as e:  # noqa: BLE001
            log.warning("Lecture annuaire agents echouee: %s", e)

    def get(self, ldap: str) -> AgentInfo | None:
        return self._by_ldap.get((ldap or "").strip())

    def name(self, ldap: str) -> str:
        info = self.get(ldap)
        return info.display if info else (ldap or "").strip()

    def wave(self, ldap: str) -> str:
        info = self.get(ldap)
        return info.wave if info else ""


# Instance globale (chargee au demarrage).
DIRECTORY = AgentDirectory(CFG.agents_csv)


# ===========================================================================
#  STRUCTURES DE DONNEES
# ===========================================================================
@dataclass
class AgentRow:
    ldap: str
    score_nps: float | None
    csat: float | None
    csat_agent: float | None
    taux_resolution: float | None
    nb_participations: float | None
    raw: dict[str, str] = field(default_factory=dict)


@dataclass
class CommentRow:
    note: str
    magasin: str
    region: str
    anciennete: str
    texte: str
    agent_ldap: str = ""
    agent_nom: str = ""
    csat_agent: str = ""
    resolution: str = ""
    extra: dict[str, str] = field(default_factory=dict)


@dataclass
class ScopeSnapshot:
    scope: str            # "Global", "Wave 1", ...
    period: str           # "J-1", "MTD", ...
    nps_global: float | None
    agents: list[AgentRow] = field(default_factory=list)
    comments: list[CommentRow] = field(default_factory=list)
    nps_delta: float | None = None   # variation vs semaine precedente (+/-)


# ===========================================================================
#  SCRAPER QUALTRICS (Playwright, page persistante)
# ===========================================================================
class QualtricsDashboard:
    def __init__(self, cfg: Config) -> None:
        if not HAS_PLAYWRIGHT:
            raise RuntimeError(
                "Playwright non installe. Faites : "
                "py -m pip install playwright && py -m playwright install chromium"
            )
        self.cfg = cfg
        self._pw = None
        self._ctx = None
        self.page = None

    # --- cycle de vie ------------------------------------------------------
    def start(self) -> None:
        log.info("Lancement du navigateur (profil persistant)...")
        self._pw = sync_playwright().start()
        self._ctx = self._pw.chromium.launch_persistent_context(
            user_data_dir=self.cfg.user_data_dir,
            headless=self.cfg.headless,
            viewport={"width": 1920, "height": 1080},
            args=["--start-maximized"],
        )
        self.page = self._ctx.pages[0] if self._ctx.pages else self._ctx.new_page()
        self.page.set_default_timeout(self.cfg.nav_timeout_ms)
        self.goto_dashboard()

    def stop(self) -> None:
        try:
            if self._ctx:
                self._ctx.close()
        finally:
            if self._pw:
                self._pw.stop()

    def goto_dashboard(self) -> None:
        log.info("Ouverture du dashboard...")
        self.page.goto(self.cfg.dashboard_url, wait_until="domcontentloaded")
        self.ensure_ready()

    def ensure_ready(self) -> None:
        """Attend que le dashboard soit charge ; sinon demande le login SSO."""
        marker = SELECTORS["ready_marker_text"]
        deadline = time.time() + 300  # 5 min pour se connecter si besoin
        asked = False
        while time.time() < deadline:
            try:
                # Marqueur = titre de page OU presence du widget NPS.
                if (self._text_present(marker)
                        or self._text_present(self.cfg.widget_nps_gauge)):
                    log.info("Dashboard pret.")
                    self._wait_settle()
                    self.reveal_widgets()
                    return
            except Exception:
                pass
            if not asked:
                log.warning(
                    ">>> Connectez-vous en SSO dans la fenetre si besoin. "
                    "J'attends que le dashboard s'affiche..."
                )
                asked = True
            time.sleep(2)
        raise RuntimeError("Dashboard non charge (timeout). Verifiez le SSO/URL.")

    # --- utilitaires bas niveau -------------------------------------------
    def _wait_settle(self) -> None:
        try:
            self.page.wait_for_load_state("networkidle", timeout=15_000)
        except PWTimeout:
            pass
        time.sleep(self.cfg.settle_seconds)

    def _leaf(self, text: str):
        """Locateur du texte `text`. Natif (rapide) d'abord, XPath en secours."""
        # 1) Rapide : get_by_text natif (accents respectes -> libelles config OK).
        try:
            loc = self.page.get_by_text(text, exact=False)
            if loc.count() > 0:
                return loc
        except Exception:
            pass
        # 2) Secours lent, insensible aux accents (rarement necessaire).
        try:
            loc = self.page.locator(xpath_leaf_contains(text))
            return loc if loc.count() > 0 else None
        except Exception:
            return None

    def _text_present(self, text: str) -> bool:
        for attempt in range(2):
            try:
                loc = self.page.get_by_text(text, exact=False).first
                if loc.is_visible(timeout=1200):
                    return True
            except Exception:
                pass
            if attempt == 0:
                self.reveal_widgets()
        return False

    def _click_text(self, text: str, exact: bool = False, timeout: int = 8000) -> bool:
        # Natif (rapide) d'abord, puis XPath insensible aux accents en secours.
        for getter in (
            lambda: self.page.get_by_text(text, exact=exact).first,
            lambda: self.page.locator(xpath_leaf_contains(text)).first,
        ):
            try:
                loc = getter()
                loc.scroll_into_view_if_needed(timeout=2500)
                loc.click(timeout=timeout)
                return True
            except Exception as e:  # noqa: BLE001
                log.debug("clic '%s' echoue: %s", text, e)
        return False

    def reveal_widgets(self) -> None:
        """Fait defiler toute la page pour forcer le rendu des widgets lazy."""
        try:
            prev = -1
            for _ in range(14):
                h = self.page.evaluate("() => document.body.scrollHeight")
                self.page.evaluate("() => window.scrollTo(0, document.body.scrollHeight)")
                time.sleep(0.5)
                if h == prev:
                    break
                prev = h
            self.page.evaluate("() => window.scrollTo(0, 0)")
            time.sleep(0.4)
        except Exception as e:  # noqa: BLE001
            log.debug("reveal_widgets: %s", e)

    # --- filtres -----------------------------------------------------------
    def select_saved_filter(self, name: str) -> None:
        """Applique un filtre enregistre via le bouton 'Filtres' (haut gauche).

        Le menu deroulant du bouton 'Filtres' liste : Enregistrer sous... /
        Enregistrer / Wave 1 / Wave 2 / Wave 3 / NPS - Rabat / Gerer les
        filtres enregistres. On ouvre ce menu puis on clique l'entree `name`.
        """
        log.info("Filtre enregistre -> %s", name)
        for attempt in range(3):
            # Nettoyer tout overlay laisse par un snapshot precedent (popover
            # Date, modale 'registre complet' des commentaires) : sinon le
            # combobox 'Filtres' ne se rouvre pas aux appels suivants.
            self._dismiss_overlays()
            self._ensure_filters_visible()
            if not self._open_filters_menu():
                log.debug("Menu 'Filtres' non ouvert (essai %d).", attempt + 1)
                time.sleep(0.6)
                continue
            if self._click_saved_filter_entry(name):
                self._wait_settle()
                return
            try:
                self.page.keyboard.press("Escape")
            except Exception:
                pass
            time.sleep(0.5)
        log.warning("Filtre enregistre '%s' : application incertaine.", name)
        self._wait_settle()

    def _dismiss_overlays(self) -> None:
        """Ferme les popovers/modales residuels et remonte en haut de page."""
        # Bouton 'Cloturer' d'une modale 'registre complet' encore ouverte.
        try:
            btn = self.page.get_by_text("Clôturer", exact=False).first
            if btn.is_visible(timeout=400):
                btn.click(timeout=1500)
                time.sleep(0.3)
        except Exception:
            pass
        for _ in range(2):
            try:
                self.page.keyboard.press("Escape")
            except Exception:
                pass
            time.sleep(0.2)
        try:
            self.page.evaluate("window.scrollTo(0,0)")
        except Exception:
            pass
        time.sleep(0.3)

    def _open_filters_menu(self) -> bool:
        """Ouvre le menu des filtres enregistres.

        Structure confirmee (dump) : bouton <button role='combobox'
        aria-label='Filtres'> (aussi span.saved-filters-dropdown-btn) qui
        ouvre un listbox d'options (Wave 1/2/3, NPS - Rabat...).
        """
        cands = [
            lambda: self.page.locator("button[role='combobox'][aria-label='Filtres']"),
            lambda: self.page.locator(".saved-filters-dropdown-btn"),
            lambda: self.page.locator(".styles__savedFiltersDropdownUnopened___02xVQ,"
                                      " [class*='savedFiltersDropdown']"),
            lambda: self.page.get_by_role("combobox", name=re.compile(r"^\s*Filtres\s*$", re.I)),
        ]
        for getter in cands:
            try:
                loc = getter()
                n = loc.count()
            except Exception:
                continue
            for i in range(min(n, 4)):
                try:
                    el = loc.nth(i)
                    el.scroll_into_view_if_needed(timeout=1500)
                    el.click(timeout=2000)
                    if self._filters_menu_open(timeout_ms=2000):
                        return True
                except Exception:
                    continue
        # Repli JS : clic direct sur le controle du combobox 'Filtres'.
        try:
            clicked = self.page.evaluate(
                r"""() => {
                  const sels=["button[role=combobox][aria-label=Filtres]",
                              ".saved-filters-dropdown-btn",
                              "[class*=savedFiltersDropdown]"];
                  for (const s of sels){
                    const el=document.querySelector(s);
                    if(el){ el.click(); return true; }
                  }
                  return false;
                }""")
            if clicked and self._filters_menu_open(timeout_ms=2000):
                return True
        except Exception:
            pass
        return False

    def _filters_menu_open(self, timeout_ms: int = 1500) -> bool:
        """Menu ouvert ? Marqueur fiable = des options du listbox visibles
        (Wave 1/2/3 / NPS - Rabat), avec repli sur 'Enregistrer sous...'."""
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            try:
                if self.page.locator("[role='option']").filter(
                        has_text=re.compile(r"^\s*(Wave \d|NPS - Rabat)\s*$")
                        ).first.is_visible(timeout=200):
                    return True
            except Exception:
                pass
            for lbl in ("Enregistrer sous", "Gérer les filtres", "Gerer les filtres"):
                try:
                    if self.page.get_by_text(lbl, exact=False).first.is_visible(timeout=150):
                        return True
                except Exception:
                    continue
        return False

    def _click_saved_filter_entry(self, name: str) -> bool:
        """Clique l'entree `name` (div role='option') du listbox ouvert."""
        rx = re.compile(rf"^\s*{re.escape(name)}\s*$")
        getters = [
            lambda: self.page.get_by_role("option", name=name, exact=True),
            lambda: self.page.locator("[role='option']").filter(has_text=rx),
        ]
        for getter in getters:
            try:
                loc = getter().first
                if loc.is_visible(timeout=1000):
                    loc.scroll_into_view_if_needed(timeout=1200)
                    loc.click(timeout=2500)
                    return True
            except Exception:
                continue
        # Repli JS : clic sur l'option dont le texte == name.
        try:
            ok = self.page.evaluate(
                r"""(nm) => {
                  const opts=[...document.querySelectorAll("[role=option]")];
                  const t=opts.find(o=>((o.textContent||'').trim())===nm);
                  if(t){ t.click(); return true; }
                  return false;
                }""", name)
            if ok:
                return True
        except Exception:
            pass
        if self._click_text(name, exact=True):
            return True
        return self._click_text(name, exact=False)

    def set_date_period(self, label: str) -> None:
        """Ouvre la pilule Date et selectionne une periode (Hier, Ce mois-ci...)."""
        log.info("Filtre Date -> %s", label)
        try:
            self.page.keyboard.press("Escape")
        except Exception:
            pass
        time.sleep(0.3)
        if not self._open_date_pill():
            raise RuntimeError("Impossible d'ouvrir le filtre Date.")
        time.sleep(0.6)
        if not self._select_period(label):
            raise RuntimeError(f"Periode '{label}' introuvable dans le menu Date.")
        self._wait_settle()
        try:
            self.page.keyboard.press("Escape")
        except Exception:
            pass
        time.sleep(0.4)

    def _open_date_pill(self) -> bool:
        """Ouvre la pilule 'Date' du bandeau de filtres (avec re-essais).

        L'ouverture est intermittente selon le rendu : on deplie la barre de
        filtres si besoin, on re-essaie plusieurs fois et on attend le popover
        en polling plutot qu'un unique court delai.
        """
        self._ensure_filters_visible()
        for attempt in range(3):
            # Locators reconstruits a chaque essai (evite les refs perimees).
            cands = []
            try:
                cands.append(self.page.get_by_role(
                    "button", name=re.compile(r"\bDate\b", re.I)))
            except Exception:
                pass
            try:
                cands.append(self.page.locator("button, [role='button']")
                             .filter(has_text=re.compile(r"\bDate\b")))
            except Exception:
                pass
            try:
                cands.append(self.page.get_by_text("Date", exact=True))
            except Exception:
                pass
            for loc in cands:
                try:
                    n = loc.count()
                except Exception:
                    continue
                for i in range(min(n, 8)):
                    try:
                        el = loc.nth(i)
                        el.scroll_into_view_if_needed(timeout=2000)
                        el.click(timeout=2500)
                        if self._date_popover_open(timeout_ms=2500):
                            return True
                    except Exception:
                        continue
            log.debug("Ouverture filtre Date: essai %d echoue.", attempt + 1)
            try:
                self.page.keyboard.press("Escape")
            except Exception:
                pass
            self._ensure_filters_visible()
            time.sleep(1.2)
        return False

    def _ensure_filters_visible(self) -> None:
        """Deplie la barre de filtres si elle est masquee ('Afficher les filtres')."""
        try:
            show = self.page.get_by_text(re.compile(r"Afficher les filtres"))
            if show.count() > 0 and show.first.is_visible(timeout=800):
                show.first.click(timeout=1500)
                time.sleep(0.6)
        except Exception:
            pass

    def _date_popover_open(self, timeout_ms: int = 1500) -> bool:
        """Popover Date ouvert ? Marqueur fiable = le bouton selecteur de
        periode, present quelle que soit la periode choisie (contrairement aux
        textes 'Affichage des donnees'/'Retablir au' qui n'apparaissent pas
        pour 'Aujourd'hui')."""
        sel_btns = ('button[aria-label^="Sélection de Date"]',
                    'button[aria-label^="Selection de Date"]',
                    ".date-filter button.btn-select",
                    ".date-filter button")
        text_markers = ["Affichage des donn", "Plage de dates", "Retablir au"]
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            for sel in sel_btns:
                try:
                    loc = self.page.locator(sel)
                    if loc.count() > 0 and loc.first.is_visible(timeout=250):
                        return True
                except Exception:
                    continue
            for lbl in text_markers:
                try:
                    if self.page.get_by_text(lbl, exact=False).first.is_visible(
                            timeout=200):
                        return True
                except Exception:
                    continue
            time.sleep(0.2)
        return False

    def _select_period(self, label: str) -> bool:
        """Dans le popover Date : ouvre le menu de periode et choisit `label`."""
        if not self._open_period_combobox():
            return False
        time.sleep(0.6)
        return self._click_period_option(label)

    def _open_period_combobox(self) -> bool:
        """Clique le bouton selecteur de periode DU popover Date.

        DOM reel : <button aria-label="Selection de Date <valeur>"
        class="btn btn-select" qstrap.select-menu items="getDateRangeMenu()">.
        """
        getters = (
            lambda: self.page.locator('button[aria-label^="Sélection de Date"]'),
            lambda: self.page.locator('button[aria-label^="Selection de Date"]'),
            lambda: self.page.locator(".date-filter button.btn-select"),
            lambda: self.page.locator(".date-filter button"),
        )
        for getter in getters:
            try:
                loc = getter()
                if loc.count() > 0:
                    loc.first.scroll_into_view_if_needed(timeout=1500)
                    loc.first.click(timeout=2000)
                    return True
            except Exception:
                continue
        return False

    def _click_period_option(self, label: str) -> bool:
        """Clique l'option de periode `label` dans le menu qstrap ouvert."""
        # 1) role=menuitem / option (menu ARIA)
        for role in ("menuitem", "option"):
            try:
                opt = self.page.get_by_role(role, name=label, exact=True)
                for i in range(min(opt.count(), 8)):
                    el = opt.nth(i)
                    try:
                        if el.is_visible(timeout=500):
                            el.click(timeout=1500)
                            return True
                    except Exception:
                        continue
            except Exception:
                pass
        # 2) texte exact visible, hors bouton declencheur (.date-filter).
        #    On parcourt du DERNIER au premier (l'item de menu est rendu
        #    apres le span du bouton) et on saute le declencheur.
        try:
            loc = self.page.get_by_text(label, exact=True)
            n = loc.count()
            for i in range(n - 1, -1, -1):
                el = loc.nth(i)
                try:
                    if not el.is_visible(timeout=400):
                        continue
                    if el.evaluate("e => !!e.closest('.date-filter')"):
                        continue
                    el.click(timeout=1200)
                    return True
                except Exception:
                    continue
        except Exception:
            pass
        return False

    # --- jauge NPS globale -------------------------------------------------
    def read_global_nps(self) -> float | None:
        """Lit la grande valeur de la jauge 'NPS' principale de l'en-tete.

        Deux jauges partagent la meme police geante (~72px) : 'NPS' (ex. 36)
        et 'NPS - Cette annee' (ex. 32). On repere la carte 'Cette annee'
        pour l'exclure, puis on prend la premiere grande valeur restante
        (en ordre DOM, la jauge 'NPS' principale arrive en premier).
        """
        res = None
        try:
            res = self.page.evaluate(
                r"""() => {
                  const leaves=[...document.querySelectorAll('*')]
                     .filter(n=>!n.children.length);
                  const nums=[];
                  for (const n of leaves){
                    const t=(n.textContent||'').trim();
                    if (/^-?\d{1,3}$/.test(t)){
                      const v=parseInt(t,10);
                      if (v>=-100 && v<=100){
                        const fs=parseFloat(getComputedStyle(n).fontSize)||0;
                        nums.push({el:n, v, fs});
                      }
                    }
                  }
                  if (!nums.length) return null;
                  const maxfs=Math.max(...nums.map(x=>x.fs));
                  // la police geante des jauges doit vraiment ressortir
                  if (maxfs < 32) return null;
                  const bigs=nums.filter(x=>x.fs>=maxfs-2);
                  function hasBig(c){
                    for (const e of c.querySelectorAll('*')){
                      if (e.children.length) continue;
                      const s=(e.textContent||'').trim();
                      if(!/^-?\d{1,3}$/.test(s)) continue;
                      const f=parseFloat(getComputedStyle(e).fontSize)||0;
                      if (f>=maxfs-2) return true;
                    }
                    return false;
                  }
                  // Carte "Cette annee" : plus petit ancetre du libelle qui
                  // contient aussi une grande valeur (= sa propre jauge).
                  let yearly=null;
                  for (const n of leaves){
                    if (/cette ann/i.test(n.textContent||'')){
                      let c=n;
                      for (let i=0;i<10 && c;i++){
                        if (hasBig(c)){ yearly=c; break; }
                        c=c.parentElement;
                      }
                      if (yearly) break;
                    }
                  }
                  for (const b of bigs){
                    if (yearly && yearly.contains(b.el)) continue;
                    return {big:b.v, fs:b.fs, n:bigs.length,
                            excluded:(yearly!=null)};
                  }
                  return {big:bigs[0].v, fs:bigs[0].fs, n:bigs.length,
                          excluded:(yearly!=null)};
                }"""
            )
        except Exception as e:  # noqa: BLE001
            log.debug("JS jauge NPS: %s", e)

        if res and isinstance(res.get("big"), (int, float)):
            big = res["big"]
            if -100 <= big <= 100:
                log.debug("Jauge NPS: big=%s fs=%s n=%s excl=%s",
                          big, res.get("fs"), res.get("n"), res.get("excluded"))
                return float(big)

        log.warning("Jauge NPS : valeur introuvable.")
        return None

    def read_nps_delta(self) -> float | None:
        """Variation '+/-N par rapport a la semaine precedente' de la jauge NPS
        principale (hors 'Cette annee')."""
        try:
            d = self.page.evaluate(
                r"""() => {
                  const cards=[...document.querySelectorAll('div,section')]
                    .filter(el=>{
                      const t=el.innerText||'';
                      return /par rapport/i.test(t) && !/cette ann/i.test(t)
                             && t.length<400;
                    })
                    .sort((a,b)=>a.innerText.length-b.innerText.length);
                  if(!cards.length) return null;
                  const t=cards[0].innerText||'';
                  const m=t.match(/([+-]\s*\d+)\s*par\s*rapport/i);
                  return m ? parseInt(m[1].replace(/\s/g,''),10) : null;
                }""")
            if isinstance(d, (int, float)) and -200 <= d <= 200:
                return float(d)
        except Exception as e:  # noqa: BLE001
            log.debug("delta NPS: %s", e)
        return None

    def _site_table(self):
        """Trouve le tableau 'Indicateurs cles par site' (entete 'Site AGENT')."""
        try:
            tables = self.page.locator("table")
            n = tables.count()
        except Exception:
            return None

        def head_text(t) -> str:
            for sel in ("thead", ""):
                try:
                    loc = t.locator(sel) if sel else t
                    return fold(loc.first.inner_text(timeout=900))
                except Exception:
                    continue
            return ""

        for i in range(n):
            t = tables.nth(i)
            h = head_text(t)
            if "site agent" in h and "score nps" in h:
                return t
        return None

    def read_site_nps(self, site: str | None = None):
        """Lit le Score NPS de la ligne <site> du tableau par site.

        La grande jauge NPS melange TOUS les sites (RABAT+VRV+WSQ). Le vrai
        NPS Rabat = la ligne 'RABAT' du tableau 'Indicateurs cles par site'.
        Renvoie (nps, participations) ou (None, None) si introuvable.
        """
        site = (site or self.cfg.site_agent_value).strip().lower()
        table = self._site_table()
        if table is None:
            return None, None
        try:
            table.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            pass
        headers, rows = self._read_one_table(table)

        def col_idx(key: str):
            for i, h in enumerate(headers):
                if key in fold(h):
                    return i
            return None

        i_nps = col_idx("score nps")
        i_part = col_idx("participation")
        for r in rows:
            if not r:
                continue
            label = fold(r[0])
            if label == site or label.startswith(site):
                nps = (parse_number(r[i_nps])
                       if i_nps is not None and i_nps < len(r) else None)
                part = (parse_number(r[i_part])
                        if i_part is not None and i_part < len(r) else None)
                return nps, part
        return None, None

    def render_html_to_png(self, html: str, out_path: Path,
                           selector: str = "#card", width: int = 1500,
                           scale: int = 2) -> Path | None:
        """Rend un HTML en PNG via un chromium headless (meme instance PW)."""
        browser = None
        try:
            browser = self._pw.chromium.launch(headless=True,
                                                args=["--no-sandbox"])
            page = browser.new_page(viewport={"width": width, "height": 1000},
                                    device_scale_factor=scale)
            page.set_content(html, wait_until="networkidle")
            page.wait_for_timeout(250)
            try:
                page.locator(selector).first.screenshot(path=str(out_path))
            except Exception:
                page.screenshot(path=str(out_path), full_page=True)
            return out_path if out_path.exists() else None
        except Exception as e:  # noqa: BLE001
            log.warning("Rendu carte HTML echoue: %s", e)
            return None
        finally:
            try:
                if browser:
                    browser.close()
            except Exception:
                pass

    @staticmethod
    def _gauge_from_delta(txt: str) -> float | None:
        """Deduit la valeur : 'precedent (NN)' + 'variation ±N'."""
        folded = fold(txt)
        m = re.search(r"([+-]\s*\d+)\s*par\s*rapport.*?\((-?\d+)\)", folded)
        if m:
            try:
                delta = int(m.group(1).replace(" ", ""))
                prev = int(m.group(2))
                val = prev + delta
                if -100 <= val <= 100:
                    return float(val)
            except ValueError:
                pass
        return None

    @staticmethod
    def _parse_gauge_value(txt: str) -> float | None:
        """
        Texte type : "NPS 8 75 ▲ +40 par rapport à la semaine précédente (35)".
          - 8  = compteur de participations (badge, a ignorer)
          - 75 = valeur NPS de la jauge (ce qu'on veut)
          - +40 / (35) = variation vs semaine precedente (a ignorer)
        Regle : on coupe juste AVANT le bloc "±N par rapport ..." puis on prend
        le DERNIER entier dans [-100, 100] (la valeur de la jauge suit le badge).
        """
        clean = txt.replace(" ", " ")
        folded = fold(clean)  # meme longueur (translate 1:1) -> indices alignes
        # Coupe avant la variation "±N par rapport".
        m = re.search(r"[+-]\s*\d+\s*par\s*rapport", folded)
        if m:
            head = clean[:m.start()]
        elif "par rapport" in folded:
            head = clean[:folded.find("par rapport")]
        else:
            head = clean
        nums = re.findall(r"-?\d+(?:[.,]\d+)?", head.replace(" ", " "))
        vals = [v for v in (parse_number(n) for n in nums) if v is not None]
        cand = [v for v in vals if -100 <= v <= 100 and float(v).is_integer()]
        return cand[-1] if cand else None

    def _widget_container(self, title: str):
        """Renvoie le conteneur (ancetre) d'un widget identifie par son titre."""
        leaf = self._leaf(title)
        if leaf is None:
            # 2e chance apres defilement.
            self.reveal_widgets()
            leaf = self._leaf(title)
            if leaf is None:
                return None
        title_loc = leaf.first
        try:
            title_loc.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            pass
        # 1) Ancetre "widget" (section/div avec table ou classe widget).
        for xp in [
            "xpath=ancestor::*[self::section or self::div]"
            "[.//table or contains(@class,'widget') or contains(@class,'Widget') "
            "or contains(@class,'card') or contains(@class,'Card')][1]",
            "xpath=ancestor::div[3]",
            "xpath=ancestor::div[2]",
        ]:
            try:
                cand = title_loc.locator(xp).first
                if cand.count() > 0:
                    return cand
            except Exception:
                continue
        return title_loc

    # --- "Afficher les donnees" (table complete, paginee) -----------------
    def open_show_data(self, widget_title: str) -> bool:
        """Ouvre '... -> Afficher les donnees' pour le widget donne."""
        log.info("Ouverture 'Afficher les donnees' : %s", widget_title)
        leaf = self._leaf(widget_title)
        if leaf is None:
            self.reveal_widgets()
            leaf = self._leaf(widget_title)
        if leaf is None:
            log.warning("Titre widget '%s' introuvable.", widget_title)
            return False
        title_loc = leaf.first
        try:
            title_loc.scroll_into_view_if_needed(timeout=5000)
        except Exception:
            pass
        time.sleep(0.4)
        # Survol pour faire apparaitre le "..." puis clic.
        try:
            title_loc.hover(timeout=3000)
        except Exception:
            pass
        clicked = self._click_widget_more(widget_title)
        if not clicked:
            log.warning("Bouton '...' non trouve pour %s", widget_title)
            return False
        time.sleep(0.5)
        if not self._click_text(SELECTORS["show_data_text"]):
            log.warning("'Afficher les donnees' non trouve pour %s", widget_title)
            return False
        # Attendre la modale.
        try:
            self.page.get_by_text("Afficher les donnees", exact=False).first.wait_for(
                timeout=8000
            )
        except Exception:
            pass
        time.sleep(0.8)
        return True

    def _click_widget_more(self, widget_title: str) -> bool:
        # Cherche un bouton d'options proche du titre du widget.
        container = self._widget_container(widget_title)
        candidates = []
        if container is not None:
            candidates.append(
                container.get_by_role("button", name=re.compile("option|more|\\.\\.\\.", re.I))
            )
            candidates.append(container.locator("button[aria-label], [role='button'][aria-label]"))
        # Fallback global
        candidates.append(
            self.page.get_by_role("button", name=re.compile("option|more", re.I))
        )
        for loc in candidates:
            try:
                n = loc.count()
                for i in range(min(n, 6)):
                    try:
                        loc.nth(i).click(timeout=1500)
                        return True
                    except Exception:
                        continue
            except Exception:
                continue
        # Recours : clic au coin haut-droit du widget (ou apparait le "...").
        if container is not None:
            try:
                container.hover(timeout=2000)
                box = container.bounding_box()
                if box:
                    self.page.mouse.move(box["x"] + box["width"] - 18,
                                         box["y"] + 18)
                    time.sleep(0.2)
                    self.page.mouse.click(box["x"] + box["width"] - 18,
                                          box["y"] + 18)
                    return True
            except Exception:
                pass
        # Dernier recours : cliquer un element contenant "..."
        return self._click_text("...", exact=False, timeout=2500)

    def read_modal_table(self) -> tuple[list[str], list[list[str]]]:
        """Lit entetes + toutes les lignes de la modale (gere la pagination)."""
        headers: list[str] = []
        all_rows: list[list[str]] = []
        seen_pages: set[str] = set()
        for _ in range(50):  # garde-fou
            table = self._modal_table_locator()
            if table is None:
                break
            h, rows = self._read_one_table(table)
            if h and not headers:
                headers = h
            # Signature de page pour detecter la fin.
            sig = "|".join(rows[0]) if rows else ""
            if sig and sig in seen_pages and rows:
                break
            seen_pages.add(sig)
            all_rows.extend(rows)
            if not self._modal_next_page():
                break
            time.sleep(0.7)
        self._close_modal()
        return headers, all_rows

    def _modal_table_locator(self):
        try:
            dlg = self.page.get_by_role("dialog").first
            if dlg.count() > 0:
                t = dlg.locator("table").first
                if t.count() > 0:
                    return t
        except Exception:
            pass
        try:
            t = self.page.locator("table").last
            return t if t.count() > 0 else None
        except Exception:
            return None

    @staticmethod
    def _read_one_table(table) -> tuple[list[str], list[list[str]]]:
        headers: list[str] = []
        rows: list[list[str]] = []
        try:
            head_cells = table.locator("thead th, thead td")
            for i in range(head_cells.count()):
                headers.append(head_cells.nth(i).inner_text().strip())
        except Exception:
            pass
        try:
            body_rows = table.locator("tbody tr")
            rc = body_rows.count()
            if rc == 0:
                body_rows = table.locator("tr")
                rc = body_rows.count()
            for r in range(rc):
                cells = body_rows.nth(r).locator("th, td")
                row = [cells.nth(c).inner_text().strip() for c in range(cells.count())]
                if any(v for v in row):
                    rows.append(row)
        except Exception:
            pass
        # Si pas d'entetes et 1re ligne ressemble a des titres, la promouvoir.
        if not headers and rows and all(not parse_number(x) for x in rows[0]):
            headers = rows.pop(0)
        return headers, rows

    def _modal_next_page(self) -> bool:
        # Cherche un bouton "suivant" (fleche) actif dans la modale.
        try:
            dlg = self.page.get_by_role("dialog").first
            root = dlg if dlg.count() > 0 else self.page
            nxt = root.get_by_role("button", name=re.compile("suivant|next|›|>", re.I))
            if nxt.count() > 0:
                btn = nxt.first
                if btn.is_enabled():
                    btn.click(timeout=2500)
                    return True
        except Exception:
            pass
        return False

    def _close_modal(self) -> None:
        try:
            self.page.keyboard.press("Escape")
            time.sleep(0.3)
        except Exception:
            pass
        # Bouton de fermeture explicite si Escape n'a pas suffi.
        try:
            dlg = self.page.get_by_role("dialog")
            if dlg.count() > 0 and dlg.first.is_visible(timeout=800):
                self._click_text("×", exact=False, timeout=1500)
        except Exception:
            pass
        time.sleep(0.3)

    # --- lecture metier ----------------------------------------------------
    def read_agents(self) -> list[AgentRow]:
        # 1) Lecture directe du tableau affiche (avec defilement) -> fiable.
        agents = self._read_agents_inline()
        if agents:
            log.info("Agents lus (tableau inline) : %d", len(agents))
            return agents
        # 2) Secours : menu "... -> Afficher les donnees" (modale paginee).
        log.info("Tableau inline vide -> essai 'Afficher les donnees'.")
        if self.open_show_data(self.cfg.widget_agents):
            headers, rows = self.read_modal_table()
            agents = self._rows_to_agents(headers, rows)
        if not agents:
            log.warning("Lecture agents : aucune donnee.")
        return agents

    def _agents_table(self):
        """Trouve LE bon <table> agents parmi tous ceux de la page (par entetes).

        Table collaborateur : en-tetes "Embedded Data - ldap", "Score NPS", ...
        (a distinguer de la table "Indicateurs cles par site" -> "Site AGENT").
        """
        try:
            tables = self.page.locator("table")
            n = tables.count()
        except Exception:
            return None

        def head_text(t) -> str:
            for sel in ("thead", ""):
                try:
                    loc = t.locator(sel) if sel else t
                    return fold(loc.first.inner_text(timeout=900))
                except Exception:
                    continue
            return ""

        # Passe 1 : table avec "embedded"/"ldap" (specifique collaborateur).
        for i in range(n):
            t = tables.nth(i)
            h = head_text(t)
            if ("embedded" in h or "ldap" in h) and "score nps" in h:
                return t
        # Passe 2 : "score nps" + "participation" mais PAS "site agent".
        for i in range(n):
            t = tables.nth(i)
            h = head_text(t)
            if "score nps" in h and "participation" in h and "site agent" not in h:
                return t
        return None

    def _read_agents_inline(self) -> list[AgentRow]:
        """Lit le <table> du widget collaborateur en faisant defiler la zone."""
        table = self._agents_table()
        if table is None:
            return []
        try:
            table.scroll_into_view_if_needed(timeout=4000)
        except Exception:
            pass

        headers: list[str] = []
        rows_by_key: dict[str, list[str]] = {}
        last_count = -1
        stable = 0
        for _ in range(80):  # garde-fou
            h, rows = self._read_one_table(table)
            if h and not headers:
                headers = h
            for r in rows:
                key = (r[0].strip() if r and r[0] else "")
                if key:
                    rows_by_key.setdefault(key, r)
            # Fin si plus aucune nouvelle ligne depuis 3 defilements.
            if len(rows_by_key) == last_count:
                stable += 1
                if stable >= 3:
                    break
            else:
                stable = 0
                last_count = len(rows_by_key)
            scrolled = self._scroll_inside(table)
            time.sleep(0.35)
            if not scrolled:
                break
        return self._rows_to_agents(headers, list(rows_by_key.values()))

    @staticmethod
    def _scroll_inside(inner_locator) -> bool:
        """Defile l'ancetre scrollable le plus proche de `inner_locator`."""
        try:
            return bool(inner_locator.evaluate(
                """node => {
                    let p = node;
                    while (p) {
                        const st = getComputedStyle(p);
                        const scrollable = (p.scrollHeight > p.clientHeight + 4) &&
                            /(auto|scroll)/.test(st.overflowY);
                        if (scrollable && p.scrollTop + p.clientHeight < p.scrollHeight - 2) {
                            p.scrollTop = Math.min(p.scrollTop + p.clientHeight,
                                                   p.scrollHeight);
                            return true;
                        }
                        p = p.parentElement;
                    }
                    return false;
                }"""
            ))
        except Exception:
            return False

    @staticmethod
    def _rows_to_agents(headers: list[str], rows: list[list[str]]) -> list[AgentRow]:
        hmap = {deaccent(h).lower(): i for i, h in enumerate(headers)}

        def col(*keys: str):
            for k in keys:
                for h, i in hmap.items():
                    if k in h:
                        return i
            return None

        i_ldap = col("ldap", "embedded", "collaborateur")
        i_nps = col("score nps", "nps")
        i_csat = col("csat")
        i_csat_agent = col("csat agent")
        i_res = col("resolution")
        i_part = col("participation")

        def get(row, idx):
            return row[idx] if idx is not None and idx < len(row) else ""

        agents: list[AgentRow] = []
        for row in rows:
            ldap = (get(row, i_ldap) or (row[0] if row else "")).strip()
            # Ne garder que les vraies lignes agent : l'identifiant doit etre un
            # LDAP numerique. Cela exclut les lignes de moyennes par question
            # (ex. "Satisfaction globale", "Du temps d'attente", "Agent") qui
            # peuvent apparaitre dans le meme tableau.
            if not re.fullmatch(r"\d{4,}", ldap):
                continue
            agents.append(AgentRow(
                ldap=ldap,
                score_nps=parse_number(get(row, i_nps)),
                csat=parse_number(get(row, i_csat)),
                csat_agent=parse_number(get(row, i_csat_agent)),
                taux_resolution=parse_number(get(row, i_res)),
                nb_participations=parse_number(get(row, i_part)),
                raw={h: (row[i] if i < len(row) else "") for h, i in
                     ((hh, ii) for ii, hh in enumerate(headers))},
            ))
        # Dedoublonnage par ldap (en gardant la 1re occurrence).
        uniq: dict[str, AgentRow] = {}
        for a in agents:
            uniq.setdefault(a.ldap, a)
        return list(uniq.values())

    def read_comments(self, limit: int | None = None,
                      deep: bool | None = None,
                      deep_limit: int | None = None) -> list[CommentRow]:
        """
        Lit les commentaires clients du panneau 'Commentaires clients'.
          - Lecture du panneau : note, magasin, region, anciennete, verbatim.
          - Si deep : ouvre '... -> Afficher l'enregistrement complet' pour les
            `deep_limit` premiers commentaires -> recupere l'agent (LDAP) et le
            verbatim complet, puis mappe l'agent en Nom/Prenom.
        """
        limit = self.cfg.comments_limit if limit is None else limit
        deep = self.cfg.comments_deep if deep is None else deep
        deep_limit = self.cfg.comments_deep_limit if deep_limit is None else deep_limit

        container = self._widget_container(self.cfg.widget_comments)
        if container is None:
            log.warning("Panneau 'Commentaires clients' introuvable.")
            return []

        self._scroll_comments(container)
        comments: list[CommentRow] = []
        # Primaire : lecture du texte du panneau, decoupe par note (0-10).
        try:
            txt = container.inner_text(timeout=5000)
            comments = self._parse_comments_text(txt)
        except Exception as e:  # noqa: BLE001
            log.debug("lecture texte commentaires: %s", e)
        # Secours : cartes DOM si le parsing texte n'a rien donne.
        if not comments:
            cards = self._comment_cards(container)
            for i in range(min(len(cards), limit)):
                try:
                    comments.append(self._parse_comment_card(cards[i]))
                except Exception:
                    pass

        # Lecture approfondie (registre complet) pour attribuer l'agent.
        if deep and comments:
            self._enrich_comments_with_records(container, comments, deep_limit)

        return comments[:limit]

    @staticmethod
    def _parse_comments_text(txt: str) -> list[CommentRow]:
        """Decoupe le texte du panneau en commentaires (delimiteur = note 0-10)."""
        lines = [l.strip() for l in txt.splitlines() if l.strip()]

        def is_note(s: str) -> bool:
            return bool(re.fullmatch(r"\d{1,2}", s)) and 0 <= int(s) <= 10

        # Se positionner sur la 1re note (saute l'entete / badge).
        i = 0
        while i < len(lines) and not is_note(lines[i]):
            i += 1

        out: list[CommentRow] = []
        while i < len(lines):
            note = lines[i]
            i += 1
            magasin = region = anciennete = ""
            # Ligne magasin (ni une note, ni la ligne "region • il y a ...").
            if (i < len(lines) and not is_note(lines[i])
                    and "•" not in lines[i] and "·" not in lines[i]):
                magasin = lines[i]
                i += 1
            # Ligne "Region • il y a X".
            if (i < len(lines) and not is_note(lines[i])
                    and ("•" in lines[i] or "·" in lines[i])):
                m = re.search(r"(.*?)\s*[•·]\s*(.*)$", lines[i])
                if m:
                    region = m.group(1).strip()
                    anciennete = m.group(2).strip()
                else:
                    region = lines[i]
                i += 1
            # Verbatim : lignes jusqu'a la prochaine note.
            verb: list[str] = []
            while i < len(lines) and not is_note(lines[i]):
                low = lines[i].lower()
                if not low.startswith("retour au haut"):
                    verb.append(lines[i])
                i += 1
            out.append(CommentRow(note=note, magasin=magasin, region=region,
                                  anciennete=anciennete, texte=" ".join(verb).strip()))
        return out

    # --- helpers commentaires ---------------------------------------------
    def _scroll_comments(self, container) -> None:
        """Fait defiler le panneau pour charger un maximum de commentaires."""
        try:
            for _ in range(8):
                container.evaluate(
                    "el => { const s = el.querySelector('*'); "
                    "el.scrollTop = el.scrollHeight; }"
                )
                time.sleep(0.4)
        except Exception:
            pass
        # Remonter en haut (commentaires recents d'abord).
        try:
            container.evaluate("el => { el.scrollTop = 0; }")
        except Exception:
            pass
        time.sleep(0.3)

    def _comment_cards(self, container):
        """Renvoie une liste de locateurs, un par carte de REPONSE.

        DOM reel : chaque commentaire est un <div data-testid='response-wrapper'
        class='styles__response___...' role='listitem'> qui contient le bouton
        '...' (data-testid='ellipsis-menu-label').
        """
        for sel in [
            "[data-testid='response-wrapper']",
            "[class*='styles__response___']",
            "[role='listitem']",
            "[class*='response']",
        ]:
            try:
                loc = container.locator(sel)
                n = loc.count()
                if 0 < n < 500:
                    return [loc.nth(i) for i in range(n)]
            except Exception:
                continue
        return []

    @staticmethod
    def _parse_comment_card(card) -> CommentRow:
        txt = card.inner_text(timeout=3000)
        lines = [l.strip() for l in txt.splitlines() if l.strip()]
        note = ""
        magasin = ""
        region = ""
        anciennete = ""
        # 1re ligne numerique = note NPS (0..10).
        if lines and re.fullmatch(r"-?\d{1,2}", lines[0]):
            note = lines[0]
            lines = lines[1:]
        # Ligne d'en-tete : "Magasin ... REGION • il y a X".
        if lines:
            head = lines[0]
            m = re.search(r"(.*?)\s*[•·]\s*(.*?)(?:\s*[•·]\s*(il y a.*))?$", head)
            if m:
                magasin = (m.group(1) or "").strip()
                region = (m.group(2) or "").strip()
                anciennete = (m.group(3) or "").strip()
            else:
                magasin = head
            lines = lines[1:]
        texte = " ".join(lines).strip()
        return CommentRow(note=note, magasin=magasin, region=region,
                          anciennete=anciennete, texte=texte)

    @staticmethod
    def _split_comment_text(txt: str) -> list[CommentRow]:
        out: list[CommentRow] = []
        for line in [l.strip() for l in txt.splitlines() if l.strip()]:
            if line.lower().startswith("commentaires"):
                continue
            out.append(CommentRow("", "", "", "", line))
        return out

    def _open_comment_menu(self, card) -> bool:
        """Ouvre le menu '...' d'une carte commentaire.

        Essaie de nombreux declencheurs (bouton, kebab, icone) dans la carte
        PUIS dans son parent (le '...' est parfois un frere), et valide que le
        menu ouvert contient bien 'Afficher l'enregistrement complet'.
        """
        full = SELECTORS["comment_full_record_text"]

        def menu_ok() -> bool:
            try:
                return self.page.get_by_text(full, exact=False).first.is_visible(
                    timeout=900)
            except Exception:
                return False

        # Bouton '...' reel : aria-label="Menu" data-testid="ellipsis-menu-label"
        # aria-haspopup="listbox", dans .styles__response-menu-button.
        selectors = [
            "[data-testid='ellipsis-menu-label']",
            "button[aria-label='Menu']",
            "button[aria-haspopup='listbox']",
            "[class*='response-menu-button'] button",
            "button[aria-haspopup='menu']",
            "button[aria-label*='Menu' i]",
        ]

        def menu_open(btn) -> bool:
            # Menu ouvert = bouton aria-expanded=true OU listbox/menu visible.
            try:
                if (btn.get_attribute("aria-expanded") or "") == "true":
                    return True
            except Exception:
                pass
            try:
                lb = self.page.locator("[role='listbox'], [role='menu']").first
                if lb.is_visible(timeout=400):
                    return True
            except Exception:
                pass
            return menu_ok()

        try:
            card.scroll_into_view_if_needed(timeout=2000)
            card.hover(timeout=1200)
        except Exception:
            pass
        time.sleep(0.2)
        for sel in selectors:
            try:
                loc = card.locator(sel)
                cnt = loc.count()
            except Exception:
                continue
            for j in range(min(cnt, 3)):
                el = loc.nth(j)
                clicked = False
                for kw in ({"timeout": 1200}, {"timeout": 900, "force": True}):
                    try:
                        el.scroll_into_view_if_needed(timeout=700)
                        el.click(**kw)
                        clicked = True
                        break
                    except Exception:
                        continue
                if not clicked:
                    continue
                time.sleep(0.35)
                if menu_open(el):
                    return True
                try:
                    self.page.keyboard.press("Escape")
                except Exception:
                    pass
        return False

    def _dump_menu_options(self) -> None:
        """Log les libelles visibles du menu '...' ouvert (listbox/menu)."""
        try:
            opts = self.page.evaluate(
                r"""() => {
                  const out=[];
                  document.querySelectorAll(
                    "[role=option],[role=menuitem],[role=listbox] *,[role=menu] *"
                  ).forEach(e=>{
                    if (e.children.length) return;
                    const t=(e.textContent||'').trim();
                    const r=e.getBoundingClientRect();
                    if (t && t.length<70 && r.width>0 && r.height>0) out.push(t);
                  });
                  return [...new Set(out)].slice(0,30);
                }""")
            log.info("  [0] options du menu '...' : %s", " | ".join(opts))
        except Exception as e:  # noqa: BLE001
            log.debug("dump menu options: %s", e)

    def _click_record_option(self) -> bool:
        """Clique l'option 'Afficher l'enregistrement complet' du menu ouvert."""
        pats = [SELECTORS["comment_full_record_text"],
                "enregistrement complet", "registre complet",
                "enregistrement", "complet"]
        # role=option / menuitem
        for role in ("option", "menuitem"):
            for pat in pats:
                try:
                    opt = self.page.get_by_role(
                        role, name=re.compile(re.escape(pat), re.I))
                    for k in range(min(opt.count(), 6)):
                        el = opt.nth(k)
                        if el.is_visible(timeout=400):
                            el.click(timeout=1200)
                            return True
                except Exception:
                    continue
        # texte visible
        for pat in pats:
            try:
                loc = self.page.get_by_text(re.compile(pat, re.I))
                for k in range(min(loc.count(), 8)):
                    el = loc.nth(k)
                    try:
                        if el.is_visible(timeout=300):
                            el.click(timeout=1000)
                            return True
                    except Exception:
                        continue
            except Exception:
                continue
        return False

    def _dump_comment_card(self, card) -> None:
        """Ecrit le HTML de la 1re carte commentaire (+ parent) pour diagnostic."""
        def outer(expr: str) -> str:
            try:
                h = card.evaluate(expr) or ""
            except Exception:
                h = ""
            return h[:8000] + ("...[TRONQUE]" if len(h) > 8000 else "")

        html = outer("e => e.outerHTML")
        parent = outer("e => e.parentElement ? e.parentElement.outerHTML : ''")
        path = Path(CFG.out_dir) / "comment_card_dump.html"
        try:
            path.write_text("<!-- ===== CARTE ===== -->\n" + html +
                            "\n\n<!-- ===== PARENT ===== -->\n" + parent,
                            encoding="utf-8")
            log.info("  [0] HTML carte commentaire dumpe : %s", path)
        except Exception as e:  # noqa: BLE001
            log.debug("dump carte commentaire: %s", e)

    def _enrich_comments_with_records(self, container, comments: list[CommentRow],
                                      deep_limit: int) -> None:
        """Ouvre 'Afficher l'enregistrement complet' pour les 1ers commentaires."""
        cards = self._comment_cards(container)
        total = min(len(cards), deep_limit, len(comments))
        log.info("Enrichissement commentaires : %d carte(s) (cards detectees=%d).",
                 total, len(cards))
        ok_open = ok_record = ok_agent = 0
        for i in range(total):
            try:
                card = cards[i]
                try:
                    card.scroll_into_view_if_needed(timeout=3000)
                    card.hover(timeout=2000)
                except Exception:
                    pass
                # "..." de la carte : detection large + verification que le
                # menu contient bien 'Afficher l'enregistrement complet'.
                opened = self._open_comment_menu(card)
                if not opened:
                    if i == 0:
                        self._dump_comment_card(card)
                    log.info("  [%d] menu '...' de la carte non trouve.", i)
                    continue
                ok_open += 1
                if i == 0:
                    self._dump_menu_options()
                time.sleep(0.2)
                if not self._click_record_option():
                    log.info("  [%d] option 'enregistrement complet' non trouvee.",
                             i)
                    self.page.keyboard.press("Escape")
                    continue
                time.sleep(0.6)
                record = self._read_registre_complet()
                # La modale peut charger lentement : si vide, on relit.
                if not record:
                    time.sleep(0.9)
                    record = self._read_registre_complet()
                if record:
                    ok_record += 1
                if i == 0 and record:
                    sample = " | ".join(
                        f"{k}={str(v)[:24]}" for k, v in list(record.items())[:20])
                    log.info("  [0] registre complet (%d champs) : %s",
                             len(record), sample)
                before = getattr(comments[i], "agent_nom", "") or ""
                self._apply_record(comments[i], record)
                after = getattr(comments[i], "agent_nom", "") or ""
                # Agent toujours vide ? On relit le registre une fois (modale
                # parfois partielle) avant d'abandonner.
                if not after:
                    time.sleep(0.6)
                    record2 = self._read_registre_complet()
                    if record2:
                        self._apply_record(comments[i], record2)
                        after = getattr(comments[i], "agent_nom", "") or ""
                if after and after != before:
                    ok_agent += 1
                elif not after:
                    log.info("  [%d] agent non identifie dans le registre "
                             "(note=%s magasin=%s).", i,
                             comments[i].note, comments[i].magasin)
                    self._dump_record_debug(i, record)
                self._close_full_record()
            except Exception as e:  # noqa: BLE001
                log.info("  [%d] erreur enrichissement: %s", i, e)
                try:
                    self.page.keyboard.press("Escape")
                except Exception:
                    pass
        log.info("Enrichissement termine : menu ouvert=%d, registre lu=%d, "
                 "agent identifie=%d.", ok_open, ok_record, ok_agent)

    def _dump_record_debug(self, idx: int, record: dict[str, str]) -> None:
        """Ecrit le registre d'un commentaire non identifie (diagnostic)."""
        try:
            out = Path(CFG.out_dir) / f"record_noagent_{idx}.txt"
            lines = [f"{k}\t{v}" for k, v in (record or {}).items()]
            out.write_text("\n".join(lines) or "(registre vide)",
                           encoding="utf-8")
            log.info("  [%d] registre non identifie dumpe : %s", idx, out)
        except Exception:  # noqa: BLE001
            pass

    def _read_registre_complet(self) -> dict[str, str]:
        """Lit la modale 'Registre complet' en dict {label: valeur}."""
        data: dict[str, str] = {}
        try:
            dlg = self.page.get_by_role("dialog").first
            root = dlg if dlg.count() > 0 else self.page
            rows = root.locator("tr")
            n = rows.count()
            for r in range(n):
                cells = rows.nth(r).locator("th, td")
                if cells.count() >= 2:
                    k = cells.nth(0).inner_text().strip()
                    v = cells.nth(1).inner_text().strip()
                    if k:
                        data[k] = v
            if not data:
                # Fallback : parse texte "label  valeur" par paires de lignes.
                txt = root.inner_text(timeout=3000)
                lines = [l.strip() for l in txt.splitlines() if l.strip()]
                for a, b in zip(lines[0::2], lines[1::2]):
                    data[a] = b
        except Exception as e:  # noqa: BLE001
            log.debug("lecture registre complet: %s", e)
        return data

    def _apply_record(self, comment: CommentRow, record: dict[str, str]) -> None:
        if not record:
            return
        norm = {fold(k): v for k, v in record.items()}

        def find(*keys):
            for k in keys:
                for kk, vv in norm.items():
                    if k in kk:
                        return vv
            return ""

        # --- Agent (LDAP) : libelle contenant "agent" OU "ldap" dont la valeur
        # --- est un identifiant numerique. Ex : "Prenom NOM ldap AGENT" ou
        # --- "Embedded Data - ldap" = 10229039. On privilegie un LDAP connu
        # --- de l'annuaire.
        ldap = ""
        best_rank = -1
        for kk, vv in norm.items():
            if "agent" not in kk and "ldap" not in kk:
                continue
            val = (vv or "").strip()
            if not re.fullmatch(r"\d{5,}", val):
                continue
            rank = ((2 if "ldap" in kk else 0) + (1 if "nom" in kk else 0)
                    + (3 if DIRECTORY.get(val) is not None else 0))
            if rank > best_rank:
                best_rank, ldap = rank, val
        if ldap:
            comment.agent_ldap = ldap
            comment.agent_nom = DIRECTORY.name(ldap)

        comment.csat_agent = find("csat agent")
        comment.resolution = find("resolution value", "resolution")

        # --- Verbatim complet : "Comments Entités" (exact), sinon variantes. ---
        verbatim = norm.get("comments entites", "")
        if not verbatim:
            # Cherche un libelle "comments entites" SANS suffixe " - ...".
            for kk, vv in norm.items():
                if kk.strip() == "comments entites":
                    verbatim = vv
                    break
        if not verbatim:
            verbatim = find("q5 - verbatim", "verbatim", "commentaire",
                            "reponse ouverte")
        if verbatim and len(verbatim) > len(comment.texte):
            comment.texte = verbatim
        comment.extra = record

    def _close_full_record(self) -> None:
        if not self._click_text(SELECTORS["full_record_close_text"]):
            try:
                self.page.keyboard.press("Escape")
            except Exception:
                pass
        time.sleep(0.3)

    # --- snapshot complet pour un (scope, periode) ------------------------
    def snapshot(self, scope: str, period_label: str, period_name: str,
                 saved_filter: str, with_comments: bool = False) -> ScopeSnapshot:
        log.info("---- Snapshot scope=%s periode=%s ----", scope, period_name)
        self.select_saved_filter(saved_filter)
        self.set_date_period(period_label)
        # Les widgets (tableau agents notamment) sont en lazy-load : il faut
        # defiler la page APRES l'application des filtres pour les rendre,
        # sinon le tableau collaborateur reste vide (agents=0).
        self.reveal_widgets()
        nps = self.read_global_nps()
        if nps is None:
            # La jauge peut ne pas etre encore rendue apres un changement de
            # periode (MTD / Semaine) : on laisse reposer puis on relit.
            for _ in range(2):
                try:
                    self.page.evaluate("window.scrollTo(0,0)")
                except Exception:  # noqa: BLE001
                    pass
                self.page.wait_for_timeout(1500)
                nps = self.read_global_nps()
                if nps is not None:
                    break
        # La grande jauge melange tous les sites (RABAT+VRV+WSQ). On prend le
        # NPS de la ligne du site cible (RABAT) dans "Indicateurs cles par site".
        if self.cfg.prefer_site_nps:
            nps_site, part_site = self.read_site_nps()
            if nps_site is not None:
                if nps is not None and abs(nps_site - nps) >= 1:
                    log.info("NPS jauge (tous sites)=%s -> remplace par NPS "
                             "site %s=%s (participations=%s)",
                             nps, self.cfg.site_agent_value, nps_site, part_site)
                nps = nps_site
            else:
                log.warning("Ligne site '%s' introuvable dans le tableau par "
                            "site -> on garde la jauge (%s).",
                            self.cfg.site_agent_value, nps)
        delta = self.read_nps_delta()
        agents = self.read_agents()
        comments = self.read_comments() if with_comments else []
        log.info("scope=%s periode=%s -> NPS=%s (delta=%s) agents=%d commentaires=%d",
                 scope, period_name, nps, delta, len(agents), len(comments))
        return ScopeSnapshot(scope=scope, period=period_name, nps_global=nps,
                             agents=agents, comments=comments, nps_delta=delta)

    # --- mode inspection (calibrage) --------------------------------------
    def inspect(self) -> None:
        log.info("=== MODE INSPECTION ===")
        log.info("URL courante : %s", self.page.url)
        self.reveal_widgets()

        dump_lines: list[str] = [f"URL: {self.page.url}", ""]

        # 1) Presence des widgets.
        for title in [self.cfg.widget_nps_gauge, self.cfg.widget_agents,
                      self.cfg.widget_comments]:
            present = self._text_present(title)
            msg = f"Widget '{title}' : {'TROUVE' if present else 'ABSENT'}"
            log.info(msg)
            dump_lines.append(msg)

        # 2) Dump des libelles candidats (pour recaler la config si besoin).
        dump_lines.append("\n--- Libelles contenant des mots-cles ---")
        for kw in ["NPS", "Indicateurs", "collaborateur", "Commentaires",
                   "Afficher", "Site", "motif"]:
            try:
                loc = self.page.get_by_text(kw, exact=False)
                n = min(loc.count(), 25)
                found = []
                for i in range(n):
                    try:
                        t = loc.nth(i).inner_text(timeout=600).strip()
                        if t and len(t) < 90:
                            found.append(t)
                    except Exception:
                        continue
                uniq = sorted(set(found))
                dump_lines.append(f"[{kw}] ({len(uniq)}): " + " | ".join(uniq[:25]))
            except Exception as e:  # noqa: BLE001
                dump_lines.append(f"[{kw}] erreur: {e}")

        # 3) Nombre de tables sur la page.
        try:
            ntab = self.page.locator("table").count()
            dump_lines.append(f"\nNombre de <table> sur la page : {ntab}")
        except Exception:
            pass

        # 4) Lectures metier.
        nps = self.read_global_nps()
        log.info("Jauge NPS lue = %s", nps)
        dump_lines.append(f"\nJauge NPS lue = {nps}")

        agents = self.read_agents()
        log.info("Agents detectes = %d", len(agents))
        dump_lines.append(f"Agents detectes = {len(agents)}")
        for a in agents[:8]:
            line = (f"  {a.ldap} ({DIRECTORY.name(a.ldap)}) | NPS={a.score_nps} "
                    f"CSAT={a.csat} res={a.taux_resolution} part={a.nb_participations}")
            log.info(line)
            dump_lines.append(line)

        comments = self.read_comments(limit=6, deep=False)
        log.info("Commentaires detectes (apercu) = %d", len(comments))
        dump_lines.append(f"Commentaires detectes = {len(comments)}")
        for c in comments[:5]:
            line = f"  [{c.note}] {c.magasin} / {c.region} : {c.texte[:80]}"
            log.info(line)
            dump_lines.append(line)

        # 5) Ecriture du fichier de diagnostic + capture.
        dump = Path(CFG.out_dir) / "inspect_dump.txt"
        try:
            dump.write_text("\n".join(dump_lines), encoding="utf-8")
            log.info(">>> Diagnostic ecrit : %s  (envoyez-moi ce fichier si un "
                     "widget reste ABSENT)", dump)
        except Exception:
            pass
        shot = Path(CFG.out_dir) / "inspect_screenshot.png"
        try:
            self.page.screenshot(path=str(shot), full_page=True)
            log.info("Capture d'ecran du dashboard : %s", shot)
        except Exception:
            pass

    def inspect_date(self) -> None:
        """Diagnostic cible : dump le popover du filtre Date + les cartes jauges.

        Produit reports/date_dump.txt (+ captures) avec le HTML exact du
        popover Date (ferme puis selecteur deroule) et le detail des cartes
        'par rapport' de l'en-tete (pour distinguer NPS=36 de Cette annee=32).
        """
        log.info("=== INSPECTION FILTRE DATE ===")
        self.reveal_widgets()
        lines: list[str] = [f"URL: {self.page.url}", ""]

        # Coller a l'etat horaire (filtre enregistre applique).
        try:
            self.select_saved_filter(self.cfg.saved_filter_global)
        except Exception as e:  # noqa: BLE001
            lines.append(f"select_saved_filter ERREUR: {e}")

        # --- 1) Cartes jauges de l'en-tete (celles avec "par rapport") -------
        lines.append("--- CARTES 'par rapport' (jauges d'en-tete) ---")
        js_cards = r"""() => {
          const cards=[...document.querySelectorAll('div,section')].filter(el=>{
            const t=(el.innerText||'');
            return /par rapport/i.test(t) && t.length<600;
          }).sort((a,b)=>a.innerText.length-b.innerText.length);
          const seen=new Set(), out=[];
          for (const c of cards){
            const t=(c.innerText||'').replace(/\s+/g,' ').trim();
            if (seen.has(t)) continue; seen.add(t);
            const nums=[];
            c.querySelectorAll('*').forEach(n=>{
              if (n.children.length) return;
              const s=(n.textContent||'').trim();
              if (/^-?\d{1,4}$/.test(s)){
                const fs=parseFloat(getComputedStyle(n).fontSize)||0;
                nums.push(s+'@'+Math.round(fs)+'px');
              }
            });
            out.push({text:t.slice(0,180), nums:nums.join(', ')});
            if (out.length>=12) break;
          }
          return out;
        }"""
        try:
            for c in self.page.evaluate(js_cards):
                lines.append(f"  TXT : {c['text']}")
                lines.append(f"  NUMS: {c['nums']}")
                lines.append("")
        except Exception as e:  # noqa: BLE001
            lines.append(f"gauge dump ERREUR: {e}")
        lines.append(f"read_global_nps() actuel = {self.read_global_nps()}")

        # --- 2) Ouverture du filtre Date + dump du popover (ferme) -----------
        lines.append("\n--- POPOVER DATE (ferme) ---")
        try:
            self.page.keyboard.press("Escape")
        except Exception:
            pass
        time.sleep(0.3)
        opened = self._open_date_pill()
        lines.append(f"_open_date_pill() = {opened}")
        js_popover = r"""() => {
          function up(el,k){let c=el;for(let i=0;i<k&&c;i++)c=c.parentElement;return c;}
          let anchor=null;
          for (const n of document.querySelectorAll('*')){
            if (n.children.length) continue;
            if (/Affichage des donn|Plage de dates/i.test(n.textContent||'')){anchor=n;break;}
          }
          if(!anchor) return {err:'ancre (Affichage des donnees) introuvable'};
          const pop=up(anchor,8);
          const inter=[];
          pop.querySelectorAll("select,[role=combobox],[role=listbox],"+
            "[role=option],button,[role=button],input,[class*=elect],"+
            "[class*=ropdown],[class*=ombo]").forEach(e=>{
            const r=e.getBoundingClientRect();
            inter.push({tag:e.tagName.toLowerCase(),
              role:e.getAttribute('role')||'',
              cls:(e.className||'').toString().slice(0,70),
              txt:(e.innerText||e.value||'').replace(/\s+/g,' ').trim().slice(0,45),
              vis:(r.width>0&&r.height>0)});
          });
          let html=pop.outerHTML||'';
          if(html.length>16000) html=html.slice(0,16000)+'\n...[TRONQUE]';
          return {inter, html};
        }"""
        if opened:
            try:
                d = self.page.evaluate(js_popover)
                if d.get("err"):
                    lines.append("ERREUR: " + d["err"])
                else:
                    lines.append("Elements interactifs du popover :")
                    for it in d["inter"]:
                        lines.append(
                            f"  <{it['tag']}> role={it['role']!r} vis={it['vis']} "
                            f"txt={it['txt']!r} cls={it['cls']!r}")
                    lines.append("\n>>> HTML POPOVER :\n" + d["html"])
            except Exception as e:  # noqa: BLE001
                lines.append(f"popover dump ERREUR: {e}")
            try:
                self.page.screenshot(
                    path=str(Path(CFG.out_dir) / "date_popover_closed.png"))
            except Exception:
                pass

            # --- 3) Derouler le selecteur de periode + lister les options ----
            lines.append("\n--- POPOVER DATE (selecteur deroule) ---")
            self._open_period_combobox()
            time.sleep(0.7)
            js_options = r"""() => {
              const W=["Aujourd'hui","Hier","Cette semaine","La semaine dernière",
                "Ce mois-ci","Le mois dernier","Ce trimestre","Le trimestre dernier",
                "Cette année","L'année dernière","Plage de dates",
                "Toute la période","7 derniers jours","30 derniers jours",
                "Hier et aujourd'hui"];
              const words=new RegExp('^('+W.join('|')+')$');
              const out=[], seen=new Set();
              document.querySelectorAll('*').forEach(e=>{
                if (e.children.length) return;
                const t=(e.textContent||'').trim();
                if(!t||t.length>32) return;
                const r=e.getBoundingClientRect();
                if(r.width<=0||r.height<=0) return;
                const pr=e.parentElement?e.parentElement.getAttribute('role'):'';
                if (words.test(t) || /option|menuitem/i.test(pr||'') ||
                    /option|menuitem/i.test(e.getAttribute('role')||'')){
                  const k=t+'|'+(pr||'');
                  if(!seen.has(k)){seen.add(k);
                    out.push({tag:e.tagName.toLowerCase(),
                      role:e.getAttribute('role')||pr||'',txt:t});}
                }
              });
              return out.slice(0,40);
            }"""
            try:
                opts = self.page.evaluate(js_options)
                lines.append(f"Options/periodes visibles ({len(opts)}):")
                for o in opts:
                    lines.append(f"  [{o['tag']} role={o['role']!r}] {o['txt']!r}")
            except Exception as e:  # noqa: BLE001
                lines.append(f"options dump ERREUR: {e}")
            try:
                self.page.screenshot(
                    path=str(Path(CFG.out_dir) / "date_popover_open.png"))
            except Exception:
                pass

        out = Path(CFG.out_dir) / "date_dump.txt"
        try:
            out.write_text("\n".join(lines), encoding="utf-8")
            log.info(">>> Diagnostic Date ecrit : %s", out)
            log.info(">>> Captures : date_popover_closed.png / "
                     "date_popover_open.png (dossier reports\\)")
        except Exception as e:  # noqa: BLE001
            log.warning("Ecriture date_dump echouee: %s", e)

    def inspect_filters(self) -> None:
        """Diagnostic cible : bouton 'Filtres' + menu des filtres enregistres.

        Produit reports/filters_dump.txt (+ captures) : liste des boutons
        'Filtres' candidats, puis apres ouverture, les entrees du menu (Wave 1
        / Wave 2 / Wave 3 / NPS - Rabat ...) avec tag/role/classe pour fiabiliser
        le clic.
        """
        log.info("=== INSPECTION MENU FILTRES ===")
        self.reveal_widgets()
        lines: list[str] = [f"URL: {self.page.url}", ""]

        # --- 1) Candidats pour le bouton qui ouvre le menu des filtres -------
        lines.append("--- BOUTONS 'Filtres' CANDIDATS ---")
        js_btns = r"""() => {
          const out=[];
          document.querySelectorAll('button,[role=button],a,div,span').forEach(e=>{
            const t=(e.textContent||'').replace(/\s+/g,' ').trim();
            if(!t || t.length>40) return;
            if(!/filtre/i.test(t)) return;
            const r=e.getBoundingClientRect();
            if(r.width<=0||r.height<=0) return;
            out.push({tag:e.tagName.toLowerCase(),
              role:e.getAttribute('role')||'',
              txt:t.slice(0,40),
              cls:(e.getAttribute('class')||'').slice(0,80),
              aria:e.getAttribute('aria-label')||''});
          });
          return out.slice(0,25);
        }"""
        try:
            for b in self.page.evaluate(js_btns):
                lines.append(f"  <{b['tag']}> role={b['role']!r} "
                             f"txt={b['txt']!r} aria={b['aria']!r} cls={b['cls']!r}")
        except Exception as e:  # noqa: BLE001
            lines.append(f"btns dump ERREUR: {e}")

        # --- 2) Ouverture du menu via _open_filters_menu ---------------------
        try:
            self.page.screenshot(
                path=str(Path(CFG.out_dir) / "filtres_menu_closed.png"))
        except Exception:
            pass
        opened = self._open_filters_menu()
        lines.append(f"\n_open_filters_menu() = {opened}")

        # --- 3) Entrees visibles contenant un nom de filtre connu ------------
        lines.append("\n--- ENTREES DU MENU (apres ouverture) ---")
        js_entries = r"""() => {
          const NAMES=["Wave 1","Wave 2","Wave 3","NPS - Rabat",
            "Enregistrer sous","Enregistrer","Gérer les filtres",
            "Gerer les filtres"];
          const out=[];
          document.querySelectorAll('*').forEach(e=>{
            const t=(e.textContent||'').replace(/\s+/g,' ').trim();
            if(!t||t.length>40) return;
            const hit=NAMES.some(n=>t===n);
            if(!hit) return;
            const r=e.getBoundingClientRect();
            const vis=(r.width>0&&r.height>0);
            out.push({tag:e.tagName.toLowerCase(),
              role:e.getAttribute('role')||'',
              par:e.parentElement?(e.parentElement.getAttribute('role')||
                 e.parentElement.tagName.toLowerCase()):'',
              txt:t, vis,
              cls:(e.getAttribute('class')||'').slice(0,80)});
          });
          // dedoublonne tag+txt
          const seen=new Set(), res=[];
          for(const o of out){const k=o.tag+'|'+o.txt+'|'+o.cls;
            if(!seen.has(k)){seen.add(k);res.push(o);}}
          return res.slice(0,40);
        }"""
        try:
            entries = self.page.evaluate(js_entries)
            lines.append(f"Entrees detectees ({len(entries)}):")
            for o in entries:
                lines.append(
                    f"  <{o['tag']}> role={o['role']!r} par={o['par']!r} "
                    f"vis={o['vis']} txt={o['txt']!r} cls={o['cls']!r}")
        except Exception as e:  # noqa: BLE001
            lines.append(f"entries dump ERREUR: {e}")

        # --- 4) HTML du conteneur du menu (ancre sur 'Gerer les filtres') ----
        js_html = r"""() => {
          function up(el,k){let c=el;for(let i=0;i<k&&c;i++)c=c.parentElement;return c;}
          let anchor=null;
          for(const n of document.querySelectorAll('*')){
            if(n.children.length) continue;
            if(/G[ée]rer les filtres|Enregistrer sous/i.test(n.textContent||'')){
              anchor=n;break;}
          }
          if(!anchor) return {err:'ancre menu introuvable (menu ferme ?)'};
          const menu=up(anchor,6);
          let html=menu.outerHTML||'';
          if(html.length>14000) html=html.slice(0,14000)+'\n...[TRONQUE]';
          return {html};
        }"""
        try:
            d = self.page.evaluate(js_html)
            if d.get("err"):
                lines.append("\nHTML MENU: " + d["err"])
            else:
                lines.append("\n>>> HTML MENU FILTRES :\n" + d["html"])
        except Exception as e:  # noqa: BLE001
            lines.append(f"html menu dump ERREUR: {e}")
        try:
            self.page.screenshot(
                path=str(Path(CFG.out_dir) / "filtres_menu_open.png"))
        except Exception:
            pass

        out = Path(CFG.out_dir) / "filters_dump.txt"
        try:
            out.write_text("\n".join(lines), encoding="utf-8")
            log.info(">>> Diagnostic Filtres ecrit : %s", out)
            log.info(">>> Captures : filtres_menu_closed.png / "
                     "filtres_menu_open.png (dossier reports\\)")
        except Exception as e:  # noqa: BLE001
            log.warning("Ecriture filters_dump echouee: %s", e)

    def inspect_site(self) -> None:
        """Diagnostic cible du filtre 'Site AGENT' (doit rester = RABAT).

        1) applique le filtre enregistre global (etat normal du script),
        2) lit la grande jauge NPS (ce que le script voit),
        3) liste les 'pilules' de filtres (Touchpoint, Date, Site AGENT...),
        4) ouvre la pilule 'Site AGENT' et dumpe ses options + l'etat coche,
        pour fiabiliser un verrouillage Site AGENT = RABAT.

        Produit reports/site_dump.txt (+ captures site_pill_*.png).
        """
        log.info("=== INSPECTION FILTRE 'Site AGENT' ===")
        self.reveal_widgets()
        lines: list[str] = [f"URL: {self.page.url}", ""]

        # --- 1) etat normal du script : on applique le filtre global ---------
        try:
            self.select_saved_filter(self.cfg.saved_filter_global)
        except Exception as e:  # noqa: BLE001
            lines.append(f"select_saved_filter ERREUR: {e}")
        self._wait_settle()

        # --- 2) valeur NPS vue par le script apres ce filtre -----------------
        try:
            nps = self.read_global_nps()
            lines.append(f"NPS GLOBAL lu apres '{self.cfg.saved_filter_global}' : {nps}")
        except Exception as e:  # noqa: BLE001
            lines.append(f"read_global_nps ERREUR: {e}")
        lines.append("")

        # --- 3) pilules de filtres (barre de filtres de la page) -------------
        lines.append("--- PILULES DE FILTRES (barre) ---")
        js_pills = r"""() => {
          const out=[];
          document.querySelectorAll('button,[role=button],[role=combobox],a,div,span')
            .forEach(e=>{
              const t=(e.textContent||'').replace(/\s+/g,' ').trim();
              if(!t || t.length>60) return;
              const r=e.getBoundingClientRect();
              if(r.width<=0||r.height<=0) return;
              // on vise la barre de filtres : les pilules sont hautes dans la page
              if(r.top>420) return;
              out.push({tag:e.tagName.toLowerCase(),
                role:e.getAttribute('role')||'',
                txt:t.slice(0,60),
                aria:e.getAttribute('aria-label')||'',
                cls:(e.getAttribute('class')||'').slice(0,90),
                top:Math.round(r.top), left:Math.round(r.left)});
            });
          const seen=new Set(), res=[];
          for(const o of out){const k=o.tag+'|'+o.txt+'|'+o.left;
            if(!seen.has(k)){seen.add(k);res.push(o);}}
          return res.slice(0,60);
        }"""
        try:
            for o in self.page.evaluate(js_pills):
                lines.append(
                    f"  <{o['tag']}> role={o['role']!r} @({o['left']},{o['top']}) "
                    f"txt={o['txt']!r} aria={o['aria']!r} cls={o['cls']!r}")
        except Exception as e:  # noqa: BLE001
            lines.append(f"pills dump ERREUR: {e}")

        try:
            self.page.screenshot(
                path=str(Path(CFG.out_dir) / "site_pill_closed.png"))
        except Exception:
            pass

        # --- 4) ouverture de la pilule 'Site AGENT' --------------------------
        lines.append("\n--- OUVERTURE DE LA PILULE 'Site AGENT' ---")
        opened = False
        for getter in (
            lambda: self.page.get_by_role(
                "button", name=re.compile(r"Site\s*AGENT", re.I)),
            lambda: self.page.locator(
                "button, [role=button], [role=combobox]").filter(
                has_text=re.compile(r"Site\s*AGENT", re.I)),
            lambda: self.page.get_by_text(
                re.compile(r"Site\s*AGENT", re.I)),
        ):
            try:
                loc = getter().first
                loc.scroll_into_view_if_needed(timeout=1500)
                loc.click(timeout=2500)
                time.sleep(1.0)
                opened = True
                break
            except Exception:
                continue
        lines.append(f"pilule 'Site AGENT' cliquee = {opened}")

        # --- 5) options du menu deroulant (RABAT / WSQ / Tout...) ------------
        lines.append("\n--- OPTIONS DU MENU 'Site AGENT' ---")
        js_opts = r"""() => {
          const out=[];
          const nodes=document.querySelectorAll(
            "[role=option],[role=menuitemcheckbox],[role=checkbox],li,label");
          nodes.forEach(e=>{
            const t=(e.textContent||'').replace(/\s+/g,' ').trim();
            if(!t || t.length>40) return;
            const r=e.getBoundingClientRect();
            if(r.width<=0||r.height<=0) return;
            const inp=e.querySelector('input[type=checkbox]');
            out.push({tag:e.tagName.toLowerCase(),
              role:e.getAttribute('role')||'',
              txt:t.slice(0,40),
              sel:e.getAttribute('aria-selected')||'',
              chk:e.getAttribute('aria-checked')||
                  (inp?(inp.checked?'input:true':'input:false'):''),
              cls:(e.getAttribute('class')||'').slice(0,90)});
          });
          const seen=new Set(), res=[];
          for(const o of out){const k=o.tag+'|'+o.txt;
            if(!seen.has(k)){seen.add(k);res.push(o);}}
          return res.slice(0,60);
        }"""
        try:
            opts = self.page.evaluate(js_opts)
            lines.append(f"Options detectees ({len(opts)}):")
            for o in opts:
                lines.append(
                    f"  <{o['tag']}> role={o['role']!r} sel={o['sel']!r} "
                    f"chk={o['chk']!r} txt={o['txt']!r} cls={o['cls']!r}")
        except Exception as e:  # noqa: BLE001
            lines.append(f"options dump ERREUR: {e}")

        # --- 6) HTML du conteneur (ancre sur 'RABAT') -----------------------
        js_html = r"""() => {
          function up(el,k){let c=el;for(let i=0;i<k&&c;i++)c=c.parentElement;return c;}
          let anchor=null;
          for(const n of document.querySelectorAll('*')){
            if(n.children.length) continue;
            if(/^\s*RABAT\s*$/i.test(n.textContent||'')){anchor=n;break;}
          }
          if(!anchor) return {err:"ancre 'RABAT' introuvable (menu ferme ?)"};
          const box=up(anchor,6);
          let html=box.outerHTML||'';
          if(html.length>12000) html=html.slice(0,12000)+'\n...[TRONQUE]';
          return {html};
        }"""
        try:
            d = self.page.evaluate(js_html)
            if d.get("err"):
                lines.append("\nHTML MENU: " + d["err"])
            else:
                lines.append("\n>>> HTML MENU 'Site AGENT' :\n" + d["html"])
        except Exception as e:  # noqa: BLE001
            lines.append(f"html menu dump ERREUR: {e}")
        try:
            self.page.screenshot(
                path=str(Path(CFG.out_dir) / "site_pill_open.png"))
        except Exception:
            pass

        out = Path(CFG.out_dir) / "site_dump.txt"
        try:
            out.write_text("\n".join(lines), encoding="utf-8")
            log.info(">>> Diagnostic Site AGENT ecrit : %s", out)
            log.info(">>> Captures : site_pill_closed.png / "
                     "site_pill_open.png (dossier reports\\)")
        except Exception as e:  # noqa: BLE001
            log.warning("Ecriture site_dump echouee: %s", e)


# ===========================================================================
#  MAQUETTE EXCEL + EXPORT IMAGE
# ===========================================================================
# Styles
_THIN = Side(style="thin", color="D0D0D0")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
_SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
_WAVE_FILL = PatternFill("solid", fgColor="E2EFDA")
_HDR_FONT = Font(bold=True, color="FFFFFF", size=11)
_TITLE_FONT = Font(bold=True, size=14, color="1F4E78")
_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _nps_fill(v: float | None) -> PatternFill | None:
    if v is None:
        return None
    if v >= 65:
        return PatternFill("solid", fgColor="C6EFCE")   # vert
    if v >= 50:
        return PatternFill("solid", fgColor="FFEB9C")   # jaune
    return PatternFill("solid", fgColor="FFC7CE")       # rouge


def _comment_note_fill(note: str) -> PatternFill | None:
    """Couleur d'une note de commentaire NPS (0-6 detracteur ... 9-10 promoteur)."""
    v = parse_number(note)
    if v is None:
        return None
    if v >= 9:
        return PatternFill("solid", fgColor="C6EFCE")   # promoteur / vert
    if v >= 7:
        return PatternFill("solid", fgColor="FFEB9C")   # passif / jaune
    return PatternFill("solid", fgColor="FFC7CE")       # detracteur / rouge


def _style_cell(ws, r, c, value, *, bold=False, fill=None, align=_CENTER,
                font_color=None, number=False):
    cell = ws.cell(row=r, column=c, value=value)
    cell.border = _BORDER
    cell.alignment = align
    f = Font(bold=bold, color=font_color or "000000", size=10)
    cell.font = f
    if fill:
        cell.fill = fill
    return cell


def build_hourly_workbook(snap: ScopeSnapshot, when: dt.datetime) -> Path:
    """Maquette 'mise a jour horaire' : NPS global + NPS par agent."""
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl non installe (py -m pip install openpyxl).")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MAJ NPS"
    ws.sheet_view.showGridLines = False

    cols = ["Agent (Nom Prenom)", "Vague", "Score NPS", "CSAT", "CSAT Agent",
            "Taux resolution", "Nb participations"]
    ncol = len(cols)

    # Titre
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    t = ws.cell(row=1, column=1,
                value=f"Mise a jour NPS  -  {when:%d/%m/%Y  %H:%M}  (Rabat)")
    t.font = _TITLE_FONT
    t.alignment = _LEFT

    # Bandeau NPS global
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    g = ws.cell(row=2, column=1,
                value=f"NPS GLOBAL (jour en cours) : "
                      f"{_fmt(snap.nps_global)}   |   Agents : {len(snap.agents)}"
                      f"   |   Commentaires : {len(snap.comments)}")
    g.font = Font(bold=True, size=12, color="1F4E78")
    g.fill = _SUB_FILL
    g.alignment = _LEFT

    # Entetes tableau
    hr = 4
    for j, name in enumerate(cols, start=1):
        _style_cell(ws, hr, j, name, bold=True, fill=_HDR_FILL,
                    font_color="FFFFFF")

    # Lignes agents (triees par NPS desc, None en bas)
    agents = sorted(snap.agents,
                    key=lambda a: (a.score_nps is None, -(a.score_nps or 0)))
    r = hr + 1
    for a in agents:
        _style_cell(ws, r, 1, DIRECTORY.name(a.ldap), align=_LEFT)
        _style_cell(ws, r, 2, DIRECTORY.wave(a.ldap))
        c3 = _style_cell(ws, r, 3, _num(a.score_nps))
        if (f := _nps_fill(a.score_nps)):
            c3.fill = f
        _style_cell(ws, r, 4, _num(a.csat))
        _style_cell(ws, r, 5, _num(a.csat_agent))
        _style_cell(ws, r, 6, _pct(a.taux_resolution))
        _style_cell(ws, r, 7, _num(a.nb_participations))
        r += 1

    _autosize(ws, ncol, widths=[26, 8, 12, 10, 12, 16, 16])
    last_row = r - 1

    # --- Bloc commentaires (si presents) ---------------------------------
    if snap.comments:
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        ch = ws.cell(row=r, column=1,
                     value=f"Commentaires clients ({len(snap.comments)})")
        ch.font = Font(bold=True, size=12, color="1F4E78")
        ch.fill = _SUB_FILL
        ch.alignment = _LEFT
        r += 1
        ccols = ["Note", "Agent", "Magasin", "Region", "Quand", "Commentaire"]
        for j, name in enumerate(ccols, start=1):
            _style_cell(ws, r, j, name, bold=True, fill=_HDR_FILL,
                        font_color="FFFFFF")
        r += 1
        for c in snap.comments:
            cell = _style_cell(ws, r, 1, c.note)
            if (f := _comment_note_fill(c.note)):
                cell.fill = f
            _style_cell(ws, r, 2, c.agent_nom or c.agent_ldap, align=_LEFT)
            _style_cell(ws, r, 3, c.magasin, align=_LEFT)
            _style_cell(ws, r, 4, c.region, align=_LEFT)
            _style_cell(ws, r, 5, c.anciennete, align=_LEFT)
            _style_cell(ws, r, 6, c.texte, align=_LEFT)
            r += 1
        # Largeurs adaptees si colonnes commentaires plus larges.
        for j, w in enumerate([8, 24, 18, 14, 16, 80], start=1):
            cur = ws.column_dimensions[get_column_letter(j)].width or 0
            if w > cur:
                ws.column_dimensions[get_column_letter(j)].width = w
        last_row = r - 1

    ws.print_area = f"A1:{get_column_letter(ncol)}{last_row}"
    path = Path(CFG.out_dir) / f"MAJ_NPS_{when:%Y%m%d_%H%M}.xlsx"
    wb.save(path)
    log.info("Maquette horaire enregistree : %s", path)
    return path


def build_morning_workbook(snaps: list[ScopeSnapshot],
                           when: dt.datetime) -> Path:
    """Maquette 'rapport matinal' : J-1 / MTD / Semaine x Global+Waves + agents."""
    if not HAS_OPENPYXL:
        raise RuntimeError("openpyxl non installe (py -m pip install openpyxl).")
    wb = openpyxl.Workbook()

    # ---- Feuille SYNTHESE (NPS par vague et periode) ---------------------
    ws = wb.active
    ws.title = "Synthese"
    ws.sheet_view.showGridLines = False
    periods = _ordered_periods(snaps)
    scopes = _ordered_scopes(snaps)
    ncol = 1 + len(periods)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    t = ws.cell(row=1, column=1,
                value=f"Rapport NPS matinal  -  {when:%A %d/%m/%Y}  (Rabat)")
    t.font = _TITLE_FONT
    t.alignment = _LEFT

    hr = 3
    _style_cell(ws, hr, 1, "Perimetre / Periode", bold=True, fill=_HDR_FILL,
                font_color="FFFFFF", align=_LEFT)
    for j, p in enumerate(periods, start=2):
        _style_cell(ws, hr, j, p, bold=True, fill=_HDR_FILL, font_color="FFFFFF")

    index = {(s.scope, s.period): s for s in snaps}
    r = hr + 1
    for scope in scopes:
        _style_cell(ws, r, 1, scope, bold=True, fill=_WAVE_FILL, align=_LEFT)
        for j, p in enumerate(periods, start=2):
            s = index.get((scope, p))
            val = s.nps_global if s else None
            cell = _style_cell(ws, r, j, _num(val))
            if (f := _nps_fill(val)):
                cell.fill = f
        r += 1
    _autosize(ws, ncol, widths=[20] + [16] * len(periods))
    ws.print_area = f"A1:{get_column_letter(ncol)}{r-1}"

    # ---- Une feuille "detail agents" par (scope) -------------------------
    cols = ["Agent (Nom Prenom)", "Vague", "Score NPS", "CSAT", "CSAT Agent",
            "Taux resolution", "Nb participations", "Periode"]
    detail = wb.create_sheet("Detail agents")
    detail.sheet_view.showGridLines = False
    detail.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    dt_title = detail.cell(row=1, column=1,
                           value="Detail NPS par agent (toutes vagues / periodes)")
    dt_title.font = _TITLE_FONT
    for j, name in enumerate(cols, start=1):
        _style_cell(detail, 3, j, name, bold=True, fill=_HDR_FILL,
                    font_color="FFFFFF")
    rr = 4
    for s in snaps:
        if not s.agents:
            continue
        detail.merge_cells(start_row=rr, start_column=1,
                           end_row=rr, end_column=len(cols))
        band = detail.cell(row=rr, column=1,
                           value=f"{s.scope}  |  {s.period}  |  NPS global = "
                                 f"{_fmt(s.nps_global)}  |  {len(s.agents)} agents")
        band.font = Font(bold=True, color="1F4E78")
        band.fill = _SUB_FILL
        rr += 1
        for a in sorted(s.agents,
                        key=lambda x: (x.score_nps is None, -(x.score_nps or 0))):
            _style_cell(detail, rr, 1, DIRECTORY.name(a.ldap), align=_LEFT)
            _style_cell(detail, rr, 2, DIRECTORY.wave(a.ldap))
            c3 = _style_cell(detail, rr, 3, _num(a.score_nps))
            if (f := _nps_fill(a.score_nps)):
                c3.fill = f
            _style_cell(detail, rr, 4, _num(a.csat))
            _style_cell(detail, rr, 5, _num(a.csat_agent))
            _style_cell(detail, rr, 6, _pct(a.taux_resolution))
            _style_cell(detail, rr, 7, _num(a.nb_participations))
            _style_cell(detail, rr, 8, s.period)
            rr += 1
        rr += 1
    _autosize(detail, len(cols), widths=[26, 8, 12, 10, 12, 16, 16, 12])

    # ---- Feuille commentaires (retours clients) --------------------------
    all_comments = [c for s in snaps for c in s.comments]
    if all_comments:
        cw = wb.create_sheet("Retours clients")
        cw.sheet_view.showGridLines = False
        ccols = ["Note", "Agent", "Magasin", "Region", "Quand", "Commentaire"]
        cw.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(ccols))
        cw.cell(row=1, column=1, value="Retours clients").font = _TITLE_FONT
        for j, name in enumerate(ccols, start=1):
            _style_cell(cw, 3, j, name, bold=True, fill=_HDR_FILL,
                        font_color="FFFFFF")
        cr = 4
        seen = set()
        for c in all_comments:
            key = (c.texte or "")[:60]
            if key in seen:
                continue
            seen.add(key)
            cell = _style_cell(cw, cr, 1, c.note)
            if (f := _comment_note_fill(c.note)):
                cell.fill = f
            _style_cell(cw, cr, 2, c.agent_nom or c.agent_ldap, align=_LEFT)
            _style_cell(cw, cr, 3, c.magasin, align=_LEFT)
            _style_cell(cw, cr, 4, c.region, align=_LEFT)
            _style_cell(cw, cr, 5, c.anciennete, align=_LEFT)
            _style_cell(cw, cr, 6, c.texte, align=_LEFT)
            cr += 1
        _autosize(cw, len(ccols), widths=[8, 24, 18, 14, 16, 70])

    path = Path(CFG.out_dir) / f"Rapport_matinal_{when:%Y%m%d}.xlsx"
    wb.save(path)
    log.info("Maquette matinale enregistree : %s", path)
    return path


# --- helpers de formatage ---------------------------------------------------
def _fmt(v: float | None) -> str:
    return "n/d" if v is None else (str(int(v)) if float(v).is_integer()
                                    else f"{v:.1f}")


def _num(v: float | None):
    if v is None:
        return ""
    return int(v) if float(v).is_integer() else round(v, 2)


def _pct(v: float | None) -> str:
    return "" if v is None else f"{int(v)}%" if float(v).is_integer() else f"{v:.0f}%"


def _autosize(ws, ncol: int, widths: list[int]) -> None:
    for j in range(1, ncol + 1):
        w = widths[j - 1] if j - 1 < len(widths) else 14
        ws.column_dimensions[get_column_letter(j)].width = w


def _ordered_periods(snaps: list[ScopeSnapshot]) -> list[str]:
    order = ["J-1", "MTD", "Semaine"]
    present = {s.period for s in snaps}
    return [p for p in order if p in present] + \
           [p for p in present if p not in order]


def _ordered_scopes(snaps: list[ScopeSnapshot]) -> list[str]:
    order = ["Global", "Wave 1", "Wave 2", "Wave 3"]
    present = {s.scope for s in snaps}
    return [p for p in order if p in present] + \
           [p for p in present if p not in order]


# ===========================================================================
#  EXPORT XLSX -> IMAGE (capture)
# ===========================================================================
def export_xlsx_to_images(xlsx_path: Path) -> list[Path]:
    """
    Convertit chaque zone d'impression de chaque feuille en PNG.
    1) via excel2img (Excel COM) -> rendu 'Excel' fidele (Windows + Excel).
    2) sinon fallback : rendu HTML via Playwright (toujours dispo ici).
    """
    images: list[Path] = []
    # --- Tentative excel2img ---
    try:
        import excel2img  # type: ignore
        wb = openpyxl.load_workbook(xlsx_path)
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            rng = ws.print_area or _used_range(ws)
            out = xlsx_path.with_name(f"{xlsx_path.stem}__{_safe(sheet)}.png")
            try:
                excel2img.export_img(str(xlsx_path), str(out), sheet, rng)
                if out.exists():
                    images.append(out)
            except Exception as e:  # noqa: BLE001
                log.debug("excel2img feuille %s echoue: %s", sheet, e)
        if images:
            log.info("Images Excel generees : %s", [p.name for p in images])
            return images
    except Exception as e:  # noqa: BLE001
        log.info("excel2img indisponible (%s) -> fallback HTML.", e)

    # --- Fallback HTML -> PNG ---
    try:
        images = _xlsx_to_png_via_html(xlsx_path)
    except Exception as e:  # noqa: BLE001
        log.warning("Fallback HTML echoue: %s", e)
    return images


def _used_range(ws) -> str:
    return f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"


def _safe(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9_-]+", "_", name)


def _xlsx_to_png_via_html(xlsx_path: Path) -> list[Path]:
    """Rend le classeur en HTML stylise puis screenshot via Playwright."""
    if not HAS_PLAYWRIGHT:
        raise RuntimeError("Playwright requis pour le fallback image.")
    wb = openpyxl.load_workbook(xlsx_path)
    images: list[Path] = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        page = browser.new_page(viewport={"width": 1400, "height": 900},
                                device_scale_factor=2)
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            html = _sheet_to_html(ws)
            page.set_content(html, wait_until="networkidle")
            out = xlsx_path.with_name(f"{xlsx_path.stem}__{_safe(sheet)}.png")
            try:
                page.locator("table").first.screenshot(path=str(out))
            except Exception:
                page.screenshot(path=str(out), full_page=True)
            if out.exists():
                images.append(out)
        browser.close()
    log.info("Images (HTML) generees : %s", [p.name for p in images])
    return images


def _sheet_to_html(ws) -> str:
    rows_html = []
    for row in ws.iter_rows():
        cells = []
        for cell in row:
            v = "" if cell.value is None else str(cell.value)
            bold = "font-weight:700;" if (cell.font and cell.font.bold) else ""
            bg = ""
            try:
                if cell.fill and cell.fill.fgColor and cell.fill.fgColor.rgb \
                        and cell.fill.fgColor.rgb not in ("00000000", None):
                    rgb = str(cell.fill.fgColor.rgb)[-6:]
                    bg = f"background:#{rgb};"
            except Exception:
                pass
            color = ""
            try:
                if cell.font and cell.font.color and cell.font.color.rgb:
                    c = str(cell.font.color.rgb)[-6:]
                    if c and c != "000000":
                        color = f"color:#{c};"
            except Exception:
                pass
            cells.append(
                f'<td style="border:1px solid #ccc;padding:4px 8px;'
                f'{bold}{bg}{color}white-space:nowrap;font-size:13px;">{v}</td>'
            )
        rows_html.append("<tr>" + "".join(cells) + "</tr>")
    return (
        "<html><head><meta charset='utf-8'><style>"
        "body{font-family:Calibri,Arial,sans-serif;margin:16px;background:#fff;}"
        "table{border-collapse:collapse;}"
        "</style></head><body><table>"
        + "".join(rows_html) + "</table></body></html>"
    )


# ===========================================================================
#  CARTE STYLEE (HTML -> PNG) facon maquette dashboard
# ===========================================================================
ASSETS_DIR = Path(__file__).resolve().parent / "assets"
_MIME = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg",
         ".svg": "image/svg+xml", ".webp": "image/webp", ".gif": "image/gif"}


def _data_uri(filename: str) -> str:
    p = ASSETS_DIR / filename
    try:
        if p.exists():
            import base64
            mime = _MIME.get(p.suffix.lower(), "image/png")
            b64 = base64.b64encode(p.read_bytes()).decode("ascii")
            return f"data:{mime};base64,{b64}"
    except Exception:  # noqa: BLE001
        pass
    return ""


def _first_asset(*cands: str) -> str:
    for c in cands:
        u = _data_uri(c)
        if u:
            return u
    return ""


def _esc(s) -> str:
    s = "" if s is None else str(s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _nps_pill_class(v: float | None) -> str:
    if v is None:
        return "pill pill-na"
    if v >= 65:
        return "pill pill-green"
    if v >= 50:
        return "pill pill-yellow"
    return "pill pill-red"


def _note_pill_class(note: str) -> str:
    v = parse_number(note)
    if v is None:
        return "npill"
    if v >= 9:
        return "npill n-green"
    if v >= 7:
        return "npill n-yellow"
    return "npill n-red"


_CARD_CSS = """
* { box-sizing: border-box; margin: 0; padding: 0; }
body { background: #eef1f6; font-family: 'Segoe UI', Arial, sans-serif;
       color: #1b2437; }
#card { width: 1460px; background: #fff; border-radius: 22px; overflow: hidden;
        box-shadow: 0 18px 50px rgba(20,30,60,.12); }
.header { position: relative; display: flex; align-items: center;
          gap: 26px; padding: 22px 30px; }
.header::after { content:''; position:absolute; right:0; top:0; height:100%;
   width:320px; background:linear-gradient(120deg,#8ec63f 0%,#5aa02a 100%); }
.hwrap-photo { position:absolute; right:0; top:0; height:100%; width:320px;
   object-fit:cover; z-index:0; }
.hwrap-photo::after{content:'';}
.logos { display:flex; align-items:center; gap:16px; z-index:2; }
.logo-img { height:40px; }
.fallback-foundever { font-weight:800; font-size:24px; color:#5b2be0;
   letter-spacing:.3px; }
.fallback-lm { display:inline-flex; align-items:center; gap:8px;
   background:#fff; border:2px solid #7ab800; border-radius:8px;
   padding:4px 10px; font-weight:800; color:#2b2b2b; }
.fallback-lm .tri { width:0;height:0;border-left:10px solid transparent;
   border-right:10px solid transparent;border-bottom:16px solid #7ab800; }
.sep { width:1px; height:34px; background:#d8dce6; }
.titlebox { z-index:2; }
.titlebox h1 { font-size:26px; font-weight:800; color:#17223b; }
.titlebox .meta { display:flex; align-items:center; gap:10px; margin-top:6px;
   color:#6b7280; font-size:14px; }
.titlebox .meta .date { color:#17223b; font-weight:600; }
.chips { display:flex; gap:18px; margin-top:8px; font-size:14px;
   color:#30405f; z-index:2; }
.chips b { color:#17223b; }
.grid { display:flex; gap:20px; padding:22px 26px 26px; }
.col-left { flex:1; display:flex; flex-direction:column; gap:20px; min-width:0; }
.col-right { width:300px; display:flex; flex-direction:column; gap:20px; }
.section { display:flex; gap:16px; }
.side { width:150px; flex:0 0 150px; }
.side .ic { width:46px;height:46px;border-radius:12px;background:#efeafe;
   display:flex;align-items:center;justify-content:center;font-size:22px;
   color:#6c5ce7; margin-bottom:10px; }
.side h3 { font-size:18px; color:#17223b; line-height:1.2; }
.side p { font-size:12px; color:#9aa3b2; margin-top:8px; }
.tablewrap { flex:1; min-width:0; }
table { width:100%; border-collapse:separate; border-spacing:0 0;
   font-size:13.5px; }
thead th { background:#273a5b; color:#fff; font-weight:600; text-align:left;
   padding:11px 12px; }
thead th:first-child { border-top-left-radius:10px; }
thead th:last-child { border-top-right-radius:10px; text-align:center; }
tbody td { padding:9px 12px; border-bottom:1px solid #eef1f6; color:#2a3550; }
tbody tr:nth-child(even) td { background:#f7f9fc; }
.center { text-align:center; }
.pill, .npill { display:inline-block; min-width:54px; text-align:center;
   padding:5px 10px; border-radius:7px; font-weight:700; }
.pill-green,.n-green { background:#c9edd4; color:#15803d; }
.pill-yellow,.n-yellow { background:#fdeeb3; color:#8a6a08; }
.pill-red,.n-red { background:#f9cccc; color:#b42318; }
.pill-na { background:#eceff4; color:#8a93a5; }
.npill { min-width:34px; }
.agentname { font-weight:600; color:#1b2437; }
.verb { color:#39445c; }
.npsblock { background:#fff; border:1px solid #eef1f6; border-radius:18px;
   padding:22px; box-shadow:0 10px 24px rgba(20,30,60,.06); position:relative; }
.npsblock .check { position:absolute; right:18px; top:18px; width:30px;
   height:30px; border-radius:50%; background:#2ecc71; color:#fff;
   display:flex; align-items:center; justify-content:center; font-weight:800; }
.npsblock .lbl { color:#6b7280; font-size:15px; margin-top:6px; }
.npsblock .big { font-size:72px; font-weight:800; color:#17223b;
   line-height:1; margin-top:4px; }
.delta { margin-top:8px; font-weight:700; font-size:15px; }
.delta.up { color:#15803d; }
.delta.down { color:#b42318; }
.spark { margin-top:14px; }
.footer-logo { background:#fff; border:1px solid #eef1f6; border-radius:18px;
   padding:22px; text-align:center; box-shadow:0 10px 24px rgba(20,30,60,.06); }
.footer-logo .duo { display:flex; align-items:center; justify-content:center;
   gap:14px; }
.footer-logo .tag { margin-top:14px; font-size:15px; color:#30405f; }
.footer-logo .tag b { color:#7ab800; }
"""


def _logo_foundever() -> str:
    uri = _first_asset("foundever.png", "foundever.svg", "foundever.jpg")
    if uri:
        return f"<img class='logo-img' src='{uri}' alt='foundever'>"
    return "<span class='fallback-foundever'>foundever<sup>™</sup></span>"


def _logo_lm() -> str:
    uri = _first_asset("leroy_merlin.png", "leroymerlin.png",
                        "leroy_merlin.svg", "leroy_merlin.jpg")
    if uri:
        return f"<img class='logo-img' src='{uri}' alt='Leroy Merlin'>"
    return ("<span class='fallback-lm'><span class='tri'></span>"
            "LEROY MERLIN</span>")


def _spark_svg() -> str:
    # Mini courbe decorative facon tendance a la hausse.
    return ("<svg class='spark' width='250' height='56' viewBox='0 0 250 56'>"
            "<polyline fill='none' stroke='#2ecc71' stroke-width='3' "
            "points='2,46 40,40 78,44 116,30 154,34 192,18 240,10'/>"
            "<circle cx='240' cy='10' r='5' fill='#2ecc71'/></svg>")


def _agent_rows_html(snap: ScopeSnapshot) -> str:
    rows = []
    for a in snap.agents:
        nom = _esc(DIRECTORY.name(a.ldap))
        wave = _esc(DIRECTORY.wave(a.ldap))
        rows.append(
            "<tr>"
            f"<td class='agentname'>{nom}</td>"
            f"<td class='center'>{wave}</td>"
            f"<td class='center'><span class='{_nps_pill_class(a.score_nps)}'>"
            f"{_fmt(a.score_nps)}</span></td>"
            f"<td class='center'>{_num(a.csat)}</td>"
            f"<td class='center'>{_num(a.csat_agent)}</td>"
            f"<td class='center'>{_pct(a.taux_resolution)}</td>"
            f"<td class='center'>{_num(a.nb_participations)}</td>"
            "</tr>")
    if not rows:
        rows.append("<tr><td colspan='7' class='center' "
                    "style='color:#9aa3b2;padding:18px'>Aucun agent</td></tr>")
    return "".join(rows)


def _comment_rows_html(snap: ScopeSnapshot) -> str:
    rows = []
    for c in snap.comments:
        rows.append(
            "<tr>"
            f"<td class='center'><span class='{_note_pill_class(c.note)}'>"
            f"{_esc(c.note)}</span></td>"
            f"<td class='agentname'>{_esc(c.agent_nom)}</td>"
            f"<td>{_esc(c.magasin)}</td>"
            f"<td>{_esc(c.region)}</td>"
            f"<td style='color:#e08a1e'>{_esc(c.anciennete)}</td>"
            f"<td class='verb'>{_esc(c.texte)}</td>"
            "</tr>")
    if not rows:
        rows.append("<tr><td colspan='6' class='center' "
                    "style='color:#9aa3b2;padding:18px'>Aucun commentaire</td></tr>")
    return "".join(rows)


def build_hourly_card_html(snap: ScopeSnapshot, when: dt.datetime) -> str:
    photo = _first_asset("warehouse.jpg", "warehouse.png", "warehouse.webp",
                         "banner.jpg", "banner.png")
    photo_html = (f"<img class='hwrap-photo' src='{photo}'>" if photo else "")
    lm2 = _logo_lm()

    delta_html = ""
    if snap.nps_delta is not None:
        up = snap.nps_delta >= 0
        arrow = "▲" if up else "▼"
        sign = "+" if snap.nps_delta > 0 else ""
        delta_html = (f"<div class='delta {'up' if up else 'down'}'>"
                      f"{arrow} {sign}{int(snap.nps_delta)} pts</div>")

    nagents = len(snap.agents)
    ncom = len(snap.comments)

    body = f"""
<div id="card">
  <div class="header">
    {photo_html}
    <div class="logos">
      {_logo_foundever()}
      <span class="sep"></span>
      {lm2}
    </div>
    <div class="titlebox">
      <h1>Mise à jour NPS</h1>
      <div class="meta"><span class="date">🗓 {when:%d/%m/%Y %H:%M} (Rabat)</span></div>
      <div class="chips">
        <span>NPS GLOBAL (jour en cours) : <b>{_fmt(snap.nps_global)}</b></span>
        <span>Agents : <b>{nagents}</b></span>
        <span>Commentaires : <b>{ncom}</b></span>
      </div>
    </div>
  </div>

  <div class="grid">
    <div class="col-left">
      <div class="section">
        <div class="side">
          <div class="ic">👤</div>
          <h3>Performance<br>par agent</h3>
        </div>
        <div class="tablewrap">
          <table>
            <thead><tr>
              <th>Agent (Nom Prénom)</th><th class="center">Vague</th>
              <th class="center">Score NPS</th><th class="center">CSAT</th>
              <th class="center">CSAT Agent</th><th class="center">Taux résolution</th>
              <th class="center">Nb participations</th>
            </tr></thead>
            <tbody>{_agent_rows_html(snap)}</tbody>
          </table>
        </div>
      </div>

      <div class="section">
        <div class="side">
          <div class="ic">💬</div>
          <h3>Commentaires<br>clients ({ncom})</h3>
          <p>Une vue détaillée des commentaires clients et de leur analyse.</p>
        </div>
        <div class="tablewrap">
          <table>
            <thead><tr>
              <th class="center">Note</th><th>Agent</th><th>Magasin</th>
              <th>Région</th><th>Quand</th><th>Commentaire</th>
            </tr></thead>
            <tbody>{_comment_rows_html(snap)}</tbody>
          </table>
        </div>
      </div>
    </div>

    <div class="col-right">
      <div class="npsblock">
        <div class="check">✓</div>
        <div class="lbl">NPS Global</div>
        <div class="big">{_fmt(snap.nps_global)}</div>
        {delta_html}
        {_spark_svg()}
      </div>
      <div class="footer-logo">
        <div class="duo">{_logo_foundever()}<span class="sep"></span>{lm2}</div>
        <div class="tag">Ensemble, créons une meilleure<br>
          <b>expérience client</b></div>
      </div>
    </div>
  </div>
</div>
"""
    return ("<!DOCTYPE html><html lang='fr'><head><meta charset='utf-8'>"
            "<style>" + _CARD_CSS + "</style></head><body>" + body +
            "</body></html>")


# ===========================================================================
#  ONETEAM : presse-papier + envoi
# ===========================================================================
def copy_image_to_clipboard(png_path: Path) -> bool:
    """Copie une image PNG dans le presse-papier Windows (format DIB)."""
    try:
        from PIL import Image  # type: ignore
        import win32clipboard  # type: ignore
        import io
        img = Image.open(png_path).convert("RGB")
        buf = io.BytesIO()
        img.save(buf, "BMP")
        data = buf.getvalue()[14:]  # retire l'entete BMP -> DIB
        buf.close()
        win32clipboard.OpenClipboard()
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32clipboard.CF_DIB, data)
        win32clipboard.CloseClipboard()
        return True
    except Exception as e:  # noqa: BLE001
        log.warning("Copie image presse-papier echouee: %s", e)
        return False


def send_to_oneteam(images: list[Path], caption: str) -> None:
    """
    Poste la/les capture(s) dans Oneteam (une par une).
      - autosend=True : focalise la fenetre Oneteam, colle chaque image
        (Ctrl+V) et valide. (Gardez le canal 'NPS Daily' ouvert.)
      - sinon : copie la 1re image au presse-papier + notification (manuel).
    """
    images = [p for p in (images or []) if p]
    if not images:
        log.warning("Aucune image a envoyer a Oneteam.")
        return

    log.info("Captures pretes : %d image(s) (canal cible: %s)",
             len(images), CFG.oneteam_channel)

    if not CFG.oneteam_autosend:
        copy_image_to_clipboard(images[0])
        _notify("NPS Daily pret",
                f"Collez (Ctrl+V) dans Oneteam / {CFG.oneteam_channel} "
                f"({len(images)} image(s)).")
        log.info("AUTOSEND desactive -> collez manuellement (Ctrl+V).")
        return

    try:
        import pyautogui  # type: ignore
        pyautogui.FAILSAFE = True

        # On memorise la position de la souris et la fenetre active AVANT
        # l'envoi, pour tout remettre en place apres (moins d'interruption
        # quand on travaille pendant que le robot poste).
        try:
            saved_mouse = pyautogui.position()
        except Exception:  # noqa: BLE001
            saved_mouse = None
        prev_win = _active_foreground_window()

        try:
            w = _oneteam_window()
            if w is None:
                log.warning("Fenetre Oneteam non trouvee -> collage manuel requis.")
                _notify("NPS Daily",
                        "Fenetre Oneteam introuvable. Collez manuellement (Ctrl+V).")
                return
            _activate_window(w)
            time.sleep(CFG.oneteam_focus_pause)
            w = _oneteam_window() or w

            sent = 0
            for idx, img in enumerate(images):
                if not copy_image_to_clipboard(img):
                    log.warning("Image %s non copiee -> ignoree.", img)
                    continue
                if not _paste_one_image(pyautogui, w):
                    # mode test (pas de validation) : stop apres le collage.
                    return
                sent += 1
                if idx < len(images) - 1:
                    time.sleep(1.2)   # laisser le message precedent partir
            log.info("%d capture(s) envoyee(s) dans Oneteam (%s).",
                     sent, CFG.oneteam_channel)
        finally:
            # On rend la main a l'utilisateur : fenetre precedente au premier
            # plan + curseur a sa place d'origine.
            if CFG.oneteam_restore_focus and prev_win is not None:
                try:
                    _activate_window(prev_win)
                except Exception:  # noqa: BLE001
                    pass
            if CFG.oneteam_restore_mouse and saved_mouse is not None:
                try:
                    pyautogui.moveTo(saved_mouse[0], saved_mouse[1], duration=0)
                except Exception:  # noqa: BLE001
                    pass
    except Exception as e:  # noqa: BLE001
        log.warning("Envoi auto Oneteam echoue (%s) -> collage manuel.", e)
        _notify("NPS Daily",
                "Envoi auto KO. Collez manuellement (Ctrl+V) dans Oneteam.")


def _paste_one_image(pyautogui, w) -> bool:
    """Colle l'image du presse-papier dans Oneteam et valide.

    Renvoie True si l'image a ete envoyee ; False en mode test (collage sans
    validation) pour signaler qu'il faut s'arreter la.
    """
    # Relire la fenetre (geometrie fraiche apres maximisation).
    w = _oneteam_window() or w
    ix = w.left + int(w.width * CFG.oneteam_input_rel_x)
    iy = w.top + int(w.height * CFG.oneteam_input_rel_y)
    log.info("Oneteam : fenetre @(%d,%d) %dx%d -> clic saisie @(%d,%d)",
             w.left, w.top, w.width, w.height, ix, iy)
    pyautogui.click(ix, iy)
    time.sleep(0.6)
    pyautogui.hotkey("ctrl", "v")
    time.sleep(CFG.oneteam_paste_wait)   # laisser l'apercu/upload se faire
    _oneteam_debug_shot(pyautogui, "apres_collage")

    if not CFG.oneteam_send_enter and not CFG.oneteam_click_send_button:
        log.info("Image collee dans Oneteam (%s) SANS envoi (mode test). "
                 "Verifiez le canal puis validez vous-meme.",
                 CFG.oneteam_channel)
        _notify("NPS Daily",
                "Image collee (test). Verifiez le canal puis envoyez.")
        return False

    if CFG.oneteam_click_send_button:
        sx = w.left + int(w.width * CFG.oneteam_send_rel_x)
        sy = w.top + int(w.height * CFG.oneteam_send_rel_y)
        pyautogui.click(sx, sy)
    else:
        pyautogui.press("enter")
    time.sleep(1.0)
    _oneteam_debug_shot(pyautogui, "apres_envoi")
    return True


def _oneteam_debug_shot(pyautogui, tag: str) -> None:
    """Enregistre une capture d'ecran de diagnostic dans reports\\ ."""
    if not CFG.oneteam_debug_screenshot:
        return
    try:
        ts = time.strftime("%Y%m%d_%H%M%S")
        p = Path(CFG.out_dir) / f"oneteam_{tag}_{ts}.png"
        pyautogui.screenshot(str(p))
        log.info("Capture diagnostic Oneteam : %s", p)
    except Exception as e:  # noqa: BLE001
        log.debug("Capture diagnostic Oneteam echouee: %s", e)


def _active_foreground_window():
    """Renvoie la fenetre actuellement au premier plan (ou None).

    Sert a rendre le focus a l'utilisateur apres l'envoi dans Oneteam.
    """
    try:
        import pygetwindow as gw  # type: ignore
        return gw.getActiveWindow()
    except Exception:  # noqa: BLE001
        return None


def _oneteam_window():
    """Renvoie la fenetre Oneteam (EverTeam) ou None.

    Essaie plusieurs intitules possibles (EverTeam via Citrix peut titrer la
    fenetre 'Ever', 'EverTeam', 'Oneteam' ou 'Citrix').
    """
    try:
        import pygetwindow as gw  # type: ignore
    except Exception as e:  # noqa: BLE001
        log.debug("pygetwindow indisponible: %s", e)
        return None
    try:
        allw = gw.getAllWindows()
    except Exception:
        return None

    excl = tuple(x.lower() for x in CFG.oneteam_window_exclude)

    def _ok(w) -> bool:
        title = (w.title or "").lower()
        if not title or w.width <= 300 or w.height <= 300:
            return False
        return not any(x in title for x in excl)   # jamais la console du robot

    # Priorite : titres forts (EverTeam) d'abord, generiques ensuite.
    titles = ["everteam", "ever team", CFG.oneteam_window_title.lower(),
              "ever", "oneteam", "one team", "citrix"]
    for tl in titles:
        for w in allw:
            if tl in (w.title or "").lower() and _ok(w):
                return w
    return None


def _activate_window(w) -> None:
    """Met la fenetre au premier plan, et la maximise pour une geometrie stable.

    (Le clic sur la zone de saisie est calcule en fraction de la fenetre : si
    la geometrie varie d'un envoi a l'autre, le clic rate. On maximise donc.)
    """
    try:
        if getattr(w, "isMinimized", False):
            w.restore()
            time.sleep(0.3)
    except Exception:
        pass
    if CFG.oneteam_maximize_before_send:
        try:
            w.maximize()
            time.sleep(0.3)
        except Exception:
            pass
    # Activation (focus). Deux tentatives : certaines versions throttlent.
    for _ in range(2):
        try:
            w.activate()
            time.sleep(0.25)
            break
        except Exception:
            time.sleep(0.2)


def _list_windows_diag() -> list[str]:
    out: list[str] = []
    try:
        import pygetwindow as gw  # type: ignore
        for w in gw.getAllWindows():
            title = (w.title or "").strip()
            if not title:
                continue
            out.append(f"'{title[:60]}' @({w.left},{w.top}) {w.width}x{w.height}")
    except Exception as e:  # noqa: BLE001
        out.append(f"(pygetwindow indisponible: {e})")
    return out


def _notify(title: str, msg: str) -> None:
    try:
        from win10toast import ToastNotifier  # type: ignore
        ToastNotifier().show_toast(title, msg, duration=6, threaded=True)
    except Exception:
        log.info("[NOTIF] %s - %s", title, msg)


# ===========================================================================
#  ORCHESTRATION
# ===========================================================================
def run_hourly_update(dash: QualtricsDashboard) -> None:
    when = now_tz()
    log.info("##### MISE A JOUR HORAIRE %s #####", when.strftime("%H:%M"))
    snap = dash.snapshot(
        scope="Global",
        period_label=CFG.date_label_today,
        period_name="Aujourd'hui",
        saved_filter=CFG.saved_filter_global,
        with_comments=True,
    )
    # Excel = source de donnees (archivage) ; la carte stylee = capture Oneteam.
    xlsx = build_hourly_workbook(snap, when)
    images: list[Path] = []
    try:
        html = build_hourly_card_html(snap, when)
        out = Path(CFG.out_dir) / f"Carte_NPS_{when:%Y%m%d_%H%M}.png"
        styled = dash.render_html_to_png(html, out)
        if styled:
            images = [Path(styled)]
            log.info("Carte stylee generee : %s", styled)
    except Exception as e:  # noqa: BLE001
        log.warning("Rendu carte stylee KO (%s) -> repli Excel.", e)
    if not images:
        images = export_xlsx_to_images(xlsx)
    caption = (f"MAJ NPS {when:%H:%M} | Global={_fmt(snap.nps_global)} "
               f"| {len(snap.agents)} agents | {len(snap.comments)} commentaires")
    send_to_oneteam(images, caption)


def run_morning_report(dash: QualtricsDashboard) -> None:
    when = now_tz()
    log.info("##### RAPPORT MATINAL %s #####", when.strftime("%d/%m %H:%M"))
    periods = [
        ("J-1", CFG.date_label_yesterday),
        ("MTD", CFG.date_label_mtd),
        ("Semaine", CFG.date_label_week),
    ]
    scopes = [("Global", CFG.saved_filter_global)]
    scopes += [(name, filt) for name, filt in CFG.saved_filters_waves.items()]

    snaps: list[ScopeSnapshot] = []
    for period_name, period_label in periods:
        for scope_name, saved_filter in scopes:
            with_comments = (period_name == "J-1" and scope_name == "Global")
            try:
                snaps.append(dash.snapshot(
                    scope=scope_name,
                    period_label=period_label,
                    period_name=period_name,
                    saved_filter=saved_filter,
                    with_comments=with_comments,
                ))
            except Exception as e:  # noqa: BLE001
                log.error("Snapshot %s/%s KO: %s", scope_name, period_name, e)
                snaps.append(ScopeSnapshot(scope_name, period_name, None))

    xlsx = build_morning_workbook(snaps, when)
    images = export_xlsx_to_images(xlsx)
    caption = f"Rapport NPS matinal {when:%d/%m} (J-1 / MTD / Semaine)"
    send_to_oneteam(images, caption)


# ===========================================================================
#  SCHEDULER INTERNE
# ===========================================================================
def main_loop() -> None:
    dash = QualtricsDashboard(CFG)
    dash.start()
    log.info("Scheduler demarre. Rapport matinal a %02d:%02d, "
             "MAJ 1x/heure de %02dh a %02dh (Rabat). "
             "La 1re MAJ part tout de suite si on est dans la plage.",
             CFG.morning_hour, CFG.morning_minute,
             CFG.hourly_start, CFG.hourly_end)

    done_morning_on: dt.date | None = None
    done_hour_key: tuple[dt.date, int] | None = None

    try:
        while True:
            now = now_tz()
            today = now.date()

            # --- Rapport matinal (1x / jour) ---
            if (now.hour == CFG.morning_hour and now.minute >= CFG.morning_minute
                    and done_morning_on != today):
                try:
                    run_morning_report(dash)
                except Exception:
                    log.error("Rapport matinal en erreur:\n%s",
                              traceback.format_exc())
                finally:
                    done_morning_on = today

            # --- MAJ horaire : 1x par heure sur la plage 08->19 ---
            # On ne se limite PAS aux 5 premieres minutes : ainsi un lancement
            # en milieu d'heure envoie tout de suite, et une veille/ralenti qui
            # ferait rater le debut d'heure est rattrape des le reveil.
            if (CFG.hourly_start <= now.hour <= CFG.hourly_end
                    and done_hour_key != (today, now.hour)):
                try:
                    run_hourly_update(dash)
                except Exception:
                    log.error("MAJ horaire en erreur:\n%s",
                              traceback.format_exc())
                finally:
                    done_hour_key = (today, now.hour)

            time.sleep(CFG.poll_seconds)
    except KeyboardInterrupt:
        log.info("Arret demande (Ctrl+C).")
    finally:
        dash.stop()


# ===========================================================================
#  CLI
# ===========================================================================
def main() -> int:
    ap = argparse.ArgumentParser(description="Robot NPS -> Oneteam")
    ap.add_argument("--run", action="store_true",
                    help="Lance le scheduler persistant (production).")
    ap.add_argument("--once-hourly", action="store_true",
                    help="Fait une seule mise a jour horaire puis quitte.")
    ap.add_argument("--once-morning", action="store_true",
                    help="Fait un seul rapport matinal puis quitte.")
    ap.add_argument("--inspect", action="store_true",
                    help="Mode calibrage : affiche ce qui est detecte.")
    ap.add_argument("--inspect-date", action="store_true",
                    help="Diagnostic cible du filtre Date (dump HTML du popover).")
    ap.add_argument("--inspect-filters", action="store_true",
                    help="Diagnostic cible du menu 'Filtres' (dump des entrees "
                         "Wave 1/2/3 / NPS - Rabat).")
    ap.add_argument("--inspect-site", action="store_true",
                    help="Diagnostic cible du filtre 'Site AGENT' (verrou RABAT).")
    ap.add_argument("--no-autosend", action="store_true",
                    help="N'envoie pas auto dans Oneteam (copie presse-papier).")
    ap.add_argument("--autosend-dry", action="store_true",
                    help="Test envoi clavier/souris : focalise Oneteam et colle "
                         "l'image mais N'APPUIE PAS sur Entree (vous validez).")
    ap.add_argument("--send-button", action="store_true",
                    help="Valide en cliquant le bouton d'envoi (avion bleu) "
                         "au lieu de la touche Entree.")
    ap.add_argument("--inspect-oneteam", action="store_true",
                    help="Liste les fenetres ouvertes (pour calibrer le ciblage "
                         "de la fenetre EverTeam/Oneteam).")
    args = ap.parse_args()

    if args.no_autosend:
        CFG.oneteam_autosend = False
    if args.autosend_dry:
        CFG.oneteam_autosend = True
        CFG.oneteam_send_enter = False
    if args.send_button:
        CFG.oneteam_autosend = True
        CFG.oneteam_send_enter = False
        CFG.oneteam_click_send_button = True

    if args.inspect_oneteam:
        log.info("=== FENETRES OUVERTES ===")
        for line in _list_windows_diag():
            log.info("  %s", line)
        win = _oneteam_window()
        if win is not None:
            log.info("Fenetre Oneteam retenue : '%s' @(%d,%d) %dx%d",
                     (win.title or "")[:50], win.left, win.top,
                     win.width, win.height)
        else:
            log.warning("Aucune fenetre Oneteam reconnue (ajustez "
                        "oneteam_window_title).")
        return 0

    if not (args.run or args.once_hourly or args.once_morning or args.inspect
            or args.inspect_date or args.inspect_filters or args.inspect_site):
        ap.print_help()
        return 0

    if args.run:
        main_loop()
        return 0

    # Modes "one-shot" : on ouvre, on fait, on ferme.
    dash = QualtricsDashboard(CFG)
    dash.start()
    try:
        if args.inspect:
            dash.inspect()
        if args.inspect_date:
            dash.inspect_date()
        if args.inspect_filters:
            dash.inspect_filters()
        if args.inspect_site:
            dash.inspect_site()
        if args.once_morning:
            run_morning_report(dash)
        if args.once_hourly:
            run_hourly_update(dash)
    finally:
        if (args.inspect or args.inspect_date or args.inspect_filters
                or args.inspect_site):
            input("\n[INSPECTION] Verifiez la fenetre puis Entree pour fermer...")
        dash.stop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
