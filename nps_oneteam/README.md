# Robot NPS → Oneteam

Automatise la diffusion des indicateurs **NPS** (depuis le dashboard **Qualtrics XM**
« Vue détaillée Foundever ») vers **Oneteam / EverTeam** (canal **NPS Daily**),
sous forme de **maquette Excel** exportée en **capture image**.

> ⚠️ **À exécuter sur VOTRE PC Windows** (là où vivent la session SSO Qualtrics
> et l'application Oneteam). Un serveur/cloud n'a pas accès à ces deux éléments.

---

## 1. Ce que fait le robot

| Déclenchement | Contenu |
|---|---|
| **Rapport matinal** (1×/jour, 08:00 Rabat) | **J‑1 / MTD / Semaine en cours** × **Global + Wave 1 + Wave 2 + Wave 3** → NPS par vague + **NPS par agent** (Nom/Prénom) + retours clients J‑1 |
| **Mise à jour horaire** (08:00 → 19:00, chaque heure) | **NPS global du jour** + **NPS par agent** + **commentaires clients** s'il y en a |

- **Par agent** : lu via le menu `⋯ → Afficher les données` du widget
  *« Indicateurs clés par collaborateur »* (table **paginée complète** → tous les agents).
- **Commentaires** : lus dans *« Commentaires clients »*, avec
  `⋯ → Afficher l'enregistrement complet` pour récupérer **l'agent (LDAP)** et le
  **verbatim complet**. Les LDAP sont convertis en **Nom + Prénom** via `agents.csv`.
- **Filtres** : la **vague** se choisit dans le menu des filtres enregistrés
  (`NPS - Rabat ▾` → Wave 1/2/3) ; la **période** dans la pilule **Date**
  (*Hier* = J‑1, *Ce mois‑ci* = MTD, *Cette semaine*, *Aujourd'hui*).

---

## 2. Installation (une seule fois)

```bat
py -m pip install -r requirements.txt
py -m playwright install chromium
```

Microsoft Excel doit être installé (pour une capture au rendu Excel fidèle via
`excel2img`). Sinon le robot bascule automatiquement sur un rendu HTML équivalent.

---

## 3. Premier lancement — login SSO + calibrage

```bat
py nps_bot.py --inspect
```

1. Une fenêtre Chromium s'ouvre sur le dashboard → **connectez‑vous en SSO**
   (la session est mémorisée dans un profil persistant, pas besoin de recommencer).
2. Le robot affiche ce qu'il détecte (jauge NPS, nb d'agents, aperçu commentaires)
   et enregistre une capture `inspect_screenshot.png` dans le dossier de sortie.
3. Si une valeur est mal lue, ajustez la section **`SELECTORS`** en haut de
   `nps_bot.py` (libellés/textes des widgets), puis relancez `--inspect`.

---

## 4. Tests manuels

```bat
py nps_bot.py --once-hourly      REM une mise à jour horaire immédiate
py nps_bot.py --once-morning     REM un rapport matinal complet immédiat
py nps_bot.py --once-hourly --no-autosend   REM génère sans envoyer dans Oneteam
```

Les fichiers (`.xlsx` + `.png`) sont créés dans `…\NPS_Oneteam_Reports\`.

---

## 5. En production (toute la journée)

```bat
py nps_bot.py --run
```

- Gardez la fenêtre Chromium **et** Oneteam ouverts, canal **NPS Daily** affiché.
- Pour l'arrêter : `Ctrl + C`.

---

## 6. Envoi vers Oneteam

Oneteam/EverTeam étant une appli desktop sans API publique :

- `oneteam_autosend = True` (défaut) : le robot **met la fenêtre Oneteam au premier
  plan**, **colle l'image** (Ctrl+V) dans la zone de saisie et **envoie** (Entrée).
  → Laissez le **canal NPS Daily ouvert** (le robot ne change pas de canal).
- Si l'envoi auto échoue (ou `--no-autosend`) : l'image est **copiée dans le
  presse‑papier** + une notification s'affiche → **collez vous‑même (Ctrl+V)**.

Réglages dans la classe `Config` de `nps_bot.py` :
`oneteam_window_title`, `oneteam_channel`, `oneteam_autosend`.

---

## 7. Annuaire agents — `agents.csv`

Colonnes : `ldap,nom,prenom,wave`. **Mettez‑le à jour** à chaque arrivée/départ
(nouvelle vague, etc.). Un LDAP absent de l'annuaire est affiché tel quel.

> 🔒 **Confidentialité** : `agents.csv` contient des données personnelles → il
> est **ignoré par Git** et reste **uniquement en local** sur votre PC.
> À la première installation, copiez le modèle fourni :
>
> ```bat
> copy agents.example.csv agents.csv
> ```
>
> puis remplacez les lignes par vos agents réels.

---

## 8. Réglages principaux (`Config` en haut de `nps_bot.py`)

| Paramètre | Rôle | Défaut |
|---|---|---|
| `morning_hour` | Heure du rapport matinal | `8` |
| `hourly_start` / `hourly_end` | Plage des MAJ horaires | `8` / `19` |
| `comments_deep` / `comments_deep_limit` | Lire « Registre complet » pour attribuer l'agent | `True` / `15` |
| `settle_seconds` | Attente après un changement de filtre | `3.5` |
| `headless` | Fenêtre visible (nécessaire pour le SSO) | `False` |

---

## 9. Limites / à savoir

- Les **sélecteurs** du dashboard sont basés sur les libellés visibles ; si
  Qualtrics modifie l'interface, repassez par `--inspect` pour recaler.
- Le fuseau est **Africa/Casablanca** (shift 7h–19h).
- L'automatisation du collage Oneteam dépend du titre de la fenêtre
  (`oneteam_window_title`) ; en cas d'échec, le collage manuel reste disponible
  (image déjà dans le presse‑papier).
