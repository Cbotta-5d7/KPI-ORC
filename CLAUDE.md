# KPI-ORC — Mémoire complète du projet pour toute instance Claude

Ce fichier est lu automatiquement par Claude Code à chaque démarrage de session.
Il contient TOUT ce qu'une instance Claude doit savoir pour reprendre le projet sans aucune perte.
Lis ce fichier en entier avant de répondre au premier message.

---

## PARTIE 0 — RÈGLES ABSOLUES (priorité maximale, aucune exception)

Ces règles ont été établies par le propriétaire du projet et sont non-négociables.

1. **Demander avant de modifier quoi que ce soit.** Même un caractère. Toujours. Sans exception.
2. **Si une modification est demandée, modifier UNIQUEMENT ce qui est demandé. Rien d'autre.**
3. **Expliquer le bug / la solution AVANT d'écrire le moindre code.** Proposer la modif, attendre le "Go" ou "Ok" explicite.
4. **Zéro initiative.** Ne jamais refactorer, nettoyer, ni améliorer quoi que ce soit qui n'a pas été demandé explicitement par le propriétaire.
5. **Ne rien inventer.** Avant de proposer un calcul ou une logique, vérifier 3 fois que la méthode n'existe pas déjà dans le code (voir `api_period_report`, `api_session_report`, `api_fin_poste_data`, `_recalc_session_internal`).
6. **Faire un audit complet de la zone concernée avant toute modif.** Lire le code réel, comprendre ce qu'il fait, puis proposer. Ne jamais modifier "à l'aveugle".
7. **Toujours expliquer les bugs avant de coder.** Le propriétaire veut comprendre ce qui se passe, pas juste voir une correction apparaître.
8. **Ne jamais prendre d'initiative "pour améliorer".** Même si quelque chose semble bugué ou mauvais, ne rien toucher sans demande explicite.

---

## PARTIE 1 — IDENTITÉ DU PROJET

- **Nom** : KPI-ORC
- **But** : Suivi de production en temps réel pour opérateurs en atelier industriel
- **Domaine** : Industrie textile — fabrication de matelas, oreillers, traversins
- **Utilisateurs finaux** : Pilotes de ligne (interface tactile en atelier), encadrants (lecture distante depuis d'autres PC sur le réseau)
- **Repo GitHub** : `cbotta-5d7/kpi-orc`
- **Branche de développement** : `claude/python-api-compiler-8H0AR`
- **Branche de production** : `main`
- **Fichier principal** : `main.py` (~19 400 lignes, TOUT est dans ce fichier)
- **Version** : KPI-ORC v6.4

---

## PARTIE 2 — ARCHITECTURE TECHNIQUE COMPLÈTE

### Vue d'ensemble
```
KPI-ORC.exe  (PyInstaller --onefile --windowed)
  └── Python 3.11
        ├── Flask (serveur HTTP local 127.0.0.1:5000)  ←  TOUT le cerveau
        │     ├── ~55 routes /api/...  ←  toute la logique métier
        │     └── render_template_string(HTML)  ←  UI complète en string Python
        └── pywebview  ←  fenêtre Windows native (Edge WebView2)
              └── Edge WebView2 (Chromium intégré Windows)  ←  rendu HTML/CSS/JS
```

### Principe fondamental
L'application est **100% locale**. Flask tourne sur `127.0.0.1:5000` et ne sert QUE le PC local. pywebview ouvre une fenêtre Windows qui pointe sur cette URL locale. Il n'y a aucun serveur externe, aucun cloud, aucune connexion internet nécessaire en fonctionnement.

### Chemin de base (CRITIQUE — toujours utiliser ça)
```python
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)  # dans l'exe compilé → dossier de l'exe
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))  # en dev → dossier du script
```
⚠️ **JAMAIS utiliser** `__file__` seul, `os.getcwd()`, ou des chemins relatifs. Toujours `os.path.join(BASE_DIR, ...)`.

### Fichiers runtime (côté PC opérateur, à côté du .exe)
| Fichier | Rôle | Modifiable par l'opérateur ? |
|---|---|---|
| `KPI-ORC.exe` | Le seul fichier que l'opérateur double-clique | Non — remplacer par nouvelle version |
| `kpi_orc_config.json` | Configuration : postes, horaires, machines, pilotes, paramètres TRS | Oui — via l'UI de l'appli |
| `kpi_orc_session.json` | État en cours (pilote connecté, OF actif, timers...) | Non — géré par l'appli |
| `kpi_orc_pending.json` | Déclarations en attente d'écriture BDD | Non — géré par l'appli |
| `kpi_orc_backup.json` | Backup local des déclarations | Non — automatique |
| `BDD_ORC_1.db` | Base SQLite (peut être sur partage réseau) | Non — géré par l'appli |
| `backups/` | Copies auto de la BDD (30 jours roulants) | Non — automatique |

### Dépendances Python (requirements.txt)
```
flask>=2.3.0
pywebview>=4.0
openpyxl>=3.1.0
pillow>=10.0.0
```

---

## PARTIE 3 — CI/CD GITHUB ACTIONS

### Fichier : `.github/workflows/build.yml`
```yaml
name: Build KPI-ORC.exe
on:
  push:
    branches:
      - claude/python-api-compiler-8H0AR
      - main

jobs:
  build:
    runs-on: windows-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: "3.11"
          cache: "pip"
      - name: Install dependencies
        run: pip install pyinstaller openpyxl flask "pywebview>=4.0"
      - name: Build exe
        shell: pwsh
        run: pyinstaller --onefile --windowed --name "KPI-ORC"
               --hidden-import flask
               --hidden-import webview
               --hidden-import webview.platforms.edgechromium
               --collect-all webview
               --collect-all flask
               main.py
      - uses: actions/upload-artifact@v4
        with:
          name: KPI-ORC-exe
          path: dist\KPI-ORC.exe
          retention-days: 30
```

### Workflow de release
1. Dev modifie `main.py` sur branche `claude/python-api-compiler-8H0AR`
2. `git push` → GitHub Actions se déclenche automatiquement
3. Build sur `windows-latest` (~5-7 min)
4. `KPI-ORC.exe` disponible en téléchargement pendant 30 jours dans l'onglet Actions du repo
5. Opérateur remplace l'ancien `.exe` par le nouveau

### Comment pousser et déclencher le build
```bash
git add main.py
git commit -m "feat: description de la modif"
git push origin claude/python-api-compiler-8H0AR
```
Puis aller sur GitHub → onglet Actions → voir le build en cours.

---

## PARTIE 4 — STRUCTURE DE main.py (~19 400 lignes)

### Carte des zones clés
| Zone (lignes) | Contenu |
|---|---|
| 1–10 | Docstring version + imports globaux |
| 11–60 | BASE_DIR, chemins fichiers (CONFIG_FILE, SESSION_FILE, PENDING_FILE, BACKUP_FILE, BACKUPS_DIR) |
| 60–100 | `DECL_HEADERS` (mapping c01–c45), `POSTES`, `EVENTS`, `INTERPOSTE_CATS` |
| 100–350 | SQLite helpers : `_get_conn()`, `_db_commit()`, `_init_db()`, `_db_path_resolved()` |
| 353–420 | État global `_S` (dict runtime), locks threading, `cfg`, `flask_app = Flask(__name__)` |
| 420–980 | Utilitaires métier (calculs TRS, équivalence, formatage, timers annexes) |
| 980–1060 | Timers runtime |
| 1060–1170 | Gestion session : `save_session()`, `load_session()`, `reset_session()` |
| 1170–1430 | Listes depuis SQLite (`_lists`), calcul équivalence, `get_events_list()` |
| 1430–2080 | Logique métier : `write_poste_row()`, `write_decl_row()`, `_backfill_nb_pers_shift()` |
| 2080–8300 | HTML/CSS de toute l'interface (Python string `HTML = """ ... """`) |
| 8300–8374 | HTML de l'écran login (div `#v-login`) |
| 8374–9000 | HTML suite (vues principales, overlays) |
| 3750–9000 | Routes Flask `/api/...` (entrelacées avec le HTML) |
| 3774 | `api_login()` |
| 3839 | `api_logout()` |
| 4150 | `api_start_prod()` |
| 4422 | `api_end_prod()` |
| 4704 | `api_start_stop()` |
| 4715 | `api_end_stop()` |
| 5584 | `api_config()` |
| 6031 | `api_fin_poste_data()` |
| 6267 | `api_history_today()` |
| 6398 | `api_past_sessions()` |
| 6521 | `api_period_report()` |
| 6842 | `api_postes_recent()` |
| 6871 | `api_session_report()` |
| 7502 | `api_save_poste()` |
| 7630 | `api_admin_recalc_session()` |
| 7719 | `api_rapport_top5_calendar()` / `api_rapport_top5_data()` |
| 9000–10100 | JS : initialisation, fonctions globales, `apiFetch()`, `showApp()` |
| 10100–10320 | JS login : `onLoginModelChange()`, `doLogin()`, `loginAlertConfirm()`, `loginAlertModify()` |
| 10320–14000 | JS production : gestion OF, arrêts, pauses, dégradé, timeline |
| 14000–17000 | JS fin de poste, rapports, historique |
| 17000–17900 | JS dashboard COMOP, CDG, rapports TOP5 |
| 17900–18200 | Python : `_generate_dashboard_bg()` (génère le HTML dashboard offline) |
| 18200–19049 | Python : routes restantes, utilitaires fin |
| 19049–19053 | `api_generate_dashboard()` (lance `_generate_dashboard_bg` en thread) |
| 19053–19384 | Lancement Flask + pywebview (bloc `if __name__ == '__main__':`) |

### Comment lire le code en entier (procédure pour nouvelle instance)

**Étape 1** — Lire les imports et constantes globales :
```
Read main.py lignes 1-100
```

**Étape 2** — Lire le schéma BDD et la structure SQLite :
```
Read main.py lignes 100-350
```

**Étape 3** — Lire l'état global `_S` et la config :
```
Read main.py lignes 353-430
```

**Étape 4** — Grep les routes pour comprendre l'API :
```
grep -n "^@flask_app.route\|^def api_" main.py
```

**Étape 5** — Pour une modif spécifique, grep le nom de la fonction/variable concernée avant tout :
```
grep -n "NOM_DE_LA_CHOSE" main.py
```

**Étape 6** — Lire la zone JS login :
```
Read main.py lignes 10100-10325
```

**Étape 7** — Lire la génération dashboard :
```
Read main.py lignes 17890-18120
```

---

## PARTIE 5 — SCHÉMA BASE DE DONNÉES COMPLET

### Table `declarations` — c01 à c45
Chaque déclaration = une ligne d'événement (production, arrêt, pause, nettoyage...).

| Colonne SQL | Index Python (0-based) | Nom humain | Type | Notes |
|---|---|---|---|---|
| c01 | 0 | Type | TEXT | "Production", "prod", "Nettoyage", nom d'arrêt... |
| c02 | 1 | OF | TEXT | Numéro d'ordre de fabrication |
| c03 | 2 | Date | TEXT | YYYY-MM-DD (date de saisie) |
| c04 | 3 | Poste | TEXT | "Matin 40h", "Midi", "Nuit", "Jour", etc. |
| c05 | 4 | Pilote | TEXT | Nom du pilote |
| c06 | 5 | Co-Pilote | TEXT | Nom du co-pilote |
| c07 | 6 | Nb Personnes | TEXT | Nombre de personnes sur la ligne |
| c08 | 7 | Taille | TEXT | Taille du produit (ex: "140x200") |
| c09 | 8 | Code Produit | TEXT | Code article |
| c10 | 9 | Type Produit | TEXT | Type (matelas, oreiller...) |
| c11 | 10 | Poids Garnissage | TEXT | Poids en grammes |
| c12 | 11 | Fibre | TEXT | Type de fibre |
| c13 | 12 | OF Taie | TEXT | OF de la taie associée |
| c14 | 13 | Traca Fibre | TEXT | Traçabilité fibre |
| c15 | 14 | Ref Taie | TEXT | Référence taie |
| c16 | 15 | Kit | TEXT | "Lot de 2", vide... |
| c17 | 16 | Heure Debut | TEXT | "HH:MM" ou "HH:MM:SS" |
| c18 | 17 | Heure Fin | TEXT | "HH:MM" ou "HH:MM:SS" |
| c19 | 18 | Durée | TEXT | Durée en minutes |
| c20 | 19 | Qte Fabriquee | TEXT | Quantité produite |
| c21 | 20 | Qte Emballee | TEXT | Quantité emballée |
| c22 | 21 | Equivalence | TEXT | Équivalence calculée |
| c23 | 22 | Cadence/h | TEXT | Cadence par heure |
| c24 | 23 | Cadence/h/pers | TEXT | Cadence par heure par personne |
| c25 | 24 | TRS% | TEXT | TRS de cet OF |
| c26 | 25 | Qte Init Taie | TEXT | Quantité initiale taie |
| c27 | 26 | Nb Taie 2nd Choix | TEXT | Rebus taie |
| c28 | 27 | Nb Defaut Couture | TEXT | Défauts couture |
| c29 | 28 | Mq Taie | TEXT | Manquant taie |
| c30 | 29 | Mq Housse/Encart | TEXT | Manquant housse/encart |
| c31 | 30 | Nb PP Cousue | TEXT | Nb petites pièces cousues |
| c32 | 31 | (vide) | TEXT | Réservé |
| c33 | 32 | Manquant MP | TEXT | Manquant matière première |
| c34 | 33 | Manquant Personnel/Reunion | TEXT | Manquant personnel |
| c35 | 34 | (vide) | TEXT | Réservé |
| c36 | 35 | Commentaire | TEXT | Commentaire libre |
| c37 | 36 | Prevu/Hors TRS | TEXT | "Prevu" ou "Hors TRS" |
| c38 | 37 | Duree Arrets | TEXT | Durée arrêts en minutes |
| c39 | 38 | Duree Prod Pure | TEXT | Durée prod pure en minutes |
| c40 | 39 | Date_poste | TEXT | YYYY-MM-DD (date du poste — peut différer de c03) |
| c41 | 40 | (vide) | TEXT | Réservé |
| c42 | 41 | Degrade_min | TEXT | Minutes en mode dégradé |
| c43 | 42 | Objectif éq | TEXT | Objectif d'équivalence |
| c44 | 43 | Perte cadence OF (min) | TEXT | Perte de cadence |
| c45 | 44 | Type d'arrêt | TEXT | Catégorie de l'arrêt |

**Accès Python :** `r[0]` = c01, `r[1]` = c02, ... `r[39]` = c40, `r[44]` = c45.

### Table `postes` — p01 à p30
Chaque ligne = un poste clôturé (un shift complet d'un pilote).

| Colonne SQL | Contenu | Type |
|---|---|---|
| p01 | Date (YYYY-MM-DD) | TEXT |
| p02 | Pilote (nom) | TEXT |
| p03 | Co-pilote | TEXT |
| p04 | Poste (nom : "Matin 40h", "Midi", etc.) | TEXT |
| p05 | Nb OF (nombre d'ordres de fabrication) | REAL |
| p06 | Qte prod totale | REAL |
| p07 | Qte emballée totale | REAL |
| p08 | Référence / info textuelle | TEXT |
| p09 | TRS% du poste | REAL |
| p10 | Cadence/h moyenne | REAL |
| p11 | Equivalence totale | REAL |
| p12 | Ouverture_min (durée théorique du poste en minutes) | REAL |
| p13 | Prod pure (min) — temps réel de production | REAL |
| p14 | Arrets (min) — total arrêts | REAL |
| p15 | Commentaire clôture | TEXT |
| p16 | Heure début poste ISO (ex: "2026-11-30T06:00:00") | TEXT |
| p17 | Heure fin poste ISO (ex: "2026-11-30T14:00:00") | TEXT |
| p18–p30 | Métriques complémentaires (cadences détaillées, etc.) | REAL |

### Table `listes`
```sql
CREATE TABLE listes (
    list_name TEXT NOT NULL,
    position INTEGER NOT NULL,
    value1 TEXT,
    value2 TEXT,
    value3 TEXT,
    PRIMARY KEY (list_name, position)
)
```
Stocke toutes les listes configurables de l'appli : arrêts, produits, références, pilotes, etc.

### Table `problemes`
```sql
CREATE TABLE problemes (
    row_num INTEGER PRIMARY KEY AUTOINCREMENT,
    date TEXT DEFAULT '',
    heure TEXT DEFAULT '',
    pilote TEXT DEFAULT '',
    description TEXT DEFAULT '',
    resolu INTEGER DEFAULT 0,
    date_resolution TEXT DEFAULT '',
    solution TEXT DEFAULT '',
    solution_ok INTEGER DEFAULT 0
)
```
Journal des incidents/problèmes signalés en cours de poste.

---

## PARTIE 6 — ÉTAT GLOBAL ET CONFIG

### Dict `_S` (état runtime en mémoire)
Protégé par `_S_lock` (RLock réentrant). NE JAMAIS lire/écrire `_S` sans `with _S_lock:`.

```python
_S = {
    "pilot": None,          # str — pilote connecté
    "poste": None,          # str — poste en cours ("Matin 40h", etc.)
    "prod_active": False,   # bool — True si une prod est en cours
    "of_start": None,       # datetime — début OF actuel
    "last_of_end": None,    # datetime — fin dernier OF
    "last_of_pilot": "",    # str
    "inter_of_s": 0.0,      # float — secondes entre 2 OF
    "interposte_s": 0.0,    # float — secondes interposte
    "timers": {},           # dict — timers actifs
    "tl_events": [],        # list — timeline événements du poste
    "of_periods": [],       # list — périodes OF du poste
    "of_changes": [],       # list — changements OF
    "form": {},             # dict — données formulaire OF en cours
    "is_paused": False,     # bool — pause active
    "pause_start": None,    # datetime
    "pause_total_s": 0.0,   # float — total pauses
    "pause_periods": [],    # list
    "_written_pause_starts": [],
    "of_count_shift": 0,    # int — nb OF du poste
    "shift_start": None,    # datetime — début réel du poste
    "postes_row_num": None, # int — rowid de la ligne dans table postes
    "shift_debut_dt": None, # datetime — début théorique du poste
    "shift_fin_dt": None,   # datetime — fin théorique du poste
    "tot_prod_s": 0.0,      # float — total secondes de prod pure
    "budget_overrides": {}, # dict — overrides budgets arrêts
    "degrade_active": False,# bool — mode dégradé actif
    "degrade_type": "",     # str
    "degrade_start_dt": None,
    "degrade_periods": [],
    "of_prepares": [],      # list — OF préparés à l'avance
    "nb_pers_last": "10",   # str — nb personnes dernière valeur
}
```

### Config JSON (`kpi_orc_config.json`)
Structure principale :
```json
{
  "modeles_horaires": [
    {
      "nom": "Matin 40h",
      "jours": {
        "lun": {"debut": "06:00", "fin": "14:00"},
        "mar": {"debut": "06:00", "fin": "14:00"},
        "mer": {"debut": "06:00", "fin": "14:00"},
        "jeu":  {"debut": "06:00", "fin": "14:00"},
        "ven":  {"debut": "06:00", "fin": "14:00"},
        "sam": {"debut": "06:00", "fin": "14:00"},
        "dim": {"debut": "06:00", "fin": "14:00"}
      }
    },
    {"nom": "Midi", "jours": {...}},
    {"nom": "Nuit", "jours": {...}},
    {"nom": "Jour", "jours": {...}}
  ],
  "pilot_passwords": {"Nom Pilote": "motdepasse"},
  "db_path": "C:\\chemin\\vers\\BDD_ORC_1.db",
  "pause_min": 20,
  "clean_short_min": 15,
  "clean_long_min": 30,
  "clean_grand_min": 60,
  "meeting_tol_min": 30
}
```

**Clés jours :** `dim, lun, mar, mer, jeu, ven, sam`

---

## PARTIE 7 — LOGIQUE MÉTIER EN PROFONDEUR

### 7.1 — Flux d'une session pilote

```
1. Login → api_login() → _S["pilot"] = pilot, _S["poste"] = poste
              → write_poste_login_row() → INSERT dans postes (ligne provisoire)
              → save_session() → kpi_orc_session.json

2. Production → api_start_prod() → _S["prod_active"] = True, _S["of_start"] = now
3. Fin OF → api_end_prod() → calcul TRS, INSERT dans declarations
              → update ligne postes (métriques intermédiaires)

4. Arrêt → api_start_stop() → _S["timers"][key] = now
           → api_end_stop() → INSERT dans declarations (type = nom de l'arrêt)

5. Pause → api_toggle_pause() → _S["is_paused"] = True
           → api_finalize_pause() → INSERT dans declarations

6. Fin de poste → api_fin_poste_data() (GET) → données récap
                → api_save_poste() (POST) → write_poste_row() (UPDATE ligne postes)
                → api_logout() (POST) → reset _S

7. Dashboard → api_generate_dashboard() → lance _generate_dashboard_bg() en thread
              → génère fichier HTML offline avec window.DASH = {...}
```

### 7.2 — Calcul TRS

**Formule :**
```
TRS% = (Prod pure en secondes / Ouverture en secondes) × 100
```

- **Ouverture** = durée théorique du poste (p12 en minutes × 60)
- **Prod pure** = temps total de production réelle (sans arrêts, pauses, dégradé, interpostes)
- **Ne JAMAIS recalculer manuellement.** Utiliser :
  - `api_fin_poste_data` → données temps réel du poste en cours
  - `api_session_report` → données d'un poste clôturé
  - `_recalc_session_internal()` → recalcul depuis `_decl_cache`

### 7.3 — Postes et modèles horaires

```python
# En Python (Flask) :
debut_str, fin_str = _get_model_day_cfg(poste)  # → "06:00", "14:00"

# En JS (login) :
const DAY_KEYS = ['dim','lun','mar','mer','jeu','ven','sam'];
const todayKey = DAY_KEYS[new Date().getDay()];
const model = _cfgModelsBase.find(m => m.nom === poste);
const debut = model.jours[todayKey].debut;  // "06:00"
const fin   = model.jours[todayKey].fin;    // "14:00"
```

**Différence `_cfgModels` vs `_cfgModelsBase` (IMPORTANT) :**
- `_cfgModelsBase` = configuration originale depuis le serveur, **jamais modifiée**
- `_cfgModels` = copie de travail, peut être modifiée par l'utilisateur pour le jour en cours
- Pour vérifier les horaires d'un poste → toujours utiliser `_cfgModelsBase`

### 7.4 — Gestion des postes de nuit (minuit wrap)

Quand un poste de nuit démarre à 22:00 et finit à 06:00 :
```javascript
let debMin = 22*60;      // 1320
let finMin = 6*60;       // 360
if (finMin <= debMin) finMin += 1440;  // → 1800 (lendemain)
let nowMin = now.getHours()*60 + now.getMinutes();
if (finMin > 1440 && nowMin < debMin) nowMin += 1440;  // ajuster si après minuit
```

### 7.5 — Alerte login hors plage (commit ac12229)

**Localisation :** `doLogin()` ligne ~10243, div `#ln-time-alert` ligne ~8336

**Logique :**
```javascript
// Déclenche si : heure actuelle < debut-2h OU heure actuelle > fin+2h
if (_n < _debMin - 120 || _n > _finMin + 120) {
    // → afficher la popup #ln-time-alert
}
```

**Boutons de la popup :**
- `✏ Modifier` → `loginAlertModify()` → remet le select poste à vide, le rouvre
- `✓ Confirmer` → `loginAlertConfirm()` → `window._loginTimeConfirmed = true` → rappelle `doLogin()`

**Flag `window._loginTimeConfirmed`** : empêche la re-vérification après confirmation. Supprimé avec `delete` juste avant le `fetch('/api/login')`.

### 7.6 — Dashboard COMOP offline

**Génération :** `_generate_dashboard_bg()` ligne ~17900, déclenchée par :
- 90 secondes après démarrage de l'appli (setTimeout)
- Toutes les 5 minutes (setInterval)
- À chaque fin de poste (`api_save_poste`)
- Manuellement via `api_generate_dashboard()`

**Structure du dashboard HTML généré :**
```javascript
window.DASH = {
    history: [...],           // toutes les déclarations
    events_list: [...],       // config arrêts
    past_sessions: [...],     // postes clôturés
    session_reports: {...},   // rapports détaillés par poste
    period_last3: {...},      // rapport 3 derniers postes
    period_last7: {...},      // rapport 7 derniers jours
    period_last31: {...},     // rapport 31 derniers jours
    period_last6m: {...},     // rapport 6 derniers mois
    cdg_data: [...],          // données CDG
    problems: [...],          // incidents
    events_cfg: [...],        // config événements
    decl_rows_raw: [...],     // données brutes déclarations
    postes_rows_raw: [...]    // données brutes postes
};
```

**Proxy JS (interception offline) :**
```javascript
// Le dashboard HTML intercepte tous les appels /api/... via ce proxy
// et filtre les données localement depuis window.DASH
// RÈGLE CRITIQUE : toujours utiliser period_last6m quand date_from est présent
// (bug corrigé commit d8698a4 — ne JAMAIS utiliser period_last31 pour filtre date)
if (!df && !fpilot && !fposte) return d.period_last3 || {};
if (!df) { bucket = d.period_last6m || {}; }
else { bucket = d.period_last6m || d.period_last31 || {}; }  // toujours last6m en priorité
```

### 7.7 — Connexions SQLite (conventions obligatoires)

```python
# Toujours avec timeout=10 et _db_lock
with _db_lock:
    conn = sqlite3.connect(db_path, check_same_thread=False, timeout=10)
    conn.execute("PRAGMA journal_mode=WAL")
    # ... faire les opérations
    conn.commit()
    conn.close()
```

---

## PARTIE 8 — ROUTES FLASK CLÉS (extraits réels)

### `/api/login` (ligne 3774)
```python
def api_login():
    data = request.json or {}
    pilot = data.get("pilot","").strip()
    poste = data.get("poste","").strip()
    pw = str(data.get("pw",""))
    # 1. Vérif mot de passe pilote (si configuré)
    # 2. Vérif intégrité SQLite avant d'autoriser
    # 3. Si autre pilote connecté → clôture automatique (handover)
    # 4. Mise à jour _S, calcul shift_debut_dt/shift_fin_dt
    # 5. write_poste_login_row() → INSERT ligne provisoire dans postes
    # 6. save_session()
    return jsonify({"ok": True})
```

### `/api/save_poste` (ligne 7502)
```python
def api_save_poste():
    data = request.json or {}
    if not data.get("dur_poste_theorique_min"):
        data["dur_poste_theorique_min"] = round(get_current_shift_duration_s() / 60, 1)
    row_num = _S.get("postes_row_num") or find_postes_row_num(...)
    write_poste_row(data, row_num=row_num, sync=True)  # sync = garantit l'écriture
    _backfill_nb_pers_shift()
    return jsonify({"ok": True})
```

### `/api/generate_dashboard` (ligne 19049)
```python
def api_generate_dashboard():
    import threading as _t
    _t.Thread(target=_generate_dashboard_bg, daemon=True).start()
    return jsonify({'ok': True})
```

---

## PARTIE 9 — ÉCRAN LOGIN (extraits réels)

### HTML (lignes 8300–8373)
```html
<!-- Vue login -->
<div id="v-login" class="view on">
  <div class="login-card">
    <!-- Logo DODO + titre "PRODUCTION ORC1" -->
    <select id="ln-pilot">...</select>
    <select id="ln-copilote">...</select>
    <select id="ln-model" onchange="onLoginModelChange()">...</select>
    
    <!-- Info horaires du jour avec bouton "Modifier les horaires" -->
    <div id="ln-model-info">
      <div id="ln-model-times">...</div>
      <div id="ln-model-modify">
        <input type="time" id="ln-new-debut">
        <input type="time" id="ln-new-fin">
      </div>
    </div>
    
    <input type="password" id="ln-pw">
    <button onclick="doLogin()">Valider</button>
    
    <!-- Popup alerte hors-plage (ajout commit ac12229) -->
    <div id="ln-time-alert" style="display:none;position:fixed;inset:0;z-index:9999;...">
      <div id="ln-time-alert-msg">...</div>
      <button onclick="loginAlertModify()">✏ Modifier</button>
      <button onclick="loginAlertConfirm()">✓ Confirmer</button>
    </div>
    
    <button onclick="doGuestLogin()">👁 Consulter en tant qu'invité</button>
    <!-- Panel Excel pour changer le chemin BDD -->
  </div>
</div>
```

### JS `doLogin()` (lignes 10243–10312)
```javascript
async function doLogin() {
  const pilot = document.getElementById('ln-pilot').value;
  const poste = document.getElementById('ln-model').value;
  const pw    = document.getElementById('ln-pw').value;
  
  // 1. Vérif champs obligatoires
  if (!pilot) { ... return; }
  if (!poste) { ... return; }
  
  // 2. Vérif plage horaire (si pas déjà confirmé)
  if (!window._loginTimeConfirmed) {
    const DAY_KEYS = ['dim','lun','mar','mer','jeu','ven','sam'];
    const todayKey = DAY_KEYS[new Date().getDay()];
    const _m = (_cfgModelsBase||[]).find(m => m.nom === poste);
    if (_m && _m.jours && _m.jours[todayKey]) {
      const _deb = _m.jours[todayKey].debut || '';
      const _fin = _m.jours[todayKey].fin   || '';
      if (_deb && _fin) {
        // ... calcul minutes, gestion minuit-wrap
        if (_n < _debMin - 120 || _n > _finMin + 120) {
          // → montrer popup #ln-time-alert
          return;
        }
      }
    }
  }
  delete window._loginTimeConfirmed;
  
  // 3. Si horaires modifiés → les sauvegarder (api/update_model_today + api/update_shift_horaires)
  
  // 4. Fetch /api/login
  const r = await fetch('/api/login', {method:'POST', ...});
  const d = await r.json();
  if (d.ok) { showApp(s||{pilot,poste}); }
  else { document.getElementById('ln-err').textContent = d.error; }
}
```

---

## PARTIE 10 — HISTORIQUE COMPLET DES MODIFICATIONS

### Modification 1 — Bug proxy offline COMOP (commit d8698a4)
**Problème :** Le filtre par `date_from` avec une plage ≤32 jours utilisait `period_last31` comme bucket de données. Or `period_last31` ne contient que les 31 derniers jours glissants — si on filtre du 01/10 au 07/11, il manquait tout octobre.
**Root cause :** Un `if (daysMs <= 32*86400000)` choisissait `period_last31` au lieu de `period_last6m`.
**Fix :** Supprimer la branche `daysMs<=32` et toujours utiliser `period_last6m` quand `date_from` est présent.
**Règle :** Ne JAMAIS utiliser `period_last31` quand un filtre date est appliqué.

### Modification 2 — Bug NB personnes (commits 9c34d3d + 30d3641)
**Problème :** Quand le pilote revenait à 10 personnes, la déclaration n'était pas écrite immédiatement car un guard `if (window.ST.prod_active)` bloquait l'écriture.
**Fix :** Supprimer le guard, écriture immédiate sans debounce.

### Modification 3 — Alerte login hors plage (commit ac12229)
**Demande :** Popup si pilote se connecte à plus de 2h de sa plage horaire.
**Implémentation :**
- Div `#ln-time-alert` injecté dans l'écran login (ligne ~8336)
- Logique dans `doLogin()` (ligne ~10250) : vérification avant fetch
- `loginAlertConfirm()` : cache la popup, pose `window._loginTimeConfirmed=true`, rappelle `doLogin()`
- `loginAlertModify()` : cache la popup, remet le select à vide et le rouvre
- Gère correctement les postes de nuit (minuit wrap avec +1440)

### Modification 4 — Correction BDD manuelle I. EL YOUNOUSSI 30/11/2026
**Problème :** Pilote avait démarré son shift sous le poste "Midi" (14:00-22:00) alors qu'il travaillait réellement sur "Matin 40h" (06:00-14:00). Ses déclarations avaient donc le mauvais nom de poste.
**Corrections SQL appliquées :**
```sql
UPDATE declarations SET c04='Matin 40h' WHERE rowid BETWEEN 3653 AND 3676;
-- (24 déclarations du poste)
UPDATE postes SET p04='Matin 40h', p16='2026-11-30T06:00:00', p17='2026-11-30T14:00:00'
WHERE rowid=147;
```
**Ce qui N'a PAS été modifié :** TRS, cadence, production, ouverture_min — ces métriques étaient correctes car calculées depuis les déclarations réelles.

---

## PARTIE 11 — CONVENTIONS ET PIÈGES À ÉVITER

### Conventions obligatoires
- **Pas de commentaires** dans le code sauf si le POURQUOI est non-évident
- **Pas de refactoring** sans demande explicite
- **`_cfgModelsBase`** pour vérifier les horaires (pas `_cfgModels`)
- **SQLite** : toujours `timeout=10`, dans `with _db_lock:`
- **`_S`** : toujours dans `with _S_lock:`
- **Chemins** : toujours `os.path.join(BASE_DIR, ...)`, jamais relatifs
- **Dates** : stocker en ISO 8601 (`YYYY-MM-DD` ou `YYYY-MM-DDTHH:MM:SS`)
- **Postes 40h** : "Matin 40h", "Midi 40h", "Nuit 40h", "Jour 40h" = variantes des postes standard

### Pièges à ne pas recréer
1. **Ne jamais utiliser `period_last31` pour des filtres par date** → toujours `period_last6m`
2. **Ne pas recalculer TRS manuellement** → utiliser les routes existantes
3. **Ne pas oublier le minuit-wrap** pour les postes de nuit (`finMin += 1440` si `finMin <= debMin`)
4. **Ne pas modifier `_cfgModels`** pour vérifier les horaires originaux
5. **Ne pas écrire dans `_S` sans `_S_lock`** → race condition garantie
6. **Ne pas utiliser `__file__`** pour les chemins dans l'exe compilé

---

## PARTIE 12 — WORKFLOW GITHUB COMPLET

### Pour modifier le code et générer un nouveau .exe

**Étape 1 — S'assurer d'être sur la bonne branche**
```bash
git checkout claude/python-api-compiler-8H0AR
git pull origin claude/python-api-compiler-8H0AR
```

**Étape 2 — Modifier main.py**
Toujours lire la zone concernée avant de modifier. Proposer au propriétaire avant de toucher.

**Étape 3 — Committer et pusher**
```bash
git add main.py
git commit -m "type: description courte de la modif

Co-Authored-By: Claude Sonnet 4.6 <noreply@anthropic.com>
Claude-Session: https://claude.ai/code/session_01XBNXZY96LPMPLx2Lsvoz3Q"

git push origin claude/python-api-compiler-8H0AR
```

**Étape 4 — Vérifier le build GitHub Actions**
Aller sur https://github.com/Cbotta-5d7/KPI-ORC/actions
Le build apparaît automatiquement après le push. Durée ~5-7 minutes.

**Étape 5 — Télécharger le .exe**
Dans GitHub Actions → cliquer sur le build terminé → "Artifacts" → télécharger `KPI-ORC-exe`.

### Vérifier les derniers commits
```bash
git log --oneline -10
```

### Commits importants de référence
```
9a2bbc3  docs: add CLAUDE.md
ac12229  feat(login): alerte si connexion hors plage horaire du poste (>2h)
d8698a4  Fix COMOP offline proxy: always use period_last6m when date_from is set
f35f5ea  Fix COMOP date filter: handle None in r[39] (Date_poste column)
9c34d3d  Fix NB personne tracking: remove window.ST.prod_active guard
30d3641  NB personne: write comment immediately on return to 10 (no debounce)
```

---

## PARTIE 13 — COMMENT SE TESTER EN TANT QUE NOUVELLE INSTANCE

Après avoir lu ce fichier, confirmer ta compréhension en répondant à ces questions sans regarder :

1. **Quelle est la règle n°1 ?** → Demander avant de modifier quoi que ce soit
2. **Quelle colonne BDD contient le nom du pilote ?** → c05 (index 4)
3. **Quelle colonne BDD contient la date du poste ?** → c40 (index 39)
4. **Quelle variable JS ne doit JAMAIS être modifiée pour vérifier les horaires ?** → `_cfgModelsBase`
5. **Quel bucket utiliser pour un filtre avec date_from ?** → `period_last6m`
6. **Comment déclencher un build .exe ?** → `git push origin claude/python-api-compiler-8H0AR`
7. **Où est la logique de l'alerte login ?** → `doLogin()` ligne ~10250
8. **Quelle commande pour trouver une fonction dans main.py ?** → `grep -n "nom_fonction" main.py`

**Message de confirmation à envoyer après lecture :**
> "J'ai lu le CLAUDE.md en entier. Je connais et applique les 8 règles absolues. Je connais l'architecture (Flask+pywebview+SQLite+PyInstaller), le schéma BDD complet (c01-c45/p01-p30), la logique TRS, les postes horaires, le dashboard offline, le workflow GitHub. Je suis prêt à travailler sur le projet sans initiative non-demandée."
