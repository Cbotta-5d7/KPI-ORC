# KPI-ORC — Mémoire complète du projet

Ce fichier est lu automatiquement par Claude Code à chaque démarrage de session.
Il contient tout ce qu'une nouvelle instance doit savoir pour reprendre sans aucune perte.

---

## RÈGLES ABSOLUES (toujours en vigueur, sans exception)

1. **Demander avant de modifier quoi que ce soit.** Même un caractère. Toujours.
2. **Si une modification est demandée, modifier UNIQUEMENT ce qui est demandé. Rien d'autre.**
3. **Expliquer le bug / la solution AVANT d'écrire le moindre code.** Proposer la modif, attendre le "Go".
4. **Zéro initiative.** Ne jamais refactorer, nettoyer, ni améliorer quoi que ce soit qui n'a pas été demandé explicitement.
5. **Ne rien inventer.** Avant de proposer un calcul, vérifier 3 fois que la méthode n'existe pas déjà dans le code (voir `api_period_report`, `api_session_report`, `api_fin_poste_data`).
6. **Faire un audit complet de la zone concernée avant toute modif.** Lire le code, comprendre, puis proposer.

---

## IDENTITÉ DU PROJET

- **Nom** : KPI-ORC
- **But** : Suivi de production en temps réel pour opérateurs en atelier (postes Matin / Midi / Nuit / Jour)
- **Domaine** : Industrie textile — fabrication de matelas/oreillers/traversins
- **Utilisateurs** : Pilotes de ligne (interface tactile), encadrants (lecture distante)
- **Repo GitHub** : `cbotta-5d7/kpi-orc`
- **Branche de dev** : `claude/python-api-compiler-8H0AR`
- **Branche de prod** : `main`

---

## ARCHITECTURE TECHNIQUE

```
KPI-ORC.exe  (PyInstaller --onefile --windowed)
  └── Python 3.11
        ├── Flask (serveur HTTP local 127.0.0.1:5000)  ←  toute la logique
        │     ├── ~55 routes /api/...
        │     └── render_template_string(HTML)  ←  UI complète en string Python
        └── pywebview  ←  fenêtre Windows native
              └── Edge WebView2 (Chromium)  ←  rendu HTML/CSS/JS
```

**Fichiers runtime (côté PC opérateur, à côté du .exe) :**
| Fichier | Rôle |
|---|---|
| `KPI-ORC.exe` | Le seul fichier que l'opérateur touche |
| `kpi_orc_config.json` | Configuration : postes, horaires, machines, pilotes, paramètres |
| `kpi_orc_session.json` | État en cours (pilote connecté, OF actif, timers...) |
| `kpi_orc_pending.json` | Déclarations en attente d'écriture BDD |
| `kpi_orc_backup.json` | Backup local des déclarations |
| `BDD_ORC_1.db` | Base SQLite (peut être sur partage réseau) |
| `backups/` | Copies auto de la BDD (30 jours roulants) |

**Chemin de base :**
```python
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)  # dans l'exe compilé
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))  # en dev
```
⚠️ Toujours utiliser `BASE_DIR` pour les chemins, jamais `__file__` seul.

---

## CI/CD — GitHub Actions

Fichier : `.github/workflows/build.yml`
- Trigger : push sur `main` ou `claude/python-api-compiler-8H0AR`
- Runner : `windows-latest`
- Python : 3.11
- Commande : `pyinstaller --onefile --windowed --name "KPI-ORC" --hidden-import flask --hidden-import webview --hidden-import webview.platforms.edgechromium --collect-all webview --collect-all flask main.py`
- Artifact : `KPI-ORC.exe` téléchargeable 30 jours

---

## STRUCTURE DE main.py (~19 400 lignes)

| Zone (lignes approx.) | Contenu |
|---|---|
| 1–60 | Imports, BASE_DIR, chemins fichiers, constantes globales |
| 60–100 | `DECL_HEADERS` (mapping colonnes BDD), `POSTES`, `EVENTS`, `INTERPOSTE_CATS` |
| 100–350 | SQLite helpers : `_get_conn()`, `_db_commit()`, `_init_db()` |
| 353–420 | État global `_S` (dict runtime), locks threading, `cfg` |
| 420–980 | Utilitaires métier (calculs TRS, équivalence, formatage...) |
| 980–1060 | Timers |
| 1060–1170 | Gestion session (save/load/reset) |
| 1170–1430 | Listes depuis SQLite (`_lists`), calcul équivalence |
| 2080–3750 | HTML/CSS de l'interface principale (Python string) |
| 3750–9000 | Routes Flask `/api/...` |
| 8300–8360 | HTML de l'écran login |
| 9000–19400 | JavaScript de l'interface (dans la Python string HTML) |
| 10100–10320 | JS login : `onLoginModelChange()`, `doLogin()`, `loginAlertConfirm()`, `loginAlertModify()` |
| 17900–18200 | `_generate_dashboard_bg()` : génération dashboard COMOP offline |
| 19049–19053 | Route `api_generate_dashboard()` |

---

## SCHÉMA BASE DE DONNÉES

### Table `declarations` (c01–c45)

| Colonne | Index DECL_HEADERS | Contenu |
|---|---|---|
| c01 | 0 | Type (Production / arrêt / nettoyage...) |
| c02 | 1 | OF (numéro d'ordre de fabrication) |
| c03 | 2 | Date (YYYY-MM-DD) |
| c04 | 3 | Poste (nom du poste : "Matin 40h", "Midi", etc.) |
| c05 | 4 | Pilote (nom) |
| c06 | 5 | Co-Pilote |
| c07 | 6 | Nb Personnes |
| c08 | 7 | Taille |
| c09 | 8 | Code Produit |
| c10 | 9 | Type Produit |
| c11 | 10 | Poids Garnissage |
| c12 | 11 | Fibre |
| c13 | 12 | OF Taie |
| c14 | 13 | Traca Fibre |
| c15 | 14 | Ref Taie |
| c16 | 15 | Kit |
| c17 | 16 | Heure Debut (HH:MM) |
| c18 | 17 | Heure Fin (HH:MM) |
| c19 | 18 | Durée (minutes) |
| c20 | 19 | Qte Fabriquee |
| c21 | 20 | Qte Emballee |
| c22 | 21 | Equivalence |
| c23 | 22 | Cadence/h |
| c24 | 23 | Cadence/h/pers |
| c25 | 24 | TRS% |
| c26 | 25 | Qte Init Taie |
| c27 | 26 | Nb Taie 2nd Choix |
| c28 | 27 | Nb Defaut Couture |
| c29 | 28 | Mq Taie |
| c30 | 29 | Mq Housse/Encart |
| c31 | 30 | Nb PP Cousue |
| c32 | 31 | (vide) |
| c33 | 32 | Manquant MP |
| c34 | 33 | Manquant Personnel/Reunion |
| c35 | 34 | (vide) |
| c36 | 35 | Commentaire |
| c37 | 36 | Prevu/Hors TRS |
| c38 | 37 | Duree Arrets (min) |
| c39 | 38 | Duree Prod Pure (min) |
| c40 | 39 | Date_poste (YYYY-MM-DD, date du poste) |
| c41 | 40 | (vide) |
| c42 | 41 | Degrade_min |
| c43 | 42 | Objectif éq |
| c44 | 43 | Perte cadence OF (min) |
| c45 | 44 | Type d'arrêt |

### Table `postes` (p01–p30)

| Colonne | Contenu |
|---|---|
| p01 | Date (YYYY-MM-DD) |
| p02 | Pilote (nom) |
| p03 | Co-pilote |
| p04 | Poste (nom : "Matin 40h", "Midi", etc.) |
| p05 | Nb OF |
| p06 | Qte prod totale |
| p07 | Qte emballée totale |
| p08 | Référence / info textuelle |
| p09 | TRS% |
| p10 | Cadence/h |
| p11 | Equivalence totale |
| p12 | Ouverture_min (durée théorique du poste en minutes) |
| p13 | Prod pure (min) |
| p14 | Arrets (min) |
| p15 | Commentaire |
| p16 | Heure début poste (ISO datetime : 2026-11-30T06:00:00) |
| p17 | Heure fin poste (ISO datetime : 2026-11-30T14:00:00) |
| p18–p30 | Métriques complémentaires |

### Table `listes`
Listes configurables (arrêts, produits, références...) stockées sous forme `(list_name, position, value1, value2, value3)`.

### Table `problemes`
Journal des problèmes/incidents : `date, heure, pilote, description, resolu, date_resolution, solution, solution_ok`.

---

## LOGIQUE MÉTIER CLÉ

### Postes et horaires
- Les postes sont configurés dans `kpi_orc_config.json` sous `modeles_horaires`
- Chaque poste a une plage horaire par jour de la semaine : `jours.lun.debut` / `jours.lun.fin`
- Clés des jours : `dim, lun, mar, mer, jeu, ven, sam`
- En JS : `_cfgModelsBase` = configuration originale (jamais modifiée), `_cfgModels` = copie de travail

### Alerte login hors plage (ajout session courante)
- Dans `doLogin()` (ligne ~10243) : avant le fetch `/api/login`, si le pilote se connecte à plus de 2h de sa plage horaire configurée → popup d'alerte
- La popup a deux boutons : "✏ Modifier" (rouvre le select poste) et "✓ Confirmer" (passe quand même)
- Flag `window._loginTimeConfirmed = true` pour ne pas re-déclencher l'alerte après confirmation
- Gère les postes de nuit (fin < début → `finMin += 1440`)

### TRS
- TRS% = (Prod pure en minutes / Ouverture en minutes) × 100
- Ouverture = durée théorique du poste (p12)
- Prod pure = temps réel de production (sans arrêts, pauses, dégradé)
- NE PAS recalculer manuellement : utiliser `api_fin_poste_data` ou `api_session_report`

### Dashboard COMOP offline
- Généré par `_generate_dashboard_bg()` (ligne ~17900)
- Produit un fichier HTML autonome (aucun serveur nécessaire)
- Données pré-calculées embarquées comme `window.DASH = {...}`
- Buckets : `period_last3` (3 derniers postes), `period_last31` (31 jours), `period_last6m` (6 mois)
- Proxy JS intercepte tous les appels `/api/...` et filtre localement depuis `window.DASH`
- **Important** : pour tout filtre avec `date_from`, toujours utiliser `period_last6m` (bug corrigé : ne plus utiliser `period_last31` pour des plages ≤32 jours)
- Généré automatiquement : 90s après démarrage, puis toutes les 5 minutes, et à chaque fin de poste

### État global `_S`
Dict Python en mémoire, protégé par `_S_lock` (RLock réentrant). Clés importantes :
- `pilot` : pilote connecté
- `poste` : poste en cours
- `prod_active` : True si une production est en cours
- `of_start` : datetime début OF actuel
- `shift_start` : datetime début de poste
- `shift_debut_dt` / `shift_fin_dt` : plage théorique du poste
- `tl_events` : timeline des événements du poste
- `of_periods` : liste des périodes OF
- `is_paused` / `pause_start` / `pause_total_s` : gestion pauses
- `degrade_active` / `degrade_type` / `degrade_start_dt` : gestion production dégradée

---

## ROUTES FLASK IMPORTANTES

| Route | Méthode | Rôle |
|---|---|---|
| `/api/state` | GET | État global `_S` + config |
| `/api/login` | POST | Connexion pilote |
| `/api/logout` | POST | Déconnexion |
| `/api/lists` | GET | Listes (postes, produits, etc.) |
| `/api/config` | GET/POST | Config JSON |
| `/api/start_prod` | POST | Démarrer une production |
| `/api/end_prod` | POST | Terminer une production / saisir données OF |
| `/api/start_stop` | POST | Démarrer un arrêt |
| `/api/end_stop` | POST | Terminer un arrêt |
| `/api/fin_poste_data` | GET | Données récap fin de poste (TRS, cadences, etc.) |
| `/api/save_poste` | POST | Clôturer et enregistrer le poste |
| `/api/history` | GET | Historique déclarations |
| `/api/history_today` | GET | Déclarations du jour |
| `/api/period_report` | GET | Rapport sur une période |
| `/api/session_report` | GET | Rapport d'un poste spécifique |
| `/api/generate_dashboard` | POST | Lance la génération dashboard COMOP async |
| `/api/postes_recent` | GET | 10 derniers postes clôturés |
| `/api/edit_row` | POST | Modifier une déclaration existante |
| `/api/delete_row` | POST | Supprimer une déclaration |
| `/api/add_past_decl` | POST | Ajouter une déclaration passée |
| `/api/admin_recalc_session` | POST | Recalculer un poste (admin) |

---

## HISTORIQUE DES MODIFICATIONS IMPORTANTES

### 1. Bug COMOP offline proxy (corrigé)
- **Problème** : filtre par date `date_from` avec plage ≤32 jours utilisait `period_last31` → les données commençaient au milieu de la période
- **Fix** : toujours utiliser `period_last6m` quand `date_from` est présent (supprimer la branche `daysMs<=32`)
- **Commit** : `d8698a4`

### 2. Bug NB personnes (corrigé)
- **Problème** : guard `window.ST.prod_active` empêchait l'écriture immédiate du commentaire au retour à 10 personnes
- **Fix** : suppression du guard, écriture immédiate sans debounce
- **Commits** : `9c34d3d`, `30d3641`

### 3. Alerte login hors plage (ajouté)
- **Ajout** : popup si pilote se connecte à >2h de sa plage horaire
- Div `#ln-time-alert` injecté après le bouton Valider (ligne ~8336)
- Logique dans `doLogin()` (ligne ~10243)
- Fonctions `loginAlertConfirm()` et `loginAlertModify()` (ligne ~10314)
- **Commit** : `ac12229`

### 4. Correction BDD I. EL YOUNOUSSI 30/11/2026
- **Problème** : pilote avait démarré sur poste "Midi" alors qu'il travaillait en "Matin 40h"
- **Corrections appliquées** :
  - `UPDATE declarations SET c04='Matin 40h' WHERE rowid BETWEEN 3653 AND 3676` (24 lignes)
  - `UPDATE postes SET p04='Matin 40h', p16='2026-11-30T06:00:00', p17='2026-11-30T14:00:00' WHERE rowid=147`
- Les métriques calculées (TRS, cadence, production) n'ont PAS été modifiées car elles étaient correctes

---

## CONVENTIONS À RESPECTER

- **Pas de commentaires dans le code** sauf si le POURQUOI est non-évident
- **Pas de refactoring** sans demande explicite
- **Toujours tester la logique sur `_cfgModelsBase`** (pas `_cfgModels`) pour les horaires de poste
- **Connexions SQLite** : toujours avec `timeout=10`, dans un `with _db_lock:`
- **Écriture dans `_S`** : toujours dans un `with _S_lock:`
- **Chemins** : toujours via `BASE_DIR`, jamais relatifs
- **Postes 40h** : "Matin 40h", "Midi 40h", "Nuit 40h", "Jour 40h" sont des variantes des postes standard
- **Dates** : stocker en ISO 8601 (`YYYY-MM-DD` ou `YYYY-MM-DDTHH:MM:SS`)

---

## PREMIER MESSAGE À ENVOYER APRÈS LECTURE

Après avoir lu ce fichier, confirmer avec :
> "J'ai lu le CLAUDE.md. Je connais les règles (demander avant toute modif, expliquer avant de coder, zéro initiative). Je connais l'architecture Flask+pywebview+SQLite+PyInstaller, le schéma BDD c01-c45/p01-p30, et les modifications déjà faites. Prêt."
