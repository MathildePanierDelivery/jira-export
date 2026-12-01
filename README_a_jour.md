# Pilotage de production — PS France

Pipeline automatisé **Jira + Tempo → Excel → Historique → Dashboard HTML** pour le suivi mensuel de la production (CA, charge, backlog, clôtures, prévisionnel) des solutions Littéralis et GEODP.

Dépôt : `MathildePanierDelivery/jira-export` · Publication : GitHub Pages

---

## Architecture

```
collect_jira_worklogs.py   →  jira_cache.pkl              (cache, NON publié)
        │   Jira API (issues + clôtures) · Tempo API (worklogs)
        ▼
controle_coherence_ca.py   →  rapport d'alertes           (résumé du run GitHub)
        │
export_mensuel.py          →  jira_export_AAAA-MM-JJ.xlsx (8 onglets, archivé en RELEASE)
        │                  →  _historique.xlsx            (accumulation du mois)
        ▼
generate_dashboard_mensuel.py  →  dashboard_mensuel.html  (lit _historique.xlsx)
generate_objectifs.py      →  objectifs.html              (objectifs d'équipe)
generate_pilotage.py       →  pilotage.html               (tendances annuelles)
generate_projections.py    →  projections.html            (analyse du backlog)
generate_analyse_ecart.py  →  analyse_ecart.html          (analyse de l'écart de CA)

generate_previsionnel.py   →  previsionnel_2026.xlsx      (capturé en fin de bascule)
```

> **Exports quotidiens** : le fichier `jira_export_AAAA-MM-JJ.xlsx` n'est plus versionné
> dans le dépôt. Chaque run l'archive comme **release** (tag `export-AAAA-MM-JJ`, une par
> jour ; les runs d'un même jour mettent à jour la même release). Le bouton « Télécharger
> le rapport Excel » de la page d'accueil pointe vers la dernière release.

---

## Les scripts

| Script | Rôle | Sorties |
|--------|------|---------|
| `collect_jira_worklogs.py` | Collecte Jira + Tempo en un passage (`--mois courant\|precedent`) | `jira_cache.pkl` |
| `controle_coherence_ca.py` | Détecte les incohérences CA (bugs Jira) → résumé du run | rapport |
| `export_mensuel.py` | Export Excel 8 onglets **et** accumulation historique | `jira_export_*.xlsx` (→ release) |
| `maj_historique.py` | Module appelé par l'export : écrit la ligne du mois | — |
| `generate_dashboard_mensuel.py` | Dashboard web depuis l'historique | `dashboard_mensuel.html` |
| `generate_objectifs.py` | Dashboard de suivi des objectifs d'équipe | `objectifs.html` |
| `generate_pilotage.py` | Dashboard de pilotage annuel (tendances) | `pilotage.html` |
| `generate_projections.py` | Analyse du backlog (composantes, jalons, phases) | `projections.html` |
| `generate_analyse_ecart.py` | Analyse de l'écart de CA (heures à 0 € valorisées) | `analyse_ecart.html` |
| `generate_previsionnel.py` | Prévisionnel pondéré du mois (par CP, par solution) | `previsionnel_2026.xlsx` |
| `orchestration.py` | Gère le verrou de bascule mensuelle (pose le 1er, levée auto à 10j) | `bascule_en_cours.flag` |
| `archiver_mois.py` | Archive l'export du mois figé dans `archives_mensuelles/` | `AAAA-MM_Mois.xlsx` |
| `horodatage.py` | Horodatage « dernière mise à jour » (heure de Paris) | `derniere_maj.txt` |
| `maj_objectifs_historique.py` | One-shot : recalcule les objectifs figés du passé (nouvelle règle) | — |

### Pourquoi un collecteur séparé ?

Les worklogs sont saisis via **Tempo**, pas l'API Jira native (qui renvoie un compte technique au lieu du vrai auteur). Le collecteur interroge l'API Tempo (`api.eu.tempo.io`), filtre sur l'équipe (7 collaborateurs via `accountId`) et joint à Jira. Une seule collecte alimente tout.

> ⚠️ **Cohérence des noms** : chaque collaborateur est identifié par son `accountId` dans
> `collect_jira_worklogs.py` (mapping `ACCOUNT_TO_COLLAB`). Le **nom** associé doit être
> rigoureusement identique dans trois endroits : le mapping du collecteur, les listes
> d'équipe de `export_mensuel.py`, et la colonne « Collaborateur » de `absences_2026.xlsx`.
> Un écart d'orthographe (accent, majuscule) fait silencieusement perdre les heures de la
> personne. À vérifier à chaque mouvement RH.

---

## L'export Excel (8 onglets)

1. **Tableau de bord** — synthèse : CA vs objectif, charge à date, projets clôturés / ouverts
2. **Suivi de production** — CA par épic (Hardware exclu)
3. **Suivi Hardware** — tickets Matériel GEODP clôturés dans le mois
4. **Capacité productive** — totaux d'équipe (aucune donnée nominative)
5. **Charge** — heures par solution et par type, % occupation
6. **Backlog** — restant à reconnaître, mobilisable vs bloqué
7. **Commandes du mois** — épics créées dans le mois
8. **Projets clôturés** — épics terminées, rework mis en évidence

### Règles métier clés

- **Solution** : normalisée par mot-clé insensible casse/accents → LITTERALIS / GEODP
- **Épics PSC** : solution = LITTERALIS ; catégorie = Projet si ticket CA rattaché, sinon Commande sans prestation
- **Temps par solution** : seul le productif compte ; Support et Interne à part
- **Matériel GEODP** : ne consomme pas d'heures (réparties sur les services)
- **Clôtures** : via changelog Jira (`status → "Terminé"`)
- **Objectifs** : **dernière estimation disponible**, prise valeur par valeur dans l'ordre
  `LE3 > LE2 > LE1 > Budget` (constante `OBJECTIFS_PRIORITE` dans `export_mensuel.py`).
  Chaque estimation est un onglet de `objectifs.xlsx`.
- **Jours ouvrés** : lundi-vendredi hors jours fériés France (lib `holidays`). La borne de
  fin du mois est exclusive (le 1er du mois suivant n'est pas compté).
- **Prévisionnel pondéré** : Prévision (cf 23610) × taux de confiance (cf 23595) —
  Haute 0,85 · Moyenne 0,50 · Basse 0,15 · non renseigné 0

---

## Accumulation & snapshots dans l'historique

À chaque run, `export_mensuel.py` écrit (ou écrase) la ligne du **mois courant** dans
`_historique.xlsx` (onglets `ca`, `charge`, `backlog`, `commandes`, `ca_deal`, `anciennete`,
`clotures`, `temps_non_valorise`, `backlog_facturable`, `backlog_anciennete`).

- **CA PY** (année précédente) récupéré automatiquement depuis `ca_2025.xlsx`.
- **Ancienneté** : seules les épics avec du CA déclaré.
- **Charge** : productif (détaillé en projet avec CA / gratuit / rework), support, interne, par solution ; plus heures saisies à date, capacité attendue et capacité totale.
- **Backlog début de mois** : photo figée au 1er run du mois (colonnes `backlog_debut_mois_*`), jamais écrasée → tendance mensuelle.
- **Clôtures** : projets clôturés *dans le mois* (flux) + dont rework.
- **Temps non valorisé** : heures travaillées sans CA déclaré, par cause (rework, gratuit,
  bloqué, dépassé, jalons non atteints), ventilées par phase d'avancement du projet.

> Le détail « gratuit » = épics de type Prestation offerte + Commande sans prestation +
> Maintenance + **Assistance Expert**.
> Les nouvelles colonnes se créent automatiquement dans l'historique au premier run qui les fournit.

---

## Orchestration & bascule mensuelle

Le pipeline est déclenché **deux fois par jour (7h et 12h, heure de Paris)** par un
service externe (cron-job.org) qui appelle l'API `workflow_dispatch`. Les `schedule:
cron` de GitHub Actions ont été retirés (trop peu fiables : retards de plusieurs heures).

`orchestration.py` gère un **verrou de bascule** (`bascule_en_cours.flag`, fichier
versionné dans le dépôt) :

| Quand | Comportement |
|-------|--------------|
| **Chaque run (hors bascule)** | collecte courant → contrôle CA → export → historique → dashboards |
| **1er du mois (calendaire)** | le verrou se **pose tout seul** → le mois courant se met en pause |
| **Pendant la bascule** | les runs sautent le mois courant (rien n'est écrasé) |
| **Levée du verrou** | manuelle (fin de bascule) ou **auto après 10 jours** (sécurité) |

Un marqueur `derniere_bascule.txt` (contient « AAAA-MM ») empêche de reposer le verrou
plusieurs fois le même mois.

Le **figement du mois précédent** et la **fin de bascule** sont des actions **manuelles**
(`workflow_dispatch` avec l'input `action`), car seul un humain sait quand Jira est prêt
(ajustements faits, remise à zéro pas encore effectuée). Voir **`PROCESS_BASCULE.md`**
pour la procédure détaillée.

Les 3 actions du workflow :
- `mois_courant` — run normal (défaut, appelé par cron-job.org)
- `figer_precedent` — fige le mois écoulé + archive l'export dans `archives_mensuelles/`
- `terminer_bascule` — lève le verrou, capture le prévisionnel, le mois courant reprend

Un **bandeau** s'affiche sur la page d'accueil tant que la bascule est en cours.
Chaque page porte un **horodatage** « Mise à jour le JJ/MM/AAAA à HH:MM » (heure de
Paris, via `horodatage.py`).

---

## Le contrôle de cohérence CA

`controle_coherence_ca.py` repère deux bugs Jira fréquents :
1. **Dépassement** : CA reconnu > montant commande
2. **Écart d'avancement** : CA reconnu ≠ (% avancement × montant commande), tolérance 1€

Rapport affiché dans le **résumé du run** (onglet Actions). N'échoue jamais le pipeline.
Lançable aussi en local : `python controle_coherence_ca.py`.

---

## Les dashboards HTML

### Dashboard mensuel (`dashboard_mensuel.html`)

`generate_dashboard_mensuel.py` lit `_historique.xlsx`, fichier autonome avec sélecteur mois / année. Sections :
- **CA** : global / Littéralis / GEODP vs objectifs
- **CA vs commandes reçues**
- **Ancienneté du CA déclaré** : répartition du CA du mois par âge de la commande (7 tranches M+0 → M+13+), en barres empilées séparées Littéralis / GEODP (cycles différents) + % CA > 6 mois par solution ; survol = nb BDC, % tranche, montant
- **Charge** : du mois (mois clos) ou à date (mois courant), avec capacité
- **Répartition des heures** : productif / support / interne (donuts)
- **Détail du temps productif** : projet avec CA / gratuit / rework, barres empilées Littéralis vs GEODP
- **Temps non valorisé** : heures sans CA déclaré, décomposées en rework / prestations
  offertes / bloqué / dépassé / jalons non atteints (barre empilée par solution), avec le
  détail des jalons non atteints par phase d'avancement du projet
- **Clôtures du mois** : projets clôturés + dont rework

Pour les mois passés, les données fines absentes (heures à date, gratuit isolé) sont repliées sur le total du mois.

### Dashboard des objectifs (`objectifs.html`)

`generate_objectifs.py` lit l'onglet `ObjectifsEquipe` de `objectifs.xlsx` (cibles révisables) et le réalisé cumulé de l'historique :
- **CA non récurrent** : cumul annuel vs paliers de prime (déclencheur / palier 2 / target)
- **Réduction rework** : cumul des clôtures rework depuis janvier vs paliers
- **CSAT** : lien vers le fichier SharePoint de suivi

Cibles modifiables dans `objectifs.xlsx` sans toucher au code.

### Dashboard de pilotage annuel (`pilotage.html`)

`generate_pilotage.py` lit tout l'historique et produit une vue **tendances multi-mois** :
- **CA mensuel** : réalisé vs objectif vs PY (année précédente)
- **CA par solution** : Littéralis vs GEODP
- **Commandes reçues vs CA déclaré** : flux entrant vs consommé, avec rapport mensuel et cumulé (rapport > 1 = le backlog grossit ; < 1 = on le résorbe)
- **Charge mensuelle** : productif / support / interne
- **Backlog** : évolution du début de mois
- **Clôtures** : projets + rework par mois
- **Tableau récapitulatif annuel**

### Analyse du backlog (`projections.html`)

`generate_projections.py` lit la photo courante du backlog facturable
(onglet `backlog_facturable`, régénéré à chaque run) :
- **Composantes** : mobilisable (non bloqué) vs bloqué — montant + nb BDC, par solution
- **Modèle de jalonnement** : rappel des 4 phases (Lancement & prérequis 0-10% /
  Mise en service 10-20% / Paramétrage & recette 20-90% / PV signé 90-100%)
- **Répartition par phase** : montant restant à reconnaître par phase, avec distinction
  **mobilisable vs bloqué** dans chaque phase
- **Échéancier de déblocage** : le backlog bloqué réparti par échéance estimée de
  déblocage (ce mois / 1-3 mois / au-delà / sans date), en montant et nb BDC. La large
  part « sans date » reflète la dépendance aux clients (assumée, non masquée).

Classement par **% d'avancement** (`customfield_21883`, lu sur le ticket « Suivi CA »).
Ancienneté basée sur la **date de création de l'épic parent**. Photo temps réel, non accumulée.

### Analyse de l'écart de CA (`analyse_ecart.html`)

`generate_analyse_ecart.py` reproduit l'analyse mensuelle de l'écart objectif / réalisé,
avec sélecteur de mois (à partir de juillet 2026, premier mois du temps non valorisé) :
- **Écart** objectif − réalisé, et heures à 0 € valorisées
- **Décomposition par cause** : jalons non atteints (récupérable), chiffrage dépassé,
  rework, tickets bloqués, prestations offertes (définitifs) — chaque cause valorisée
  au **taux horaire de référence** (moyenne 3 mois de CA ÷ heures productives)
- **Récupérable vs définitif** : le CA à venir (jalons) séparé du coût perdu
- **Alerte de complétude** : bandeau si la saisie des heures du mois est < 90 %
  (une sous-saisie fausse l'analyse à la hausse comme à la baisse)

## Fichiers de configuration

| Fichier | Contenu | Publié ? |
|---------|---------|----------|
| `absences_2026.xlsx` | Congés / maladie, un onglet par mois | ❌ sensible (Secret) |
| `objectifs.xlsx` | Objectifs CA (Budget / LE1 / LE2 / LE3) + onglet ObjectifsEquipe (cibles équipe) | ✅ |
| `ca_2025.xlsx` | CA réalisé 2025 (référence PY) | ✅ |
| `_historique.xlsx` | Cumul mensuel (alimenté par le pipeline) | ✅ |
| `previsionnel_2026.xlsx` | Prévisionnel pondéré mensuel | ✅ (non sensible) |

> `objectifs.xlsx` a un **double usage** : les onglets Budget/LE1/LE2/LE3 (objectifs
> mensuels de facturation) **et** l'onglet ObjectifsEquipe (objectifs d'équipe annuels).
> Pour le modifier, **toujours partir du fichier existant** et ajouter/éditer un onglet —
> ne jamais recréer un classeur neuf, sous peine de perdre les autres onglets.

---

## ⚠️ Données sensibles — à ne JAMAIS committer

- **`absences_2026.xlsx`** — congés / maladie nominatifs (données de santé)
- **`jira_cache.pkl`** — tous les worklogs de l'équipe

Protection : `.gitignore` + le fichier absences entre par le Secret `ABSENCES_B64`
(reconstitué le temps du run puis supprimé) ; le cache est généré puis supprimé avant
publication. L'export Excel publié ne contient **aucune** donnée RH nominative
(onglet Capacité = totaux d'équipe uniquement).

Les exports quotidiens `jira_export_*.xlsx` sont aussi dans `.gitignore` : non sensibles,
mais archivés en releases plutôt que dans l'arborescence du dépôt.

---

## Déploiement GitHub Actions

### Secrets requis

*Settings → Secrets and variables → Actions*

| Secret | Valeur |
|--------|--------|
| `JIRA_URL` | `https://sogelink.atlassian.net` |
| `JIRA_EMAIL` | `mathilde.panier@sogelink.com` |
| `JIRA_API_TOKEN` | token Jira |
| `TEMPO_TOKEN` | token Tempo |
| `ABSENCES_B64` | `absences_2026.xlsx` encodé en base64 |

Le téléversement des exports en releases utilise le `GITHUB_TOKEN` automatique
(permission `contents: write`, déjà déclarée dans le workflow) — aucun secret à ajouter.

### Encoder les absences (PowerShell)

```powershell
[Convert]::ToBase64String([IO.File]::ReadAllBytes((Resolve-Path "absences_2026.xlsx"))) | Set-Clipboard
```

Coller dans le Secret `ABSENCES_B64`. **À refaire chaque mois.** (Dans CMD, taper `powershell` d'abord.)

### Lancer

- **Manuel** : Actions → Pipeline mensuel → Run workflow (choisir l'`action`)
- **Automatique** : un service externe (cron-job.org) appelle l'API `workflow_dispatch`
  deux fois par jour, à **7h et 12h** (heure de Paris), avec l'action `mois_courant`.
  Les `schedule: cron` de GitHub Actions ont été retirés (trop peu fiables).
- **Bascule mensuelle** : le 1er du mois, le verrou se pose automatiquement ; le figement
  du mois précédent et la fin de bascule sont **manuels** (voir `PROCESS_BASCULE.md`).

---

## Lancer en local

```bash
pip install -r requirements.txt

# PowerShell
$env:JIRA_URL = "https://sogelink.atlassian.net"
$env:JIRA_EMAIL = "mathilde.panier@sogelink.com"
$env:JIRA_TOKEN = "ton_token_jira"
$env:TEMPO_TOKEN = "ton_token_tempo"

python collect_jira_worklogs.py --mois courant --refresh
python export_mensuel.py
python generate_dashboard_mensuel.py
python generate_objectifs.py            # dashboard des objectifs
python generate_pilotage.py             # pilotage annuel
python generate_projections.py          # analyse du backlog
python generate_analyse_ecart.py        # analyse de l'écart de CA
python generate_previsionnel.py         # optionnel : prévisionnel du mois
```

---

## Équipe suivie (au 01/11/2026)

**Chargés de déploiement (CD)**
- Littéralis : Bérénice Bossard · Marine Masingarbe
- GEODP : Maxime Pontonnier (100 %) · Timon Bos (80 %)

**Chefs de projet (CP)**
- Littéralis : Marie-Maud Chiarappa · Rémy Vincent
- GEODP : Estelle Leduc

> Mouvements RH : à chaque arrivée/départ, mettre à jour **les trois sources** (mapping
> `ACCOUNT_TO_COLLAB` du collecteur, listes d'équipe de `export_mensuel.py`, et
> `absences_2026.xlsx`), avec des noms strictement identiques.

---

## Chantiers à venir

- Comparaison prévu / réalisé (taux de report du prévisionnel)
- Statistiques projets : délais entre étapes (réception → production → clôture)
- Écoulement du backlog : temps restant ÷ capacité → délai en semaines/mois
- Centraliser la définition de l'équipe dans un fichier de config unique (éviter la
  triple saisie collecteur / export / absences)
- Suivi continu des temps par projet (`Temps_Clockwork`)
- Le fichier de reconnaissance CA détaillé reste généré **en local** (non publié, sensible)
