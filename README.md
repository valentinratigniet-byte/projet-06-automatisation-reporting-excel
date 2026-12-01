# Projet 06 — Automatisation d'un reporting Excel

[![CI](https://github.com/valentinratigniet-byte/projet-06-automatisation-reporting-excel/actions/workflows/ci.yml/badge.svg)](https://github.com/valentinratigniet-byte/projet-06-automatisation-reporting-excel/actions/workflows/ci.yml)

> Beaucoup d'équipes refont **chaque semaine le même rapport Excel à la main**. Ce
> projet supprime la corvée : un script régénère le rapport tout seul — mis en forme,
> avec KPIs et graphiques — planifiable, avec une mini-interface. **Impact concret :
> ~38 heures/an rendues aux équipes.**

🗺️ **[Schéma du dépôt (GitDiagram)](https://gitdiagram.com/valentinratigniet-byte/projet-06-automatisation-reporting-excel)** : vue d'ensemble générée automatiquement à partir du code.

## 📊 Ce qui est produit

```mermaid
flowchart LR
    PG[("PostgreSQL<br/>Projet 07")] -- "extraction" --> PY["generate_report.py<br/>openpyxl"]
    PY --> XLSX[("Classeur Excel<br/>4 feuilles, graphiques natifs")]
    SCHED["Planificateur<br/>Windows / cron"] -. "1×/semaine" .-> PY
    UI["App Streamlit<br/>bouton Générer"] -.-> PY

    style XLSX fill:#137A8B,color:#fff
    style PG fill:#E4A93C,color:#1a1a1a
```

Un classeur Excel **mis en forme par le code** (`output/exemple_rapport_ventes.xlsx`),
4 feuilles :

| Feuille | Contenu |
|---|---|
| **Synthèse** | KPIs (CA, commandes, panier moyen, croissance) en en-tête |
| **CA mensuel** | tableau + **graphique en courbes** natif Excel |
| **Top produits** | top 10 + **barres de données** (mise en forme conditionnelle) |
| **Par catégorie** | tableau + **histogramme** |

Couleurs, formats €, bordures, graphiques : tout est généré programmatiquement
(openpyxl), identité « Petrol & Ambre ».

## 🧭 Méthodologie : la démarche, étape par étape

**1. Décomposer le travail manuel avant de l'automatiser.** Extraire, agréger, mettre en forme, faire les
graphiques, vérifier : chaque étape du rapport fait à la main est listée et estimée
([docs/gain-de-temps.md](docs/gain-de-temps.md)). C'est cette liste qui dit quoi automatiser, et ce que ça rapporte.

**2. Calculer dans la base, pas dans Excel.** Les 4 agrégations (KPI, CA mensuel, top 10 produits, CA par
catégorie) sont des requêtes SQL. Excel ne reçoit que le résultat : plus de copier-coller ni de tableau croisé à
reconstruire.

**3. Définir le chiffre d'affaires, puis éviter un faux signal.** Le CA du rapport est le **CA validé**
(commandes payées, expédiées ou livrées, même règle que le Projet 09) : une commande annulée ou en attente n'est pas
du chiffre d'affaires, et elle est exclue de toutes les feuilles. La croissance compare les deux derniers mois **complets** : le mois en cours,
inachevé, ferait toujours apparaître une baisse.

**4. Produire un vrai fichier Excel, pas un export brut.** Formats €, couleurs, barres de données et graphiques
natifs sont générés par le code (openpyxl). Le destinataire reçoit le classeur qu'il aurait fait lui-même, et il
peut encore le modifier.

**5. Retirer l'humain du déclenchement.** Le Planificateur de tâches (ou cron) lance le script chaque semaine ; une
mini-app Streamlit permet de le générer à la demande. La CI génère un rapport complet sur une vraie base à chaque push.

**Ce que j'ai écarté et pourquoi :** une macro VBA (liée à un poste et à un classeur ouvert), un outil BI (le
besoin est un fichier Excel que l'équipe utilise déjà). **Limite :** les temps « à la main » sont une estimation
type, pas une mesure chronométrée.

## ⏱️ Gain de temps (voir [docs/gain-de-temps.md](docs/gain-de-temps.md))

| | À la main | Automatisé |
|---|---|---|
| Par rapport | ~48 min | **< 1 min** |
| Par an | ~38 h | **~0 h** |
| Erreurs | possibles | **nulles** (déterministe) |

## 🚀 Utiliser

Prérequis : base du [Projet 07](https://github.com/valentinratigniet-byte/projet-07-base-ecommerce) lancée (Docker, port 5433).

```bash
pip install -r requirements.txt

# Générer le rapport (ligne de commande)
python src/generate_report.py            # → output/rapport_ventes_<date>.xlsx

# Ou via la mini-app (MVP)
streamlit run src/app.py                 # bouton "Générer" + téléchargement
```

## 🕗 Planifier (sans intervention manuelle)

- **Windows** — Planificateur de tâches → action `python src\generate_report.py`.
- **Linux/macOS** — cron : `0 8 * * 1 cd /chemin && python src/generate_report.py`.

Détails dans [docs/gain-de-temps.md](docs/gain-de-temps.md).

## 🗂️ Structure

```
projet-06-automatisation-reporting-excel/
├── src/
│   ├── generate_report.py   ← extraction Postgres → Excel mis en forme (openpyxl)
│   └── app.py               ← mini-app Streamlit (MVP)
├── output/
│   └── exemple_rapport_ventes.xlsx  ← exemple généré (versionné)
├── requirements.txt
└── docs/gain-de-temps.md    ← note avant/après (impact business)
```

---

*Projet 06 du [Portfolio Data](https://github.com/valentinratigniet-byte). Automatiser une corvée récurrente et **chiffrer
le temps gagné** — l'impact business le plus tangible.*
