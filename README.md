# Accorder un prêt sans discriminer : un LLM éthique *by design*

Projet du cours **Ethics of AI #4** (ECE Paris, Ing Data & IA). L'objectif est de rendre éthique *by design* un workflow d'IA classique, celui d'un LLM qui décide d'accorder ou non un crédit.

[![Ouvrir dans Colab](https://colab.research.google.com/assets/colab-badge.svg)](https://colab.research.google.com/github/justhein/projet_ethique_ia/blob/main/projet_ethique_ia.ipynb)

## Ce que fait le projet

| Étape de la consigne | Où |
|---|---|
| Dataset réel, mise en lumière et réduction des biais | `projet_ethique_ia.ipynb`, §1 à 3 |
| Adaptation d'un LLM par **Full fine-tuning**, **LoRA** et **Distillation**, benchmark et choix | §4 |
| Utilisation comme assistant de décision de crédit (démo Léa / Thomas) | §5 |
| Explication des décisions avec **LIME** et **SHAP** | §6 |
| Bilan *ethics by design* : 7 principes, parties prenantes, red teaming, limites | §7 |
| Slides de présentation (10 min) | `slides/presentation.pptx` |

- **Dataset** : [German Credit (UCI Statlog)](https://archive.ics.uci.edu/dataset/144/statlog+german+credit+data), 1 000 demandes de crédit, licence CC BY 4.0, copie brute dans `data/german.data`.
- **Biais étudiés** : âge (moins de 25 ans) et sexe. Dans l'historique, le Disparate Impact vaut 0,82 pour l'âge et 0,90 pour le sexe.
- **Réduction** : retrait des variables sensibles du texte (*protégé par défaut*) et *reweighing* (Kamiran & Calders, 2012).
- **LLM** : famille Pythia (EleutherAI). Full FT et LoRA sur Pythia-410m, distillation du Pythia-410m (full FT) vers Pythia-160m.

## Exécuter le notebook

1. Ouvrir `projet_ethique_ia.ipynb` dans **Google Colab** (badge ci-dessus).
2. *Exécution → Modifier le type d'exécution → GPU T4*.
3. *Exécution → Tout exécuter* (environ 30 minutes en mode rapide).
4. À la fin, `resultats.zip` est téléchargé. Il contient `results/` (dont `summary.json`) et `figures/`.

### Sur un Mac Apple Silicon (M1 à M5)

Le notebook utilise automatiquement la puce du Mac (MPS). Le mode rapide (`FAST=1`, par défaut) prend environ 30 minutes ; `FAST=0` lance la version complète (Pythia-410m, beaucoup plus longue).

```bash
git clone -b llm-rapide https://github.com/justhein/projet_ethique_ia.git && cd projet_ethique_ia
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt jupyter
jupyter nbconvert --to notebook --execute projet_ethique_ia.ipynb --output projet_ethique_ia.ipynb --ExecutePreprocessor.timeout=-1
```

Les résultats arrivent dans `results/`, `figures/` et `resultats.zip`.

Sans GPU ni puce Apple, la partie LLM est très lente. `SMOKE_TEST=1` sert uniquement à tester le code avec des mini-modèles aléatoires : les résultats LLM n'ont alors aucun sens.

## Régénérer les slides avec les résultats Colab

Les slides sur les données et les biais utilisent déjà les vrais résultats (`results/summary_cpu.json`). Les slides LLM (benchmark, démo, LIME/SHAP, red teaming) se remplissent automatiquement dès que `results/summary.json` est présent :

```bash
unzip resultats.zip          # à la racine du repo
cd slides && npm install && npm run build
```

## Structure

```
projet_ethique_ia.ipynb   notebook complet (Colab)
data/german.data          dataset brut UCI
results/summary_cpu.json  résultats données + forêt aléatoire (exécutés hors GPU)
figures/                  figures exportées par le notebook
slides/                   build_slides.js → presentation.pptx
requirements.txt          dépendances Python (hors Colab)
```
