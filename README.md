# Examen Blanc NLP - M1

Projet de Traitement Automatique des Langues (NLP) pour l'analyse d'un rapport IoT et d'un communiqué de crise.

## Structure

- `analysis.py` : Script principal contenant toutes les analyses (Partie I & II)
- `requirements.txt` : Dépendances Python
- `Rapport_Stage_IoT_Long.docx` : Document d'entrée Partie I
- `Communique_Crise_Long.docx` : Document d'entrée Partie II
- `sujet_blanc_nlp_complet.pdf` : Énoncé complet
- `dataset_tokens.csv` : Dataset généré (TECH/NON_TECH pour classification)

## Exigences

- Python 3.10+
- Environnement virtuel recommandé : `.venv310`

## Installation

```bash
python3.10 -m venv .venv310
source .venv310/bin/activate
pip install -r requirements.txt
```

## Utilisation

```bash
.venv310/bin/python analysis.py
```

## Résultats

### Partie I - Rapport IoT
- Extraction et nettoyage du texte
- Détection de la langue principale (français, confiance 1.00)
- Détection des anglicismes (lexique + langdetect)
- Extraction vocabulaire technique avec spaCy (NER + POS)
- Génération dataset de validation TECH/NON_TECH

### Partie II - Communiqué de crise
- Classification des paragraphes (Responsabilité / Contexte / Engagement)
- Vérification de la présence et de l'ordre
- Score global : 100/100
- Détection des négations (dépendances spaCy)
- Analyse de polarité (-3 global)

## Technologies

- **spaCy** : NER, POS tagging, dépendances syntaxiques
- **langdetect** : Détection de langue
- **python-docx** : Extraction de documents Word
- **regex** : Patterns IoT spécialisés

## Mode d'analyse

- Mode principal : spaCy (NER + POS + dépendances)
- Fallback : Heuristiques regex pour compatibilité
