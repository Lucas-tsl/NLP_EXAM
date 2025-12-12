import re
import csv
from collections import Counter, defaultdict
from pathlib import Path
from typing import List, Dict, Tuple

from docx import Document
from langdetect import detect_langs

# Chargement spaCy optionnel 
try:
    import spacy

    try:
        _NLP = spacy.load("fr_core_news_sm")
        SPACY_AVAILABLE = True
    except Exception:
        _NLP = None
        SPACY_AVAILABLE = False
except Exception:
    _NLP = None
    SPACY_AVAILABLE = False


def ensure_spacy_notice() -> None:
    if not SPACY_AVAILABLE:
        print("[INFO] spaCy non disponible. Utilisez l'environnement Python 3.10 (.venv310) pour activer NER/POS et dépendances.")

# Segmentation de phrases légère pour éviter les dépendances lourdes
SENTENCE_SPLIT_RE = re.compile(r"(?<=[.!?])\s+")

# Indices lexicaux anglais pour repérer les anglicismes
EN_CUES = {
    "the",
    "and",
    "for",
    "with",
    "of",
    "in",
    "to",
    "from",
    "by",
    "device",
    "network",
    "data",
    "cloud",
    "gateway",
    "sensor",
    "iot",
    "protocol",
    "security",
    "firmware",
    "hardware",
    "software",
    "management",
    "service",
    "system",
    "analysis",
}

# Termes et motifs techniques IoT à repérer
TECH_PATTERNS = [
    r"\bmqtt\b",
    r"\blora\b",
    r"\bble\b",
    r"\bwifi\b",
    r"\bwi[- ]?fi\b",
    r"\bzigbee\b",
    r"\besp32\b",
    r"\barespressif\b",
    r"\barnet\b",
    r"\bbluetooth\b",
    r"\bgateway\b",
    r"\biot\b",
    r"\bsensor\w*",
    r"\bactuator\w*",
    r"\bapi\b",
    r"\bhttp\b",
    r"\bcoap\b",
    r"\bmodbus\b",
    r"\bopc-?ua\b",
    r"\bjson\b",
    r"\brest\b",
    r"\btoken\b",
]
TECH_REGEXES = [re.compile(pat, flags=re.IGNORECASE) for pat in TECH_PATTERNS]

NEGATION_TERMS = {"ne", "pas", "aucun", "aucune", "jamais", "sans", "ni", "rien"}
NEG_POLARITY = {
    "incident",
    "panne",
    "erreur",
    "problème",
    "risque",
    "retard",
    "faible",
    "critique",
    "défaut",
    "faille",
    "menace",
    "perte",
    "dommage",
    "crise",
    "interruption",
}

ROOT = Path(__file__).resolve().parent
RAPPORT_PATH = ROOT / "Rapport_Stage_IoT_Long.docx"
COM_PATH = ROOT / "Communique_Crise_Long.docx"


def clean_text(text: str) -> str:
    text = text.replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def load_docx(path: Path) -> str:
    doc = Document(path)
    parts = [clean_text(para.text) for para in doc.paragraphs if para.text.strip()]
    return "\n".join(parts)


def split_sentences(text: str) -> List[str]:
    # Use punctuation-based splitting as a light-weight fallback
    raw = SENTENCE_SPLIT_RE.split(text)
    sentences: List[str] = []
    for chunk in raw:
        chunk = chunk.strip()
        if chunk:
            sentences.append(chunk)
    return sentences if sentences else [text]


def detect_main_language(text: str) -> Tuple[str, float]:
    langs = detect_langs(text)
    if not langs:
        return "unknown", 0.0
    top = langs[0]
    return top.lang, top.prob


def english_presence(sentences: List[str]) -> float:
    count = 0
    for sent in sentences:
        tokens = re.findall(r"[A-Za-z-]+", sent.lower())
        if any(tok in EN_CUES for tok in tokens):
            count += 1
    return 100.0 * count / max(len(sentences), 1)


def english_presence_langdetect(sentences: List[str]) -> float:
    hits = 0
    for sent in sentences:
        try:
            langs = detect_langs(sent)
        except Exception:
            continue
        if langs and langs[0].lang == "en" and langs[0].prob >= 0.5:
            hits += 1
    return 100.0 * hits / max(len(sentences), 1)


def extract_tech_terms(text: str) -> Counter:
    tokens = re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ0-9-]+", text)
    counter: Counter = Counter()

    if SPACY_AVAILABLE and _NLP is not None:
        doc = _NLP(text)
        for ent in doc.ents:
            if ent.label_ in {"ORG", "PRODUCT", "MISC"}:
                counter[ent.text.lower()] += 1
        for tok in doc:
            if tok.pos_ in {"NOUN", "PROPN"}:
                for reg in TECH_REGEXES:
                    if reg.search(tok.text):
                        counter[tok.text.lower()] += 1
                        break
    else:
        for tok in tokens:
            for reg in TECH_REGEXES:
                if reg.search(tok):
                    counter[tok.lower()] += 1
                    break
        for tok in tokens:
            if tok[0].isupper() and len(tok) >= 3 and tok.isalpha():
                counter[tok.lower()] += 1

    return counter


def build_dataset(tech_counter: Counter, text: str, out_csv: Path) -> None:
    tech_common = [t for t, _ in tech_counter.most_common(30)]
    tokens = re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ]+", text.lower())
    freq = Counter(tokens)
    non_candidates = [t for t, _ in freq.most_common(200) if t not in tech_counter]
    rows = []
    for tok in tech_common[:20]:
        rows.append((tok, "TECH"))
    for tok in non_candidates:
        if tok.isalpha() and tok not in NEGATION_TERMS and len(rows) < 40:
            rows.append((tok, "NON_TECH"))
        if len(rows) >= 40:
            break
    with out_csv.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["token", "label"])
        writer.writerows(rows)


def classify_paragraph(paragraph: str) -> str:
    p = paragraph.lower()
    resp_score = 0
    ctx_score = 0
    eng_score = 0

    if re.search(r"\bnous\b|\bnotre\b|\bnos\b|\bje\b", p):
        resp_score += 2
    if re.search(r"\bje tiens\b|\bnous assumons|responsabilit|excuse|regret", p):
        resp_score += 2

    if re.search(r"incident|panne|anomalie|cause|défaillance|impact|interruption|urgence|analyse", p):
        ctx_score += 2
    if re.search(r"depuis|historique|chronologie", p):
        ctx_score += 0.5

    if re.search(r"allons|allant|mettrons|planifions|engageons|engagement|mesure|sera|seront|prévoyons|souhaitons|mettr?e en place", p):
        eng_score += 2.5
    if re.search(r"délai|calendrier|prochaine|avenir|améliorer|renforcée|préventive|restauration|restituer", p):
        eng_score += 1

    tie_break = {"Contexte": 0, "Responsabilite": 1, "Engagement": 2}

    scores = {"Responsabilite": resp_score, "Contexte": ctx_score, "Engagement": eng_score}
    # Pick the label with the highest score; tie-breaker favors Engagement > Responsabilite > Contexte
    best = max(scores.items(), key=lambda kv: (kv[1], tie_break[kv[0]]))
    if best[1] == 0:
        return "Contexte"
    return best[0]


def evaluate_order(labels: List[str]) -> Tuple[bool, List[str]]:
    expected = ["Responsabilite", "Contexte", "Engagement"]
    positions = {lab: idx for idx, lab in enumerate(labels)}
    present = [lab for lab in expected if lab in positions]
    is_ok = present == expected
    # Suggest corrected order by expected sequence of seen labels
    corrected = [lab for lab in expected if lab in labels]
    return is_ok, corrected


def density_lexicale(text: str) -> float:
    tokens = re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ]+", text.lower())
    if not tokens:
        return 0.0
    unique = len(set(tokens))
    return unique / len(tokens)


def detect_negations(sentences: List[str]) -> List[str]:
    negated = []

    if SPACY_AVAILABLE and _NLP is not None:
        for sent in sentences:
            doc = _NLP(sent)
            if any(tok.dep_ == "neg" or tok.text.lower() in NEGATION_TERMS for tok in doc):
                negated.append(sent)
    else:
        for sent in sentences:
            lower = sent.lower()
            tokens = lower.split()
            if re.search(r"ne\s+\w+\s+pas", lower):
                negated.append(sent)
                continue
            if any(term in tokens for term in NEGATION_TERMS):
                negated.append(sent)
    return negated


def polarity(sentences: List[str]) -> Tuple[int, List[str]]:
    hits = []
    score = 0
    for sent in sentences:
        lower = sent.lower()
        found = [w for w in NEG_POLARITY if w in lower]
        if found:
            hits.append(f"{sent} -> {', '.join(found)}")
            score -= len(found)
    return score, hits


def analyze_rapport():
    print("=== PARTIE I : Rapport IoT ===")
    print(f"Mode d'analyse : {'spaCy (NER + POS)' if SPACY_AVAILABLE and _NLP else 'Heuristique (regex + patterns)'}")

    text = load_docx(RAPPORT_PATH)
    print(f"Taille du texte : {len(text)} caracteres")
    lang, prob = detect_main_language(text)
    print(f"Langue principale : {lang} (confiance {prob:.2f})")
    print(f"Justification : {'OK' if lang == 'fr' and prob > 0.9 else 'A verifier'} (francais majoritaire attendu)")

    sentences = split_sentences(text)
    ang_percent = english_presence(sentences)
    ang_ld = english_presence_langdetect(sentences)
    print("\nDetection d'anglicismes :")
    print(f"  - Lexique : {ang_percent:.1f}% des phrases")
    print(f"  - Langdetect par phrase : {ang_ld:.1f}% des phrases")

    tech_counter = extract_tech_terms(text)
    print(f"\nExtraction vocabulaire technique ({len(tech_counter)} termes uniques) :")
    for tok, freq in tech_counter.most_common(15):
        print(f"  {tok}: {freq}")

    dataset_path = ROOT / "dataset_tokens.csv"
    build_dataset(tech_counter, text, dataset_path)
    print(f"\nDataset binaire genere : {dataset_path}")
    print("Format: token,label avec >=20 TECH et >=20 NON_TECH")

    tech_known = {"iot", "mqtt", "esp32", "lora", "wifi", "zigbee", "bluetooth", "gateway", "sensor", "api", "http", "coap", "json", "rest", "docker", "grafana", "timescaledb", "lorawan", "tls"}
    non_tech_guess = [tok for tok, _ in tech_counter.most_common(50) if tok not in tech_known]
    print(f"\nAnalyse critique : faux positifs probables -> {len(non_tech_guess)}")
    print(f"Exemples a etiqueter NON_TECH : {non_tech_guess[:10]}")
    print("Suggestions : filtrer stopwords FR/EN, POS tagging, lexique IoT etendu, validation manuelle")


def analyze_communique():
    print("\n=== PARTIE II : Communique de crise ===")
    print(f"Mode d'analyse : {'spaCy (dep + POS)' if SPACY_AVAILABLE and _NLP else 'Heuristique (regex + rules)'}")
    text = load_docx(COM_PATH)
    paragraphs = [p for p in text.split("\n") if p.strip()]
    labels = []
    buckets: Dict[str, List[str]] = defaultdict(list)

    for para in paragraphs:
        label = classify_paragraph(para)
        labels.append(label)
        buckets[label].append(para)

    for label in ["Responsabilite", "Contexte", "Engagement"]:
        print(f"\n-- {label} --")
        for para in buckets.get(label, []):
            print(f"* {para}")

    has_order, corrected = evaluate_order(labels)
    print(f"Ordre attendu respecte : {has_order}")
    if not has_order:
        print(f"Ordre suggere : {' -> '.join(corrected)}")

    score = 100
    missing = [lab for lab in ["Responsabilite", "Contexte", "Engagement"] if lab not in buckets]
    if missing:
        score -= 30
    if not has_order:
        score -= 20
    sizes = [len(buckets.get(lab, [])) for lab in ["Responsabilite", "Contexte", "Engagement"]]
    if max(sizes) - min(sizes) > 2:
        score -= 10
    density = density_lexicale(text)
    score += int(10 * density)
    score = max(0, min(score, 100))
    print(f"Score global : {score}/100")

    sentences = split_sentences(text)
    negated = detect_negations(sentences)
    print("\nPhrases avec negation :")
    for sent in negated:
        print(f"- {sent}")

    # Placement des negations par section (critique : eviter dans Engagement)
    neg_by_label = defaultdict(list)
    for para, label in zip(paragraphs, labels):
        for sent in split_sentences(para):
            if sent in negated:
                neg_by_label[label].append(sent)
    for label, sents in neg_by_label.items():
        print(f"Negations dans {label} : {len(sents)}")

    pol_score, pol_hits = polarity(sentences)
    print(f"Score de polarite (plus negatif si <0) : {pol_score}")
    for hit in pol_hits:
        print(f"- {hit}")


def main():
    ensure_spacy_notice()
    if not RAPPORT_PATH.exists():
        raise FileNotFoundError(RAPPORT_PATH)
    if not COM_PATH.exists():
        raise FileNotFoundError(COM_PATH)
    analyze_rapport()
    analyze_communique()


if __name__ == "__main__":
    main()
