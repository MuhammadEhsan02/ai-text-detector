import html
import logging
import re
from pathlib import Path

import joblib
import numpy as np
import torch
from flask import Flask, jsonify, render_template, request
from transformers import AutoModelForSequenceClassification, AutoTokenizer

try:
    import nltk
    from nltk.corpus import stopwords
    from nltk.stem import WordNetLemmatizer
except ImportError:
    nltk = None
    stopwords = None
    WordNetLemmatizer = None


BASE_DIR = Path(__file__).resolve().parent
ARTIFACT_DIR = BASE_DIR / "artifacts"
STATIC_IMAGE_DIR = BASE_DIR / "static" / "images"

CLASSICAL_MODEL_PATH = ARTIFACT_DIR / "classical_model.joblib"
VECTORIZER_PATH = ARTIFACT_DIR / "tfidf_vectorizer.joblib"
CLASSICAL_METADATA_PATH = ARTIFACT_DIR / "classical_metadata.joblib"
TRANSFORMER_MODEL_PATH = ARTIFACT_DIR / "transformer_model"
TRANSFORMER_METADATA_PATH = ARTIFACT_DIR / "transformer_metadata.joblib"

LABEL_NAMES = {0: "Human-Written", 1: "AI-Generated"}

DATASET_SUMMARY = {
    "dataset": "train_v2_drcat_02.csv",
    "task": "Binary text classification",
    "original_shape": "44866 rows, 5 columns",
    "cleaned_shape": "44860 rows, 4 columns",
    "training_samples": 35888,
    "testing_samples": 8972,
    "tfidf_features": 20000,
    "human_written": 27369,
    "ai_generated": 17497,
    "human_percentage": "61.00%",
    "ai_percentage": "39.00%",
}

MODEL_RESULTS = [
    {"model": "Linear SVM", "accuracy": 0.9950, "precision": 0.9965, "recall": 0.9906, "f1": 0.9936},
    {"model": "Logistic Regression", "accuracy": 0.9938, "precision": 0.9977, "recall": 0.9863, "f1": 0.9920},
    {"model": "Multinomial Naive Bayes", "accuracy": 0.9766, "precision": 0.9801, "recall": 0.9594, "f1": 0.9697},
    {"model": "RoBERTa", "accuracy": 0.9931, "precision": 0.9856, "recall": 0.9969, "f1": 0.9912},
    {"model": "BERT", "accuracy": 0.9924, "precision": 0.9839, "recall": 0.9969, "f1": 0.9903},
]

CHARTS = [
    {"title": "Class Distribution", "file": "class_distribution.png"},
    {"title": "Classical Model Performance", "file": "classical_model_performance.png"},
    {"title": "Accuracy Comparison", "file": "accuracy_comparison.png"},
    {"title": "F1-Score Comparison", "file": "f1_comparison.png"},
    {"title": "Precision and Recall Comparison", "file": "precision_recall_comparison.png"},
    {"title": "Final Model Comparison", "file": "final_model_comparison.png"},
]

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
logger = logging.getLogger(__name__)

url_pattern = re.compile(r"https?://\S+|www\.\S+")
html_pattern = re.compile(r"<.*?>")
invisible_pattern = re.compile(r"[\u200b-\u200f\u202a-\u202e\ufeff]")
non_alpha_pattern = re.compile(r"[^a-z\s]")
space_pattern = re.compile(r"\s+")
sentence_pattern = re.compile(r"[.!?]+")


class ModelRegistry:
    def __init__(self):
        self.stop_words = set()
        self.lemmatizer = None
        self.vectorizer = None
        self.classical_model = None
        self.classical_metadata = {}
        self.transformer_tokenizer = None
        self.transformer_model = None
        self.transformer_metadata = {}
        self.transformer_device = torch.device("cuda" if torch.cuda.is_available() else "cpu")
        self.load_text_resources()
        self.load_classical()
        self.load_transformer()

    def load_text_resources(self):
        if nltk is None or stopwords is None or WordNetLemmatizer is None:
            logger.warning("NLTK is not installed. Text preprocessing will use a reduced fallback.")
            return
        for resource, lookup in [
            ("stopwords", "corpora/stopwords"),
            ("wordnet", "corpora/wordnet"),
            ("omw-1.4", "corpora/omw-1.4"),
        ]:
            try:
                nltk.data.find(lookup)
            except LookupError:
                try:
                    nltk.download(resource, quiet=True)
                except Exception as exc:
                    logger.warning("Could not download NLTK resource %s: %s", resource, exc)
        try:
            self.stop_words = set(stopwords.words("english"))
            self.lemmatizer = WordNetLemmatizer()
        except Exception as exc:
            logger.warning("Could not initialize NLTK preprocessing resources: %s", exc)

    def load_classical(self):
        try:
            if not CLASSICAL_MODEL_PATH.exists() or not VECTORIZER_PATH.exists():
                logger.warning("Classical artifacts are incomplete.")
                return
            self.vectorizer = joblib.load(VECTORIZER_PATH)
            self.classical_model = joblib.load(CLASSICAL_MODEL_PATH)
            if CLASSICAL_METADATA_PATH.exists():
                self.classical_metadata = joblib.load(CLASSICAL_METADATA_PATH)
            logger.info("Classical model loaded.")
        except Exception as exc:
            logger.exception("Classical model loading failed: %s", exc)
            self.vectorizer = None
            self.classical_model = None

    def load_transformer(self):
        try:
            required = ["config.json", "model.safetensors", "tokenizer.json", "tokenizer_config.json"]
            if not TRANSFORMER_MODEL_PATH.exists() or not all((TRANSFORMER_MODEL_PATH / name).exists() for name in required):
                logger.warning("Transformer artifacts are incomplete.")
                return
            self.transformer_tokenizer = AutoTokenizer.from_pretrained(TRANSFORMER_MODEL_PATH, local_files_only=True)
            self.transformer_model = AutoModelForSequenceClassification.from_pretrained(
                TRANSFORMER_MODEL_PATH,
                local_files_only=True,
            )
            self.transformer_model.to(self.transformer_device)
            self.transformer_model.eval()
            if TRANSFORMER_METADATA_PATH.exists():
                self.transformer_metadata = joblib.load(TRANSFORMER_METADATA_PATH)
            logger.info("Transformer model loaded on %s.", self.transformer_device)
        except Exception as exc:
            logger.exception("Transformer model loading failed: %s", exc)
            self.transformer_tokenizer = None
            self.transformer_model = None

    @property
    def classical_available(self):
        return self.vectorizer is not None and self.classical_model is not None

    @property
    def transformer_available(self):
        return self.transformer_tokenizer is not None and self.transformer_model is not None


registry = ModelRegistry()
app = Flask(__name__)


def normalize_text(text):
    if not isinstance(text, str):
        return ""
    text = html.unescape(text)
    text = invisible_pattern.sub("", text)
    text = html_pattern.sub(" ", text)
    text = url_pattern.sub(" ", text)
    text = space_pattern.sub(" ", text).strip()
    return text


def clean_text(text):
    normalized = normalize_text(text).lower()
    normalized = non_alpha_pattern.sub(" ", normalized)
    tokens = space_pattern.sub(" ", normalized).strip().split()
    if registry.lemmatizer is not None:
        tokens = [
            registry.lemmatizer.lemmatize(token)
            for token in tokens
            if token not in registry.stop_words and len(token) > 1
        ]
    else:
        tokens = [token for token in tokens if len(token) > 1]
    return " ".join(tokens)


def input_stats(text):
    normalized = normalize_text(text)
    words = normalized.split()
    sentence_count = len([item for item in sentence_pattern.split(normalized) if item.strip()])
    return {
        "characters": len(text),
        "words": len(words),
        "sentences": sentence_count,
    }


def unavailable_result(model_name):
    return {
        "available": False,
        "model_name": model_name,
        "prediction": None,
        "confidence": None,
        "message": "Model artifacts are not available.",
    }


def predict_classical(text):
    if not registry.classical_available:
        return unavailable_result("Classical Model")
    cleaned = clean_text(text)
    if len(cleaned) < 2:
        return {
            "available": True,
            "model_name": registry.classical_metadata.get("model_name", "Classical Model"),
            "prediction": None,
            "confidence": None,
            "message": "Text is too short after preprocessing.",
        }
    features = registry.vectorizer.transform([cleaned])
    prediction_id = int(registry.classical_model.predict(features)[0])
    confidence = None
    if hasattr(registry.classical_model, "predict_proba"):
        probabilities = registry.classical_model.predict_proba(features)[0]
        confidence = float(probabilities[prediction_id] * 100)
    return {
        "available": True,
        "model_name": registry.classical_metadata.get("model_name", "Classical Model"),
        "prediction": LABEL_NAMES.get(prediction_id, str(prediction_id)),
        "confidence": round(confidence, 2) if confidence is not None else None,
    }


def predict_transformer(text):
    if not registry.transformer_available:
        return unavailable_result("Transformer Model")
    normalized = normalize_text(text)
    if len(normalized) < 2:
        return {
            "available": True,
            "model_name": registry.transformer_metadata.get("model_name", "Transformer Model"),
            "prediction": None,
            "confidence": None,
            "message": "Text is too short for Transformer inference.",
        }
    encoded = registry.transformer_tokenizer(
        normalized,
        padding="max_length",
        truncation=True,
        max_length=256,
        return_tensors="pt",
    )
    encoded = {key: value.to(registry.transformer_device) for key, value in encoded.items()}
    with torch.no_grad():
        logits = registry.transformer_model(**encoded).logits
        probabilities = torch.softmax(logits, dim=1).detach().cpu().numpy()[0]
    prediction_id = int(np.argmax(probabilities))
    confidence = float(probabilities[prediction_id] * 100)
    return {
        "available": True,
        "model_name": registry.transformer_metadata.get("model_name", "Transformer Model"),
        "prediction": LABEL_NAMES.get(prediction_id, str(prediction_id)),
        "confidence": round(confidence, 2),
    }


def final_decision(classical_result, transformer_result):
    predictions = [
        result["prediction"]
        for result in [classical_result, transformer_result]
        if result.get("available") and result.get("prediction")
    ]
    if not predictions:
        return {
            "label": "Unavailable",
            "message": "No model prediction is currently available.",
        }
    if len(predictions) == 1:
        return {
            "label": predictions[0],
            "message": "Decision is based on the available model.",
        }
    if predictions[0] == predictions[1]:
        return {
            "label": predictions[0],
            "message": "Both models agree.",
        }
    return {
        "label": "Model disagreement detected",
        "message": "The classical and Transformer model confidence scores should be reviewed.",
    }


@app.route("/")
def index():
    artifact_status = {
        "classical_available": registry.classical_available,
        "transformer_available": registry.transformer_available,
        "classical_model": registry.classical_metadata.get("model_name", "Classical Model"),
        "transformer_model": registry.transformer_metadata.get("model_name", "Transformer Model"),
    }
    return render_template(
        "index.html",
        dataset=DATASET_SUMMARY,
        results=MODEL_RESULTS,
        charts=CHARTS,
        artifact_status=artifact_status,
    )


@app.route("/health")
def health():
    return jsonify(
        {
            "status": "ok",
            "classical_available": registry.classical_available,
            "transformer_available": registry.transformer_available,
        }
    )


@app.route("/predict", methods=["POST"])
def predict():
    try:
        payload = request.get_json(silent=True) or {}
        text = payload.get("text", "")
        if not isinstance(text, str) or not text.strip():
            return jsonify({"status": "error", "message": "Please enter text for analysis."}), 400

        classical_result = predict_classical(text)
        transformer_result = predict_transformer(text)
        decision = final_decision(classical_result, transformer_result)

        return jsonify(
            {
                "status": "success",
                "input_stats": input_stats(text),
                "classical": classical_result,
                "transformer": transformer_result,
                "final_decision": decision,
            }
        )
    except Exception as exc:
        logger.exception("Prediction failed: %s", exc)
        return jsonify({"status": "error", "message": "Prediction failed. Please review the server logs."}), 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)

