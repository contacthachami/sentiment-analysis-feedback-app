from flask import Flask, request, jsonify, session
from flask_cors import CORS
from transformers import pipeline
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
from datetime import datetime, timezone
from functools import wraps
from pathlib import Path
import os
import re
import sqlite3
import unicodedata
from werkzeug.security import check_password_hash, generate_password_hash

"""
Sentiment Analysis API Server

This Flask application provides a REST API endpoint for sentiment analysis using the DistilBERT model.
The server accepts text input and returns sentiment analysis results (positive/negative) with confidence scores.

Dependencies:
    - Flask: Web framework for the API
    - transformers: Hugging Face's transformers library for NLP tasks
    - flask_cors: Handle Cross-Origin Resource Sharing (CORS)
"""

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("APP_SECRET_KEY", "dev-secret-key-change-me")
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
CORS(app, supports_credentials=True, origins=["http://localhost:5173", "http://localhost:5174", "http://127.0.0.1:5173", "http://127.0.0.1:5174"])

# Configuration for the sentiment analysis model
SENTIMENT_MODEL_NAME = "distilbert/distilbert-base-uncased-finetuned-sst-2-english"
SENTIMENT_MODEL_REVISION = "714eb0f"
NEUTRAL_CONFIDENCE_THRESHOLD = 0.70
DATABASE_PATH = Path(__file__).resolve().parent / "sentiment_feedback.db"

# Initialize the sentiment analysis pipeline.
# If a deep-learning backend is unavailable for the local Python version,
# we fallback to VADER so the API remains functional.
sentiment_classifier = None
fallback_classifier = SentimentIntensityAnalyzer()

POSITIVE_LEXICON = {
    "excellent", "parfait", "parfaite", "super", "genial", "geniale", "incroyable", "top",
    "rapide", "fluide", "professionnel", "professionnelle", "reactif", "reactive", "satisfait",
    "satisfaite", "aime", "adore", "love", "amazing", "great", "good", "helpful", "stable",
    "performant", "performante", "efficace", "clair", "claire", "intuitif", "intuitive", "fiable",
    "recommande", "reussi", "reussie"
}

NEGATIVE_LEXICON = {
    "lent", "lente", "bug", "bugs", "erreur", "erreurs", "mauvais", "mauvaise", "nul", "nulle",
    "catastrophique", "probleme", "problemes", "insupportable", "frustrant", "frustrante", "confus",
    "confuse", "difficile", "instable", "horrible", "pire", "poor", "bad", "awful", "terrible",
    "fail", "fails", "failed", "crash", "bloque", "bloquee", "impossible", "inutilisable", "casse",
    "paiement", "timeouts", "timeout"
}

TOKEN_PATTERN = re.compile(r"\b[\w']+\b", re.UNICODE)


def normalize_text(value: str) -> str:
    lowered = value.lower()
    normalized = unicodedata.normalize("NFKD", lowered)
    return "".join(char for char in normalized if not unicodedata.combining(char))


def keyword_sentiment_score(text: str):
    normalized_text = normalize_text(text)
    tokens = TOKEN_PATTERN.findall(normalized_text)

    positive_hits = sum(1 for token in tokens if token in POSITIVE_LEXICON)
    negative_hits = sum(1 for token in tokens if token in NEGATIVE_LEXICON)
    total_hits = positive_hits + negative_hits

    if total_hits == 0:
        return 0.0, positive_hits, negative_hits

    # Score in range [-1, 1] based on positive/negative lexical evidence.
    lexicon_score = (positive_hits - negative_hits) / total_hits
    return float(lexicon_score), positive_hits, negative_hits


def hybrid_fallback_sentiment(text: str):
    polarity = fallback_classifier.polarity_scores(text)
    vader_compound = float(polarity.get("compound", 0.0))
    lexicon_score, positive_hits, negative_hits = keyword_sentiment_score(text)

    # Blend generic VADER polarity with explicit French-friendly lexical cues.
    blended_score = (0.6 * vader_compound) + (0.4 * lexicon_score)
    confidence = min(1.0, abs(blended_score) + (0.07 * (positive_hits + negative_hits)))

    if blended_score >= 0.18:
        label = "POSITIVE"
    elif blended_score <= -0.18:
        label = "NEGATIVE"
    else:
        label = "NEUTRAL"

    raw_label = "POSITIVE" if blended_score > 0 else "NEGATIVE"
    return label, confidence, raw_label


def get_db_connection():
    connection = sqlite3.connect(DATABASE_PATH)
    connection.row_factory = sqlite3.Row
    return connection


def initialize_database():
    connection = get_db_connection()
    try:
        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS analyses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                text TEXT NOT NULL,
                label TEXT NOT NULL,
                raw_label TEXT NOT NULL,
                score REAL NOT NULL,
                engine TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )

        connection.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )

        connection.commit()

        default_users = [
            ("admin", "Admin@2026", "admin"),
            ("analyst", "Analyst@2026", "analyst"),
        ]
        for username, password, role in default_users:
            existing_user = connection.execute(
                "SELECT id FROM users WHERE username = ?",
                (username,),
            ).fetchone()
            if not existing_user:
                connection.execute(
                    """
                    INSERT INTO users (username, password_hash, role, created_at)
                    VALUES (?, ?, ?, ?)
                    """,
                    (
                        username,
                        generate_password_hash(password),
                        role,
                        datetime.now(timezone.utc).isoformat(),
                    ),
                )

        connection.commit()
    finally:
        connection.close()


def get_current_user():
    user_id = session.get("user_id")
    if not user_id:
        return None

    connection = get_db_connection()
    try:
        row = connection.execute(
            "SELECT id, username, role, created_at FROM users WHERE id = ?",
            (user_id,),
        ).fetchone()
        if not row:
            return None

        return {
            "id": row["id"],
            "username": row["username"],
            "role": row["role"],
            "createdAt": row["created_at"],
        }
    finally:
        connection.close()


def require_auth(allowed_roles=None):
    def decorator(handler):
        @wraps(handler)
        def wrapper(*args, **kwargs):
            current_user = get_current_user()
            if not current_user:
                return jsonify({"error": "Authentication required."}), 401

            if allowed_roles and current_user["role"] not in allowed_roles:
                return jsonify({"error": "Insufficient role permissions."}), 403

            return handler(*args, **kwargs)

        return wrapper

    return decorator


def analyze_text_payload(input_text: str):
    if sentiment_classifier is not None:
        analysis_result = sentiment_classifier(input_text)
        raw_prediction = analysis_result[0]
        score = float(raw_prediction.get("score", 0.0))
        raw_label = str(raw_prediction.get("label", "")).upper()
        derived_label = "NEUTRAL" if score < NEUTRAL_CONFIDENCE_THRESHOLD else raw_label
        engine = "distilbert-tf"
    else:
        derived_label, score, raw_label = hybrid_fallback_sentiment(input_text)
        engine = "hybrid-vader-lexicon"

    return {
        "label": derived_label,
        "score": score,
        "raw_label": raw_label,
        "engine": engine
    }


def save_analysis_entry(text: str, sentiment: dict):
    created_at = datetime.now(timezone.utc).isoformat()
    connection = get_db_connection()
    try:
        cursor = connection.execute(
            """
            INSERT INTO analyses (text, label, raw_label, score, engine, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                text,
                sentiment["label"],
                sentiment["raw_label"],
                sentiment["score"],
                sentiment["engine"],
                created_at,
            ),
        )
        connection.commit()
        return cursor.lastrowid, created_at
    finally:
        connection.close()


def row_to_history_item(row):
    return {
        "id": row["id"],
        "text": row["text"],
        "label": row["label"],
        "raw_label": row["raw_label"],
        "score": float(row["score"]),
        "engine": row["engine"],
        "createdAt": row["created_at"],
    }

try:
    sentiment_classifier = pipeline(
        task="sentiment-analysis",
        model=SENTIMENT_MODEL_NAME,
        revision=SENTIMENT_MODEL_REVISION,
        framework="tf"
    )
except Exception:
    sentiment_classifier = None

initialize_database()

@app.route('/analyze', methods=['POST'])
@require_auth(["admin", "analyst"])
def analyze_sentiment():
    """
    Endpoint to analyze the sentiment of provided text.
    
    Expected JSON payload:
    {
        "text": "string of text to analyze"
    }
    
    Returns:
    - Success: JSON object containing sentiment analysis result
        {
            "sentiment": {
                "label": "POSITIVE/NEGATIVE",
                "score": float (confidence score)
            }
        }
    - Error: JSON object with error message and 400 status code
        {
            "error": "error message"
        }
    """
    request_data = request.get_json(silent=True) or {}
    input_text = str(request_data.get('text', '')).strip()

    # Validate input
    if not input_text:
        return jsonify({
            "error": "No text provided. Please include 'text' field in your request."
        }), 400

    try:
        sentiment = analyze_text_payload(input_text)
        analysis_id, created_at = save_analysis_entry(input_text, sentiment)

        return jsonify({
            "sentiment": sentiment,
            "entry": {
                "id": analysis_id,
                "text": input_text,
                "createdAt": created_at,
                **sentiment,
            }
        })
    
    except Exception as e:
        return jsonify({
            "error": f"Analysis failed: {str(e)}"
        }), 500


@app.route('/analyze/batch', methods=['POST'])
@require_auth(["admin", "analyst"])
def analyze_sentiment_batch():
    request_data = request.get_json(silent=True) or {}
    texts = request_data.get("texts", [])

    if not isinstance(texts, list):
        return jsonify({
            "error": "Field 'texts' must be an array of strings."
        }), 400

    prepared_texts = [str(text).strip() for text in texts if str(text).strip()]

    if not prepared_texts:
        return jsonify({
            "error": "No valid texts provided in batch request."
        }), 400

    if len(prepared_texts) > 100:
        return jsonify({
            "error": "Batch size too large. Maximum 100 texts per request."
        }), 400

    try:
        results = []
        for text in prepared_texts:
            sentiment = analyze_text_payload(text)
            analysis_id, created_at = save_analysis_entry(text, sentiment)
            results.append({
                "id": analysis_id,
                "text": text,
                "createdAt": created_at,
                **sentiment,
            })

        return jsonify({
            "count": len(results),
            "results": results
        })

    except Exception as e:
        return jsonify({
            "error": f"Batch analysis failed: {str(e)}"
        }), 500


@app.route('/history', methods=['GET'])
@require_auth(["admin", "analyst"])
def get_history():
    limit = request.args.get("limit", default=100, type=int)
    sentiment = str(request.args.get("sentiment", default="ALL")).upper()

    limit = max(1, min(limit, 1000))
    allowed_labels = {"ALL", "POSITIVE", "NEGATIVE", "NEUTRAL"}
    if sentiment not in allowed_labels:
        sentiment = "ALL"

    connection = get_db_connection()
    try:
        if sentiment == "ALL":
            rows = connection.execute(
                "SELECT * FROM analyses ORDER BY id DESC LIMIT ?",
                (limit,)
            ).fetchall()
        else:
            rows = connection.execute(
                "SELECT * FROM analyses WHERE label = ? ORDER BY id DESC LIMIT ?",
                (sentiment, limit)
            ).fetchall()

        return jsonify({
            "items": [row_to_history_item(row) for row in rows]
        })
    finally:
        connection.close()


@app.route('/history', methods=['DELETE'])
@require_auth(["admin"])
def clear_history():
    connection = get_db_connection()
    try:
        connection.execute("DELETE FROM analyses")
        connection.commit()
    finally:
        connection.close()

    return jsonify({"message": "History cleared."})


@app.route('/stats', methods=['GET'])
@require_auth(["admin", "analyst"])
def get_stats():
    connection = get_db_connection()
    try:
        totals = connection.execute(
            """
            SELECT
                COUNT(*) AS total,
                SUM(CASE WHEN label = 'POSITIVE' THEN 1 ELSE 0 END) AS positives,
                SUM(CASE WHEN label = 'NEGATIVE' THEN 1 ELSE 0 END) AS negatives,
                SUM(CASE WHEN label = 'NEUTRAL' THEN 1 ELSE 0 END) AS neutrals,
                AVG(score) AS average_score
            FROM analyses
            """
        ).fetchone()

        latest_engine = connection.execute(
            "SELECT engine FROM analyses ORDER BY id DESC LIMIT 1"
        ).fetchone()

        total = int(totals["total"] or 0)
        positives = int(totals["positives"] or 0)
        negatives = int(totals["negatives"] or 0)
        neutrals = int(totals["neutrals"] or 0)
        average_score = float(totals["average_score"] or 0.0)

        return jsonify({
            "total": total,
            "positives": positives,
            "negatives": negatives,
            "neutrals": neutrals,
            "averageScore": average_score,
            "positivePercent": ((positives / total) * 100) if total else 0,
            "negativePercent": ((negatives / total) * 100) if total else 0,
            "neutralPercent": ((neutrals / total) * 100) if total else 0,
            "engine": latest_engine["engine"] if latest_engine else ("distilbert-tf" if sentiment_classifier is not None else "hybrid-vader-lexicon")
        })
    finally:
        connection.close()


@app.route('/health', methods=['GET'])
def health():
    return jsonify({
        "status": "ok",
        "engine": "distilbert-tf" if sentiment_classifier is not None else "hybrid-vader-lexicon",
        "database": str(DATABASE_PATH)
    })


@app.route('/auth/login', methods=['POST'])
def login():
    request_data = request.get_json(silent=True) or {}
    username = str(request_data.get("username", "")).strip().lower()
    password = str(request_data.get("password", "")).strip()

    if not username or not password:
        return jsonify({"error": "Username and password are required."}), 400

    connection = get_db_connection()
    try:
        row = connection.execute(
            "SELECT id, username, password_hash, role, created_at FROM users WHERE username = ?",
            (username,),
        ).fetchone()
    finally:
        connection.close()

    if not row or not check_password_hash(row["password_hash"], password):
        return jsonify({"error": "Invalid credentials."}), 401

    session.clear()
    session["user_id"] = row["id"]

    return jsonify({
        "user": {
            "id": row["id"],
            "username": row["username"],
            "role": row["role"],
            "createdAt": row["created_at"],
        }
    })


@app.route('/auth/logout', methods=['POST'])
@require_auth(["admin", "analyst"])
def logout():
    session.clear()
    return jsonify({"message": "Logged out."})


@app.route('/auth/me', methods=['GET'])
@require_auth(["admin", "analyst"])
def me():
    return jsonify({"user": get_current_user()})

if __name__ == '__main__':
    app.run(debug=True)

