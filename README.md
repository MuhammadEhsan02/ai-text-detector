# AI Text Detector

Flask web app for detecting whether text is Human-Written or AI-Generated.

The project compares:
- Classical NLP model: TF-IDF with Linear SVM
- Transformer model: RoBERTa

## Run Locally

```bash
pip install -r requirements.txt
python app.py
```

Open:

```text
http://127.0.0.1:5000
```

## API

```text
POST /predict
```

Input:

```json
{"text": "sample text here"}
```

## Main Files

- `app.py`
- `templates/`
- `static/`
- `artifacts/`
- `notebook/`
- `requirements.txt`
