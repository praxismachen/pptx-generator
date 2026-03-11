"""
app.py – Flask API für den Existenzgründungs-PPTX-Generator
Deployment: Railway (railway.app) – kostenloser Einstieg
"""

import os
import base64
from flask import Flask, request, jsonify, send_file
import io
from generate_pptx import generate_presentation

app = Flask(__name__)

TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), "template.pptx")
API_KEY = os.environ.get("API_KEY", "drschauer-secret-key-2025")


def auth_check(req):
    key = req.headers.get("X-API-Key") or req.args.get("api_key")
    return key == API_KEY


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok", "service": "PPTX Generator Dr. Schauer"})


@app.route("/generate", methods=["POST"])
def generate():
    """
    POST /generate
    Header: X-API-Key: <API_KEY>
    Body (JSON):
    {
      "vorhaben_typ":        "Praxisübernahme",
      "ansprache":           "Sehr geehrte Frau Dr. Tinwald,",
      "anrede_titel":        "Frau Dr.",
      "name_vollstaendig":   "Iris Tinwald",
      "fachrichtung":        "Allgemeinmedizin",
      "strasse_hausnummer":  "Ahornweg 2c",
      "plz":                 "82547",
      "ort":                 "Eurasburg",
      "handynummer":         "0179/7005794",
      "festnetznummer":      "-",
      "email":               "iris.tinwald@googlemail.com",
      "familienstand":       "Verheiratet",
      "name_abgeber":        "Noch unbekannt",
      "praxis_strasse":      "Noch unbekannt",
      "praxis_plz":          "Noch unbekannt",
      "praxis_ort":          "Noch unbekannt",
      "uebernahme_zeitpunkt":"Noch unbekannt",
      "kaufpreis":           "Noch unbekannt",
      "rechtsform":          "Einzelunternehmen",
      "anzahl_zulassungen":  "1",
      "art_zulassungen":     "Allgemeinmedizin",
      "return_format":       "pptx"   // oder "base64"
    }

    Returns:
      - return_format=pptx   → PPTX-Datei als Download
      - return_format=base64 → JSON { "filename": "...", "content_base64": "..." }
    """
    if not auth_check(request):
        return jsonify({"error": "Unauthorized"}), 401

    data = request.get_json(force=True)
    if not data:
        return jsonify({"error": "Kein JSON-Body erhalten"}), 400

    required = ["vorhaben_typ", "anrede_titel", "name_vollstaendig"]
    missing = [k for k in required if not data.get(k)]
    if missing:
        return jsonify({"error": f"Fehlende Pflichtfelder: {missing}"}), 400

    try:
        pptx_bytes = generate_presentation(data, TEMPLATE_PATH)
    except Exception as e:
        return jsonify({"error": f"Generierung fehlgeschlagen: {str(e)}"}), 500

    # Dateiname
    name_slug = data.get("name_vollstaendig", "Mandant").replace(" ", "_")
    filename = f"Existenzgruendung_{name_slug}.pptx"

    return_format = data.get("return_format", "base64")

    if return_format == "pptx":
        return send_file(
            io.BytesIO(pptx_bytes),
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            as_attachment=True,
            download_name=filename,
        )
    else:
        # Base64 für Make-Integration
        encoded = base64.b64encode(pptx_bytes).decode("utf-8")
        return jsonify({
            "filename": filename,
            "content_base64": encoded,
            "size_bytes": len(pptx_bytes),
        })


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
