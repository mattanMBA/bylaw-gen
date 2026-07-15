"""HTTP service wrapping the generation engine (see docs/architecture.md
section 5 for the design rationale).

Binds to 127.0.0.1 ONLY -- this must never be exposed on a public interface.
PHP calls it over loopback with a shared-secret header. Run behind a real
WSGI server (gunicorn/waitress) in production, with a request timeout
configured there (e.g. `gunicorn --timeout 30`) -- this module does not
implement its own per-request timeout, that's a deployment/ops concern.

Environment variables:
  BYLAWS_SHARED_SECRET  required. Must match the secret PHP sends in the
                         X-Bylaws-Secret header. No default -- refuses to
                         start without it (see main()).
  BYLAWS_PORT            optional, default 8877.

Run directly for local development:  python app.py
Run in production behind a real WSGI server, e.g.:
  gunicorn -w 2 -b 127.0.0.1:8877 --timeout 30 app:app
"""
import hmac
import io
import os
import sys

from flask import Flask, jsonify, request, send_file

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from generator import generate
from validators import ValidationError

app = Flask(__name__)

# 1 MiB is far more than any realistic answers payload needs (free-text
# fields included) -- caps a malicious/broken client from sending something
# huge before it ever reaches JSON parsing or Jinja rendering.
app.config["MAX_CONTENT_LENGTH"] = 1 * 1024 * 1024

SHARED_SECRET = os.environ.get("BYLAWS_SHARED_SECRET")


def _check_secret():
    provided = request.headers.get("X-Bylaws-Secret", "")
    return SHARED_SECRET is not None and hmac.compare_digest(provided, SHARED_SECRET)


@app.route("/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})


@app.route("/generate", methods=["POST"])
def generate_document():
    if not _check_secret():
        return jsonify({"error": "unauthorized"}), 401

    answers = request.get_json(silent=True)
    if answers is None or not isinstance(answers, dict):
        return jsonify({"error": "request body must be a JSON object"}), 400

    try:
        doc = generate(answers)
    except ValidationError as e:
        return jsonify({"error": "validation_failed", "details": e.errors}), 400
    except Exception as e:  # noqa: BLE001 -- surface as a clean 500, don't leak a traceback to the client
        app.logger.exception("generation failed")
        return jsonify({"error": "generation_failed", "details": str(e)}), 500

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        as_attachment=True,
        download_name="tikanon.docx",
    )


def main():
    if not SHARED_SECRET:
        print(
            "ERROR: BYLAWS_SHARED_SECRET environment variable is not set. "
            "Refusing to start without a shared secret (see module docstring).",
            file=sys.stderr,
        )
        sys.exit(1)
    port = int(os.environ.get("BYLAWS_PORT", "8877"))
    # host is hardcoded to loopback-only, deliberately not configurable via
    # env var -- this service must never bind to a public interface.
    app.run(host="127.0.0.1", port=port)


if __name__ == "__main__":
    main()
