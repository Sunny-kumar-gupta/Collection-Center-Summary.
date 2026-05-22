"""
Collection Center Summary - Flask Web App
==========================================
Upload an Excel billing file -> get a formatted summary workbook.

Runs on: Localhost, Render, Railway, Replit, Docker, any WSGI host.
"""

import io
import logging
import os
import tempfile
import traceback
from datetime import datetime, timezone
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file


# ---------------------------------------------------------------------------
# App factory
# ---------------------------------------------------------------------------
def create_app():
    """Application factory - creates and configures the Flask app."""

    base_dir = Path(__file__).resolve().parent

    app = Flask(
        __name__,
        template_folder=str(base_dir / "templates"),
        static_folder=str(base_dir / "static"),
    )

    # ---- Configuration ----
    app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024          # 25 MB
    app.config["SAMPLES_DIR"]        = str(base_dir / "samples")

    # Secret key (needed for flash / session if ever used)
    app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-key-change-in-production")

    # ---- Logging ----
    if not app.debug:
        logging.basicConfig(
            level=logging.INFO,
            format="%(asctime)s [%(levelname)s] %(message)s",
        )

    # ---- Register routes ----
    register_routes(app)
    register_error_handlers(app)

    app.logger.info("App ready  |  base_dir=%s", base_dir)
    return app


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
ALLOWED_EXTS = {".xlsx", ".xlsm"}


def register_routes(app):

    @app.route("/")
    def index():
        """Render the upload UI."""
        return render_template("index.html", max_mb=25)

    @app.route("/health")
    def health():
        """Health-check endpoint for Render / Railway / load balancers."""
        return jsonify(
            status="healthy",
            timestamp=datetime.now(timezone.utc).isoformat(),
        ), 200

    @app.route("/api/sample")
    def download_sample():
        """Download the bundled sample input file."""
        sample = Path(app.config["SAMPLES_DIR"]) / "sample_input.xlsx"
        if not sample.exists():
            return jsonify(error="Sample file not found on server."), 404
        return send_file(
            str(sample),
            as_attachment=True,
            download_name="sample_input.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    @app.route("/api/generate", methods=["POST"])
    def api_generate():
        """Receive an Excel file, return the Collection Center Summary."""
        # -- lazy import so the module loads even if pandas is missing at
        #    import time (e.g. during collect-static phases on some hosts)
        from core import generate_summary

        # Validate upload
        if "file" not in request.files:
            return jsonify(error="No file part in the request."), 400

        upload = request.files["file"]
        if not upload or upload.filename == "":
            return jsonify(error="No file selected."), 400

        ext = Path(upload.filename).suffix.lower()
        if ext not in ALLOWED_EXTS:
            return jsonify(
                error=f"Unsupported file type '{ext}'. Upload .xlsx or .xlsm only."
            ), 400

        # Process inside a temp directory that auto-cleans
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            in_path  = tmp_path / f"input{ext}"
            out_path = tmp_path / "Collection_Center_Summary.xlsx"

            upload.save(in_path)
            app.logger.info("Processing: %s (%d bytes)", upload.filename, in_path.stat().st_size)

            try:
                generate_summary(str(in_path), str(out_path))
            except ValueError as exc:
                return jsonify(error=str(exc)), 400
            except Exception as exc:
                app.logger.error("Generate failed:\n%s", traceback.format_exc())
                return jsonify(error=f"Processing failed: {exc}"), 500

            # Read bytes into memory so temp dir can be safely deleted
            buf = io.BytesIO(out_path.read_bytes())
            buf.seek(0)

        app.logger.info("Summary ready, sending download.")
        return send_file(
            buf,
            as_attachment=True,
            download_name="Collection_Center_Summary.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


def register_error_handlers(app):

    @app.errorhandler(413)
    def too_large(_):
        return jsonify(error="File is too large. Maximum size is 25 MB."), 413

    @app.errorhandler(404)
    def not_found(_):
        return jsonify(error="Endpoint not found."), 404

    @app.errorhandler(500)
    def server_error(_):
        return jsonify(error="Internal server error."), 500


# ---------------------------------------------------------------------------
# Create the app object at module level so gunicorn / WSGI servers can find it
# ---------------------------------------------------------------------------
app = create_app()


# ---------------------------------------------------------------------------
# Local development runner
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    print(f"\n  🚀  Starting dev server on http://127.0.0.1:{port}\n")
    app.run(host="0.0.0.0", port=port, debug=True)
