"""
WSGI entry point
================
Used by gunicorn, uWSGI, and other WSGI servers.

    gunicorn wsgi:app
    gunicorn app:app      # also works (app.py exports `app` at module level)

Both point to the same Flask application instance.
"""

from app import app  # noqa: F401

if __name__ == "__main__":
    app.run()
