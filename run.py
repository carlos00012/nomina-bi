"""Servidor de producción local (waitress)."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from waitress import serve

from app import create_app

app = create_app()

if __name__ == "__main__":
    host = app.config.get("HOST", "127.0.0.1")
    port = app.config.get("PORT", 5000)
    print(f"\n  Nómina BI en http://{host}:{port}\n")
    serve(app, host=host, port=port, threads=8)
