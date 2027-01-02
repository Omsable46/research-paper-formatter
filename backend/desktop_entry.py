"""Packaged entry point for the local FastAPI sidecar."""

from __future__ import annotations

import argparse
import logging
import os
import sys
from pathlib import Path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Research Paper Formatter backend")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, required=True)
    parser.add_argument("--data-dir", type=Path)
    parser.add_argument("--mode", choices=("installed", "portable"), default="installed")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if args.host != "127.0.0.1":
        raise SystemExit("The desktop backend may only bind to 127.0.0.1.")
    if not 1 <= args.port <= 65535:
        raise SystemExit("A valid local port is required.")

    backend_dir = Path(__file__).resolve().parent
    if str(backend_dir) not in sys.path:
        sys.path.insert(0, str(backend_dir))
    if args.data_dir:
        os.environ["RPF_DATA_DIR"] = str(args.data_dir.resolve())
    os.environ["RPF_DESKTOP_MODE"] = "1"
    os.environ["RPF_PORTABLE_MODE"] = "1" if args.mode == "portable" else "0"

    log_dir = Path(os.environ.get("RPF_LOG_DIR", args.data_dir or backend_dir))
    log_dir.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=log_dir / "backend.log",
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s %(message)s",
        encoding="utf-8",
    )
    logging.getLogger(__name__).info("Starting local backend on 127.0.0.1:%s", args.port)

    # Import after runtime paths and logging are configured. The production
    # application modules retain their normal development defaults.
    from app.main import app
    import uvicorn

    config = uvicorn.Config(
        app,
        host="127.0.0.1",
        port=args.port,
        access_log=False,
        log_level="info",
        log_config=None,
    )
    server = uvicorn.Server(config)
    app.state.desktop_shutdown = lambda: setattr(server, "should_exit", True)
    try:
        server.run()
    finally:
        app.state.desktop_shutdown = None
        logging.shutdown()


if __name__ == "__main__":
    main()

