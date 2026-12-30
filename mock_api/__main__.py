"""CLI entry point to run the local Holded API v2 mock server."""

from __future__ import annotations

import argparse
from pathlib import Path

import uvicorn

from mock_api.app import DEFAULT_DATA_PATH, create_app


def main() -> None:
    """Parse CLI arguments and start uvicorn."""
    parser = argparse.ArgumentParser(description="Run Holded API v2 mock server")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8099)
    parser.add_argument("--data", type=Path, default=DEFAULT_DATA_PATH)
    parser.add_argument(
        "--fail",
        default="",
        help="Comma-separated fault modes: rate-limit,server-error,quota-month,server-error-always,cursor-loop",
    )
    args = parser.parse_args()
    fail_modes = {m.strip() for m in args.fail.split(",") if m.strip()}
    app = create_app(data_path=args.data, fail_modes=fail_modes)
    uvicorn.run(app, host=args.host, port=args.port, log_level="info")


if __name__ == "__main__":
    main()