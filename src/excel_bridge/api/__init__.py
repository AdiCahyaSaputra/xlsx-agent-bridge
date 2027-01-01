"""Local FastAPI HTTP interface for the Excel bridge."""

from excel_bridge.api.app import create_app

__all__ = ["create_app"]
