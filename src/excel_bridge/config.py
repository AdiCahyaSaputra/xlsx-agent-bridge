"""Runtime configuration and shared environment defaults."""

import os
from pathlib import Path

from pydantic import BaseModel, ConfigDict, Field

DEFAULT_API_PREFIX = "/v1"
DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 8765
DEFAULT_BRIDGE_URL = f"http://{DEFAULT_HOST}:{DEFAULT_PORT}{DEFAULT_API_PREFIX}"
DEFAULT_STATE_DIR_NAME = ".excel-bridge"
AGENT_HEADER_NAME = "X-Excel-Bridge-Agent"

ENV_BRIDGE_URL = "EXCEL_BRIDGE_URL"
ENV_BRIDGE_TOKEN = "EXCEL_BRIDGE_TOKEN"
ENV_BRIDGE_AGENT = "EXCEL_BRIDGE_AGENT"
ENV_BRIDGE_STATE_DIR = "EXCEL_BRIDGE_STATE_DIR"


def get_state_dir() -> Path:
    """Return the local directory storing bridge lock, state, token, and audit logs."""
    override = os.getenv(ENV_BRIDGE_STATE_DIR)

    if override:
        return Path(override).expanduser().resolve()

    return (Path.home() / DEFAULT_STATE_DIR_NAME).resolve()


class BridgeConfig(BaseModel):
    """Configuration for the local Excel bridge runtime."""

    model_config = ConfigDict(extra="forbid")

    host: str = Field(default=DEFAULT_HOST, min_length=1)
    port: int = Field(default=DEFAULT_PORT, ge=1, le=65535)

    poll_interval: float = Field(default=1.0, gt=0)
    debounce_ms: int = Field(default=300, ge=0)

    max_queue_size: int = Field(default=100, ge=1)
    operation_timeout: float = Field(default=30.0, gt=0)

    max_range_cells: int = Field(default=10_000, ge=1)
    max_change_history: int = Field(default=1_000, ge=1)
