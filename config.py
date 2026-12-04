"""OwnStable automation configuration."""

from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()

BASE_DIR = Path(__file__).resolve().parent
DOWNLOADS_DIR = BASE_DIR / "downloads"
FIXTURES_DIR = BASE_DIR / "fixtures"

BASE_URL = os.getenv("OWNSTABLE_BASE_URL", "https://test.ownstable.horse")
EMAIL = os.getenv("OWNSTABLE_EMAIL", "")
PASSWORD = os.getenv("OWNSTABLE_PASSWORD", "")

# Service providers for Part B UI comparison
SERVICE_PROVIDERS = [
    "Centennial Park Veterinary Practice",
    "Chris Waller Racing",
    "Coolmore (Mt White)",
    "Dehaen Equine Services",
    "Jas The Farrier Pty Ltd",
    "Limitless Lodge",
    "Muskoka Farm",
    "Sydney Horse Transport",
]

# Tolerance for currency comparisons (floating point / Excel rounding)
CURRENCY_TOLERANCE = 0.02
# Items sheets can have slightly larger rounding drift vs invoice totals
ITEMS_TOLERANCE = 1.00
