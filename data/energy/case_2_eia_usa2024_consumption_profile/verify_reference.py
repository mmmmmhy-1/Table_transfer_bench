from pathlib import Path

from scripts.reference_reconciliation import command
from scripts.verify_eia_table8 import verify_consumption


if __name__ == "__main__":
    command(Path(__file__).resolve().parent, verify_consumption)
