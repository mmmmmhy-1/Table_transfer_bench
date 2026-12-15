from pathlib import Path

from scripts.verify_bea_ons_gold import verify_reference


if __name__ == "__main__":
    verify_reference(Path(__file__).resolve().parent, 'reconstruction')
