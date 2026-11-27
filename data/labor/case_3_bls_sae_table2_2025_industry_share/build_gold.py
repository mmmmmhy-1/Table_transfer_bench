"""Portable project-native BLS reference builder; accepts an alternate output path."""
from pathlib import Path
import argparse,sys
HERE=Path(__file__).resolve().parent
sys.path.insert(0,str(HERE.parents[2]))
from scripts.incoming_case_support import build_bls_gold
if __name__=='__main__':
    parser=argparse.ArgumentParser();parser.add_argument('--output',type=Path,default=HERE/'gold_output.xlsx')
    build_bls_gold(HERE,parser.parse_args().output)
