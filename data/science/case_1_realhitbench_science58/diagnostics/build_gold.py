"""Rebuild the OP4 intermediate with the project's existing Python XLSX runtime."""
import argparse
import importlib.util
from pathlib import Path
from openpyxl import load_workbook

HERE=Path(__file__).resolve().parent


def build(output):
    spec=importlib.util.spec_from_file_location('science58_reference_builder',HERE.parent/'build_gold.py')
    module=importlib.util.module_from_spec(spec);spec.loader.exec_module(module)
    book=load_workbook(HERE.parent/'input.xlsx');sheet=book.active
    sheet['O4']='TNF Treatment';sheet['P4']='siRNA Target'
    for row in range(5,15):
        sheet.cell(row,15),sheet.cell(row,16)
        state,target=module.parse_condition(sheet.cell(row,2).value)
        sheet.cell(row,15,state);sheet.cell(row,16,target)
    sheet.column_dimensions['O'].width=24;sheet.column_dimensions['P'].width=24
    book.save(output)


if __name__=='__main__':
    parser=argparse.ArgumentParser();parser.add_argument('--output',type=Path,default=HERE/'intermediate_extract_treatment_factors.xlsx')
    build(parser.parse_args().output)
