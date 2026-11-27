"""Gold, independent-source, representation and fault regressions for four imports."""
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import hashlib
import math
import importlib.util
import json
import subprocess
import sys
import unittest

from openpyxl import load_workbook
from openpyxl.worksheet.cell_range import CellRange
from benchmark.runner import ROOT,score
from scripts.incoming_case_support import bls_source

CASES=[e for e in json.loads((ROOT/'data/catalog.json').read_text(encoding='utf-8'))['cases'] if 'bls_sae' in e['path'] or 'synthetic_gcse' in e['path']]


class NovemberImportsTests(unittest.TestCase):
    def test_reference_and_changed_value_through_runner(self):
        addresses = {'synthetic_ap':'B5', 'eia_usa':'A7', 'eia_epa2025':'B5',
                     'ofwat_wcopr':'B5', 'rogs2026':'C5', 'fdic_qbp2026q1':'C5', 'table13':'C3', 'table14':'C5'}
        catalog = json.loads((ROOT/'data/catalog.json').read_text(encoding='utf-8'))['cases']
        with TemporaryDirectory() as directory:
            candidate = Path(directory)/'candidate.xlsx'
            for entry in catalog:
                case = ROOT/entry['path']
                address = next((cell for fragment,cell in addresses.items() if fragment in case.name),None)
                if address is None:
                    continue
                with self.subTest(case=case.name):
                    gold = case/'gold_output.xlsx'
                    result = score(case,gold)
                    self.assertEqual(result['hard_task_success'],1,result)
                    metadata = json.loads((case/'metadata.json').read_text(encoding='utf-8'))
                    for name,checksum in metadata.get('integration', {}).get('package_workbook_sha256', {}).items():
                        self.assertEqual(hashlib.sha256((case/name).read_bytes()).hexdigest(),checksum)
                    book = load_workbook(gold)
                    book.active[address] = -999
                    book.save(candidate)
                    book.close()
                    self.assertEqual(score(case,candidate)['hard_task_success'],0)

    def test_ofwat_diagnostic_references(self):
        for case in (ROOT/'data/business').glob('case_*_ofwat_*'):
            with self.subTest(case=case.name):
                folder = case/'diagnostics'
                spec = importlib.util.spec_from_file_location('ofwat_diagnostic',folder/'evaluate_diagnostics.py')
                module = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(module)
                meta = json.loads((case/'metadata.json').read_text(encoding='utf-8'))
                review = meta['composition_review']
                for item in review['checkpoint_review']['checkpoints']:
                    result = module.assess(item['validator_mode'],case/item['reference_xlsx'])
                    self.assertTrue(result['passed'],result)
                for item in review['diagnostic_review']['task_index']:
                    result = module.assess(item['mode'],case/item['gold'])
                    self.assertTrue(result['passed'],result)

    def test_fleet_age_shares_and_semantic_merges(self):
        case = ROOT/'data/industry/case_2_mmo_ukfleet2025_table14'
        gold = case/'gold_output.xlsx'
        with TemporaryDirectory() as directory:
            candidate = Path(directory)/'table14.xlsx'
            for scenario in ('equivalent_formula', 'wrong_scale', 'filled_unknown', 'missing_merge'):
                with self.subTest(scenario=scenario):
                    book = load_workbook(gold)
                    sheet = book.active
                    if scenario == 'equivalent_formula':
                        sheet['C14'] = '=SUM(C6:C10)'
                    elif scenario == 'wrong_scale':
                        sheet['F5'].number_format = '0.00%'
                    elif scenario == 'filled_unknown':
                        sheet['G5'] = 0
                    else:
                        sheet.unmerge_cells('A5:A15')
                    book.save(candidate)
                    book.close()
                    result = score(case,candidate)
                    self.assertEqual(result['hard_task_success'],int(scenario == 'equivalent_formula'),result)


class IncomingPackageTests(unittest.TestCase):
    def test_package_bytes_and_source_family_isolation(self):
        self.assertEqual(len(CASES),4)
        families={e['source_family_id'] for e in CASES};self.assertEqual(len(families),2)
        for e in CASES:
            case=ROOT/e['path'];meta=json.loads((case/'metadata.json').read_text(encoding='utf-8'))
            for name,want in meta.get('integration', {}).get('package_workbook_sha256', {}).items():
                self.assertEqual(hashlib.sha256((case/name).read_bytes()).hexdigest(),want)
            if 'synthetic_gcse' in case.name:
                self.assertEqual(meta['source']['source_type'], 'synthetic')
            else:
                self.assertEqual(meta['source']['license_url'], 'https://www.bls.gov/opub/copyright-information.htm')
            same_family=[ROOT/x['path']/'input.xlsx' for x in CASES if x['source_family_id']==e['source_family_id']]
            self.assertEqual(same_family[0].read_bytes(),same_family[1].read_bytes())

    def test_bls_independent_xml_and_openpyxl_source_parsers_agree(self):
        for e in CASES:
            if 'bls_sae' not in e['path']:continue
            case=ROOT/e['path'];records,industries,blocks=bls_source(case)
            spec=importlib.util.spec_from_file_location('bls_source_ref',case/'source_reference.py')
            module=importlib.util.module_from_spec(spec);spec.loader.exec_module(module)
            original=module.source_table(case/'input.xlsx')
            self.assertEqual(industries,original['industries'])
            self.assertEqual(sum(map(len,blocks)),2013)
            for a,b in zip(records,original['records']):
                for field in ('area','state_section','parent_metro','year','values','coverage','published_sector_sum'):
                    if field=='published_sector_sum':self.assertTrue(math.isclose(a[field],b[field],rel_tol=1e-12,abs_tol=1e-10))
                    else:self.assertEqual(a[field],b[field],field)

    def test_all_four_reference_builders_reproduce_valid_gold(self):
        with TemporaryDirectory() as temporary:
            temporary=Path(temporary)
            for e in CASES:
                with self.subTest(case=e['case_id']):
                    case=ROOT/e['path']
                    if 'bls_sae' in e['path']:
                        output=temporary/'rebuilt.xlsx'
                        command=[sys.executable,'-B',str(case/'build_gold.py'),'--output',str(output)]
                    else:
                        directory=temporary/case.name;directory.mkdir()
                        for name in ('input.xlsx','build_gold.py'):(directory/name).write_bytes((case/name).read_bytes())
                        output=directory/'gold_output.xlsx'
                        command=[sys.executable,'-X','utf8','-B',str(directory/'build_gold.py')]
                    run=subprocess.run(command,capture_output=True,text=True,encoding='utf-8')
                    self.assertEqual(run.returncode,0,run.stdout+run.stderr)
                    result=score(case,output);self.assertEqual(result['hard_task_success'],1,result)

    def test_coverage_missing_values_display_precision_and_hidden_sheets(self):
        with TemporaryDirectory() as temporary:
            path=Path(temporary)/'output.xlsx'
            for e in CASES:
                case=ROOT/e['path']
                variants=['hidden_sheet','wrong_source_value','text_numeric']
                variants+=['wrong_coverage','missing_to_zero','wrong_decimal'] if 'bls_sae' in e['path'] else ['wrong_percent_scale','wrong_hierarchy']
                if 'sex_split' in e['path']:variants+=['wrong_decimal','wrong_routing','exclusive_substitution']
                for variant in variants:
                    with self.subTest(case=case.name,variant=variant):
                        book=load_workbook(case/'gold_output.xlsx');sheet=book.active
                        coordinate='E5' if 'bls_sae' in e['path'] else 'E6'
                        if variant=='hidden_sheet':book.create_sheet('hidden').sheet_state='hidden'
                        elif variant=='wrong_source_value':sheet[coordinate]=-100
                        elif variant=='text_numeric':sheet[coordinate]=str(sheet[coordinate].value)
                        elif variant=='wrong_coverage':sheet['Q5']='PARTIAL'
                        elif variant=='missing_to_zero':
                            records,_,_=bls_source(case)
                            i=next(i for i,r in enumerate(records) if type(r['values']['Mining and Logging']) not in (int,float))
                            sheet.cell(i+5,5,0)
                        elif variant=='wrong_decimal':sheet[coordinate].number_format='0.0000000'
                        elif variant=='wrong_percent_scale':sheet[coordinate].number_format='0.0%'
                        elif variant=='wrong_hierarchy':sheet.unmerge_cells('A3:A5')
                        elif variant=='wrong_routing':sheet['B6']='16'
                        elif variant=='exclusive_substitution':sheet['F6']=sheet['F6'].value-sheet['E6'].value
                        book.save(path);self.assertEqual(score(case,path)['hard_task_success'],0)

    def test_equivalent_formulas_titles_and_percentage_point_formats(self):
        with TemporaryDirectory() as temporary:
            path=Path(temporary)/'output.xlsx'
            for e in CASES:
                case=ROOT/e['path'];book=load_workbook(case/'gold_output.xlsx')
                for sheet in book:
                    if 'bls_sae' in e['path']:
                        sheet['A3']='Geographic context';sheet['E3']='Industry observations'
                        sheet['P5']='=SUM(E5:O5)'
                    else:
                        value=sheet['E6'].value;sheet['E6']=f'={value!r}'
                        if 'sex_split' in e['path']:sheet['E6'].number_format='0.0"%"'
                    areas=[CellRange(str(m)) for m in sheet.merged_cells.ranges]
                    for area in areas:sheet.unmerge_cells(str(area))
                    end=sheet.max_row;last=sheet.max_column
                    from openpyxl.utils import get_column_letter
                    sheet.move_range(f'A3:{get_column_letter(last)}{end}',rows=2,translate=True)
                    for area in areas:
                        if area.min_row>=3:area.shift(row_shift=2)
                        sheet.merge_cells(str(area))
                book.save(path);result=score(case,path)
                self.assertEqual(result['hard_task_success'],1,(case.name,result))

    def test_wrong_formula_with_correct_cached_result_fails(self):
        ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with TemporaryDirectory() as temporary:
            path=Path(temporary)/'wrong_cached.xlsx'
            for e in CASES:
                if 'bls_sae' not in e['path']:continue
                case=ROOT/e['path']
                with ZipFile(case/'gold_output.xlsx') as source,ZipFile(path,'w') as target:
                    for info in source.infolist():
                        body=source.read(info.filename)
                        if info.filename=='xl/worksheets/sheet1.xml':
                            tree=ET.fromstring(body);next(tree.iter(ns+'f')).text='1000+1'
                            body=ET.tostring(tree,encoding='utf-8')
                        target.writestr(info,body)
                self.assertEqual(score(case,path)['hard_task_success'],0)


if __name__=='__main__':unittest.main()
