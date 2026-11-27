"""Cross-case semantic, representation and runner integration regressions."""
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import json
import importlib.util
import subprocess
import sys
import unittest

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.cell_range import CellRange

from benchmark.runner import ROOT, score, plan_episodes
from scripts.build_review_assets import derive
from scripts.validate_annotations import validate_composition_review

CATALOG=json.loads((ROOT/'data/catalog.json').read_text(encoding='utf-8'))['cases']


class CaseStandardsTests(unittest.TestCase):
    def test_science58_intermediate_subtasks_and_rebuild(self):
        case=next(ROOT/e['path'] for e in CATALOG if 'science58' in e['path'])
        directory=case/'diagnostics'
        spec=importlib.util.spec_from_file_location('science58_diagnostics',directory/'evaluate.py')
        checker=importlib.util.module_from_spec(spec);spec.loader.exec_module(checker)
        reference=directory/'intermediate_extract_treatment_factors.xlsx'
        self.assertEqual(checker.evaluate_factors(reference)['hard_task_success'],1)
        self.assertEqual(checker.evaluate_oracle(case/'gold_output.xlsx')['hard_task_success'],1)
        self.assertEqual(checker.evaluate_factors(case/'input.xlsx')['hard_task_success'],0)
        with TemporaryDirectory() as temp:
            path=Path(temp)/'output.xlsx'
            subprocess.run([sys.executable,'-B',str(directory/'build_gold.py'),'--output',str(path)],check=True,capture_output=True)
            self.assertEqual(checker.evaluate_factors(path)['hard_task_success'],1)
            for address,value in [('O5','Yes'),('P13','Runx1'),('C5',0),('F9',22.127)]:
                book=load_workbook(reference);book.active[address]=value;book.save(path)
                self.assertEqual(checker.evaluate_factors(path)['hard_task_success'],0,address)

    def test_all_catalog_gold_and_source_evidence(self):
        for entry in CATALOG:
            with self.subTest(case=entry['case_id']):
                case=ROOT/entry['path']
                self.assertEqual(score(case,case/'gold_output.xlsx')['hard_task_success'],1)
                if 'synthetic_ap' in case.name or 'archive' in json.loads((case/'metadata.json').read_text(encoding='utf-8')).get('integration',{}):
                    # Imported packages carry their own reference and diagnostic checks.
                    continue
                checkpoints,evidence=derive(case)
                stored=json.loads((case/'diagnostics/semantic_checkpoints.json').read_text(encoding='utf-8'))
                self.assertEqual(checkpoints,stored['semantic_checkpoints'])
                self.assertEqual(evidence,stored['source_to_gold_evidence'])

    def test_guided_is_identical_contract_or_explained_unavailable(self):
        expected_unavailable=[]
        for entry in CATALOG:
            case=ROOT/entry['path'];meta=json.loads((case/'metadata.json').read_text(encoding='utf-8'))
            guided=case/'instruction_guided.txt'
            if guided.exists():
                self.assertEqual(meta['prompt_tracks']['guided'],guided.name)
                self.assertTrue(guided.read_text(encoding='utf-8').endswith((case/'instruction.txt').read_text(encoding='utf-8')))
            else:
                self.assertNotIn('guided',meta['prompt_tracks'])
                self.assertTrue(meta['guided_diagnostic']['reason'])
                expected_unavailable.append(entry['case_id'])
        jobs,unavailable=plan_episodes(['model'],CATALOG,['discovery','guided'],1)
        self.assertEqual(len(jobs)+len(unavailable),2*len(CATALOG))
        self.assertCountEqual([item['case_id'] for item in unavailable],expected_unavailable)

    def test_review_contracts_reject_missing_rationales_and_references(self):
        for entry in CATALOG:
            case=ROOT/entry['path'];meta=json.loads((case/'metadata.json').read_text(encoding='utf-8'))
            self.assertEqual(validate_composition_review(meta,case),[])
            broken=deepcopy(meta)
            checkpoint={'after_node':meta['operation_nodes'][0]['id'],'reference_json':'missing.json'}
            broken['composition_review']['checkpoint_review']['checkpoints'].append(checkpoint)
            self.assertTrue(validate_composition_review(broken,case))
            if meta['dependency_edges']:
                broken=deepcopy(meta);broken['composition_review']['dependency_rationales']=[]
                self.assertTrue(validate_composition_review(broken,case))

    def test_all_cases_accept_uncached_formulas_and_style_only_extents(self):
        with TemporaryDirectory() as temp:
            path=Path(temp)/'output.xlsx'
            for entry in CATALOG:
                with self.subTest(case=entry['case_id']):
                    case=ROOT/entry['path'];book=load_workbook(case/'gold_output.xlsx');sheet=book.active
                    if 'synthetic_ap' in case.name or 'archive' in json.loads((case/'metadata.json').read_text(encoding='utf-8')).get('integration',{}):
                        book.close()
                        continue
                    for row in sheet:
                        for cell in row:cell.font=Font(name='Arial',size=15,color='0000FF')
                    sheet['XFD1048576'].fill=PatternFill('solid',fgColor='FFFF00')
                    book.save(path)
                    result=score(case,path)
                    self.assertEqual(result['hard_task_success'],1,result)

    def test_all_cases_reject_wrong_content_missing_rows_and_extra_fields(self):
        cells={'environment21':'C7','labor43':'E2','business13':'C3','science58':'E2','jts0402':'G9','environment43':'E5',
               'bls_sae_table2_2025_employment':'E5','bls_sae_table2_2025_industry_share':'E5','synthetic_gcse_grade_pivot':'E6','synthetic_gcse_sex_split':'E6'}
        with TemporaryDirectory() as temp:
            path=Path(temp)/'output.xlsx'
            for entry in CATALOG:
                case=ROOT/entry['path'];key=next((key for key in cells if key in case.name),None)
                if key is None:continue
                for mutation in ('wrong_value','delete_row','extra_field'):
                    with self.subTest(case=key,mutation=mutation):
                        book=load_workbook(case/'gold_output.xlsx');sheet=book.active
                        if mutation=='wrong_value':sheet[cells[key]]='incorrect'
                        elif mutation=='delete_row':sheet.delete_rows(7 if key=='jts0402' else 5)
                        else:sheet.cell(1,sheet.max_column+1,'extra')
                        book.save(path)
                        self.assertEqual(score(case,path)['hard_task_success'],0)

    def test_wrong_formula_is_rejected_even_with_correct_stale_cache(self):
        ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        with TemporaryDirectory() as temp:
            path=Path(temp)/'wrong_formula_cached.xlsx'
            for entry in CATALOG:
                if not any(x in entry['path'] for x in ('environment43','jts0402')):continue
                case=ROOT/entry['path']
                with ZipFile(case/'gold_output.xlsx') as source,ZipFile(path,'w') as target:
                    changed=False
                    for info in source.infolist():
                        body=source.read(info.filename)
                        if info.filename=='xl/worksheets/sheet1.xml':
                            tree=ET.fromstring(body)
                            formula=next(tree.iter(ns+'f'))
                            formula.text='1+1000';changed=True
                            body=ET.tostring(tree,encoding='utf-8')
                        target.writestr(info,body)
                    self.assertTrue(changed)
                self.assertEqual(score(case,path)['hard_task_success'],0)

    def test_environment43_title_rows_are_optional(self):
        case=next(ROOT/e['path'] for e in CATALOG if 'environment43' in e['path'])
        book=load_workbook(case/'gold_output.xlsx');sheet=book.active
        areas=[str(m) for m in sheet.merged_cells.ranges if m.min_row>=3]
        for merged in list(sheet.merged_cells.ranges):sheet.unmerge_cells(str(merged))
        sheet['A1']=None;sheet['A2']=None
        sheet.move_range('A3:G48',rows=-2,translate=True)
        for area in areas:
            cellrange=CellRange(area);cellrange.shift(row_shift=-2);sheet.merge_cells(str(cellrange))
        with TemporaryDirectory() as temp:
            path=Path(temp)/'no_title.xlsx';book.save(path)
            result=score(case,path)
            self.assertEqual(result['hard_task_success'],1,result)

    def test_transport_equivalent_SUM_and_percentage_unit_errors(self):
        case=next(ROOT/e['path'] for e in CATALOG if '/transport/' in e['path'])
        with TemporaryDirectory() as temp:
            path=Path(temp)/'output.xlsx';book=load_workbook(case/'gold_output.xlsx');sheet=book.active
            sheet['AF7']='=SUM(E7,-W7)';book.save(path)
            self.assertEqual(score(case,path)['hard_task_success'],1)
            sheet['J7'].number_format='0%';book.save(path)
            self.assertEqual(score(case,path)['hard_task_success'],0)


if __name__=='__main__':unittest.main()
