from pathlib import Path
import sys,json,tempfile
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
HERE=Path(__file__).resolve().parents[1];sys.path.insert(0,str(HERE))
from evaluate import check as evaluate

def run():
 gold=HERE/'gold_output.xlsx';results=[]
 def check(name,expected,mutation=None,mode='main',path=gold):
  if mutation:
   w=load_workbook(path);mutation(w);p=Path(tmp)/(name+'.xlsx');w.save(p)
  else:p=path
  ok,msg=evaluate(p,mode);assert ok==expected,(name,ok,msg);results.append({'test':name,'expected':expected,'actual':ok,'detail':msg})
 def setcell(a,v):return lambda w:setattr(w.active[a],'value',v)
 def literal(w):
  s=w.active;v=load_workbook(gold,data_only=True).active
  for row in s:
   for c in row:
    if c.data_type=='f':c.value=v[c.coordinate].value
 with tempfile.TemporaryDirectory() as tmp:
  check('gold',True)
  check('base_checkpoint',True,mode='reshape',path=HERE/'diagnostics/intermediate_reshape_panel.xlsx')
  check('uncached_formulas',True,lambda w:None)
  check('numeric_literals',True,literal)
  check('color_change',True,lambda w:setattr(w.active['C3'],'fill',PatternFill('solid',fgColor='FFFF00')))
  check('changed_source',False,setcell('C3',3.45))
  check('wrong_yoy',False,setcell('G23','=C23-C22'))
  check('wrong_prior_quarter',False,setcell('G23','=(C23-D22)*100'))
  check('first_year_yoy',False,setcell('G3',0))
  check('unobserved_quarter',False,setcell('D23',0))
  check('unobserved_yoy',False,setcell('H23',0))
  check('partial_year_mean',False,setcell('K23','=C23'))
  check('wrong_mean',False,setcell('K22','=SUM(C22:F22)'))
  check('wrong_percent_format',False,lambda w:setattr(w.active['C3'],'number_format','0.00%'))
  check('incorrect_header_group',False,setcell('G1','QoQ Change (bps)'))
  check('missing_group_merge',False,lambda w:w.active.unmerge_cells('A3:A23'))
  check('missing_header_merge',False,lambda w:w.active.unmerge_cells('C1:F1'))
  check('duplicate_year',False,setcell('B4',2006))
  check('extra_sheet',False,lambda w:w.create_sheet('Extra'))
  check('unsafe_formula',False,setcell('G23','=WEBSERVICE("https://example.com")'))
  check('bad_checkpoint',False,setcell('C2',0),mode='reshape',path=HERE/'diagnostics/intermediate_reshape_panel.xlsx')
 (HERE/'diagnostics/regression_results.json').write_text(json.dumps(results,indent=2)+'\n');print(f'{len(results)}/{len(results)} tests passed')
if __name__=='__main__':run()
