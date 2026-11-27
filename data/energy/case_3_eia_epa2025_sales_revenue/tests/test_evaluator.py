from pathlib import Path
import sys,tempfile,json
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
HERE=Path(__file__).resolve().parents[1];sys.path.insert(0,str(HERE))
from evaluate import check as evaluate

def run():
 results=[]
 with tempfile.TemporaryDirectory() as temp:
  tmp=Path(temp)/'test.xlsx'
  def test(name,fn,want):
   w=load_workbook(HERE/'gold_output.xlsx');s=w.active;fn(w,s);w.save(tmp)
   try:ok,reason=evaluate(tmp)
   except Exception as e:ok,reason=False,str(e)
   assert ok==want,(name,ok,reason);results.append({'test':name,'expected_pass':want,'observed_pass':ok,'reason':reason})
  test('gold',lambda w,s:None,True)
  test('recolored',lambda w,s:setattr(s['B5'],'fill',PatternFill('solid',fgColor='FF0000')),True)
  def values(w,s):
   cache=load_workbook(HERE/'gold_output.xlsx',data_only=True).active
   for row in s.iter_rows():
    for c in row:
     if c.data_type=='f':c.value=cache[c.coordinate].value
  test('literal_numeric_equivalence',values,True)
  test('wrong_sector_match',lambda w,s:setattr(s['E5'],'value',200947),False)
  test('wrong_year',lambda w,s:setattr(s['B5'],'value',1482874),False)
  test('published_total_not_recomputed',lambda w,s:setattr(s['E9'],'value',553164),False)
  test('mean_of_sector_prices',lambda w,s:setattr(s['H9'],'value',12.25),False)
  test('price_without_unit_conversion',lambda w,s:setattr(s['H5'],'value',0.1723),False)
  test('rounded_price_change',lambda w,s:setattr(s['J6'],'value',0.049),False)
  test('percentage_points_not_ratio',lambda w,s:setattr(s['D5'],'value',2.4),False)
  test('missing_total',lambda w,s:s.delete_rows(9),False)
  test('duplicate_record',lambda w,s:s.append(['Residential',1,2]),False)
  test('wrong_hierarchy',lambda w,s:s.unmerge_cells('B3:D3'),False)
  test('wrong_group',lambda w,s:setattr(s['E3'],'value','Sales'),False)
  test('missing_percent_format',lambda w,s:setattr(s['D5'],'number_format','General'),False)
  for mode,f in [('join','intermediate_join_sector_year.xlsx'),('totals','intermediate_generate_all_sectors.xlsx')]:
   path=HERE/'diagnostics'/f;ok,reason=evaluate(path,mode);assert ok;results.append({'test':mode+'_reference','expected_pass':True,'observed_pass':ok,'reason':reason})
   w=load_workbook(path);w.active['C2']=999;w.save(tmp);ok,reason=evaluate(tmp,mode);assert not ok;results.append({'test':mode+'_wrong_value','expected_pass':False,'observed_pass':ok,'reason':reason})
 print(json.dumps(results,indent=2));return results
if __name__=='__main__':run()
