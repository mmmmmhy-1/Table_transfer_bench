from pathlib import Path
import json, csv, math, collections
import openpyxl, xlsxwriter
from xlsxwriter.utility import xl_col_to_name
P=Path(__file__).resolve().parent
SRC='https://doi.org/10.5281/zenodo.17849927'
RAW=['ClassTime','StudentID','Gender','Program','YearLevel','QuizTotal','Project','Midterm','Final','Attendance','Participation','Assignment on time percent','Page Views','FinalGrade']
DER=['Component Score','Grade Difference','Reconciliation Status','Grade Band']
HEAD=RAW+DER
SUMHEAD=['ClassTime','Student Count','Mean FinalGrade','A','B','C','D','Difference Count','Difference Share']
GROUPS=[(0,4,'Student Information'),(5,8,'Assessment Scores'),(9,12,'Learning Engagement'),(13,16,'Grade Reconciliation'),(17,17,'Grade Classification')]
EPS=1e-8

def get_data():
    s=openpyxl.load_workbook(P/'input.xlsx',data_only=True)['Gradebook']; vals=list(s.values); rows=[dict(zip(vals[0],r)) for r in vals[1:] if any(v is not None for v in r)]
    assert len(rows)==192 and len({r['StudentID'] for r in rows})==192 and all(len(r)==14 and all(v is not None for v in r.values()) for r in rows)
    rows.sort(key=lambda r:r['ClassTime'])
    for r in rows:
        r['Component Score']=sum(r[k] for k in ['QuizTotal','Project','Midterm','Final','Attendance'])
        r['Grade Difference']=r['FinalGrade']-r['Component Score']
        r['Reconciliation Status']='Match' if abs(r['Grade Difference'])<=EPS else 'Different'
        r['Grade Band']='A' if r['FinalGrade']>=90 else 'B' if r['FinalGrade']>=80 else 'C' if r['FinalGrade']>=70 else 'D'
    return rows

def summary(rows):
    out=[]
    for c in [0,1,'Overall']:
        a=[r for r in rows if c=='Overall' or r['ClassTime']==c]; counts=collections.Counter(r['Grade Band'] for r in a); diff=sum(r['Reconciliation Status']=='Different' for r in a)
        out.append([c,len(a),sum(r['FinalGrade'] for r in a)/len(a),*[counts[k] for k in 'ABCD'],diff,diff/len(a)])
    return out

def book(path,name):
    w=xlsxwriter.Workbook(str(path)); s=w.add_worksheet(name);s.hide_gridlines(2)
    f={}
    f['title']=w.add_format({'bold':True,'font_size':16,'font_color':'#FFFFFF','bg_color':'#183B55','valign':'vcenter'})
    f['group']=w.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':'#24566E','align':'center','valign':'vcenter','text_wrap':True})
    f['head']=w.add_format({'bold':True,'font_color':'#183B55','bg_color':'#DCEAF1','align':'center','valign':'vcenter','text_wrap':True,'bottom':1,'bottom_color':'#9DB9C7'})
    f['text']=w.add_format({'font_color':'#17613A','valign':'vcenter'})
    f['num']=w.add_format({'font_color':'#17613A','num_format':'0.00','valign':'vcenter'})
    f['int']=w.add_format({'font_color':'#17613A','num_format':'0','valign':'vcenter'})
    f['derived']=w.add_format({'font_color':'#000000','num_format':'0.00','valign':'vcenter'})
    f['dtext']=w.add_format({'font_color':'#000000','valign':'vcenter','align':'center'})
    f['dint']=w.add_format({'num_format':'0','font_color':'#000000'})
    f['pct']=w.add_format({'num_format':'0.00%','font_color':'#000000'})
    f['merge']=w.add_format({'bold':True,'font_color':'#183B55','bg_color':'#E4EEF3','align':'center','valign':'vcenter'})
    f['note']=w.add_format({'font_size':10,'font_color':'#64748B','text_wrap':True,'valign':'vcenter'})
    return w,s,f

def write_summary(s,f,rows,start,detail_start=3,oracle=False):
    # start: zero-based summary header; detail_start: zero-based first detail row
    for j,h in enumerate(SUMHEAD):s.write(start,j,h,f['head'])
    s.set_row(start,32)
    for i,rec in enumerate(summary(rows)):
        r=start+i+1; c=rec[0]; s.write(r,0,c,f['merge'] if c=='Overall' else f['text'])
        if oracle: # oracle input is separate; diagnostic output may contain values
            for j,v in enumerate(rec[1:],1):s.write(r,j,v,f['pct'] if j==8 else f['derived'] if j==2 else f['dint'])
            continue
        a=detail_start+1+(0 if c in (0,'Overall') else 142);b=detail_start+(142 if c==0 else 192)
        forms=[f'=COUNT(N{a}:N{b})',f'=AVERAGE(N{a}:N{b})',*[f'=COUNTIF(R{a}:R{b},"{k}")' for k in 'ABCD'],f'=COUNTIF(Q{a}:Q{b},"Different")',f'=H{r+1}/B{r+1}']
        for j,(form,val) in enumerate(zip(forms,rec[1:]),1):s.write_formula(r,j,form,f['pct'] if j==8 else f['derived'] if j==2 else f['dint'],val)

def flat(path,headers,rows,name='Data'):
    w,s,f=book(path,name);s.freeze_panes(1,1);s.set_row(0,34)
    for j,h in enumerate(headers):s.write(0,j,h,f['head']);s.set_column(j,j,max(15,min(29,len(h)+3)))
    for i,row in enumerate(rows,1):
        for j,v in enumerate(row):s.write(i,j,v,f['pct'] if headers[j]=='Difference Share' else f['text'] if isinstance(v,str) else f['num'])
    w.close()

def build():
    rows=get_data(); w,s,f=book(P/'gold_output.xlsx','Grade Audit');s.set_zoom(80);s.freeze_panes(3,2)
    s.merge_range('A1:R1','Student Grade Audit',f['title']);s.set_row(0,29)
    for a,b,g in GROUPS:
        if a!=b:s.merge_range(1,a,1,b,g,f['group'])
        else:s.write(1,a,g,f['group'])
    s.set_row(1,28);s.set_row(2,36)
    for j,h in enumerate(HEAD):s.write(2,j,h,f['head']);s.set_column(j,j, max(11,min(25,len(h)+3)))
    s.set_column('A:A',12);s.set_column('B:B',12);s.set_column('L:L',21);s.set_column('Q:Q',22);s.set_column('R:R',16)
    for i,r in enumerate(rows,3):
        x=i+1
        for j,k in enumerate(RAW):
            if j==0:continue
            s.write(i,j,r[k],f['text'] if isinstance(r[k],str) else f['int'] if k in ['Gender','Program','YearLevel','Page Views','Assignment on time percent'] else f['num'])
        forms=[f'=SUM(F{x}:J{x})',f'=N{x}-O{x}',f'=IF(ABS(P{x})<=1E-8,"Match","Different")',f'=IF(N{x}>=90,"A",IF(N{x}>=80,"B",IF(N{x}>=70,"C","D")))']
        for j,(k,form) in enumerate(zip(DER,forms),14):s.write_formula(i,j,form,f['derived'] if j<16 else f['dtext'],r[k])
    s.merge_range('A4:A145',0,f['merge']);s.merge_range('A146:A195',1,f['merge'])
    s.merge_range('A197:I197','Class Performance Summary',f['title']);s.set_row(196,28)
    write_summary(s,f,rows,197)
    s.merge_range('A203:R203','Source: Corrine Chen (2025), Anonymized Dataset for Class Time and Academic Performance Study, CC BY 4.0. '+SRC,f['note']);s.set_row(202,28)
    s.merge_range('A204:R204','Analysis bands are benchmark-defined; differences are reconciliation flags, not confirmed grading errors. Source codes and original grades are unchanged.',f['note']);s.set_row(203,26)
    w.close()
    canonical={'sheet':'Grade Audit','headers':HEAD,'header_groups':GROUPS,'detail_rows':[[r[h] for h in HEAD] for r in rows],'summary_headers':SUMHEAD,'summary_rows':summary(rows),'source_url':SRC}
    (P/'gold_canonical.json').write_text(json.dumps(canonical,indent=2,ensure_ascii=False))
    d=P/'diagnostics'; d.mkdir(exist_ok=True)
    specs={
      'component':(['StudentID','Component Score'],[[r['StudentID'],r['Component Score']] for r in rows]),
      'classification':(['StudentID','Grade Difference','Reconciliation Status','Grade Band'],[[r[k] for k in ['StudentID','Grade Difference','Reconciliation Status','Grade Band']] for r in rows]),
      'oracle_summary':(SUMHEAD,summary(rows))}
    for key,(h,v) in specs.items():flat(d/(key+'_gold.xlsx'),h,v)
    oracle_head=['StudentID','ClassTime','FinalGrade','Reconciliation Status','Grade Band']
    flat(d/'oracle_input.xlsx',oracle_head,[[r[k] for k in oracle_head] for r in rows])
    # provide correct component scores plus raw fields for downstream classification diagnostic
    flat(d/'classification_input.xlsx',['StudentID','FinalGrade','Component Score'],[[r[k] for k in ['StudentID','FinalGrade','Component Score']] for r in rows])
    (d/'intermediate_contracts.json').write_text(json.dumps({k:{'headers':h,'rows':v} for k,(h,v) in specs.items()},indent=2))
    (d/'instruction_component.txt').write_text('From input.xlsx, output one sheet with StudentID and Component Score. Calculate Component Score = QuizTotal + Project + Midterm + Final + Attendance. Keep each StudentID exactly once; preserve full precision. Order by ClassTime then original row order.\n')
    (d/'instruction_classification.txt').write_text('From classification_input.xlsx, output StudentID, Grade Difference, Reconciliation Status, Grade Band. Difference = FinalGrade - Component Score. Match if absolute difference <= 1e-8, otherwise Different. Grade Band A >=90, B >=80 and <90, C >=70 and <80, D <70; use original FinalGrade. Preserve input order and full precision.\n')
    (d/'instruction_oracle_summary.txt').write_text('From oracle_input.xlsx, generate one flat table with headers '+', '.join(SUMHEAD)+'. Report ClassTime 0, 1, then Overall; count students, average original FinalGrade, counts of bands A-D, count Different statuses, and difference share (numeric fraction formatted as percent). Preserve full precision.\n')
    source=openpyxl.load_workbook(P/'input.xlsx',data_only=True).active
    lookup={r[0]:i for i,r in enumerate(list(source.values)[1:],2)}; cols={c.value:c.column_letter for c in source[1]}
    with (d/'source_trace.csv').open('w',newline='') as fp:
        out=csv.writer(fp);out.writerow(['student_id','field','input_cell','output_cell','value'])
        for i,r in enumerate(rows,4):
            for j,k in enumerate(RAW):
                target=(f'A{4 if r["ClassTime"]==0 else 146}' if j==0 else f'{xl_col_to_name(j)}{i}')
                out.writerow([r['StudentID'],k,f'Gradebook!{cols[k]}{lookup[r["StudentID"]]}',f'Grade Audit!{target}',r[k]])
    print('built',len(rows),summary(rows))
if __name__=='__main__':build()
