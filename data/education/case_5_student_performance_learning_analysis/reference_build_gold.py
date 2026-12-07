import json, math, hashlib, zipfile, shutil, sys, collections, statistics, itertools, copy, xml.etree.ElementTree as ET
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.comments import Comment

def num(x):return float(x) if isinstance(x,str) else x
def att(x):return (float(x.split('-')[0])+float(x.split('-')[1]))/2 if isinstance(x,str) and '-' in x else num(x)
def mean(xs):return statistics.mean(xs)
def band(x):return '0-1h' if x<=1 else '2-3h' if x<=3 else '4h+'
def cgband(x):return '0-<2' if x<2 else '2-<3' if x<3 else '3-<3.5' if x<3.5 else '3.5-4'
def status(x):return 'Study more' if x>0 else 'Social more' if x<0 else 'Equal'

TM={'App development': 'App Development', 'Artificial Intelligence': 'Artificial Intelligence', 'Basic': 'Unspecified', 'Basic knowledge': 'Unspecified', 'Communication': 'Communication', 'Content creation': 'Content Creation', 'Cyber security': 'Cyber Security', 'Data entry': 'Data Entry', 'Database': 'Database', 'Digital Marketing': 'Digital Marketing', "Don't have any": 'No Skills', 'E-commerce': 'E-commerce', 'Graphics Designing': 'Graphic Design', 'Graphics design': 'Graphic Design', 'Graphics designing': 'Graphic Design', "Haven't started yet": 'No Skills', 'I do not know this': 'Unspecified', 'Its on learning phase': 'Unspecified', 'Learning frontend': 'Unspecified', 'MIS': 'MIS', 'Machine Learning': 'Machine Learning', 'Market Analysis': 'Market Analysis', 'Memorizing': 'Memorizing', 'Mentoring': 'Mentoring', 'Networking': 'Networking', 'No Skill': 'No Skills', 'No skill': 'No Skills', 'No skills': 'No Skills', 'None': 'No Skills', 'Not Any': 'No Skills', 'Not yet': 'No Skills', 'Nothing': 'No Skills', 'Nothing in this chart': 'Unspecified', 'Nothing much': 'Unspecified', 'Nothing properly': 'Unspecified', 'Nothing specially': 'Unspecified', 'Other': 'Other', 'Photographey': 'Photography', 'Photography': 'Photography', 'Problem solving': 'Problem Solving', 'Programming': 'Programming', 'Python': 'Python', 'Software Development': 'Software Development', 'System analysis': 'System Analysis', 'Teaching': 'Teaching', 'Trying to learn': 'Unspecified', 'Video editing': 'Video Editing', 'Web development': 'Web Development', 'Web development skill': 'Web Development', 'graphic design': 'Graphic Design', "i don't": 'No Skills', 'learner': 'Unspecified', 'no skills': 'No Skills', 'video editing': 'Video Editing', 'videography': 'Videography'}
IM={'Artificial Intelligence': 'Artificial Intelligence', 'Blockchain': 'Blockchain', 'Competitive programming': 'Competitive Programming', 'Creating a game using a program language': 'Creating A Game Using A Program Language', 'Cyber Security': 'Cyber Security', 'Cyber security': 'Cyber Security', 'Cybersecurity': 'Cyber Security', 'Data Schince': 'Data Science', 'Data Science': 'Data Science', 'Entrepreneur': 'Entrepreneur', 'Event management': 'Event Management', 'Full stack web development': 'Full Stack Web Development', 'Hardware': 'Hardware', 'Machine Learning': 'Machine Learning', 'NETWORKING': 'Networking', 'Networking': 'Networking', 'Software': 'Software', 'Syber Security': 'Cyber Security', 'Teaching': 'Teaching', 'UI/UX': 'UI/UX', 'Web Development': 'Web Development', 'Web developing': 'Web Development', 'Web development': 'Web Development', 'confuse': 'Unspecified', 'programming': 'Programming'}

def dump(p,j):p.write_text(json.dumps(j,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
def save(w,p,cache=None):
 w.save(p)
 if not cache:return
 ns={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}; tag='{'+ns['s']+'}'
 tmp=p.with_suffix('.tmp')
 with zipfile.ZipFile(p) as z,zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as out:
  for name in z.namelist():
   data=z.read(name)
   if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
    idx=int(name.split('sheet')[-1].split('.')[0])-1; d=cache.get(w.sheetnames[idx],{})
    if d:
     root=ET.fromstring(data)
     for c in root.findall('.//s:c',ns):
      if c.attrib['r'] not in d:continue
      v=d[c.attrib['r']]; el=c.find('s:v',ns)
      if el is None:el=ET.SubElement(c,tag+'v')
      if isinstance(v,str):c.set('t','str');el.text=v
      else:c.attrib.pop('t',None);el.text=str(v)
     data=ET.tostring(root,encoding='utf-8',xml_declaration=True)
   out.writestr(name,data)
 tmp.replace(p)

def book():w=Workbook();w.remove(w.active);return w
def sheet(w,name,widths):
 s=w.create_sheet(name);s.sheet_view.showGridLines=False;s.freeze_panes='B4';s.sheet_view.zoomScale=90
 for i,width in enumerate(widths,1):s.column_dimensions[L(i)].width=width
 return s
NAVY='24476A'; TEAL='286B70'; LIGHT='E6EEF5'; PALE='F2F6FA'; GREEN='17694B'; GREY='44546A'
def style(c,fill=None,bold=False,color=GREY,align=None,fmt=None):
 c.font=Font(name='Calibri',size=11,bold=bold,color=color);c.alignment=Alignment(horizontal=align or ('right' if isinstance(c.value,(int,float)) else 'left'),vertical='center',wrap_text=True)
 if fill:c.fill=PatternFill('solid',fgColor=fill)
 if fmt:c.number_format=fmt

def title(s,r,text,n):
 s.merge_cells(start_row=r,start_column=1,end_row=r,end_column=n);c=s.cell(r,1,text);style(c,NAVY,True,'FFFFFF');s.row_dimensions[r].height=25

def heads(s,r,groups,cols):
 c=1
 for name,n in groups:
  if n>1:s.merge_cells(start_row=r,start_column=c,end_row=r,end_column=c+n-1)
  for j in range(c,c+n):style(s.cell(r,j),TEAL,True,'FFFFFF','center')
  s.cell(r,c).value=name;c+=n
 assert c-1==len(cols)
 for j,h in enumerate(cols,1):style(s.cell(r+1,j,h),LIGHT,True,NAVY,'center')
 s.row_dimensions[r].height=23;s.row_dimensions[r+1].height=35

def put(s,r,vals,derived=(),formats=None):
 for c,v in enumerate(vals,1):
  if v is None:continue
  cell=s.cell(r,c,v);style(cell,PALE if r%2==0 else None,False,'202020' if c in derived else GREEN,fmt=(formats or {}).get(c))
 s.row_dimensions[r].height=19

def merge_group(s,start,end,c=1):
 if end>start:s.merge_cells(start_row=start,start_column=c,end_row=end,end_column=c)
 style(s.cell(start,c),LIGHT,True,NAVY,'center')

def formula(s,r,c,f,value,cache,fmt=None):
 cell=s.cell(r,c,f);style(cell,PALE if r%2==0 else None,False,'202020','right' if isinstance(value,(int,float)) else 'left',fmt);cache.setdefault(s.title,{})[cell.coordinate]=value

def flat(p,headers,rows,name='Data'):
 w=book();s=sheet(w,name,[max(15,min(44,len(str(h))+3)) for h in headers]);s.freeze_panes='B2';
 for j,h in enumerate(headers,1):style(s.cell(1,j,h),NAVY,True,'FFFFFF','center')
 s.row_dimensions[1].height=40
 for i,r in enumerate(rows,2):put(s,i,r)
 save(w,p)

def canonical(p):
 w=load_workbook(p,data_only=True);return {'sheets':[{'name':s.title,'merges':sorted(str(x) for x in s.merged_cells.ranges),'cells':{c.coordinate:c.value for row in s for c in row if c.value is not None}} for s in w]}
# Reference generator runs independently on cropped input, not the raw private source.
A_COL=['Record ID','Learning Mode','Daily Study Hours','Daily Social Media Hours','Attendance (%)','Previous SGPA','Current CGPA']
B_COL=['Record ID','Skills','Interest Area','Daily Skill Development Hours','Daily Study Hours','Current CGPA']
C_COL=['Record ID','Gender','Admission Year','Current Semester','Previous SGPA','Current CGPA','Completed Credits','Learning Mode','Daily Study Hours']

def build(kind,input_path,out,diag=None):
 data=list(load_workbook(input_path,data_only=True).active.values);rows=data[1:];w=book();cache={};
 if kind=='A':
  clean=[[r[0],r[1],num(r[2]),num(r[3]),att(r[4]),num(r[5]),num(r[6])] for r in rows]
  ordered=sorted(clean,key=lambda r:(r[1],['0-1h','2-3h','4h+'].index(band(r[2])),r[0]));s=sheet(w,'Learning Analysis',[15,17,16,17,16,15,15,17,18,19,17]);title(s,1,'Student Learning Profile',11)
  heads(s,2,[('Identity',2),('Learning behavior',3),('Academic results',2),('Derived indicators',4)],A_COL+['Study-Social Gap','Study Time Band','Time Allocation Status','CGPA Band'])
  for rr,d in enumerate(ordered,4):
   put(s,rr,d,formats={5:'0.0',6:'0.00',7:'0.00'});gap=d[2]-d[3]
   formula(s,rr,8,f'=C{rr}-D{rr}',gap,cache,'0.00');formula(s,rr,9,f'=IF(C{rr}<=1,"0-1h",IF(C{rr}<=3,"2-3h","4h+"))',band(d[2]),cache);formula(s,rr,10,f'=IF(H{rr}>0,"Study more",IF(H{rr}<0,"Social more","Equal"))',status(gap),cache);formula(s,rr,11,f'=IF(G{rr}<2,"0-<2",IF(G{rr}<3,"2-<3",IF(G{rr}<3.5,"3-<3.5","3.5-4")))',cgband(d[6]),cache)
  base=len(ordered)+6;title(s,base,'Learning Mode Performance Summary',7);heads(s,base+1,[('Group',2),('Students',1),('Academic performance',2),('Time allocation',2)],['Learning Mode','Study Time Band','Student Count','Mean CGPA','Mean Attendance (%)','Study More Count','Social More Count'])
  summary=[];offset=4
  for (mode,b),g in itertools.groupby(ordered,key=lambda d:(d[1],band(d[2]))):
   g=list(g);lo=offset;hi=offset+len(g)-1;offset=hi+1;rr=base+3+len(summary);n=len(g);v=[mode,b,n,mean([x[6] for x in g]),mean([x[4] for x in g]),sum(x[2]>x[3] for x in g),sum(x[2]<x[3] for x in g)];summary.append(v);put(s,rr,v[:2]);
   for c,f,val,fmt in [(3,f'=COUNTA(A{lo}:A{hi})',n,'0'),(4,f'=AVERAGE(G{lo}:G{hi})',v[3],'0.0000'),(5,f'=AVERAGE(E{lo}:E{hi})',v[4],'0.00'),(6,f'=COUNTIF(J{lo}:J{hi},"Study more")',v[5],'0'),(7,f'=COUNTIF(J{lo}:J{hi},"Social more")',v[6],'0')]:formula(s,rr,c,f,val,cache,fmt)
  if diag:
   flat(diag/'normalized_gold.xlsx',A_COL,clean);flat(diag/'classified_gold.xlsx',A_COL+['Study-Social Gap','Study Time Band','Time Allocation Status','CGPA Band'],[d+[d[2]-d[3],band(d[2]),status(d[2]-d[3]),cgband(d[6])] for d in clean]);flat(diag/'summary_gold.xlsx',['Learning Mode','Study Time Band','Student Count','Mean CGPA','Mean Attendance (%)','Study More Count','Social More Count'],summary)
  stats={'detail_rows':len(clean),'detail_columns':11,'summary_rows':len(summary),'summary':summary}
 elif kind=='B':
  clean=[[r[0],list(dict.fromkeys(TM[t.strip()] for t in r[1].split(','))),IM[r[2]],num(r[3]),num(r[4]),num(r[5])] for r in rows]
  expanded=sorted([[r[0],sk,r[2],r[3],r[4],r[5]] for r in clean for sk in r[1]],key=lambda r:(r[1],r[0]));assert len({(r[0],r[1]) for r in expanded})==len(expanded)
  s=sheet(w,'Skill Analysis',[17,29,31,20,18,16]);title(s,1,'Student Skill Associations',6);cols=['Record ID','Skill','Interest Area','Daily Skill Development Hours','Daily Study Hours','Current CGPA'];heads(s,2,[('Identity',1),('Skill and interest',2),('Learning behavior',2),('Academic results',1)],cols)
  for rr,d in enumerate(expanded,4):put(s,rr,d,formats={6:'0.00'})
  base=len(expanded)+6;title(s,base,'Skill Coverage and Performance',6);sh=['Skill','Student Count','Coverage (%)','Mean Skill Development Hours','Mean Study Hours','Mean CGPA'];heads(s,base+1,[('Skill',1),('Coverage',2),('Learning behavior',2),('Academic results',1)],sh)
  summary=[];offset=4;interests=[];total=len(rows)
  for sk,g in itertools.groupby(expanded,key=lambda r:r[1]):
   g=list(g);lo=offset;hi=offset+len(g)-1;offset=hi+1;n=len(g);rr=base+3+len(summary);v=[sk,n,n/total,mean([x[3] for x in g]),mean([x[4] for x in g]),mean([x[5] for x in g])];summary.append(v);put(s,rr,[sk]);
   for c,f,val,fmt in [(2,f'=COUNTA(A{lo}:A{hi})',n,'0'),(3,f'=B{rr}/{total}',n/total,'0.00%'),(4,f'=AVERAGE(D{lo}:D{hi})',v[3],'0.00'),(5,f'=AVERAGE(E{lo}:E{hi})',v[4],'0.00'),(6,f'=AVERAGE(F{lo}:F{hi})',v[5],'0.0000')]:formula(s,rr,c,f,val,cache,fmt)
   for interest,count in sorted(collections.Counter(x[2] for x in g).items()):interests.append((sk,interest,count,lo,hi))
  base2=base+len(summary)+5;title(s,base2,'Skill and Interest Distribution (observed pairs)',3);heads(s,base2+1,[('Association',2),('Coverage',1)],['Skill','Interest Area','Student Count'])
  for i,(sk,interest,count,lo,hi) in enumerate(interests):
   rr=base2+3+i;put(s,rr,[sk,interest]);formula(s,rr,3,f'=COUNTIF(C{lo}:C{hi},B{rr})',count,cache,'0')
  if diag:
   flat(diag/'normalized_gold.xlsx', ['Record ID','Normalized Skill List','Interest Area','Daily Skill Development Hours','Daily Study Hours','Current CGPA'],[[r[0],'; '.join(r[1]),*r[2:]] for r in clean]);flat(diag/'expanded_gold.xlsx',cols,expanded);flat(diag/'summary_gold.xlsx',sh,summary);flat(diag/'interest_gold.xlsx',['Skill','Interest Area','Student Count'],[list(x[:3]) for x in interests])
  stats={'detail_rows':len(expanded),'detail_columns':6,'summary_rows':len(summary),'interest_rows':len(interests),'unique_students':total,'summary':summary}
 else:
  clean=[[r[0],r[1],int(r[2]),num(r[3]),num(r[4]),num(r[5]),num(r[6]),r[7],num(r[8])] for r in rows];summaryall={}
  for gender in ['Female','Male']:
   group=sorted([r for r in clean if r[1]==gender],key=lambda r:(r[2],r[0]));s=sheet(w,gender,[17,15,15,15,15,15,18,17,17]);title(s,1,f'{gender} - Student Academic Profile',9);cols=['Admission Year','Record ID','Gender','Current Semester','Previous SGPA','Current CGPA','Completed Credits','Learning Mode','Daily Study Hours'];heads(s,2,[('Admission',1),('Student information',3),('Academic results',3),('Learning behavior',2)],cols)
   for rr,d in enumerate(group,4):put(s,rr,[d[2],d[0],d[1],*d[3:]],formats={5:'0.00',6:'0.00'})
   base=len(group)+6;title(s,base,'Admission Cohort Summary',8);heads(s,base+1,[('Cohort',1),('Students',1),('Academic results',3),('Learning mode',2),('Coverage',1)],['Admission Year','Student Count','Mean Previous SGPA','Mean Current CGPA','Mean Completed Credits','Online Count','Offline Count','Cohort Share (%)'])
   offset=4;summary=[]
   for year,g in itertools.groupby(group,key=lambda r:r[2]):
    g=list(g);lo=offset;hi=offset+len(g)-1;offset=hi+1;merge_group(s,lo,hi);n=len(g);rr=base+3+len(summary);v=[year,n,mean([x[4] for x in g]),mean([x[5] for x in g]),mean([x[6] for x in g]),sum(x[7]=='Online' for x in g),sum(x[7]=='Offline' for x in g),n/len(group)];summary.append(v);put(s,rr,[year]);
    for c,f,val,fmt in [(2,f'=COUNTA(B{lo}:B{hi})',n,'0'),(3,f'=AVERAGE(E{lo}:E{hi})',v[2],'0.0000'),(4,f'=AVERAGE(F{lo}:F{hi})',v[3],'0.0000'),(5,f'=AVERAGE(G{lo}:G{hi})',v[4],'0.00'),(6,f'=COUNTIF(H{lo}:H{hi},"Online")',v[5],'0'),(7,f'=COUNTIF(H{lo}:H{hi},"Offline")',v[6],'0'),(8,f'=B{rr}/COUNTA(B4:B{3+len(group)})',v[7],'0.00%')]:formula(s,rr,c,f,val,cache,fmt)
   summaryall[gender]=summary
  if diag:
   p=book()
   for gender in ['Female','Male']:
    s1=sheet(p,gender,[17]*9);s1.append(C_COL)
    for r in clean:
     if r[1]==gender:s1.append(r)
   save(p,diag/'partition_gold.xlsx');flat(diag/'normalized_gold.xlsx',C_COL,clean)
   flat(diag/'summary_gold.xlsx',['Gender','Admission Year','Student Count','Mean Previous SGPA','Mean Current CGPA','Mean Completed Credits','Online Count','Offline Count','Cohort Share (%)'],[[g,*r] for g,vals in summaryall.items() for r in vals])
  stats={'detail_rows':len(clean),'detail_columns':9,'female':sum(r[1]=='Female' for r in clean),'male':sum(r[1]=='Male' for r in clean),'summary_rows':sum(map(len,summaryall.values())),'summary':summaryall}
 for s in w:s.sheet_properties.pageSetUpPr.fitToPage=True
 save(w,out,cache);stats['formula_count']=sum(map(len,cache.values()));return stats

if __name__=='__main__' and len(sys.argv)>1 and sys.argv[1] in 'ABC':
 k=sys.argv[1];build(k,Path(sys.argv[2]),Path(sys.argv[3]));sys.exit()
