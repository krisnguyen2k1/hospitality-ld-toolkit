import random
from xlstyle import *
from openpyxl.chart import LineChart
from openpyxl.worksheet.pagebreak import Break
import os
OUT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))+'/2-kirkpatrick-l3/Behaviour_Change_Tracker.xlsx'
random.seed(11)
BH=['Listens fully before replying','Apologises and names the problem','Offers a solution or gets help fast','Says what happens next and when','Checks back with the guest','Records the case before the shift ends']
N0,NR=6,40; N1=N0+NR-1
# ---------- Read me
ws=sheet('Read Me','Behaviour Change Tracker (Kirkpatrick Level 3)','Did people do the job differently after training, and did it last?',[5,30,88],land=False)
def para(r,t,h=32):
    ws.cell(r,2,t).font=F(); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=3); ws.cell(r,2).alignment=Alignment(wrap_text=True,vertical='center'); ws.row_dimensions[r].height=h
para(4,'Use this workbook with the Observation Kit (Word). Supervisors fill in the paper form; L&D types the ratings here.')
para(5,'The example is "Make it right", a service recovery programme at Azure Cove Resort, a fictional property. Every rating, result and amount is dummy data. The TNA in Part 1 planned this programme before opening. In this story it moved to week 5 after opening, so the first four weeks of operation are the "before" period and both periods can be compared fairly.',62)
sec(ws,7,'How to use it'); head(ws,8,['#','Sheet','What you do'],h=22)
for i,(a,b) in enumerate([('Settings','Name the programme and its six behaviours. Agree the targets with the HOD before training starts.'),
('Observations','Enter ratings from the forms: before training, day 30 and day 60. Use codes, never names.'),
('Business Result','Enter the weekly KPI. Choose one that the behaviour should move.'),
('Barriers','Log why a behaviour is not being used. Most causes are not solved by more training.'),
('Results','Read the change by behaviour, by department and against the comparison group.'),
('GM Report','One page to present, with a suggested decision.')],1):
    r=8+i; put(ws,r,1,i,al='center'); put(ws,r,2,a); ws.cell(r,2).hyperlink=f"#'{a}'!A1"; ws.cell(r,2).font=F(bold=True,color=TEAL,underline='single'); put(ws,r,3,b); ws.row_dimensions[r].height=30
sec(ws,16,'Colour guide'); put(ws,17,2,'Blue text on pale yellow',inp=True); put(ws,17,3,'You type here. All example values can be overwritten.'); put(ws,18,2,'Black or green text'); put(ws,18,3,'Formula or fixed text. Do not overwrite.')
sec(ws,20,'What this can and cannot prove')
for i,t in enumerate(['It shows whether behaviour changed and lasted. It does not prove that training alone caused the change. A new supervisor, a quieter season or a new process may also help.',
'A comparison group makes the case stronger. Observe a few people who will be trained later, using the same form on the same days.',
'Small groups move a lot. With 10 people, one person is 10 points. Report the number of people beside every percentage.',
'Use the results to coach and to improve the programme, not for discipline. If people fear the form, the ratings stop being honest.',
'Created by Kris Nguyen. Written from scratch; it contains no employer material. The four-level model was created by Donald Kirkpatrick.'],21): para(i,t)
# ---------- Settings
ws=sheet('Settings','Settings','Agree these with the Head of Department before the training starts.',[46,20,60],land=False)
head(ws,4,['Item','Value','Note'],h=22); S={}
for i,(k,a,v,f,n) in enumerate([('prog','Programme','Make it right: service recovery',None,'Shown on the GM Report'),
('prop','Property','Azure Cove Resort (fictional)',None,'Shown on the GM Report'),
('tgt','Target: ratings at standard on day 60',0.8,'0%','At standard means a rating of 3 or 4'),
('min','Smallest change worth having (points)',0.2,'0%','Below this, stop and redesign. Uses the change beyond the comparison group if there is one'),
('slip','Slipping alert: drop from day 30 to day 60 (points)',0.1,'0%','A drop this large means the habit is fading'),
('cost','Programme cost (VND)',73550000,'#,##0','Dummy figure. Same as the TNA example in Part 1'),
('esc','Average cost of a problem not solved at first contact (VND)',450000,'#,##0','Dummy figure: refunds, free items and staff time. Ask Finance'),
('share','Share of the improvement credited to training',0.5,'0%','A cautious guess. Agree it with the HOD, because other changes also help'),
('kpi','KPI target: problems solved at first contact',0.8,'0%','From the HOD Findings in Part 1')],5):
    put(ws,i,1,a); put(ws,i,2,v,inp=True,fmt=f,al='right' if f else 'left'); put(ws,i,3,n); S[k]=f'Settings!$B${i}'; ws.row_dimensions[i].height=32
sec(ws,16,'The six behaviours'); head(ws,17,['Behaviour','Short label','What the observer sees'],h=22)
for i,(b,sh,o) in enumerate(zip(BH,['Listens','Apologises','Solves','Explains','Checks back','Records'],
['Lets the guest finish. Eye contact. No excuses.','Says sorry once, sincerely, and repeats the problem in own words.','Acts within the authority limit, or brings a supervisor within two minutes.','Tells the guest who will act and by what time.','Returns or calls to confirm the guest is happy.','Writes the case in the log with time, action and result.']),18):
    put(ws,i,1,b,inp=True); put(ws,i,2,sh,inp=True); put(ws,i,3,o,inp=True); ws.row_dimensions[i].height=30
sec(ws,25,'Rating scale'); head(ws,26,['Rating','Meaning','How to decide'],h=22)
for i,x in enumerate([('1','Not done','The chance was there and the behaviour did not happen'),('2','With help','Done only after a reminder, or only in part'),('3','At standard','Done alone and in full'),('4','Role model','Done so well that others could learn by watching'),('N','Not seen','No chance to see it. Not counted in the results')],27):
    for j,v in enumerate(x,1): put(ws,i,j,v,al='center' if j==1 else None)
# ---------- Observations
ws=sheet('Observations','Observation Ratings','Rate 1 to 4, or N if not seen. A person counts only if all three rounds are done, so the same people are compared each time.',[9,20,16]+[7.5]*18+[11,9,9,9])
for c,t in [(4,'Before training'),(10,'Day 30'),(16,'Day 60')]:
    head(ws,4,[t]+[None]*5,c=c,h=20); ws.merge_cells(start_row=4,start_column=c,end_row=4,end_column=c+5)
head(ws,5,['Code','Department','Group']+[None]*18+['Counted?','Average before','Average day 30','Average day 60'],h=66)
for b in range(3):
    for j in range(6):
        x=ws.cell(5,4+b*6+j,f'=Settings!$B${18+j}'); x.alignment=Alignment(textRotation=90,horizontal='center',vertical='center')
depts=['Front Office']*8+['Food and Beverage']*10+['Housekeeping']*6
comp=['Front Office']*3+['Food and Beverage']*3+['Housekeeping']*2
base=[2.55,2.3,2.05,1.95,1.7,1.85]; d30=[3.15,3.0,2.85,2.75,2.75,2.45]; d60=[3.35,3.2,3.0,2.8,2.3,2.55]
adj={'Front Office':.15,'Food and Beverage':0,'Housekeeping':-.2}
def rate(m): return max(1,min(4,round(random.gauss(m,.5))))
for i in range(NR):
    r=N0+i; row=None
    if i<32:
        tr=i<24; d=(depts+comp)[i]; sk=random.gauss(0,.12)
        A=[rate(m+adj[d]+sk) for m in base]
        B=[rate((m if tr else base[j]+.2)+adj[d]+sk) for j,m in enumerate(d30)]
        C=[rate((m if tr else base[j]+.25)+adj[d]+sk) for j,m in enumerate(d60)]
        row=A+B+C
        if i in(5,13,20): row[4]='N'
        if i==9: row[16]='N'
        if i==22: row[12:]=[None]*6
        put(ws,r,1,f'P{i+1:02d}',inp=True,al='center'); put(ws,r,2,d,inp=True); put(ws,r,3,'Trained' if tr else 'Comparison',inp=True)
    else:
        for c in(1,2,3): put(ws,r,c,None,inp=True)
    for j in range(18):
        put(ws,r,4+j,row[j] if row else None,inp=True,al='center')
    put(ws,r,22,f'=IF(A{r}="","",IF(AND(COUNT(D{r}:I{r})>0,COUNT(J{r}:O{r})>0,COUNT(P{r}:U{r})>0),"Yes","No"))',al='center')
    for q,(a,b) in enumerate(['DI','JO','PU']): put(ws,r,23+q,f'=IF(COUNT({a}{r}:{b}{r})=0,"",AVERAGE({a}{r}:{b}{r}))',fmt='0.0',al='center')
dv(ws,f'C{N0}:C{N1}','"Trained,Comparison"'); dv(ws,f'D{N0}:U{N1}','"1,2,3,4,N"')
rng=f'D{N0}:U{N1}'
for v,c in [(1,'F3C1AF'),(2,'FBE6C6'),(3,'D5E9DC'),(4,'A9D3BC')]: ws.conditional_formatting.add(rng,CellIsRule(operator='equal',formula=[str(v)],fill=fill(c)))
ws.conditional_formatting.add(f'V{N0}:V{N1}',CellIsRule(operator='equal',formula=['"No"'],fill=fill('F6C7B6')))
ws.freeze_panes='D6'; ws.print_title_rows='4:5'
O=lambda c:f'Observations!${c}${N0}:${c}${N1}'
# ---------- Business result
ws=sheet('Business Result','Business Result (Kirkpatrick Level 4)','One KPI, counted the same way every week. Leave training weeks out of both periods.',[9,17,18,24,16],land=False)
head(ws,4,['Week','Period','Guest problems logged','Solved at first contact','Rate'],h=34)
K=[('Before',31,12),('Before',28,12),('Before',34,13),('Before',30,12),('Training',33,15),('Training',29,16),('After',32,19),('After',35,22),('After',30,20),('After',36,25),('After',33,23),('After',31,22),('After',34,25),('After',32,23)]
K0,K1=5,5+19
for i in range(20):
    r=K0+i; k=K[i] if i<len(K) else (None,)*3
    put(ws,r,1,i+1,al='center')
    for j,v in enumerate(k): put(ws,r,2+j,v,inp=True,al='center')
    put(ws,r,5,f'=IF(OR(C{r}="",C{r}=0),"",D{r}/C{r})',fmt='0%',al='center')
dv(ws,f'B{K0}:B{K1}','"Before,Training,After"')
q=lambda c:f"'Business Result'!${c}${K0}:${c}${K1}"
b=K1+2; sec(ws,b,'Summary'); G={}
for i,(k,t,f,fm) in enumerate([('kb','Rate before training',f'=IFERROR(SUMIF({q("B")},"Before",{q("D")})/SUMIF({q("B")},"Before",{q("C")}),0)','0%'),
('ka','Rate after training',f'=IFERROR(SUMIF({q("B")},"After",{q("D")})/SUMIF({q("B")},"After",{q("C")}),0)','0%'),
('kc','Change (points)',f'=E{b+2}-E{b+1}','+0%;-0%;0%'),
('mv','Average problems per month after training',f'=IFERROR(AVERAGEIF({q("B")},"After",{q("C")})*52/12,0)','0'),
('sv','Estimated monthly saving credited to training (VND)',f'=MAX(0,E{b+3})*E{b+4}*{S["esc"]}*{S["share"]}','#,##0'),
('pb','Months to recover the programme cost',f'=IF(E{b+5}>0,{S["cost"]}/E{b+5},"Not reached")','0.0')],1):
    r=b+i; put(ws,r,1,t,bold=True); ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4); put(ws,r,5,f,fmt=fm,al='right',bold=True).fill=fill(SAND); G[k]=f"'Business Result'!$E${r}"
ws.cell(b+8,1,'The saving is an estimate built on two assumptions in Settings. Present it as a range, never as a fact.').font=F(italic=True)
# ---------- Barriers
ws=sheet('Barriers','Why a Behaviour Is Not Used','Ask people rated 1 or 2 on day 30: "What gets in the way?" Log the cause, not the person.',[6,14,30,28,46,46,18,14])
head(ws,4,['#','Round','Behaviour','Type of barrier','What people said','Action','Owner (role)','Status'],h=30)
bt=['Did not know how','Forgot or no habit','No time or staff','No tool or process','Supervisor does not ask for it','Not sure it is allowed']
for i,x in enumerate([('Day 30',BH[4],bt[1],'I solve the problem, then the next guest arrives and I forget to go back.','Add "who needs a check-back?" to the shift handover','F&B Supervisor','Done'),
('Day 30',BH[5],bt[3],'The log is on the office computer, far from the restaurant.','Put a paper log at each outlet; enter it once per shift','F&B Manager','Done'),
('Day 30',BH[2],bt[5],'I am not sure how much I can offer without asking.','Print the authority limit on a pocket card','Rooms Manager','Done'),
('Day 60',BH[4],bt[4],'Nobody asks me about it any more.','Supervisors ask one check-back question in each briefing','All supervisors','Open'),
('Day 60',BH[4],bt[2],'In the breakfast rush we have no spare minute.','Host makes the check-back during peak hours','F&B Manager','Open')],5):
    put(ws,i,1,i-4,al='center')
    for j,v in enumerate(x): put(ws,i,2+j,v,inp=True)
    ws.row_dimensions[i].height=34
for i in range(10,20):
    put(ws,i,1,i-4,al='center')
    for j in range(2,9): put(ws,i,j,None,inp=True)
dv(ws,'B5:B19','"Day 30,Day 60"'); dv(ws,'C5:C19','=Settings!$A$18:$A$23'); dv(ws,'D5:D19','"'+','.join(bt)+'"'); dv(ws,'H5:H19','"Open,Done"')
ws.freeze_panes='A5'
# ---------- Results
ws=sheet('Results','Results','Share of ratings at standard (3 or 4). Counted people only.',[42,13,13,13,15,15,17],land=False)
def pct(col,grp,dept=None):
    e=f',{O("B")},{dept}' if dept else ''
    f=lambda op:f'COUNTIFS({O("C")},"{grp}",{O("V")},"Yes",{O(col)},"{op}"{e})'
    return f('>=3'),f('>=1')
sec(ws,4,'1. By behaviour (trained group)'); head(ws,5,['Behaviour','Before','Day 30','Day 60','Change, before to day 60','Change, day 30 to day 60','Status'],h=46)
for j in range(6):
    r=6+j; put(ws,r,1,f'=Settings!$A${18+j}',link=True)
    for k in range(3):
        a,b_=pct(L(4+k*6+j),'Trained'); put(ws,r,2+k,f'=IFERROR({a}/{b_},0)',fmt='0%',al='center')
    put(ws,r,5,f'=D{r}-B{r}',fmt='+0%;-0%;0%',al='center'); put(ws,r,6,f'=D{r}-C{r}',fmt='+0%;-0%;0%',al='center')
    put(ws,r,7,f'=IF(ROUND(-F{r},6)>={S["slip"]},"Slipping",IF(ROUND(D{r},6)>={S["tgt"]},"On target","Below target"))',al='center',bold=True); ws.row_dimensions[r].height=22
def total(r,label,grp,dept=None):
    put(ws,r,1,label,bold=True)
    for k in range(3):
        ps=[pct(L(4+k*6+j),grp,dept) for j in range(6)]
        put(ws,r,2+k,f'=IFERROR(({"+".join(p[0] for p in ps)})/({"+".join(p[1] for p in ps)}),0)',fmt='0%',al='center',bold=True)
    put(ws,r,5,f'=D{r}-B{r}',fmt='+0%;-0%;0%',al='center',bold=True)
total(12,'All behaviours','Trained'); put(ws,12,6,'=D12-C12',fmt='+0%;-0%;0%',al='center',bold=True); put(ws,12,7,None)
for c in range(1,8): ws.cell(12,c).fill=fill(SAND)
for t,c in [('On target','CFE6D8'),('Below target','FBE6C6'),('Slipping','F6C7B6')]: ws.conditional_formatting.add('G6:G11',CellIsRule(operator='equal',formula=[f'"{t}"'],fill=fill(c)))
sec(ws,14,'2. Trained group and comparison group'); head(ws,15,['Group','Before','Day 30','Day 60','Change, before to day 60','People counted'],h=34)
for r,l,g in [(16,'Trained','Trained'),(17,'Comparison (not yet trained)','Comparison')]:
    total(r,l,g); put(ws,r,6,f'=COUNTIFS({O("C")},"{g}",{O("V")},"Yes")',al='center')
put(ws,18,1,'Change beyond the comparison group',bold=True)
for c in (2,3,4,6): put(ws,18,c,None)
put(ws,18,5,'=IF(F17=0,"No group",E16-E17)',fmt='+0%;-0%;0%',al='center',bold=True)
for c in range(1,7): ws.cell(18,c).fill=fill(SAND)
sec(ws,20,'3. By department (trained group)'); head(ws,21,['Department','Before','Day 30','Day 60','Change, before to day 60','People counted'],h=34)
for i,d in enumerate(['Front Office','Food and Beverage','Housekeeping',None,None],22):
    total(i,None,'Trained',f'$A{i}'); put(ws,i,1,d,inp=True)
    for c in 'BCD': ws[f'{c}{i}']=f'=IF($A{i}="","",{ws[f"{c}{i}"].value[1:]})'
    ws[f'E{i}']=f'=IF($A{i}="","",D{i}-B{i})'; put(ws,i,6,f'=IF($A{i}="","",COUNTIFS({O("C")},"Trained",{O("V")},"Yes",{O("B")},$A{i}))',al='center')
ch=BarChart(); ch.type='bar'; ch.title='Ratings at standard, by behaviour'; ch.height=11; ch.width=24; ch.roundedCorners=False
ch.add_data(Reference(ws,min_col=2,max_col=4,min_row=5,max_row=11),titles_from_data=True); ch.set_categories(Reference(ws,min_col=1,min_row=6,max_row=11))
for s,c in zip(ch.series,['CFC6B4','7FB0AA',TEAL]): s.graphicalProperties.solidFill=c
ch.x_axis.scaling.orientation='maxMin'; ch.gapWidth=50; ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False; ch.y_axis.scaling.min=0; ch.y_axis.scaling.max=1; ch.y_axis.numFmt='0%'; ch.y_axis.majorUnit=.2
ws.add_chart(ch,'A29')
# ---------- GM report
ws=sheet('GM Report','Did the training change what guests experience?','',[44,17,17,17,17],tab='B5532F',land=False)
ws['A2']=f'={S["prog"]}&"  |  "&{S["prop"]}'; ws['A2'].font=F(bold=True)
sec(ws,4,'Answer in one line'); 
ws['A5']=(f'="Behaviour at standard moved from "&TEXT(Results!B12,"0%")&" to "&TEXT(Results!D12,"0%")&" in 60 days ("&Results!F16&" people)."&IF(OR({G["kb"]}=0,{G["ka"]}=0)," Business result not measured yet."," Problems solved at first contact moved from "&TEXT({G["kb"]},"0%")&" to "&TEXT({G["ka"]},"0%")&".")')
sec(ws,7,'Suggested decision')
ws['A8']=(f'=IF(IF(ISNUMBER(Results!E18),Results!E18,Results!E12)<{S["min"]},"Stop and redesign. The change is too small to justify more sessions.",IF(COUNTIF(Results!G6:G11,"On target")=6,"Extend to the next group. All behaviours are on target.","Continue, but fix the weak behaviours first. "&COUNTIF(Results!G6:G11,"On target")&" of 6 behaviours are on target; "&COUNTIF(Results!G6:G11,"Slipping")&" slipping and "&COUNTIF(Results!G6:G11,"Below target")&" below target."))')
for r,h in ((5,48),(8,48)):
    ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=5); x=ws.cell(r,1); x.font=F(size=12,bold=(r==8)); x.fill=fill(SAND); x.alignment=Alignment(wrap_text=True,vertical='center',indent=1); ws.row_dimensions[r].height=h
sec(ws,10,'Evidence'); head(ws,11,['Measure','Before','After','Change (points)','Target'],h=22)
E_=[('Behaviour at standard (day 60)','=Results!B12','=Results!D12','='+S['tgt']),('Comparison group (not yet trained)','=Results!B17','=Results!D17',None),('Problems solved at first contact','='+G['kb'],'='+G['ka'],'='+S['kpi'])]
for i,(a,b1,c1,t) in enumerate(E_,12):
    put(ws,i,1,a); put(ws,i,2,b1,fmt='0%',al='center',link=True); put(ws,i,3,c1,fmt='0%',al='center',link=True); put(ws,i,4,f'=C{i}-B{i}',fmt='+0%;-0%;0%',al='center',bold=True); put(ws,i,5,t,fmt='0%',al='center',link=True); ws.row_dimensions[i].height=22
sec(ws,16,'By behaviour'); head(ws,17,['Behaviour','Before','Day 30','Day 60','Status'],h=22)
for j in range(6):
    r=18+j; put(ws,r,1,f'=Results!A{6+j}',link=True)
    for c in(2,3,4): put(ws,r,c,f'=Results!{L(c)}{6+j}',fmt='0%',al='center',link=True)
    put(ws,r,5,f'=Results!G{6+j}',al='center',bold=True); ws.row_dimensions[r].height=20
for t,c in [('On target','CFE6D8'),('Below target','FBE6C6'),('Slipping','F6C7B6')]: ws.conditional_formatting.add('E18:E23',CellIsRule(operator='equal',formula=[f'"{t}"'],fill=fill(c)))
sec(ws,25,'Value (estimate)')
for i,(a,f,fm) in enumerate([('Programme cost (VND)',S['cost'],'#,##0'),('Estimated monthly saving credited to training (VND)',G['sv'],'#,##0'),('Months to recover the cost',G['pb'],'0.0')],26):
    put(ws,i,1,a); put(ws,i,2,'='+f,fmt=fm,al='right',link=True); ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=3); ws.row_dimensions[i].height=28
sec(ws,30,'What we need from leaders')
for i,t in enumerate(['Supervisors ask one check-back question in every briefing for the next 30 days.','F&B Manager gives the check-back to the host during peak hours.','Observe again on day 90 before training the next group.'],31):
    put(ws,i,1,t,inp=True); ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=5); ws.row_dimensions[i].height=20
ws['A35']='Limits: small group, ratings by supervisors, and other changes happened in the same period. The result shows a link, not proof that training alone caused it.'
ws.merge_cells('A35:E35'); ws['A35'].font=F(italic=True,color='5B6568'); ws['A35'].alignment=Alignment(wrap_text=True); ws.row_dimensions[35].height=30
wb.move_sheet('GM Report',-(len(wb.sheetnames)-2))
wb.properties.creator='Kris Nguyen'; wb.properties.title='Behaviour Change Tracker'; wb.save(OUT)
