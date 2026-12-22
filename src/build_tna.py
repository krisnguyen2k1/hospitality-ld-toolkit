from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule,ColorScaleRule,FormulaRule
from openpyxl.chart import BarChart,Reference
import os
OUT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))+'/1-tna/Pre-opening_TNA_Toolkit.xlsx'
INK,TEAL,SAND,LINE='1F2A2E','1F5C5C','F3EEE4','D5CFC2'
F=lambda **k:Font(name='Arial',size=k.pop('size',10),**k)
fill=lambda c:PatternFill('solid',fgColor=c)
bd=Border(*[Side(style='thin',color=LINE)]*4)
wb=Workbook()
def sheet(name,title,sub,widths,tab=TEAL,land=True):
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False; ws.sheet_properties.tabColor=tab
    for i,w in enumerate(widths,1): ws.column_dimensions[L(i)].width=w
    ws['A1']=title; ws['A1'].font=F(size=16,bold=True,color=TEAL); ws.row_dimensions[1].height=26
    ws['A2']=sub; ws['A2'].font=F(italic=True,color='5B6568')
    ws.page_setup.orientation='landscape' if land else 'portrait'; ws.page_setup.paperSize=9
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.oddFooter.left.text='Fictional resort. All figures are dummy data.'; ws.oddFooter.right.text='&P / &N'
    return ws
def head(ws,r,vals,c=1,h=32):
    for i,v in enumerate(vals):
        x=ws.cell(r,c+i,v); x.font=F(bold=True,color='FFFFFF'); x.fill=fill(TEAL); x.border=bd
        x.alignment=Alignment(wrap_text=True,vertical='center',horizontal='center')
    ws.row_dimensions[r].height=h
def put(ws,r,c,v,inp=False,fmt=None,al=None,bold=False,link=False):
    x=ws.cell(r,c,v); x.border=bd
    x.font=F(bold=bold,color='0000FF' if inp else ('008000' if link else INK))
    if inp: x.fill=fill('FFFBE6')
    if fmt: x.number_format=fmt
    x.alignment=Alignment(wrap_text=True,vertical='center',horizontal=al)
    return x
def sec(ws,r,t):
    ws.cell(r,1,t).font=F(size=12,bold=True,color=TEAL); ws.row_dimensions[r].height=22
def dv(ws,rng,f,msg=None):
    d=DataValidation(type='list',formula1=f,allow_blank=True); d.error='Please choose from the list.'; d.showErrorMessage=True
    ws.add_data_validation(d); d.add(rng)
def dvn(ws,rng,a,b,t='whole'):
    d=DataValidation(type=t,operator='between',formula1=str(a),formula2=str(b),allow_blank=True); d.error=f'Enter a number from {a} to {b}.'; d.showErrorMessage=True
    ws.add_data_validation(d); d.add(rng)
wb.remove(wb.active)
# ---------- data
skills=['Brand and service standards','Service English','Service recovery','Personalised service','Product knowledge','Upselling','Technical skills for the role','Food safety','Health, safety and fire','Coaching and supervision']
roles=[('Front Office','Guest Service Agent',18,[3,4,3,3,4,3,3,0,3,0],[2,2,1,1,1,1,2,0,1,0]),
('Front Office','Concierge and Bell',14,[3,3,3,3,4,2,3,0,3,0],[1,2,1,1,1,1,2,0,1,0]),
('Housekeeping','Room Attendant',48,[3,2,2,3,2,0,3,0,3,0],[1,1,1,1,1,0,2,0,1,0]),
('Housekeeping','Housekeeping Supervisor',8,[4,3,3,3,3,0,4,0,3,3],[2,2,2,2,1,0,3,0,2,1]),
('Food and Beverage','Server',40,[3,3,3,3,4,3,3,3,3,0],[1,1,1,1,1,1,2,1,1,0]),
('Food and Beverage','Bartender',10,[3,3,3,3,4,3,3,3,3,0],[2,1,2,2,1,2,3,2,1,0]),
('Food and Beverage','F&B Supervisor',10,[4,4,4,3,4,4,4,3,3,3],[2,2,2,2,2,2,3,2,2,1]),
('Kitchen','Commis and Chef de Partie',34,[2,1,0,2,3,0,3,4,3,0],[1,1,0,1,1,0,2,2,1,0]),
('Kitchen','Steward',12,[2,1,0,0,0,0,3,3,3,0],[1,0,0,0,0,0,2,1,1,0]),
('Spa','Spa Therapist',12,[3,3,3,4,3,3,4,0,3,0],[2,2,1,2,1,1,3,0,1,0]),
('Engineering','Technician',14,[2,2,2,0,2,0,3,0,4,0],[1,1,1,0,1,0,3,0,2,0]),
('Security','Security Officer',14,[3,2,3,2,3,0,3,0,4,0],[1,1,1,1,1,0,2,0,2,0])]
nR=len(roles)
# ---------- Read me
ws=sheet('Read Me','Pre-opening Training Needs Analysis Toolkit','For Learning and Development teams preparing to open a luxury resort',[5,34,86],land=False)
r=4
for t in ['This workbook takes you from "what do our leaders need?" to a costed 12-month training plan you can present to the General Manager.',
 'The example is Azure Cove Resort, a fictional 5-star property. Every name, score, price and result is dummy data. Replace it with your own.']:
    ws.cell(r,2,t).font=F(); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=3); ws.cell(r,2).alignment=Alignment(wrap_text=True,vertical='center'); ws.row_dimensions[r].height=32; r+=1
r+=1; sec(ws,r,'How to use it'); r+=1; head(ws,r,['#','Sheet','What you do'],h=22)
for i,(a,b) in enumerate([('Settings','Enter headcount, budget limit, costs and scoring rules first. The other sheets read from here.'),
 ('HOD Interview','Print or share the question guide. Hold a 45-minute conversation with each Head of Department.'),
 ('HOD Findings','Log the business problem first, then the cause. Only a knowledge or skill gap is a training need.'),
 ('Skills Matrix','Set the required and current level for each role. The gap table fills itself.'),
 ('Priorities','Score impact and risk. The gap score comes from the matrix. Legal training is always a Must do.'),
 ('Plan and Budget','Turn each priority into a programme. Sessions, hours and cost are calculated.'),
 ('Calendar','Check the monthly training load and what will be finished before opening.'),
 ('GM Summary','One page to present. It updates by itself.')],1):
    r+=1; put(ws,r,1,i,al='center'); put(ws,r,2,a,bold=True); put(ws,r,3,b); ws.row_dimensions[r].height=30
    ws.cell(r,2).hyperlink=f"#'{a}'!A1"; ws.cell(r,2).font=F(bold=True,color=TEAL,underline='single')
r+=2; sec(ws,r,'Colour guide'); r+=1
put(ws,r,2,'Blue text on pale yellow',inp=True); put(ws,r,3,'You type here. All example values can be overwritten.'); r+=1
put(ws,r,2,'Black text'); put(ws,r,3,'Formula or fixed text. Do not overwrite.'); r+=1
put(ws,r,2,'Green text',link=True); put(ws,r,3,'Value pulled from another sheet. Do not overwrite.')
r+=2; sec(ws,r,'Good to know'); 
for t in ['A TNA is only as good as its evidence. Check HOD opinions against observation, trial runs, guest feedback or test results before you score.',
 'Legal training topics, hours and trainer qualifications depend on current law. Confirm them with your HR or safety team. This workbook does not give legal advice.',
 'Do not record named individuals here. Skill levels are averages for a role.',
 'Created by Kris Nguyen. Written from scratch; it contains no employer material.']:
    r+=1; ws.cell(r,2,t).font=F(); ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=3); ws.cell(r,2).alignment=Alignment(wrap_text=True,vertical='center'); ws.row_dimensions[r].height=32
# ---------- Settings
ws=sheet('Settings','Settings','Start here. The other sheets read these values.',[40,20,62],land=False)
sec(ws,4,'Property and budget'); head(ws,5,['Item','Value','Note'],h=22)
S={}
rows=[('name','Property name','Azure Cove Resort (fictional)',None,'Appears on the GM Summary'),
('cap','Training budget limit (VND)',400000000,'#,##0','Dummy figure. Use the limit your Finance team gives you'),
('cont','Contingency',0.08,'0%','Added to the plan total for changes and late joiners'),
('pay','Average monthly pay cost per employee (VND)',11000000,'#,##0','Dummy figure. Used only to estimate the cost of time spent in training'),
('hrs','Working hours per month',208,'0','26 days x 8 hours. Change to match your contracts'),
('ref','Refreshments and room set-up per session (VND)',600000,'#,##0','Dummy figure'),
('open','Opening month number in the plan (1 to 12)',5,'0','Month 5 means four full months of training before opening'),
('peak','Maximum training hours per employee per month',16,'0','Above this the Calendar shows a warning')]
for i,(k,a,v,f,n) in enumerate(rows,6):
    put(ws,i,1,a); put(ws,i,2,v,inp=True,fmt=f,al='right' if f else 'left'); put(ws,i,3,n); S[k]=f"Settings!$B${i}"; ws.row_dimensions[i].height=30
dvn(ws,S['open'].split('!')[1].replace('$',''),1,12)
sec(ws,16,'Skill level scale (0 to 4)'); head(ws,17,['Level','Meaning','How you would know'],h=22)
for i,(a,b,c) in enumerate([(0,'None or not needed','Required: the role does not use it. Current: no knowledge yet'),(1,'Aware','Can explain it but has not done it'),(2,'With help','Does it with a supervisor nearby'),(3,'To standard','Does it alone, to standard, every time'),(4,'Can teach','Does it well under pressure and can coach others')],18):
    put(ws,i,1,a,al='center'); put(ws,i,2,b); put(ws,i,3,c)
sec(ws,24,'Gap score: how an average gap becomes a score of 1 to 5'); head(ws,25,['Average gap is at least (levels)','Gap score','Note'],h=22)
for i,(a,b) in enumerate([(0,1),(0.5,2),(1,3),(1.5,4),(2,5)],26):
    put(ws,i,1,a,inp=True,fmt='0.0',al='center'); put(ws,i,2,b,al='center'); put(ws,i,3,'Keep the values in rising order' if i==26 else None)
sec(ws,32,'Priority bands: impact x gap x risk (1 to 125)'); head(ws,33,['Score is at least','Priority','Meaning'],h=22)
for i,(a,b,c) in enumerate([(0,'Low','Handle through on-the-job coaching'),(30,'Medium','Start before opening if time allows, or soon after'),(60,'High','Complete before opening where possible')],34):
    put(ws,i,1,a,inp=True,al='center'); put(ws,i,2,b); put(ws,i,3,c)
sec(ws,38,'Impact and risk scales (1 to 5)'); head(ws,39,['Score','Impact on the business','Risk if we do nothing'],h=32)
for i,(a,b,c) in enumerate([(1,'Little effect','Inconvenience only'),(3,'Affects one KPI','Repeated guest complaints or rework'),(5,'Affects guest scores, revenue or licence to operate','Injury, legal breach or damage to reputation')],40):
    put(ws,i,1,a,al='center'); put(ws,i,2,b); put(ws,i,3,c); ws.row_dimensions[i].height=42
# ---------- Interview
ws=sheet('HOD Interview','HOD Interview Guide','45 minutes per Head of Department. Ask about the business before you ask about training.',[5,16,54,44,60])
put(ws,4,2,'Department',bold=True); put(ws,4,3,'Food and Beverage (example)',inp=True); put(ws,4,4,'Interviewer and date',bold=True); put(ws,4,5,'L&D Executive, month 1',inp=True)
head(ws,6,['#','Part','Question','Listen for','Notes (example answers)'],h=24)
qs=[('Business','What must your department get right in the first 90 days after opening?','Two or three results, not a list of courses','Breakfast without queues, and guests who come back for dinner in the resort.'),
('Business','Which numbers will you be judged on?','KPI name, target, who reports it','F&B guest score, average check, food safety audit.'),
('Business','What worries you most about opening day?','Risk, and how likely it is','Most servers have never worked in a 5-star outlet.'),
('Performance','What should a guest see your team do that they cannot do today?','Observable behaviour','Describe a dish without reading the menu and suggest a pairing.'),
('Performance','Where did the last trial run or service test go wrong?','Facts, frequency, which shift or role','Complaint in trial dinner two was passed to three people before anyone acted.'),
('Performance','Who already does this well? What do they do differently?','Possible departmental trainers','Two bartenders from a 5-star city hotel. Both explain clearly.'),
('Cause','If their job depended on it, could they do it today?','Yes means it is not a skill problem','Upselling: no. They do not know the products.'),
('Cause','Do they have the tools, time, standards and staffing to do it?','Process or resource causes','The complaint log has no owner. That is a process gap.'),
('Cause','What happens when someone does it well, or does not do it?','Feedback, recognition, consequences','Supervisors correct mistakes but rarely praise.'),
('Training','Which roles need help first, and by when?','Role, number of people, deadline','All 40 servers, before the first full trial run.'),
('Training','When can you release people, and for how long?','Realistic hours by week','Two hours at 14:30, never on trial-run days.'),
('Commitment','What will you and your supervisors do after the training?','A named action, such as observation or a briefing','Supervisors observe two servers per shift for 30 days.')]
for i,q in enumerate(qs,7):
    put(ws,i,1,i-6,al='center'); put(ws,i,2,q[0]); put(ws,i,3,q[1],bold=True); put(ws,i,4,q[2]); put(ws,i,5,q[3],inp=True); ws.row_dimensions[i].height=36
ws.freeze_panes='A7'; ws.print_title_rows='6:6'
# ---------- Findings
ws=sheet('HOD Findings','HOD Findings Log','Not every problem is a training problem. Name the cause before you plan a course.',[5,19,42,26,22,14,14,22,30,44])
head(ws,4,['#','Department','Business problem','KPI affected','Evidence','Result now','Target','Main cause','Is training the answer?','Next step'])
D=['Front Office','Housekeeping','Food and Beverage','Kitchen','Spa','Engineering','Security','All departments']
fd=[('Front Office','Agents cannot answer common questions about the resort','Arrival experience score','Mystery check-in, 20 guests','68%','90%','Knowledge or skill','Product knowledge walk and quiz'),
('Housekeeping','Rooms are clean but guest preferences are missed','Room experience score','Room inspection, 50 rooms','55%','85%','Knowledge or skill','Personalised service practice'),
('Housekeeping','Room turnaround is slower than planned','Minutes per room','Time study, 30 rooms','46 min','35 min','Process or tools','Fix trolley set-up and linen supply first, then review'),
('Food and Beverage','Complaints are passed from person to person','Complaints solved at first contact','Trial dinner log','40%','80%','Knowledge or skill','Service recovery workshop with clear authority limits'),
('Food and Beverage','Servers take orders but do not recommend','Average check','Trial dinner, 120 covers','8%','25%','Knowledge or skill','Upselling practice after product tasting'),
('Kitchen','Temperature records are incomplete','Food safety audit score','Internal audit','72%','95%','Motivation or feedback','Chef checks records daily; short refresher only'),
('Spa','Therapists use different treatment steps','Treatment consistency','Observation, 12 treatments','60%','90%','Knowledge or skill','Protocol practice with a senior therapist'),
('All departments','New supervisors correct mistakes but do not coach','90-day turnover','HOD interviews','Not yet known','Below 15%','Knowledge or skill','Supervisor coaching programme')]
for i,x in enumerate(fd,5):
    put(ws,i,1,i-4,al='center')
    for j,v in enumerate(x[:7]): put(ws,i,2+j,v,inp=True,al='center' if j in(4,5) else None)
    put(ws,i,9,f'=IF(H{i}="","",IF(H{i}="Knowledge or skill","Yes",IF(H{i}="Motivation or feedback","Partly: the manager must act first","No: fix the cause first")))')
    put(ws,i,10,x[7],inp=True); ws.row_dimensions[i].height=44
for i in range(13,21):
    put(ws,i,1,i-4,al='center')
    for j in list(range(2,9))+[10]: put(ws,i,j,None,inp=True)
    put(ws,i,9,f'=IF(H{i}="","",IF(H{i}="Knowledge or skill","Yes",IF(H{i}="Motivation or feedback","Partly: the manager must act first","No: fix the cause first")))')
dv(ws,'B5:B20','"'+','.join(D)+'"'); dv(ws,'H5:H20','"Knowledge or skill,Process or tools,Motivation or feedback,Staffing"')
ws.conditional_formatting.add('I5:I20',FormulaRule(formula=['LEFT(I5,3)="Yes"'],fill=fill('DDEFE3')))
ws.conditional_formatting.add('I5:I20',FormulaRule(formula=['OR(LEFT(I5,2)="No",LEFT(I5,6)="Partly")'],fill=fill('FBE9D9')))
ws.freeze_panes='C5'; ws.print_title_rows='4:4'
# ---------- Skills matrix
ws=sheet('Skills Matrix','Skills Matrix by Role','Levels 0 to 4 (see Settings). Enter tables 1 and 2. Table 3 is calculated.',[20,27,11]+[13]*10)
top=[4,4+nR+4,4+2*(nR+4)]
R1,R2,R3=[t+2 for t in top]
for k,t in enumerate(['1. Required level at opening','2. Current level (average for the role)','3. Gap (required minus current)']):
    sec(ws,top[k],t); head(ws,top[k]+1,['Department','Role','Headcount']+skills,h=44)
    for i,(d,ro,h,req,cur) in enumerate(roles):
        r=top[k]+2+i
        if k==0: put(ws,r,1,d,inp=True); put(ws,r,2,ro,inp=True); put(ws,r,3,h,inp=True,al='center')
        else:
            for c in (1,2,3): put(ws,r,c,f'={L(c)}{R1+i}',al='center' if c==3 else None)
        for j in range(10):
            c=4+j
            if k<2: put(ws,r,c,(req,cur)[k][j],inp=True,al='center')
            else: put(ws,r,c,f'=MAX(0,{L(c)}{R1+i}-{L(c)}{R2+i})',al='center')
    if k<2: dvn(ws,f'D{top[k]+2}:M{top[k]+1+nR}',0,4,'decimal')
e1,e3=R1+nR-1,R3+nR-1
ws.conditional_formatting.add(f'D{R3}:M{e3}',ColorScaleRule(start_type='num',start_value=0,start_color='FFFFFF',mid_type='num',mid_value=1,mid_color='FCE8C8',end_type='num',end_value=3,end_color='E0876A'))
ws.cell(R1+nR,2,'Total headcount').font=F(bold=True); put(ws,R1+nR,3,f'=SUM(C{R1}:C{e1})',al='center',bold=True); HC=f"'Skills Matrix'!$C${R1+nR}"
sm=e3+1
for q,(t,fm,fn) in enumerate([('Average gap (people who need the skill)','=IFERROR(SUMPRODUCT($C${a}:$C${b},{c}{x}:{c}{y})/SUMPRODUCT($C${a}:$C${b},--({c}{a}:{c}{b}>0)),0)','0.0'),('People with a gap','=SUMPRODUCT($C${a}:$C${b},--({c}{x}:{c}{y}>0))','0')]):
    r=sm+q; put(ws,r,1,t,bold=True); ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=3)
    for j in range(10):
        x=put(ws,r,4+j,fm.replace('{a}',str(R1)).replace('{b}',str(e1)).replace('{x}',str(R3)).replace('{y}',str(e3)).replace('{c}',L(4+j)),fmt=fn,al='center',bold=True); x.fill=fill(SAND)
ws.freeze_panes='D4'
from openpyxl.worksheet.pagebreak import Break
ws.row_breaks.append(Break(id=top[2]-1))
SK=f"'Skills Matrix'!$D${top[0]+1}:$M${top[0]+1}"; AG=f"'Skills Matrix'!$D${sm}:$M${sm}"; PG=f"'Skills Matrix'!$D${sm+1}:$M${sm+1}"
# ---------- Priorities
ws=sheet('Priorities','Training Priorities','Score = impact x gap x risk. Legal training is always a Must do, whatever its score.',[7,40,28,30,10,10,10,11,11,10,10,13,9])
head(ws,4,['ID','Training need','Linked skill','Business result it supports','Legal? (Yes/No)','Impact (1-5)','Risk (1-5)','Average gap','Gap score (1-5)','People with a gap','Total score','Priority','Rank'],h=44)
needs=[('Follow safe work, fire and emergency procedures',8,'Zero serious incidents','Yes',5,5),
('Handle food safely and keep records',7,'Food safety audit 95%','Yes',5,5),
('Know the resort, outlets and local area',4,'Arrival experience score 90%','No',4,3),
('Deliver brand and service standards every time',0,'Overall guest score','No',5,4),
('Solve guest problems at first contact',2,'80% solved at first contact','No',5,4),
('Notice and act on guest preferences',3,'Room experience score 85%','No',4,3),
('Use clear service English',1,'Fewer communication complaints','No',4,3),
('Recommend and upsell with confidence',5,'25% of tables accept a suggestion','No',4,2),
('Meet technical standards in each role',6,'Treatment and room consistency 90%','No',4,4),
('Coach and give feedback as a new supervisor',9,'90-day turnover below 15%','No',5,4)]
nN=len(needs); P0,P1=5,5+14
for i in range(P0,P1+1):
    n=needs[i-P0] if i-P0<nN else None
    put(ws,i,1,f'N{i-P0+1:02d}',al='center')
    vals=[n[0],skills[n[1]],n[2],n[3],n[4],n[5]] if n else [None]*6
    for j,v in enumerate(vals): put(ws,i,2+j,v,inp=True,al='center' if j>2 else None)
    put(ws,i,8,f'=IF(C{i}="","",INDEX({AG},MATCH(C{i},{SK},0)))',fmt='0.0',al='center',link=True)
    put(ws,i,9,f'=IF(C{i}="","",LOOKUP(ROUND(H{i},4),Settings!$A$26:$A$30,Settings!$B$26:$B$30))',al='center')
    put(ws,i,10,f'=IF(C{i}="","",INDEX({PG},MATCH(C{i},{SK},0)))',al='center',link=True)
    put(ws,i,11,f'=IF(OR(C{i}="",F{i}="",G{i}=""),"",F{i}*I{i}*G{i})',al='center',bold=True)
    put(ws,i,12,f'=IF(K{i}="","",IF(E{i}="Yes","Must do",LOOKUP(K{i},Settings!$A$34:$A$36,Settings!$B$34:$B$36)))',al='center',bold=True)
    put(ws,i,13,f'=IF(K{i}="","",SUMPRODUCT(--(N${P0}:N${P1}>N{i}))+1)',al='center')
    x=ws.cell(i,14,f'=IF(K{i}="",-1,K{i}+IF(E{i}="Yes",1000,0)-ROW()/1000)'); x.font=F(color='999999')
    ws.row_dimensions[i].height=30
ws['N4']='Sort key'; ws.column_dimensions['N'].hidden=True
dv(ws,f'C{P0}:C{P1}','='+SK); dv(ws,f'E{P0}:E{P1}','"Yes,No"'); dvn(ws,f'F{P0}:G{P1}',1,5)
for t,c in [('Must do','E9C9BD'),('High','FBE0BE'),('Medium','FFF4D1'),('Low','E6EFEA')]:
    ws.conditional_formatting.add(f'L{P0}:L{P1}',CellIsRule(operator='equal',formula=[f'"{t}"'],fill=fill(c)))
ws.freeze_panes='C5'; ws.print_title_rows='4:4'
PR=lambda c:f"Priorities!${c}${P0}:${c}${P1}"
# ---------- Plan
ws=sheet('Plan and Budget','12-Month Plan and Budget (VND)','One row per programme. Prices are dummy figures for the example.',[5,34,9,12,21,11,12,10,10,9,11,14,13,15,10,10,13,30,12])
head(ws,4,['#','Programme','Need ID','Priority','Method','Coverage of people with a gap','Participants','Group size','Sessions','Hours each','Learning hours','External fee per session','Material per person','Cost','Start month (1-12)','Months','Before opening?','How we will measure it','Kirkpatrick level'],h=58)
pg=[('Safety, fire and emergency induction','N01','Classroom and drill',1,25,4,3500000,30000,1,4,'Drill result and incident rate','Level 2-3'),
('Food safety essentials','N02','Classroom and kitchen practice',1,20,4,4000000,40000,2,3,'Test score and weekly audit','Level 2-3'),
('Know our resort: walk, taste and quiz','N03','Site walk',1,20,3,0,60000,3,2,'Quiz score, mystery questions','Level 2'),
('Service standards academy','N04','Workshop and trial run',1,20,8,0,80000,2,3,'Standards audit in trial runs','Level 3'),
('Make it right: service recovery','N05','Role play',0.8,16,4,6000000,50000,3,2,'Problems solved at first contact','Level 3-4'),
('Noticing what guests need','N06','Workshop and floor practice',0.6,16,3,0,40000,4,3,'Observation, room experience score','Level 3'),
('Service English, by role','N07','Small group and app',0.6,15,12,3000000,120000,2,6,'Speaking check before and after','Level 2'),
('Recommend with confidence','N08','Tasting and role play',1,15,3,0,90000,6,2,'Suggestions accepted, average check','Level 3-4'),
('Skills check by departmental trainers','N09','On the job',1,8,4,0,20000,3,3,'Skills checklist signed off','Level 3'),
('First-time supervisor coaching','N10','Workshop and coaching',1,14,16,18000000,250000,4,4,'Observation at 30 and 60 days, turnover','Level 3-4')]
B0,B1=5,5+14
for i in range(B0,B1+1):
    p=pg[i-B0] if i-B0<len(pg) else None
    v=dict(zip('BCEFHJLMOPRS',p)) if p else {}
    put(ws,i,1,i-B0+1,al='center')
    for c,f in [('B',None),('C',None),('E',None),('F','0%'),('H','0'),('J','0'),('L','#,##0;(#,##0);-'),('M','#,##0;(#,##0);-'),('O','0'),('P','0'),('R',None),('S',None)]:
        put(ws,i,ord(c)-64,v.get(c),inp=True,fmt=f,al=None if c in'BER' else ('right' if c in 'LM' else 'center'))
    put(ws,i,4,f'=IF(C{i}="","",INDEX({PR("L")},MATCH(C{i},{PR("A")},0)))',al='center',link=True)
    put(ws,i,7,f'=IF(C{i}="","",ROUNDUP(ROUND(INDEX({PR("J")},MATCH(C{i},{PR("A")},0))*F{i},6),0))',al='center')
    put(ws,i,9,f'=IF(OR(C{i}="",H{i}=""),"",ROUNDUP(G{i}/H{i},0))',al='center')
    put(ws,i,11,f'=IF(OR(C{i}="",J{i}=""),"",G{i}*J{i})',fmt='#,##0',al='center')
    put(ws,i,14,f'=IF(OR(C{i}="",H{i}=""),"",I{i}*(L{i}+{S["ref"]})+G{i}*M{i})',fmt='#,##0;(#,##0);-',al='right',bold=True)
    put(ws,i,17,f'=IF(OR(O{i}="",P{i}=""),"",IF(O{i}+P{i}-1<{S["open"]},"Yes",IF(O{i}<{S["open"]},"Partly","No")))',al='center')
    ws.row_dimensions[i].height=32
dv(ws,f'C{B0}:C{B1}','='+PR('A')); dvn(ws,f'O{B0}:P{B1}',1,12); dvn(ws,f'F{B0}:F{B1}',0,1,'decimal'); dvn(ws,f'H{B0}:H{B1}',1,200)
dv(ws,f'S{B0}:S{B1}','"Level 1,Level 2,Level 2-3,Level 3,Level 3-4,Level 4"')
ws.conditional_formatting.add(f'Q{B0}:Q{B1}',FormulaRule(formula=[f'AND(OR($D{B0}="Must do",$D{B0}="High"),$Q{B0}<>"Yes",$Q{B0}<>"")'],fill=fill('F6C7B6')))
ws.freeze_panes='C5'; ws.print_title_rows='4:4'
b=B1+2; sec(ws,b,'Budget check')
T={}
for q,(k,t,f,fm) in enumerate([('sub','Programme cost',f'=SUM(N{B0}:N{B1})','#,##0'),('con','Contingency',f'=N{b+1}*{S["cont"]}','#,##0'),('tot','Total plan',f'=N{b+1}+N{b+2}','#,##0'),('cap','Budget limit',f'={S["cap"]}','#,##0'),('left','Left in budget (negative means over)',f'=N{b+4}-N{b+3}','#,##0;(#,##0);-'),
 ('hrs','Total learning hours',f'=SUM(K{B0}:K{B1})','#,##0'),('hph','Learning hours per employee',f'=IFERROR(N{b+6}/{HC},0)','0.0'),('cph','Plan cost per employee',f'=IFERROR(N{b+3}/{HC},0)','#,##0'),('time','Pay cost of time in training (not in the budget above)',f'=IFERROR(N{b+6}*{S["pay"]}/{S["hrs"]},0)','#,##0')],1):
    r=b+q; put(ws,r,10,t,bold=True); ws.merge_cells(start_row=r,start_column=10,end_row=r,end_column=13)
    x=put(ws,r,14,f,fmt=fm,al='right',bold=True); x.fill=fill(SAND); T[k]=f"'Plan and Budget'!$N${r}"
ws.conditional_formatting.add(f'N{b+5}',CellIsRule(operator='lessThan',formula=['0'],fill=fill('F6C7B6')))
ws.cell(b+1,2,'Red cells in "Before opening?" are Must do or High priorities that will not be finished before opening. Move them earlier, or agree the risk with the GM.').font=F(italic=True)
ws.merge_cells(start_row=b+1,start_column=2,end_row=b+3,end_column=8); ws.cell(b+1,2).alignment=Alignment(wrap_text=True,vertical='top')
# ---------- Calendar
ws=sheet('Calendar','Training Calendar and Load','Learning hours by month, spread evenly over each programme.',[36,12]+[9]*12)
head(ws,4,['Programme','Priority']+[None]*12,h=34)
for m in range(1,13):
    x=ws.cell(4,2+m,f'=IF({m}={S["open"]},"Opens","")&IF({m}={S["open"]},CHAR(10),"")&"Month {m}"')
for i in range(B0,B1+1):
    put(ws,i,1,f"=IF('Plan and Budget'!B{i}=\"\",\"\",'Plan and Budget'!B{i})",link=True); put(ws,i,2,f"='Plan and Budget'!D{i}",link=True,al='center')
    for m in range(1,13):
        q="'Plan and Budget'!"
        put(ws,i,2+m,f'=IF(OR({q}$O{i}="",{q}$P{i}="",{q}$K{i}=""),"",IF(AND({m}>={q}$O{i},{m}<{q}$O{i}+{q}$P{i}),{q}$K{i}/{q}$P{i},""))',fmt='#,##0',al='center')
    ws.row_dimensions[i].height=22
t=B1+1
for q,(a,f,fm) in enumerate([('Total hours','=SUM({c}%d:{c}%d)'%(B0,B1),'#,##0'),('Hours per employee','=IFERROR({c}%d/%s,0)'%(t,HC),'0.0'),('Load check','=IF({c}%d>%s,"Too high","OK")'%(t+1,S['peak']),None)]):
    put(ws,t+q,1,a,bold=True).fill=fill(SAND); put(ws,t+q,2,None).fill=fill(SAND)
    for m in range(3,15): put(ws,t+q,m,f.replace('{c}',L(m)),fmt=fm,al='center',bold=True).fill=fill(SAND)
ws.conditional_formatting.add(f'C{B0}:N{B1}',FormulaRule(formula=[f'ISNUMBER(C{B0})'],fill=fill('BFD9D4')))
ws.conditional_formatting.add(f'C{t+2}:N{t+2}',CellIsRule(operator='equal',formula=['"Too high"'],fill=fill('F6C7B6')))
ws.conditional_formatting.add('C4:N4',FormulaRule(formula=[f'COLUMN(C4)-2={S["open"]}'],fill=fill('B5532F')))
ws.freeze_panes='C5'
ws.cell(t+4,1,'Employee averages hide peaks. Check the busiest department with its HOD before you publish dates.').font=F(italic=True)
# ---------- GM Summary
ws=sheet('GM Summary','Training Plan: Summary for the General Manager','Updates by itself from the other sheets.',[8,42,14,14,32,20],tab='B5532F',land=False)
ws['A3']=f'={S["name"]}'; ws['A3'].font=F(bold=True,size=12)
lab=[('Total plan (VND)',T['tot'],'#,##0'),('Budget limit (VND)',T['cap'],'#,##0'),('Hours per employee',T['hph'],'0.0'),('Cost per employee (VND)',T['cph'],'#,##0')]
sec(ws,5,'The plan in numbers')
for i,(a,f,fm) in enumerate(lab,6):
    put(ws,i,1,a); ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=2); put(ws,i,3,'='+f,fmt=fm,al='right',bold=True); ws.merge_cells(start_row=i,start_column=3,end_row=i,end_column=4)
put(ws,6,5,'Budget status'); put(ws,6,6,f'=IF({T["left"]}<0,"Over budget","Within budget")',bold=True,al='center')
put(ws,7,5,'Must do and High programmes ready by opening'); q="'Plan and Budget'!"
rg=lambda c:f"{q}${c}${B0}:${c}${B1}"
put(ws,7,6,f'=COUNTIFS({rg("D")},"Must do",{rg("Q")},"Yes")+COUNTIFS({rg("D")},"High",{rg("Q")},"Yes")&" of "&COUNTIF({rg("D")},"Must do")+COUNTIF({rg("D")},"High")',bold=True,al='center')
put(ws,8,5,'Months above the training load limit'); put(ws,8,6,f'=COUNTIF(Calendar!$C${t+2}:$N${t+2},"Too high")',bold=True,al='center')
put(ws,9,5,'Problems where training is not the full answer'); put(ws,9,6,"=COUNTIF('HOD Findings'!$I$5:$I$20,\"No*\")+COUNTIF('HOD Findings'!$I$5:$I$20,\"Partly*\")",bold=True,al='center')
for i in range(6,10): ws.row_dimensions[i].height=30
sec(ws,11,'Top 6 priorities'); head(ws,12,['Rank','Training need','Priority','People','Business result it supports','Programme cost (VND)'])
for k in range(1,7):
    i=12+k; m=f'MATCH(A{i},{PR("M")},0)'
    put(ws,i,1,k,al='center')
    for c,s,al in [(2,'B',None),(3,'L','center'),(4,'J','center'),(5,'D',None)]: put(ws,i,c,f'=IFERROR(INDEX({PR(s)},{m}),"")',al=al,link=True)
    put(ws,i,6,f'=IFERROR(SUMIF({rg("C")},INDEX({PR("A")},{m}),{rg("N")}),"")',fmt='#,##0',al='right',link=True); ws.row_dimensions[i].height=30
sec(ws,20,'Decisions needed from the GM'); 
for i,x in enumerate(['Approve the total plan and contingency.','Agree protected training hours with every HOD before opening.','Accept that supervisor coaching finishes after opening, because it includes observation on the job.','Ask HODs to own the problems that training cannot fix (see HOD Findings).'],21):
    put(ws,i,1,i-20,al='center'); put(ws,i,2,x,inp=True); ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=6)
    ws.row_dimensions[i].height=20
ch=BarChart(); ch.type='col'; ch.title='Training hours per employee, by month'; ch.height=7.5; ch.width=23; ch.legend=None; ch.roundedCorners=False
cs=wb['Calendar']; ch.add_data(Reference(cs,min_col=3,max_col=14,min_row=t+1),from_rows=True,titles_from_data=False); ch.set_categories(Reference(cs,min_col=3,max_col=14,min_row=4))
ch.series[0].graphicalProperties.solidFill=TEAL; ch.gapWidth=60; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False; ch.y_axis.numFmt='0'; ch.y_axis.majorGridlines.spPr=None
ws.add_chart(ch,'A26')
wb.move_sheet('GM Summary',-(len(wb.sheetnames)-2))
wb.properties.creator='Kris Nguyen'; wb.properties.title='Pre-opening TNA Toolkit'
wb.save(OUT)
