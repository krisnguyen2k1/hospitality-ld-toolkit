"""Builds the dummy dashboard data from the Part 1 plan (roles, gaps, programmes)."""
import re,random,csv,sys
random.seed(7)
src=open(sys.argv[1]).read()
ns={}; exec(src[src.index('skills=['):src.index('nR=len')],ns); roles=ns['roles']
exec(src[src.index('needs=['):src.index('nN=len')],ns); needs=ns['needs']
exec(src[src.index('pg=['):src.index('B0,B1=5')],ns); pg=ns['pg']
D=['Front Office','Housekeeping','Food and Beverage','Kitchen','Spa','Engineering','Security']
HC={d:sum(r[2] for r in roles if r[0]==d) for d in D}
import math
plan={(d,m):[0.0,0.0] for d in D for m in range(1,13)}; act={k:[0.0,0.0] for k in plan}
eff={'Front Office':.98,'Housekeeping':.80,'Food and Beverage':.94,'Kitchen':.90,'Spa':1.0,'Engineering':.92,'Security':.96}
for name,nid,meth,cov,grp,hrs,fee,mat,st,mo,*_ in pg:
    sk=needs[int(nid[1:])-1][1]
    ppl={d:sum(r[2] for r in roles if r[0]==d and r[3][sk]>r[4][sk]) for d in D}; tot=sum(ppl.values())
    part=math.ceil(round(tot*cov,6)); cost=math.ceil(part/grp)*(fee+600000)+part*mat
    for d in D:
        sh=ppl[d]/tot
        for m in range(st,st+mo):
            plan[d,m][0]+=part*sh*hrs/mo; plan[d,m][1]+=cost*sh/mo
        # service recovery moved to weeks 5-6 after opening (month 6)
        s2,m2=(6,1) if nid=='N05' else (st,mo)
        for m in range(s2,s2+m2):
            w=eff[d]*random.uniform(.92,1.06); act[d,m][0]+=part*sh*hrs/m2*w; act[d,m][1]+=cost*sh/m2*random.uniform(.97,1.08)
ramp=[.25,.5,.78,.95,1,1,.99,1,1]
left={'Front Office':.11,'Housekeeping':.25,'Food and Beverage':.17,'Kitchen':.13,'Spa':.08,'Engineering':.07,'Security':.13}  # early-leaver rate by joining cohort
comp={'Front Office':[.40,.66,.86,.97,.98,.98,.99,.99,.99],'Housekeeping':[.22,.45,.66,.86,.87,.88,.89,.90,.91],'Food and Beverage':[.25,.50,.72,.93,.94,.95,.96,.96,.97],
'Kitchen':[.3,.55,.78,.95,.96,.95,.96,.97,.97],'Spa':[.4,.7,.9,1,1,1,1,1,1],'Engineering':[.5,.75,.93,1,1,1,1,1,1],'Security':[.6,.85,1,1,1,1,1,1,1]}
rows=[]
for d in D:
    prev=0; carry=0.0; gone=[0]*16; cohorts={}
    for m in range(1,10):
        h=max(1,round(HC[d]*ramp[m-1]))
        later=1 if m>=6 and HC[d]>=30 and m%2==0 else 0      # people who leave after their first 90 days
        new=max(0,h-(prev-gone[m]-later)); h=prev-gone[m]-later+new; prev=h
        x=new*left[d]*(1.1 if m<=3 else .75)+carry; lv=min(new,int(x+.5)); carry=x-lv
        gone[m+1]+=lv-lv//2; gone[m+2]+=lv//2; cohorts[m]=(h,new,lv)
    for m in range(1,13):
        ph,pc=plan[d,m]
        if m>9: rows.append([m,d,'','%.0f'%ph,'','%.0f'%round(pc,-3),'','','','','']); continue
        h,new,lv=cohorts[m]
        ah,ac=act[d,m]
        if m>=5: ah+=new*8; ac+=new*90000            # induction for replacements, not in the plan
        topics=2 if d in('Food and Beverage','Kitchen') else 1
        req=h*topics; done=round(req*comp[d][m-1])
        rows.append([m,d,h,'%.0f'%ph,'%.0f'%ah,'%.0f'%round(pc,-3),'%.0f'%round(ac,-3),req,done,new,lv if m<=6 else ''])
rows.sort(key=lambda r:(r[0],D.index(r[1])))
with open(sys.argv[2],'w',newline='') as f:
    w=csv.writer(f,lineterminator='\n'); w.writerow('month,department,headcount,plan_hours,actual_hours,plan_cost_vnd,actual_cost_vnd,mandatory_required,mandatory_done,new_hires,left_within_90_days'.split(',')); w.writerows(rows)
