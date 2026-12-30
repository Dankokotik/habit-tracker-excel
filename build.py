"""Builds the habit tracker as .xlsx files.

python build.py          -> both files
DEMO=1 python build.py   -> demo.xlsx with made-up data (for screenshots)
"""
import calendar, datetime, os, random
import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell as rc, xl_col_to_name as cn
DEMO=bool(os.environ.get('DEMO'))

def build(path,native):
    wb=xlsxwriter.Workbook(path)
    BG,PN,PN2,GR,DG,WH,MU,LN,IN='#11161C','#12404F','#182028','#76E02E','#24551A','#F2F6F8','#9FB2BC','#4A626E','#1D3640'
    cache={}
    def f(**k):
        d=dict(font_name='Arial',font_size=10,font_color=WH,bg_color=BG,valign='vcenter',align='center');d.update(k)
        key=str(sorted(d.items()))
        if key not in cache: cache[key]=wb.add_format(d)
        return cache[key]
    base=f(); box=dict(border=1,border_color=LN)
    hd=f(bg_color=PN,bold=True,**box); cell=f(bg_color=PN2,**box); inp=f(bg_color=IN,**box)
    lab=f(font_color=MU,font_size=9,bg_color=PN2,top=1,left=1,right=1,border_color=LN)
    def val(nf='0',**k): return f(bold=True,font_size=16,bg_color=PN2,bottom=1,left=1,right=1,border_color=LN,num_format=nf,**k)
    M=['January','February','March','April','May','June','July','August','September','October','November','December']
    WD=['Mo','Tu','We','Th','Fr','Sa','Su']
    H=[('Wake up at 06:30 ⏰',7),('Workout 💪',4),('Reading 📖',7),('Plan the day 📅',7),('Study 🧠',5),('Project work 🎯',5),('No socials before noon 📵',7),('Drink 2 L of water 💧',7),('Journaling ✏️',7),('In bed by 23:00 🌙',7)]
    N=50; T='TRUE' if native else '"✓"'
    S="'Start'!"; YR=S+'$C$6'; SL=S+'$C$7'
    st=wb.add_worksheet('Start'); da=wb.add_worksheet('Dashboard'); wk=wb.add_worksheet('Week'); gf=wb.add_worksheet('Charts')
    ms=[wb.add_worksheet(m) for m in M]; ex=wb.add_worksheet('Example'); dt=wb.add_worksheet('Data')
    for w,c in ((st,'#FFFFFF'),(da,GR),(wk,GR),(gf,GR),(ex,'#F2B233')): w.set_tab_color(c)
    for w in ms: w.set_tab_color(PN)
    def prep(w,z=80):
        w.hide_gridlines(2); w.set_column(0,16383,9,base); w.set_zoom(z); w.set_landscape(); w.set_paper(9); w.fit_to_pages(1,1)
    if DEMO: # LibreOffice paints links blue, and screenshots don't need them
        for w in wb.worksheets(): w.write_url=lambda r,c,u=None,fm=None,t=None,_w=w: _w.write(r,c,t if t is not None else fm,fm if t is not None else u) if not isinstance(r,str) else None
    def tick(w,r,c,v,fm):
        if native: w.insert_checkbox(r,c,v,fm)
        else:
            w.write(r,c,'✓' if v else None,fm) if v else w.write_blank(r,c,None,fm)
    def bar(w,rg): w.conditional_format(rg,{'type':'data_bar','data_bar_2010':True,'bar_solid':True,'bar_only':True,'bar_color':GR,'bar_border_color':GR,'min_type':'num','max_type':'num','min_value':0,'max_value':1})
    def style(ch,title,w,h,leg=False,pct=True,mx=None):
        ch.set_title({'name':title,'overlay':False,'name_font':{'name':'Arial','size':12,'color':WH}})
        ch.set_chartarea({'fill':{'color':PN2},'border':{'color':LN}}); ch.set_plotarea({'fill':{'none':True}})
        ch.set_legend({'none':True}); ft={'name':'Arial','size':9,'color':MU}
        ch.set_x_axis({'num_font':ft,'line':{'color':LN},'major_tick_mark':'none'})
        y={'num_font':ft,'line':{'none':True},'major_gridlines':{'visible':True,'line':{'color':'#2A3A44','width':.5}},'min':0,'num_format':'0%' if pct else '[<1]"";0'}
        if mx: y['max']=mx; y['major_unit']=.2 if mx==1 else 1
        ch.set_y_axis(y); ch.set_size({'width':w,'height':h})
    def donut(w,src,r,c,name,wd,ht,title=None,xo=0):
        ch=wb.add_chart({'type':'doughnut'})
        ch.add_series({'name':name,'values':src,'points':[{'fill':{'color':GR},'border':{'none':True}},{'fill':{'color':PN},'border':{'none':True}}]})
        ch.set_hole_size(68); ch.set_legend({'none':True}); ch.set_chartarea({'fill':{'color':PN2},'border':{'color':LN}})
        ch.set_title({'name':title,'overlay':False,'name_font':{'name':'Arial','size':12,'color':WH}} if title else {'none':True})
        ch.set_size({'width':wd,'height':ht}); w.insert_chart(r,c,ch,{'object_position':2,'x_offset':xo})
    def link(w,r,c1,c2,items):
        pass
    lk=f(font_color=GR,underline=1,bg_color=PN2,**box)
    # ---- Start
    prep(st,100); st.set_column(0,0,2,base); st.set_column(1,1,38,base); st.set_column(2,2,16,base); st.set_column(3,3,3,base); st.set_column(4,4,108,base)
    st.set_row(1,38); st.merge_range('B2:E2','HABIT TRACKER',f(bold=True,font_size=24,bg_color=PN,font_color=GR,**box))
    L=f(align='left',bg_color=PN2,indent=1,**box); Lw=f(align='left',bg_color=PN2,indent=1,text_wrap=True,**box); IL=f(bg_color=IN,align='left',indent=1,**box)
    st.merge_range('B4:C4','Settings',hd)
    st.write('B5','Fill in the cells of this colour',IL); st.write('C5','input',inp)
    st.write('B6','Year',L); st.write('C6',datetime.date.today().year if DEMO else 2027,inp); st.write('B7','Sleep goal, hours',L); st.write('C7',8,inp)
    st.write('B9','Habits (up to 50)',hd); st.write('C9','Days per week',hd)
    for i in range(N):
        n,g=H[i] if i<len(H) else (None,None)
        st.write(9+i,1,n,IL); st.write(9+i,2,g,inp)
    st.data_validation(9,2,8+N,2,{'validate':'integer','criteria':'between','minimum':1,'maximum':7,'error_title':'Goal','error_message':'Enter a number from 1 to 7'})
    st.data_validation('C6',{'validate':'integer','criteria':'between','minimum':2020,'maximum':2100})
    st.data_validation('C7',{'validate':'decimal','criteria':'between','minimum':1,'maximum':14})
    st.write('E4','How to use',hd)
    tk='click the checkboxes' if native else 'pick ✓ from the list in the cell (Delete clears it)'
    G=['1. Enter your habits on the left and how many days a week you want to do them. They appear in every month.',
       f'2. Open the month sheet every day: {tk}, then add hours of sleep and mood from 1 to 5.',
       '3. Everything else is calculated for you: percentages, streaks, charts and the yearly Dashboard.',
       '4. Week holds your daily tasks. To start a new week, copy the sheet or clear the tasks.',
       '5. Charts shows one month: pick it from the list at the top. Example does not affect your statistics.']
    for i,g in enumerate(G): st.write(4+i,4,g,L)
    st.write('E11','How it is calculated',hd)
    G=['Monthly goal = days per week ÷ 7 × days in the month.','Progress = done ÷ goal, capped at 100% for each habit.',
       'Pace = the same, but measured against the days that have passed.','Streak = days in a row, carried across months. Today does not break it yet.',
       'Strong day = at least 80% of habits done.','XP: 10 per check + 50 per strong day. A new level every 500 XP.']
    for i,g in enumerate(G): st.write(11+i,4,g,L)
    st.write('E19','Go to',hd); st.write_url('E20',"internal:'Dashboard'!A1",lk,'Dashboard'); st.write_url('E21',"internal:'Week'!A1",lk,'Week')
    def hide(w,r,c1,c2):
        for q,kw in ((f'=AND($B{r+1}="",$B{r}="")',dict(border=1)),(f'=$B{r+1}=""',dict(bottom=1,left=1,right=1))):
            w.conditional_format(r,c1,r+N-1,c2,{'type':'formula','criteria':q,'format':wb.add_format({'font_color':BG,'bg_color':BG,'border_color':BG,**kw}),'stop_if_true':True})
    # ---- months
    R0=11; C0=2; CE=32; HB=S+f'$B${{}}'
    rs,rm,rc_,rp=7,8,9,10
    act=f"SUMPRODUCT(--({S}$B$10:$B${9+N}<>\"\"))"
    E_=f"MAX(0,MIN(TODAY()-DATE({YR},1,1)+1,DATE({YR}+1,1,1)-DATE({YR},1,1)))"
    b0=3+2*N; cS,cP,cH,cM,cW=[cn(b0+i) for i in range(5)]; EC=f"${cn(b0+6)}$1"
    D="'Data'!"
    def month(w,m,example=False):
        nm=w.get_name(); prep(w,80); w.fit_to_pages(1,1 if os.environ.get('RENDER') else 0)
        if not os.environ.get('RENDER'): w.print_area(0,0,R0+N-1,39)
        w.set_column(0,0,1,base); w.set_column(1,1,27,base); w.set_column(C0,CE,3.3,base); w.set_column(33,33,1,base)
        for c,wd in zip(range(34,40),(6,5.3,6.3,17,6.3,7.5)): w.set_column(c,c,wd,base)
        w.set_row(3,8); w.set_row(4,18); w.set_row(5,30); w.set_row(6,34)
        w.merge_range(0,1,2,1,M[m-1] if not example else 'Example',f(bold=True,font_size=20,bg_color=PN,font_color=GR,**box))
        dim=f"DAY(DATE({YR},{m}+1,0))"; ms_=f"(DATE({YR},{m},1)-DATE({YR},1,1)+1)"
        cnt=f"$AI${R0+1}:$AI${R0+N}"; goal=f"$AJ${R0+1}:$AJ${R0+N}"
        tot=f"SUMPRODUCT(({cnt}<{goal})*{cnt}+({cnt}>={goal})*{goal})" 
        prog=f"IF(SUM({goal})=0,0,SUMPRODUCT($AK${R0+1}:$AK${R0+N},{goal})/SUM({goal}))"
        el=dim if example else f"MAX(0,MIN(TODAY()-DATE({YR},{m},1)+1,{dim}))"
        pr=f"{cn(C0)}{rp+1}:{cn(CE)}{rp+1}"
        K=[('Month progress',f"={prog}",'0%'),('Done',f"=SUM({cnt})",'0'),('Pace to date',f"=IF(OR({el}=0,SUM({goal})=0),0,MIN(1,SUM({cnt})/(SUM({goal})*{el}/{dim})))",'0%'),
           ('Strong days',f'=COUNTIF({pr},">="&4/5)','0'),('Average sleep',f'=IFERROR(AVERAGE({cn(C0)}{rs+1}:{cn(CE)}{rs+1}),0)','0.0')]
        for i,(a,b,nf) in enumerate(K):
            c=C0+i*4; w.merge_range(4,c,4,c+3,a,lab); w.merge_range(5,c,5,c+3,'',val(nf)); w.write_formula(5,c,b,val(nf))
        w.merge_range(4,1,5,1,'Month summary',hd)
        w.merge_range(4,22,4,CE,'Progress',lab); w.merge_range(5,22,5,CE,'',val('0%')); w.write_formula(5,22,'=$C$6',val('0%')); bar(w,'W6:AG6')
        w.write(6,1,'Month notes',hd); w.merge_range(6,C0,6,CE,'',f(bg_color=IN,align='left',text_wrap=True,indent=1,**box))
        p,n=M[m-2],M[m%12]
        for r_,c1,c2,to,t in ((4,34,36,'Dashboard','Dashboard'),(5,34,36,'Charts','Charts'),(4,37,37,p,'← '+p),(5,37,37,n,n+' →'),(4,38,39,'Week','Week'),(5,38,39,'Start','Start')):
            if c1!=c2: w.merge_range(r_,c1,r_,c2,'',lk)
            w.write_url(r_,c1,f"internal:'{to}'!A1",lk,t)
        w.merge_range(6,34,6,39,'Sleep and mood: green = good, yellow = close, red = low',f(bg_color=PN2,font_color=MU,font_size=8,text_wrap=True,**box))
        for k in range(5):
            a=C0+k*7; w.merge_range(0,a,0,min(a+6,CE),f'Week {k+1}' ,hd)
        big=calendar.monthrange(2028,m)[1]
        for d in range(1,32):
            c=C0+d-1; L_=cn(c)
            if d<=28: w.write_formula(2,c,f"=DATE({YR},{m},{d})",f(bg_color=PN,bold=True,num_format='d',**box))
            else: w.write_formula(2,c,f'=IF({d}<={dim},DATE({YR},{m},{d}),"")',f(bg_color=PN,bold=True,num_format='d',**box))
            w.write_formula(1,c,f'=IF({L_}3="","",INDEX({{"Mo","Tu","We","Th","Fr","Sa","Su"}},WEEKDAY({L_}3,2)))',f(bg_color=PN,font_size=9,**box))
        rnd=random.Random(7 if example else 40+m); P=[.8,.55,.85,.9,.7,.7,.5,.9,.6,.65]
        now=datetime.date.today()
        def filled(d): return example or (DEMO and (m,d)<=(now.month,now.day))
        up=0 if example else .02*(m-9)
        for i in range(N):
            r=R0+i; w.set_row(r,20)
            w.write_formula(r,1,f'=IF({S}$B${10+i}="","",{S}$B${10+i})',f(bg_color=PN2,align='left',indent=1,**box))
            for d in range(1,32):
                c=C0+d-1; fm=f(bg_color=PN2,font_size=11,**box)
                if d<=big: tick(w,r,c,filled(d) and i<10 and rnd.random()<P[i]+up+.012*(d-10),fm)
                else: w.write_blank(r,c,None,cell)
            rg=f"$C{r+1}:$AG{r+1}"; e=f'$B{r+1}=""'
            w.write_formula(r,34,f'=IF({e},0,COUNTIF({rg},{T}))',f(bg_color=PN2,num_format='0;;0',**box))
            w.write_formula(r,35,f'=IF({e},0,ROUND({S}$C${10+i}/7*{dim},0))',f(bg_color=PN2,**box))
            w.write_formula(r,36,f'=IF($AJ{r+1}=0,0,MIN(1,$AI{r+1}/$AJ{r+1}))',f(bg_color=PN2,num_format='0%',**box))
            w.write_formula(r,37,f'=$AK{r+1}',f(bg_color=PN2,num_format='0%',**box))
            if example:
                w.write_formula(r,38,f'=IF({e},0,{dim}-SUMPRODUCT(MAX((COLUMN({rg})-2<={dim})*({rg}<>{T})*(COLUMN({rg})-2))))',cell)
                w.write_array_formula(r,39,r,39,f'{{=IF($AI{r+1}=0,0,MAX(FREQUENCY(IF({rg}={T},COLUMN({rg})),IF({rg}<>{T},COLUMN({rg})))))}}',cell)
            else:
                rc1=cn(3+N+i); dc=cn(3+i); run=f"{D}${rc1}$2:${rc1}$367"; don=f"{D}${dc}$2:${dc}$367"; ref=f"MIN({D}{EC},{ms_}+{dim}-1)"
                w.write_formula(r,38,f"=IF({D}{EC}<{ms_},0,IF(OR(INDEX({don},{ref})=1,{ref}<{D}{EC},{ref}=1),INDEX({run},{ref}),INDEX({run},MAX(1,{ref}-1))))",cell)
                w.write_formula(r,39,f"=MAX(INDEX({run},{ms_}):INDEX({run},{ms_}+{dim}-1))",cell)
        w.merge_range(0,34,1,39,'Each habit',hd)
        for c,t in zip(range(34,40),('Done','Goal','%','Progress','Streak','Best')): w.write(2,c,t,hd)
        hide(w,R0,34,39); hide(w,R0,1,CE)
        bar(w,f"AL{R0+1}:AL{R0+N}")
        G1=f"$C${R0+1}:$AG${R0+N}"
        off=wb.add_format({'font_color':PN2}); on=wb.add_format({'bg_color':DG,'font_color':GR}); we=wb.add_format({'bg_color':'#1F2B35'})
        w.conditional_format(R0,C0,R0+N-1,CE,{'type':'formula','criteria':f'=OR($B{R0+1}="",C$3="")','format':off,'stop_if_true':True})
        w.conditional_format(R0,C0,R0+N-1,CE,{'type':'formula','criteria':f'=C{R0+1}={T}','format':on,'stop_if_true':True})
        w.conditional_format(R0,C0,R0+N-1,CE,{'type':'formula','criteria':'=AND(C$3<>"",WEEKDAY(N(C$3),2)>5)','format':we})
        w.conditional_format(1,C0,2,CE,{'type':'formula','criteria':'=C$3=TODAY()','format':wb.add_format({'bg_color':GR,'font_color':'#0B1A05'})})
        if not native: w.data_validation(R0,C0,R0+N-1,C0+big-1,{'validate':'list','source':['✓'],'error_message':'Pick ✓ or clear the cell'})
        w.write(rs,1,'Hours of sleep 😴',f(bg_color=PN,bold=True,align='left',indent=1,**box)); w.write(rm,1,'Mood 1–5 🙂',f(bg_color=PN,bold=True,align='left',indent=1,**box))
        for d in range(1,32):
            c=C0+d-1; ok=filled(d) and d<=big
            fs=f(bg_color=IN,font_size=9,**box)
            w.write(rs,c,rnd.choice([6,6.5,7,7.5,8,8,8.5]) if ok else None,fs); w.write(rm,c,rnd.choice([3,3,4,4,5]) if ok else None,fs)
        w.data_validation(rs,C0,rs,CE,{'validate':'decimal','criteria':'between','minimum':0,'maximum':24,'error_message':'Hours from 0 to 24'})
        w.data_validation(rm,C0,rm,CE,{'validate':'integer','criteria':'between','minimum':1,'maximum':5,'error_message':'A number from 1 to 5'})
        for row,g,y in ((rs,SL,f'{SL}-1.5'),(rm,'4','3')):
            a=f'C{row+1}'
            for cr,bc,fc in ((f'=AND({a}<>"",{a}>={g})',DG,GR),(f'=AND({a}<>"",{a}>={y})','#574A12','#FFD75A'),(f'={a}<>""','#5A2222','#FFA3A3')):
                w.conditional_format(row,C0,row,CE,{'type':'formula','criteria':cr,'format':wb.add_format({'bg_color':bc,'font_color':fc}),'stop_if_true':True})
        w.write(rc_,1,'Done per day',hd); w.write(rp,1,'Day %',hd)
        for d in range(1,32):
            L_=cn(C0+d-1)
            w.write_formula(rc_,C0+d-1,f'=IF({L_}$3="","",SUMPRODUCT(({L_}{R0+1}:{L_}{R0+N}={T})*($B${R0+1}:$B${R0+N}<>"")))',f(bg_color=PN2,font_size=9,**box))
            w.write_formula(rp,C0+d-1,f'=IF({L_}$3="","",IF({act}=0,0,{L_}{rc_+1}/{act}))',f(bg_color=PN2,font_size=7,num_format='0%',**box))
        fg=f(bold=True,font_size=14,font_color=GR,bg_color=PN2,num_format='0%',**box); fl=f(bold=True,font_size=14,bg_color=PN2,num_format='0" to go"',**box)
        w.merge_range(7,34,7,36,'Complete',hd); w.merge_range(8,34,10,36,'',fg); w.write_formula(8,34,'=$C$6',fg)
        w.merge_range(7,37,7,39,'Left to reach goal',hd); w.merge_range(8,37,10,39,'',fl); w.write_formula(8,37,f"=SUMPRODUCT(({goal}>{cnt})*({goal}-{cnt}))",fl)
        w.set_column(40,40,1,base); w.set_column(41,16383,None,None,{'hidden':1}); w.freeze_panes(3,2)
    for i,w in enumerate(ms): month(w,i+1)
    month(ex,1,True)
    # ---- Data
    plain=wb.add_format({'font_name':'Arial','font_size':9}); dfm=wb.add_format({'font_name':'Arial','font_size':9,'num_format':'d mmm yyyy'})
    for c,t in enumerate(['Date','Month','Day']+[f'Habit {i+1}' for i in range(N)]+[f'Streak {i+1}' for i in range(N)]+['Done','%','Sleep','Mood','Weekday']): dt.write(0,c,t,plain)
    dt.write(0,b0+5,'Days elapsed',plain); dt.write_formula(0,b0+6,'='+E_,plain)
    def ch(a): return "CHOOSE($B{r},"+",".join(f"'{m}'!{a}" for m in M)+")"
    for j,m in enumerate(M): wb.define_name(f'grid_{j+1:02d}',f"='{m}'!$C${R0+1}:$AG${R0+N}")
    cg='CHOOSE($B{r},'+','.join(f'grid_{j+1:02d}' for j in range(12))+')'; _=ch(f"$C${R0+1}:$AG${R0+N}"); cs=ch(f"$C${rs+1}:$AG${rs+1}"); cm=ch(f"$C${rm+1}:$AG${rm+1}")
    for k in range(366):
        r=k+2
        dt.write_formula(k+1,0,f'=IF(YEAR(DATE({YR},1,1)+{k})={YR},DATE({YR},1,1)+{k},"")',dfm)
        dt.write_formula(k+1,1,f'=IF(A{r}="",12,MONTH(A{r}))',plain); dt.write_formula(k+1,2,f'=IF(A{r}="",31,DAY(A{r}))',plain)
        for i in range(N):
            dt.write_formula(k+1,3+i,f'=IF(OR($A{r}="",{S}$B${10+i}=""),0,IF(INDEX({cg.format(r=r)},{i+1},$C{r})={T},1,0))',plain)
            c=cn(3+i); dt.write_formula(k+1,3+N+i,f'={c}{r}' if k==0 else f'=IF({c}{r}=1,{cn(3+N+i)}{r-1}+1,0)',plain)
        dt.write_formula(k+1,b0,f'=SUM(D{r}:{cn(2+N)}{r})',plain); dt.write_formula(k+1,b0+1,f'=IF(OR($A{r}="",{act}=0),0,{cS}{r}/{act})',plain)
        for c,x in ((b0+2,cs),(b0+3,cm)):
            q=f"INDEX({x.format(r=r)},1,$C{r})"; dt.write_formula(k+1,c,f'=IF($A{r}="","",IF({q}="","",{q}))',plain)
        dt.write_formula(k+1,b0+4,f'=IF(A{r}="",0,WEEKDAY(A{r},2))',plain)
    # ---- Charts
    prep(gf,80); gf.set_column(0,0,1,base); gf.set_column(1,1,27,base); gf.set_column(2,30,5.6,base); gf.set_row(1,18); gf.set_row(2,32)
    AL=M+['Example']
    gf.merge_range(1,1,2,1,'Charts',f(bold=True,font_size=20,bg_color=PN,font_color=GR,**box))
    gf.merge_range(1,2,1,6,'Month (pick here ▼)',lab); fm=f(bold=True,font_size=16,bg_color=IN,font_color=GR,**box); gf.merge_range(2,2,2,6,'',fm)
    gf.write_formula(2,2,'=INDEX({'+','.join(f'"{m}"' for m in M)+'},MONTH(TODAY()))',fm)
    gf.data_validation(2,2,2,2,{'validate':'list','source':AL})
    hb=b0+8; IX=f"${cn(hb+1)}$1"; ix=D+IX
    dt.write(0,hb,'Month no.',plain); dt.write_formula(0,hb+1,"=MATCH('Charts'!$C$3,{"+','.join(f'"{m}"' for m in AL)+"},0)",plain)
    def pick(a,i): return f"CHOOSE({i},"+",".join(f"'{m}'!{a}" for m in AL)+")"
    for i,(a,b,nf) in enumerate((('Progress','$C$6','0%'),('Done','$G$6','0'),('Strong days','$O$6','0'),('Average sleep','$S$6','0.0'))):
        c=7+i*3; gf.merge_range(1,c,1,c+2,a,lab); fm=val(nf); gf.merge_range(2,c,2,c+2,'',fm); gf.write_formula(2,c,'='+pick(b,ix),fm)
    for r_,t in ((1,'Dashboard'),(2,'Start')):
        gf.merge_range(r_,19,r_,22,'',lk); gf.write_url(r_,19,f"internal:'{t}'!A1",lk,t)
    for k,t in enumerate(('Day','Day %','Done','Sleep','Mood')): dt.write(1,hb+k,t,plain)
    for d in range(1,32):
        dt.write(1+d,hb,d,plain)
        for k,rw in ((1,rp),(2,rc_),(3,rs),(4,rm)): dt.write_formula(1+d,hb+k,f"=N(INDEX({pick(f'$C${rw+1}:$AG${rw+1}',IX)},1,{d}))",plain)
    dt.write(33,hb,'Progress',plain); dt.write_formula(33,hb+1,"='Charts'!$H$3",plain); dt.write_formula(34,hb+1,f"=1-{cn(hb+1)}34",plain)
    def cc(kind,k,name,clr,r,x,wd,ht,**q):
        a=wb.add_chart({'type':kind}); S_={'name':name,'categories':['Data',2,hb,32,hb],'values':['Data',2,hb+k,32,hb+k],'fill':{'color':clr}}
        if kind=='column': S_['gap']=35
        else: S_['fill']={'color':clr,'transparency':35}; S_['line']={'color':clr,'width':2}
        a.add_series(S_); style(a,name,wd,ht,**q); a.show_hidden_data(); gf.insert_chart(r,1,a,{'object_position':3,'x_offset':x})
    cc('column',1,'Daily progress, %',GR,4,0,1000,300,mx=1)
    donut(gf,['Data',33,hb+1,34,hb+1],4,1,'Progress',440,300,'Month progress',xo=1010)
    cc('area',2,'Habits per day',GR,20,0,477,270,pct=False); cc('column',3,'Sleep, hours','#5CC8F2',20,487,477,270,pct=False); cc('column',4,'Mood, 1–5','#FFD75A',20,974,476,270,pct=False,mx=5)
    dt.hide()
    def dr(c): return f"{D}${c}$2:${c}$367"
    # ---- Dashboard
    prep(da,80); da.set_column(0,0,1,base); da.set_column(1,1,27,base); da.set_column(C0,CE,3.3,base); da.set_column(33,33,1,base)
    for c,wd in zip(range(34,40),(11,9,7,10,6,8)): da.set_column(c,c,wd,base)
    da.set_row(1,18); da.set_row(2,32)
    da.merge_range('B2:B3','',hd); da.write_formula('B2',f'="Year "&{YR}',f(bold=True,font_size=20,bg_color=PN,font_color=GR,**box))
    xp=f"(10*SUM({dr(cS)})+50*COUNTIF({dr(cP)},\">=\"&4/5))"
    hr=36 # habit table row
    hc,hg=f"$C${hr+1}:$C${hr+N}",None
    K=[('Level',f"=INT({xp}/500)+1",'0'),('XP',f"={xp}",'#,##0'),('Checks this year',f"=SUM({dr(cS)})",'#,##0'),('Strong days',f"=COUNTIF({dr(cP)},\">=\"&4/5)",'0'),
       ('Best streak',f"=MAX({D}${cn(3+N)}$2:${cn(2+2*N)}$367)",'0" days"'),('Average sleep',f"=IFERROR(AVERAGE({dr(cH)}),0)",'0.0')]
    for i,(a,b,nf) in enumerate(K):
        c=C0+i*4; da.merge_range(1,c,1,c+3,a,lab); da.merge_range(2,c,2,c+3,'',val(nf)); da.write_formula(2,c,b,val(nf))
    da.merge_range(1,26,1,CE,'To next level',lab); da.merge_range(2,26,2,CE,'',val('0%')); da.write_formula(2,26,f"=MOD({xp},500)/500",val('0%')); bar(da,'AA3:AG3')
    da.merge_range(1,34,1,36,'',lk); da.write_url(1,34,"internal:'Start'!A1",lk,'Settings'); da.write_url(1,37,"internal:'Charts'!A1",lk,'Charts'); da.merge_range(1,38,1,39,'',lk); da.write_url(1,38,"internal:'Week'!A1",lk,'Week')
    da.merge_range(2,34,2,39,'',lk); da.write_formula(2,34,f"=HYPERLINK(\"#'\"&INDEX({{{','.join(chr(34)+m+chr(34) for m in M)}}},MONTH(TODAY()))&\"'!A1\",\"Current month →\")",lk)
    da.write(4,1,'Year map',hd)
    for d in range(1,32): da.write(4,C0+d-1,d,hd)
    for c,t in zip(range(34,40),('Month','Progress','Done','Strong days','Sleep','Mood')): da.write(4,c,t,hd)
    for i,m in enumerate(M):
        r=5+i; da.set_row(r,20); da.write_url(r,1,f"internal:'{m}'!A1",f(bg_color=PN2,align='left',indent=1,**box),m)
        for d in range(1,32):
            da.write_formula(r,C0+d-1,f'=IF({d}<=DAY(DATE({YR},{i+2},0)),INDEX({dr(cP)},DATE({YR},{i+1},{d})-DATE({YR},1,1)+1),"")',f(bg_color=BG,num_format=';;;',border=1,border_color=BG))
        da.write(r,34,m,cell); q=f"'{m}'!"
        da.write_formula(r,35,f"={q}$C$6",f(bg_color=PN2,num_format='0%',bold=True,**box)); da.write_formula(r,36,f"={q}$G$6",cell); da.write_formula(r,37,f"={q}$O$6",cell)
        da.write_formula(r,38,f"={q}$S$6",f(bg_color=PN2,num_format='0.0;;"–"',**box)); da.write_formula(r,39,f"=IFERROR(AVERAGE({q}$C${rm+1}:$AG${rm+1}),0)",f(bg_color=PN2,num_format='0.0;;"–"',**box))
    da.conditional_format(5,C0,16,CE,{'type':'blanks','format':wb.add_format({'bg_color':BG}),'stop_if_true':True})
    da.conditional_format(5,C0,16,CE,{'type':'3_color_scale','min_type':'num','mid_type':'num','max_type':'num','min_value':0,'mid_value':.5,'max_value':1,'min_color':'#1E2A33','mid_color':'#2F7D1E','max_color':'#8BF53F'})
    da.write(17,1,'Darker = less done, brighter = more',f(font_color=MU,font_size=9,align='left',indent=1))
    da.write(hr-2,1,'Habits this year',f(bold=True,font_size=14,align='left',indent=1))
    da.write(hr-1,1,'Habit',hd)
    sp=[(2,4,'Done'),(5,7,'Pace'),(8,17,'Progress'),(18,20,'Streak'),(21,23,'Best'),(24,32,'Status')]
    for a,b,t in sp: da.merge_range(hr-1,a,hr-1,b,t,hd)
    for i in range(N):
        r=hr+i; da.set_row(r,20); e=f'$B{r+1}=""'; dc,ru=cn(3+i),cn(3+N+i); E=f"{D}{EC}"
        da.write_formula(r,1,f'=IF({S}$B${10+i}="","",{S}$B${10+i})',f(bg_color=PN2,align='left',indent=1,**box))
        F=[(f"=IF({e},0,SUM({dr(dc)}))",'0'),(f"=IF(OR({e},{E}=0),0,MIN(1,$C{r+1}/({S}$C${10+i}/7*{E})))",'0%'),(f"=$F{r+1}",'0%'),
           (f"=IF({E}=0,0,IF(INDEX({dr(dc)},{E})=1,INDEX({dr(ru)},{E}),INDEX({dr(ru)},MAX(1,{E}-1))))",'0'),(f"=MAX({dr(ru)})",'0'),
           (f'=IF({e},"",IF({E}=0,"Not started yet",IF($F{r+1}>=0.9,"Great 🔥",IF($F{r+1}>=0.7,"Good 👍",IF($F{r+1}>=0.4,"Could be better","Needs attention")))))','General')]
        for (a,b,_),(fx,nf) in zip(sp,F):
            fm=f(bg_color=PN2,num_format=nf,**box); da.merge_range(r,a,r,b,'',fm); da.write_formula(r,a,fx,fm)
    hide(da,hr,1,CE)
    bar(da,f'I{hr+1}:R{hr+N}')
    r=hr-1; da.merge_range(r,34,r,36,'Weekday',hd); da.merge_range(r,37,r,39,'Average %',hd)
    for i,d in enumerate(WD):
        da.merge_range(hr+i,34,hr+i,36,d,cell); fm=f(bg_color=PN2,num_format='0%',**box); da.merge_range(hr+i,37,hr+i,39,'',fm)
        el=f'({dr("A")}<>"")*({dr(cW)}={i+1})*(ROW({dr("A")})-1<={D}{EC})'
        da.write_formula(hr+i,37,f'=IFERROR(SUMPRODUCT({el}*{dr(cP)})/SUMPRODUCT({el}),0)',fm)
    da.merge_range(hr+8,34,hr+8,39,'Best day of the week',hd); fm=f(bg_color=PN2,bold=True,font_size=14,font_color=GR,**box); da.merge_range(hr+9,34,hr+10,39,'',fm)
    rg=f"$AL${hr+1}:$AL${hr+7}"; da.write_formula(hr+9,34,f'=IF(MAX({rg})=0,"–",INDEX($AI${hr+1}:$AI${hr+7},MATCH(MAX({rg}),{rg},0)))',fm)
    y=18
    a=wb.add_chart({'type':'column'}); a.add_series({'name':'Progress','categories':['Dashboard',5,34,16,34],'values':['Dashboard',5,35,16,35],'fill':{'color':GR},'gap':45}); style(a,'Progress by month',526,270,mx=1); da.insert_chart(y,1,a,{'object_position':2})
    a=wb.add_chart({'type':'line'}); a.add_series({'name':'Sleep','categories':['Dashboard',5,34,16,34],'values':['Dashboard',5,38,16,38],'line':{'color':'#5CC8F2','width':2.25},'marker':{'type':'circle','size':6,'fill':{'color':'#5CC8F2'},'border':{'none':True}}}); style(a,'Average sleep, hours',526,270,pct=False); da.insert_chart(y,1,a,{'object_position':2,'x_offset':536})
    a=wb.add_chart({'type':'column'}); a.add_series({'name':'Average %','categories':['Dashboard',hr,34,hr+6,34],'values':['Dashboard',hr,37,hr+6,37],'fill':{'color':GR},'gap':45}); style(a,'Strongest weekday',392,270,mx=1); da.insert_chart(y,34,a,{'object_position':2})
    da.set_column(40,40,1,base); da.set_column(41,16383,None,None,{'hidden':1})
    # ---- Week
    prep(wk,80); wk.set_column(0,0,1,base); NT=12
    wk.set_row(1,18); wk.set_row(2,32)
    big_=f(bold=True,font_size=20,bg_color=PN,font_color=GR,**box); wk.merge_range(1,1,2,2,'Week planner',big_)
    FN=['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday']; tr=18
    for i in range(7):
        a=1+i*3; wk.set_column(a,a,22,base); wk.set_column(a+1,a+1,4.3,base); wk.set_column(a+2,a+2,1,base)
    wk.merge_range(1,4,1,5,'Week starting (Monday)',lab); fm=val('d mmm yyyy'); wk.merge_range(2,4,2,5,'',fm); wk.write_formula(2,4,'=TODAY()-WEEKDAY(TODAY(),2)+1',fm)
    dn='+'.join(f"${cn(2+i*3)}${tr+NT+1}" for i in range(7)); nd='+'.join(f"${cn(2+i*3)}${tr+NT+2}" for i in range(7))
    wk.merge_range(1,7,1,8,'Tasks done',lab); fm=val('General'); wk.merge_range(2,7,2,8,'',fm); wk.write_formula(2,7,f'=({dn})&" of "&({dn}+{nd})',fm)
    wk.merge_range(1,10,1,14,'Week progress',lab); fm=val('0%'); wk.merge_range(2,10,2,14,'',fm); wk.write_formula(2,10,f'=IF(({dn}+{nd})=0,0,({dn})/({dn}+{nd}))',fm); bar(wk,'K3:O3')
    wk.merge_range(1,16,1,20,'Main goal of the week',lab); wk.merge_range(2,16,2,20,'',f(bold=True,font_size=13,bg_color=IN,**box))
    hf=f(font_color=BG,font_size=8)
    sm={0:[('Plan the week',1),('Tidy the desk',1),('Cook a healthy dinner',0)]}
    if DEMO: sm.update({1:[('Call parents',1),('Read 20 pages',1),('Buy groceries',1),('Clear the inbox',0)],2:[('Workout',1),('Finish the report',0),('Go for a walk',1)],3:[('Review the month',0),('Plan January',0)]})
    for i in range(7):
        a=1+i*3; A,B=cn(a),cn(a+1)
        wk.merge_range(4,a,4,a+1,FN[i],f(bold=True,font_size=14,bg_color=PN,**box)); fm=f(bg_color=PN,font_color=MU,num_format='d mmm',**box); wk.merge_range(5,a,5,a+1,'',fm); wk.write_formula(5,a,f'=$E$3+{i}',fm)
        d1,d2=f"${B}${tr+NT+1}",f"${B}${tr+NT+2}"
        wk.write_formula(7,a,f'=IF({d1}+{d2}=0,0,{d1}/({d1}+{d2}))',hf); wk.write_formula(8,a,f'=1-{A}8',hf)
        donut(wk,['Week',7,a,8,a],6,a,FN[i],194,180)
        fm=f(bold=True,font_size=14,font_color=GR,bg_color=PN2,num_format='0%',**box); wk.merge_range(15,a,15,a+1,'',fm); wk.write_formula(15,a,f'={A}8',fm)
        wk.merge_range(17,a,17,a+1,'Tasks',hd)
        for j in range(NT):
            s=sm.get(i,[]); t,v=s[j] if j<len(s) else (None,0); wk.set_row(tr+j,28)
            wk.write(tr+j,a,t,f(bg_color=IN,align='left',text_wrap=True,**box)); tick(wk,tr+j,a+1,bool(v),f(bg_color=PN2,font_size=11,**box))
        q=f'AND(${A}{tr+1}<>"",${B}{tr+1}={T})'
        wk.conditional_format(tr,a,tr+NT-1,a,{'type':'formula','criteria':'='+q,'format':wb.add_format({'bg_color':DG,'font_color':GR,'font_strikeout':True})})
        wk.conditional_format(tr,a+1,tr+NT-1,a+1,{'type':'formula','criteria':'='+q,'format':wb.add_format({'bg_color':DG,'font_color':GR})})
        if not native: wk.data_validation(tr,a+1,tr+NT-1,a+1,{'validate':'list','source':['✓']})
        x=f"${A}${tr+1}:${A}${tr+NT}"; z=f"${B}${tr+1}:${B}${tr+NT}"
        wk.write(tr+NT,a,'Done',hd); wk.write_formula(tr+NT,a+1,f'=SUMPRODUCT(({x}<>"")*({z}={T}))',hd)
        wk.write(tr+NT+1,a,'Left',hd); wk.write_formula(tr+NT+1,a+1,f'=SUMPRODUCT(({x}<>"")*({z}<>{T}))',hd)
        wk.merge_range(tr+NT+3,a,tr+NT+3,a+1,'Notes',hd); wk.merge_range(tr+NT+4,a,tr+NT+9,a+1,'',f(bg_color=IN,align='left',valign='top',text_wrap=True,**box))
        wk.conditional_format(4,a,5,a+1,{'type':'formula','criteria':f'=${A}$6=TODAY()','format':wb.add_format({'bg_color':GR,'font_color':'#0B1A05'})})
    wk.set_column(22,16383,None,None,{'hidden':1})
    st.activate(); wb.close()

if __name__=='__main__':
    if DEMO: build('demo.xlsx',False)
    else: build('habit-tracker.xlsx',True); build('habit-tracker-old-excel.xlsx',False)
