"""Generate 6M position-day valuations, audit aggregation, build Excel workbench."""
import argparse
from pathlib import Path
import numpy as np
import xlsxwriter
from openpyxl import load_workbook

ROOT=Path(__file__).resolve().parent
N=50_000
CLASSES=['Sovereign','Agency','IG credit','Listed equity','Covered bonds']
GROUPS=['Issuer pool A','Issuer pool B','Issuer pool C','Issuer pool D','Issuer pool E']
RATES=np.array([.03,.05,.12,.24,.08])
BASE=(119,200.,2.,3.,23.,False)
STRESS=(119,200.,8.,15.,23.,True)

def generate():
    data=np.zeros((120,25),dtype='int64')
    counts=np.zeros_like(data)
    factor=np.arange(N,dtype='int64'); desk=factor//100%500; slot=factor%100
    kind=(desk+2*slot)%5; group=(desk//5+slot//5)%5
    assigned=kind*5+group
    check=0
    for day in range(120):
        marks=8000+(factor*7919%3631)+day*(kind+2)+(desk*13+slot*7+day*83)%1700
        # Integer cents. Month-end drift, asset shock, and low-quality pools coexist.
        mv=marks*(5+slot%13)*(1+desk%9)
        if day>=100: mv=np.where((kind==3)&(group<2),mv*77//100,mv)
        np.add.at(data[day],assigned,mv)
        np.add.at(counts[day],assigned,1)
        assert int(data[day].sum())==int(mv.sum())
        for k in range(25):
            assert data[day,k]==mv[assigned==k].sum()
        check+=int(mv.sum())
    assert counts.sum()==120*N==6_000_000 and counts.min()>0
    assert check==data.sum()
    return data,check

def decisions(data,params):
    day,requirement,addon,shock,cap,exclude=params
    gross=0.; eligible=[0.]*5
    for k,n in enumerate(data[day]):
        asset,group=divmod(k,5)
        gross+=int(n)/100
        if exclude and asset==3:continue
        effective=min(.95,RATES[asset]+addon/100)
        market=1-shock/100 if asset in (2,3) else 1
        eligible[group]+=int(n)/100*market*(1-effective)
    recognized=sum(min(x,requirement*1e6*cap/100) for x in eligible)
    return [gross,sum(eligible),recognized,recognized-requirement*1e6],eligible

def workbook(data,check):
    f=ROOT/'Collateral-Haircut-Ladder.xlsx'
    w=xlsxwriter.Workbook(f); deck=w.add_worksheet('Decision'); sums=w.add_worksheet('Snapshots')
    header=w.add_format({'bold':True,'font_color':'#F8F2C6','bg_color':'#203719','font_size':20})
    dark=w.add_format({'bold':True,'font_color':'#FFFFFF','bg_color':'#3E5632'})
    note=w.add_format({'font_color':'#263916','bg_color':'#F6F0CB','text_wrap':True,'valign':'vcenter'})
    control=w.add_format({'bg_color':'#FCE99B','bold':True,'font_color':'#263916'})
    cash=w.add_format({'num_format':'"$"#,##0.00;[Red]("$"#,##0.00)','font_color':'#263916'})
    deck.set_column('A:A',34); deck.set_column('B:E',19); deck.set_row(0,31); deck.set_row(1,26)
    deck.merge_range('A1:E1','COLLATERAL HAIRCUT LADDER',header)
    deck.merge_range('A2:E2','Synthetic model · amber cells are editable · USD · calculate on open',note)
    deck.write_row('A4',['Control','Current','Baseline'],dark)
    specs=[('Observation day (0–119)',0,119,'integer'),('Required collateral ($M)',1,1000,'decimal'),('Extra haircut (percentage points)',0,60,'decimal'),('Risky asset shock (%)',0,90,'decimal'),('Issuer pool cap (% of requirement)',5,100,'decimal'),('Exclude equities? (0 or 1)',0,1,'integer')]
    for i,(label,low,high,typ) in enumerate(specs,4):
        p=BASE[i-4]; deck.write(i,0,label);deck.write(i,1,int(p) if isinstance(p,bool) else p,control);deck.write(i,2,int(p) if isinstance(p,bool) else p)
        deck.data_validation(i,1,i,1,{'validate':typ,'criteria':'between','minimum':low,'maximum':high,'error_type':'stop'})
    deck.merge_range('A12:E12','What changed?',header)
    deck.write_row('A13',['Metric','Current','Baseline','Delta','Direction'],dark)
    current, issuer=decisions(data,BASE)
    for ix,(label,expr) in enumerate(zip(['Gross marked value','Eligible after haircut','Recognized after issuer cap','Surplus / shortfall'],['SUM(B23:B47)','SUM(D23:D47)','SUM(B51:B55)','B16-B6*1000000']),13):
        rn=ix+1
        deck.write(ix,0,label)
        deck.write_formula(ix,1,'='+expr,cash,current[ix-13])
        deck.write(ix,2,current[ix-13],cash)
        deck.write_formula(ix,3,f'=B{rn}-C{rn}',cash,0)
        deck.write_formula(ix,4,f'=IF(ABS(D{rn})<0.005,"Unchanged",IF(D{rn}>0,"Up","Down"))',None,'Unchanged')
    deck.merge_range('A19:E19','Baseline comparison uses day 119 and the frozen controls in column C.',note)
    deck.merge_range('A20:E20','Edit multiple amber cells to stress the cap. Reset by copying C5:C10 to B5:B10.',note)
    deck.write_row('A22',['Class / issuer pool','Observed value','Base haircut','Eligible stressed value','Issuer pool'],dark)
    for k in range(25):
        a,g=divmod(k,5); row=22+k; rn=row+1
        deck.write(row,0,CLASSES[a]+' / '+GROUPS[g])
        gross=data[119,k]/100; hit=gross*(.97 if a in (2,3) else 1)*(1-RATES[a]-.02)
        deck.write_formula(row,1,f'=INDEX(Snapshots!$B$2:$Z$121,$B$5+1,{k+1})',cash,gross)
        deck.write(row,2,RATES[a],w.add_format({'num_format':'0%'}))
        eligible=f'=IF(AND($B$10=1,{a}=3),0,B{rn}*IF(OR({a}=2,{a}=3),1-$B$8/100,1)*(1-MIN(0.95,C{rn}+$B$7/100)))'
        deck.write_formula(row,3,eligible,cash,hit);deck.write(row,4,GROUPS[g])
    deck.write_row('A50',['Issuer pool','Recognized amount','Eligible before cap'],dark)
    for g,label in enumerate(GROUPS,50):
        deck.write(g,0,label); idx=g-50; rn=g+1
        deck.write_formula(g,2,f'=SUMIF($E$23:$E$47,A{rn},$D$23:$D$47)',cash,issuer[idx])
        deck.write_formula(g,1,f'=MIN(C{rn},$B$6*1000000*$B$9/100)',cash,min(issuer[idx],BASE[1]*1e6*BASE[4]/100))
    sums.write_row(0,0,['Day']+[f'{CLASSES[k//5]} / {GROUPS[k%5]}' for k in range(25)],dark)
    sums.set_column('B:Z',20,cash)
    for i,row in enumerate(data,1): sums.write_row(i,0,[i-1]+(row/100).tolist())
    chart=w.add_chart({'type':'bar'})
    chart.add_series({'name':'Eligible before cap','categories':'=Decision!$A$51:$A$55','values':'=Decision!$C$51:$C$55','fill':{'color':'#4F6535'}})
    chart.add_series({'name':'Recognized','categories':'=Decision!$A$51:$A$55','values':'=Decision!$B$51:$B$55','fill':{'color':'#D3A817'}})
    chart.set_title({'name':'Issuer pool haircut and cap comparison'})
    chart.set_x_axis({'name':'USD','num_format':'$0,,"M"'});chart.set_size({'width':620,'height':280})
    deck.insert_chart('A58',chart)
    deck.freeze_panes(3,1); sums.freeze_panes(1,1); w.close()
    val=load_workbook(f,data_only=True); formula=load_workbook(f,data_only=False)
    assert abs(val['Decision']['B17'].value-current[3])<.005
    assert abs(sum(val['Decision'][f'B{i}'].value for i in range(51,56))-current[2])<.005
    assert formula['Decision']['B17'].value=='=B16-B6*1000000'
    cached=val['Snapshots']
    rebuilt=np.array([[round(cached.cell(d+2,k+2).value*100) for k in range(25)] for d in range(120)])
    assert np.array_equal(rebuilt,data) and int(rebuilt.sum())==check
    d,_=decisions(rebuilt,STRESS)
    assert round(d[3],2)==-3891911.38
    for i,new in enumerate([118,220,12,18,20,True]):
        changed=list(BASE);changed[i]=new
        assert decisions(rebuilt,changed)[0]!=current
    assert len(formula['Decision'].data_validations.dataValidation)==6
    return f

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--audit-only',action='store_true');args=p.parse_args()
    data,check=generate()
    print('6,000,000 position-day valuations; 3,000 verified issuer/class/day totals; checksum cents:',check)
    for name,prm in [('Baseline',BASE),('Equity exclusion stress',STRESS)]:
        d,_=decisions(data,prm)
        print(name,', '.join(f'{v:,.2f}' for v in d))
    if not args.audit_only:print(workbook(data,check))
