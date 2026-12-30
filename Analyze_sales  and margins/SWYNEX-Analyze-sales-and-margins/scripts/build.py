import pandas as pd, openpyxl, sys, subprocess
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference
def build(csv,out):
    d=pd.read_csv(csv,dtype=str,keep_default_na=False); n=len(d); L=max(n+1,2)
    wb=openpyxl.load_workbook('input/analysis-template.xlsx'); T=wb['Template']
    raw=wb.create_sheet('Raw'); raw.append(list(d.columns))
    def num(x):
        try: return float(x)
        except ValueError: return x or None
    for r in d.itertuples(index=False):
        raw.append([v if i in(0,1,2,3) else num(v) for i,v in enumerate(r)])
    c=wb.create_sheet('Clean')
    c.append(['key','month','region','category','status','valid','returned','net_sales','cost','gross_profit'])
    for i in range(2,n+2):
        c.append([f'=Raw!A{i}&"|"&Raw!B{i}&"|"&Raw!C{i}&"|"&Raw!D{i}&"|"&Raw!E{i}&"|"&Raw!F{i}&"|"&Raw!G{i}&"|"&Raw!H{i}',
         f'=IF(AND(LEN(Raw!B{i})=10,ISNUMBER(IFERROR(DATEVALUE(Raw!B{i}),"x"))),LEFT(Raw!B{i},7),"")',
         f'=PROPER(TRIM(Raw!C{i}))', f'=PROPER(TRIM(Raw!D{i}))',
         f'=IF(MATCH(A{i},$A$2:$A${L},0)<ROW()-1,"Duplicate",IF(B{i}="","Invalid date",IF(NOT(ISNUMBER(Raw!F{i})),"Missing price",'
         f'IF(NOT(AND(ISNUMBER(Raw!E{i}),ISNUMBER(Raw!G{i}))),"Missing quantity/cost",IF(OR(Raw!E{i}<=0,Raw!E{i}<>INT(Raw!E{i}),Raw!F{i}<=0,Raw!G{i}<0,AND(Raw!H{i}<>0,Raw!H{i}<>1),ISBLANK(Raw!H{i})),"Constraint violation","Valid")))))',
         f'=IF(E{i}="Valid",1,0)', f'=IF(F{i}=1,Raw!H{i},0)',
         f'=IF(AND(F{i}=1,G{i}=0),Raw!E{i}*Raw!F{i},0)', f'=IF(AND(F{i}=1,G{i}=0),Raw!E{i}*Raw!G{i},0)', f'=H{i}-I{i}'])
    R=lambda x:f'Clean!${x}$2:${x}${L}'
    months=sorted({x[:7] for x in d.date if x[:2]=='20'}) or ['2026-01']
    regs=['East','North','South','West']; cats=['Accessories','Electronics','Home','Office']
    def table(ws,start,dims,rows):
        k=len(dims)
        for j,h in enumerate(dims+['net_sales','gross_profit','margin_pct','return_rate','valid_txns','returned_txns']):
            ws.cell(start,j+1,h)
        for a,row in enumerate(rows):
            r=start+1+a
            for j,v in enumerate(row): ws.cell(r,j+1,v)
            crit=''.join(f',{R({"month":"B","region":"C","category":"D"}[h])},{openpyxl.utils.get_column_letter(j+1)}{r}' for j,h in enumerate(dims))
            col=lambda o:openpyxl.utils.get_column_letter(k+o)
            f=[f'=SUMIFS({R("H")}{crit})',f'=SUMIFS({R("J")}{crit})',f'=IF({col(1)}{r}=0,"N/A",{col(2)}{r}/{col(1)}{r})',
               f'=IF({col(5)}{r}=0,"N/A",{col(6)}{r}/{col(5)}{r})',f'=COUNTIFS({R("F")},1{crit})',f'=COUNTIFS({R("F")},1,{R("G")},1{crit})']
            for o,x in enumerate(f):
                cell=ws.cell(r,k+1+o,x); cell.number_format=['#,##0.00','#,##0.00','0.0%','0.0%','0','0'][o]
    hdr=next(r for r in range(1,T.max_row+1) if T.cell(r,1).value=='month')
    table(T,hdr,['month','region','category'],[[m,g,c_] for m in months for g in regs for c_ in cats])
    T.title='Month_Region_Category'
    for name,dims,rows in [('By_Month',['month'],[[m] for m in months]),('By_Category',['category'],[[x] for x in cats]),
      ('By_Region',['region'],[[x] for x in regs]),('Month_Category',['month','category'],[[m,x] for m in months for x in cats])]:
        table(wb.create_sheet(name),1,dims,rows)
    s=wb.create_sheet('Summary',0); s.append(['Measure','Value'])
    items=[('Input rows',f'=COUNTA(Raw!A2:A{L})'),*[(x,f'=COUNTIF({R("E")},"{x}")') for x in ['Duplicate','Invalid date','Missing price','Missing quantity/cost','Constraint violation','Valid']],
      ('Reconciliation difference (rows)','=B2-SUM(B3:B8)'),('Returned valid rows',f'=SUM({R("G")})'),('Net sales',f'=SUM({R("H")})'),('Cost',f'=SUM({R("I")})'),
      ('Gross profit',f'=SUM({R("J")})'),('Gross margin %','=IF(B11=0,"N/A",B13/B11)'),('Return rate','=IF(B8=0,"N/A",B10/B8)'),
      ('Net sales check: monthly total minus overall',f'=ROUND(SUM(By_Month!B2:B{len(months)+1})-B11,2)')]
    for x in items: s.append(list(x))
    for r in (11,12,13,16): s.cell(r,2).number_format='#,##0.00'
    for r in (14,15): s.cell(r,2).number_format='0.0%'
    m=wb['By_Month']; ch=BarChart(); ch.title='Net sales and gross profit by month'; ch.roundedCorners=False
    ch.add_data(Reference(m,min_col=2,max_col=3,min_row=1,max_row=len(months)+1),titles_from_data=True)
    ch.set_categories(Reference(m,min_col=1,min_row=2,max_row=len(months)+1)); ch.x_axis.delete=False; ch.y_axis.delete=False
    ch.title.overlay=False; ch.legend.overlay=False; ch.width=18; s.add_chart(ch,'D2')
    for ws in wb.worksheets:
        h=hdr if ws.title=='Month_Region_Category' else 1
        for cell in ws[h]:
            if cell.value: cell.font=Font(name='Arial',bold=True,color='FFFFFF'); cell.fill=PatternFill('solid',fgColor='1F3864')
        for i in range(1,11): ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=18
        ws.freeze_panes=f'A{h+1}'
        for row in ws.iter_rows(min_row=h+1):
            for cell in row: cell.font=Font(name='Arial')
    s.column_dimensions['A'].width=45
    wb.save(out)
    print(subprocess.run(['python','/mnt/skills/public/xlsx/scripts/recalc.py',out,'120'],capture_output=True,text=True).stdout)
if __name__=='__main__': build(*sys.argv[1:])
