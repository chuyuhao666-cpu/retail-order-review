"""Run with Python 3.10+ and openpyxl. Inputs stay local; results are aggregate only."""
from pathlib import Path
from decimal import Decimal
from hashlib import sha256
from zipfile import ZipFile
from urllib.request import urlopen
from io import BytesIO
import csv, sqlite3
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.chart import LineChart, Reference
from openpyxl.utils import get_column_letter

ROOT=Path(__file__).resolve().parent
DATA=ROOT/'data'/'Online Retail.xlsx'
OUT=ROOT
URL='https://archive.ics.uci.edu/static/public/352/online+retail.zip'
SHA='43465a06f2ccf7c8b5bd2892bc7defb52f97487934fe93b16ae4c3936424676d'

def source():
    if not DATA.exists():
        DATA.parent.mkdir(exist_ok=True)
        with urlopen(URL,timeout=120) as resp, ZipFile(BytesIO(resp.read())) as z:
            raw=z.read('Online Retail.xlsx')
        if sha256(raw).hexdigest()!=SHA: raise ValueError('UCI file changed; review the source before using it.')
        DATA.write_bytes(raw)
    if sha256(DATA.read_bytes()).hexdigest()!=SHA: raise ValueError('Unexpected source file. Check data/Online Retail.xlsx')

def read_rows(sheet):
    # 只导入必要字段，不读取客户身份进行分组。保留三位小数的原始单价。
    for inv,_,_,qty,ts,price,_,country in sheet.iter_rows(min_row=2,values_only=True,max_col=8):
        milli=Decimal(str(price))*1000
        assert milli==int(milli) and int(qty)==qty
        yield (ts.strftime('%Y-%m'),str(inv or '').strip(),int(qty),int(milli),country)

def analyse():
    source(); db=sqlite3.connect(':memory:')
    db.execute('CREATE TABLE lines(month TEXT, invoice TEXT, qty INTEGER, price_m INTEGER, country TEXT)')
    wb=load_workbook(DATA,read_only=True,data_only=True)
    db.executemany('INSERT INTO lines VALUES (?,?,?,?,?)',read_rows(wb.worksheets[0])); wb.close()
    db.executescript((ROOT/'analysis.sql').read_text(encoding='utf-8'))
    detail=db.execute('SELECT * FROM monthly JOIN comparison USING(month) ORDER BY month').fetchall()
    total=db.execute('SELECT COUNT(*) FROM lines').fetchone()[0]
    uk=db.execute('SELECT COUNT(*) FROM scope').fetchone()[0]
    # 交叉核验：直接从明细层去重计数、加总，不经过订单视图。
    checks=db.execute("""SELECT month,COUNT(DISTINCT invoice),SUM(qty*price_m),COUNT(*)
        FROM lines WHERE country='United Kingdom' AND month BETWEEN '2011-01' AND '2011-11'
        AND invoice!='' AND lower(substr(invoice,1,1))!='c' AND qty>0 AND price_m>0
        GROUP BY month ORDER BY month""").fetchall()
    assert total==541909 and [r[0] for r in detail]==[f'2011-{i:02}' for i in range(1,12)]
    assert checks==[(r[0],r[1],r[2],r[5]) for r in detail]
    assert not db.execute('SELECT invoice FROM orders GROUP BY invoice HAVING COUNT(*)>1').fetchone()
    db.close()
    def gbp(m): return round(m/1000,3)
    rows=[[m,n,gbp(s),gbp(a),gbp(mx),l,nt,gbp(st),gbp(at)] for m,n,s,a,mx,l,nt,st,at in detail]
    flows=[['全表明细',total],['英国且 2011 年 1—11 月',uk],['满足正向条件的明细',sum(r[5] for r in rows)],['范围内未纳入的明细',uk-sum(r[5] for r in rows)],['有效订单（发票去重）',sum(r[1] for r in rows)]]
    changes=[]
    for label,n,s in [('全量正向订单',1,2),('每月各去最大一单',6,7)]:
        x,y=detail[-2:]; a0=x[s]/x[n]; a1=y[s]/y[n]
        volume=(y[n]-x[n])*a0; value=y[n]*(a1-a0)
        assert abs(volume+value-(y[s]-x[s]))<0.001
        changes.append([label,y[s]/x[s]-1,y[n]/x[n]-1,a1/a0-1,gbp(y[s]-x[s]),gbp(volume),gbp(value)])
    return rows,flows,changes

def export(rows,flows,changes):
    OUT.mkdir(exist_ok=True); wb=Workbook();wb.remove(wb.active)
    tables=[('monthly','月度指标',['月份','订单数','正向金额 £','客单价 £','最大一单 £','有效明细行','去大单后订单数','去大单后金额 £','去大单后客单价 £'],rows),('bridge','环比拆解',['口径（11月对10月）','金额环比','订单数环比','客单价环比','金额变化 £','订单数贡献 £','客单价贡献 £'],changes),('audit','核对',['口径','数量'],flows)]
    for key,title,cols,items in tables:
        with (OUT/(key+'.csv')).open('w',encoding='utf-8-sig',newline='') as f:
            writer=csv.writer(f);writer.writerow(cols);writer.writerows(items)
        sh=wb.create_sheet(title);sh.append(cols)
        for item in items:sh.append(item)
        sh.freeze_panes='B2';sh.sheet_view.showGridLines=False;sh.auto_filter.ref=sh.dimensions
        for j in range(1,len(cols)+1):sh.column_dimensions[get_column_letter(j)].width=(34 if key=='audit' else 24) if j==1 else 21
        for i,row in enumerate(sh,1):
            sh.row_dimensions[i].height=24
            for j,c in enumerate(row,1):
                c.font=Font(name='微软雅黑',size=10,bold=(i==1),color='FFFFFF' if i==1 else '18344B');c.alignment=Alignment(horizontal='center',vertical='center')
                c.fill=PatternFill('solid',fgColor='163C58' if i==1 else ('D8F2EA' if key=='monthly' and i>10 else ('EEF4F8' if i%2==0 else 'FFFFFF')))
                if i>1 and j>1:c.number_format='0.00%' if key=='bridge' and j<=4 else ('#,##0' if key=='audit' or (key=='monthly' and j in [2,6,7]) else '#,##0.00')
        if key=='monthly':
            for col,anchor in [(2,'A15'),(4,'F15')]:
                chart=LineChart();chart.title=cols[col-1]+' · 2011 年 1–11 月';chart.legend=None;chart.height=7;chart.width=15
                chart.add_data(Reference(sh,min_col=col,min_row=1,max_row=12),titles_from_data=True);chart.set_categories(Reference(sh,min_col=1,min_row=2,max_row=12));sh.add_chart(chart,anchor)
        if key=='bridge':
            for i,t in enumerate(['先固定10月客单价，看订单数变化；再按11月订单量计算客单价变化。两项相加等于金额变化。','此为算术拆解，不代表因果关系。大单剔除仅作敏感性检查。','数据：Chen, D. (2015). Online Retail. UCI Machine Learning Repository. CC BY 4.0. https://doi.org/10.24432/C5BW33'],6):
                sh.merge_cells(start_row=i,end_row=i,start_column=1,end_column=7);sh.cell(i,1,t);sh.row_dimensions[i].height=24
    wb.save(OUT/'report.xlsx'); test=load_workbook(OUT/'report.xlsx');assert len(test.worksheets[0]._charts)==2
    for sh,(_,_,cols,items) in zip(test,tables):
        assert sh.max_row==(8 if sh.title=='环比拆解' else len(items)+1) and sh.max_column==len(cols)
        assert [c.value for c in sh[1]]==cols
        for actual,expected in zip(sh.iter_rows(min_row=2,values_only=True),items):
            assert all(a==b or (isinstance(b,float) and abs(a-b)<1e-8) for a,b in zip(actual,expected))
    test.close()

if __name__=='__main__':
    data=analyse();export(*data);print(data[0][-2:]);print(data[1]);print(data[2]);print('Checks passed.')
