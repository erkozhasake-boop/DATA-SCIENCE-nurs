from flask import Flask, render_template, request, redirect, url_for, flash, send_file
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from pathlib import Path
from threading import RLock
from io import BytesIO
import os, re
from copy import copy

app = Flask(__name__)
app.secret_key = os.environ.get('AUTOFLOW_SECRET', 'local-autoflow-demo-change-for-deployment')
ROOT = Path(__file__).resolve().parent
FILE = ROOT / 'data.xlsx'
LOCK = RLock()
PRICE_FILE = ROOT / 'prices.py'
MONTHS = ['Қаңтар','Ақпан','Наурыз','Сәуір','Мамыр','Маусым','Шілде','Тамыз','Қыркүйек','Қазан','Қараша','Желтоқсан']
CAR_FIELDS = ['id','brand','model','year','body','engine','mileage','transmission','stock','buy','sell','demand']
MONEY = '#,##0 "₸";[Red](#,##0 "₸");-'

def num(v, integer=False):
    value = float(str(v or 0).replace(' ','').replace(',','.'))
    if value < 0 or value > 10**13: raise ValueError('Теріс немесе тым үлкен мән енгізілді')
    return int(value) if integer else round(value,2)

def read():
    return load_workbook(FILE)

def cars(w):
    s=w['Автомобильдер']; out=[]
    for r in range(5,s.max_row+1):
        ident=s.cell(r,1).value
        if not ident or str(ident).strip().upper().startswith('ЖЫЛДЫҚ ЖИЫНТЫҚ'): continue
        d={k:s.cell(r,i+1).value for i,k in enumerate(CAR_FIELDS)}
        if not d['brand'] or not d['model']: continue
        d['brand']=str(d['brand']).strip();d['model']=str(d['model']).strip()
        d['row']=r
        for k in ['stock','buy','sell','demand']:
            try: d[k]=float(d[k] or 0)
            except (ValueError, TypeError):
                # A formula or malformed input is not a valid car record.
                d=None;break
        if d is None: continue
        out.append(d)
    return out

def expenses(w):
    s=w['Шығындар']; out=[]
    for r in range(5,s.max_row+1):
        name=s.cell(r,1).value
        if not name or 'БАРЛЫҚ' in str(name).upper() or not isinstance(s.cell(r,2).value,(int,float)): continue
        out.append({'row':r,'name':str(name),'monthly':float(s.cell(r,2).value or 0)})
    return out

def sales(w):
    if 'Сатылымдар' not in w: return []
    s=w['Сатылымдар']; out=[]
    for r in range(2,s.max_row+1):
        if s.cell(r,1).value:
            out.append({'row':r,'date':str(s.cell(r,1).value),'id':s.cell(r,2).value,'car':s.cell(r,3).value,'qty':int(s.cell(r,4).value or 0),'price':float(s.cell(r,5).value or 0),'cost':float(s.cell(r,6).value or 0),'revenue':float(s.cell(r,4).value or 0)*float(s.cell(r,5).value or 0),'profit':float(s.cell(r,4).value or 0)*(float(s.cell(r,5).value or 0)-float(s.cell(r,6).value or 0))})
    return out

def setup(w):
    if 'Сатылымдар' not in w:
        s=w.create_sheet('Сатылымдар')
        s.append(['Күні','Автомобиль ID','Автомобиль','Саны','Сату бағасы (₸)','Сатып алу бағасы (₸)','Табыс (₸)','Жалпы пайда (₸)'])
        s.freeze_panes='A2'; s.auto_filter.ref='A1:H1'
        for c in s[1]: c.fill=PatternFill('solid',fgColor='17263B');c.font=Font(color='FFFFFF',bold=True);c.alignment=Alignment(wrap_text=True)
        for col,width in {'A':17,'B':18,'C':30,'D':12,'E':23,'F':25,'G':23,'H':23}.items(): s.column_dimensions[col].width=width
    if 'Баптаулар' not in w:
        s=w.create_sheet('Баптаулар');s.append(['Көрсеткіш','Мән','Түсіндірме']);s.append(['КТС мөлшерлемесі',0.20,'Оқу үлгісіне арналған, нақты салық базасы бөлек анықталады']);s.append(['Есеп түрі','Болжам','Жылдық сұраныс нақты сатылым емес'])
        s.column_dimensions['A'].width=30;s.column_dimensions['B'].width=20;s.column_dimensions['C'].width=75
    # Original summary values are retained only through formulas, never duplicated as hardcoded totals.
    s=w['Автомобильдер']
    for c in cars(w):
        r=c['row']
        s.cell(r,13,f'=L{r}*K{r}');s.cell(r,14,f'=L{r}*J{r}');s.cell(r,15,f'=M{r}-N{r}');s.cell(r,16,f'=IFERROR(O{r}/M{r},0)')
    summary_row=next((r for r in range(5,s.max_row+1) if str(s.cell(r,1).value or '').strip().upper().startswith('ЖЫЛДЫҚ ЖИЫНТЫҚ')),None)
    if summary_row:
        for col in (9,12,13,14,15):
            letter=get_column_letter(col)
            s.cell(summary_row,col,f'=SUM({letter}5:{letter}{summary_row-1})')
    e=w['Шығындар']; rows=expenses(w)
    for x in rows: e.cell(x['row'],3,f'=B{x["row"]}*12')
    totalrow=next((r for r in range(5,e.max_row+1) if 'БАРЛЫҚ' in str(e.cell(r,1).value or '').upper()),None)
    if totalrow:
        e.cell(totalrow,2,f'=SUM(B5:B{totalrow-1})');e.cell(totalrow,3,f'=SUM(C5:C{totalrow-1})')
    q=w['Қорытынды']
    last=max([c['row'] for c in cars(w)],default=4)
    rev=f"SUM('Автомобильдер'!M5:M{last})"
    cost=f"SUM('Автомобильдер'!N5:N{last})"
    op=f"'Шығындар'!C{totalrow}" if totalrow else '0'
    qform={
      5:f"=SUM('Автомобильдер'!I5:I{last})",
      6:f"=SUMPRODUCT('Автомобильдер'!I5:I{last},'Автомобильдер'!J5:J{last})",
      7:f"=SUM('Автомобильдер'!L5:L{last})",
      8:f'={rev}',9:f'={cost}',10:'=B8-B9',11:f'={op}',
      12:'=B9+B11',13:'=B8-B12',14:'=IFERROR(B13/B8,0)',
      15:"='Баптаулар'!B2",16:'=MAX(0,B13)*B15',17:'=B12+B16',
      18:'=B8-B17',19:'=IFERROR(B18/B8,0)'}
    notes={5:'Автомобильдер парағы: қор сандарының қосындысы',6:'Қор саны × сатып алу бағасы',7:'Жылдық сұраныстар қосындысы (болжам)',8:'Жылдық сұраныс × сату бағасы',9:'Жылдық сұраныс × сатып алу бағасы',10:'Жылдық табыс − сатып алу шығыны',11:'Айлық операциялық шығындар × 12',12:'Сатып алу шығыны + операциялық шығын',13:'Жылдық табыс − барлық шығын',14:'Салыққа дейінгі пайда / табыс',15:'Баптаулар парағындағы есептік КТС',16:'MAX(0, салыққа дейінгі пайда) × КТС',17:'Барлық шығын + КТС',18:'Жылдық табыс − салықпен барлық шығын',19:'Есептік таза пайда / жылдық табыс'}
    for r,formula in qform.items():
        q.cell(r,2,formula);q.cell(r,3,notes[r])
        if r in (14,15,19):q.cell(r,2).number_format='0.00%'
        else:q.cell(r,2).number_format=MONEY
    q.column_dimensions['C'].width=58
    m=w['Айлық талдау']
    for r in range(5,17):
        m.cell(r,2,f'=SUM(\'Автомобильдер\'!M5:M{last})/12');m.cell(r,3,f'=SUM(\'Автомобильдер\'!N5:N{last})/12');m.cell(r,4,f'=\'Шығындар\'!C{totalrow}/12' if totalrow else '=0');m.cell(r,5,f'=B{r}-C{r}-D{r}');m.cell(r,6,f'=IFERROR(E{r}/B{r},0)')
    # Monthly total remains a formula, never a hardcoded duplicate.
    for col in range(2,6):
        letter=get_column_letter(col)
        m.cell(17,col,f'=SUM({letter}5:{letter}16)')
    m.cell(17,6,'=IFERROR(E17/B17,0)')
    # Last month balances rounding against annual totals.
    for col,source in ((2,8),(3,9),(4,11)):
        letter=get_column_letter(col)
        m.cell(16,col,f'=\'Қорытынды\'!B{source}-SUM({letter}5:{letter}15)')
    return w

def format_excel(w):
    for sheet in w:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                font = copy(cell.font)
                font.sz = 24
                cell.font = font
                alignment = copy(cell.alignment)
                alignment.wrap_text = True
                cell.alignment = alignment
            if any(c.value is not None for c in row):
                sheet.row_dimensions[row[0].row].height = max(sheet.row_dimensions[row[0].row].height or 0, 65)
        for col in range(1, sheet.max_column + 1):
            dim = sheet.column_dimensions[get_column_letter(col)]
            dim.width = max(dim.width or 0, 30)
        if sheet.title == 'Қорытынды':
            sheet.column_dimensions['C'].width = 85
            for r in range(5,20):
                sheet.row_dimensions[r].height = 95

def save(w):
    setup(w)
    format_excel(w)
    prices = {str(c['id']): {'brand': c['brand'], 'model': c['model'], 'buy': c['buy'], 'sell': c['sell']} for c in cars(w)}
    from pprint import pformat
    source = '# -*- coding: utf-8 -*-\n# Auto-generated from data.xlsx; do not edit manually.\nPRICES = ' + pformat(prices, sort_dicts=True, width=100) + '\n'
    tmp=FILE.with_suffix('.tmp.xlsx')
    price_tmp=PRICE_FILE.with_suffix('.tmp')
    w.save(tmp)
    price_tmp.write_text(source, encoding='utf-8')
    os.replace(tmp,FILE)
    os.replace(price_tmp,PRICE_FILE)


def metrics(w):
    cc=cars(w); ee=expenses(w); ss=sales(w)
    rev=sum(c['sell']*c['demand'] for c in cc); cost=sum(c['buy']*c['demand'] for c in cc); ops=sum(x['monthly']*12 for x in ee)
    pre=rev-cost-ops; tax=max(pre,0)*float(w['Баптаулар']['B2'].value or 0)
    if 'Баптаулар' not in w: setup(w)
    return {'cars':len(cc),'stock':sum(c['stock'] for c in cc),'demand':sum(c['demand'] for c in cc),'revenue':rev,'cost':cost,'ops':ops,'pre':pre,'tax':tax,'net':pre-tax,'margin':(pre-tax)/rev*100 if rev else 0,'sales_count':len(ss),'actual_revenue':sum(x['revenue'] for x in ss),'actual_profit':sum(x['profit'] for x in ss)}

@app.template_filter('money')
def money(v): return f'{float(v or 0):,.0f}'.replace(',',' ')+' ₸'

@app.route('/')
def home():
    with LOCK:
        w=read();return render_template('index.html',page='dashboard',m=metrics(w),cars=cars(w)[:6],expenses=expenses(w),sales=sales(w)[-5:][::-1],months=MONTHS)

@app.route('/cars')
def car_page():
    with LOCK:
        w=read();query=request.args.get('q','').strip().lower();allcars=cars(w)
        if query: allcars=[c for c in allcars if query in (str(c['brand'])+' '+str(c['model'])+' '+str(c['id'])).lower()]
        return render_template('index.html',page='cars',cars=allcars,q=query,m=metrics(w))

@app.route('/cars/save',methods=['POST'])
def car_save():
    try:
        with LOCK:
            w=read();s=w['Автомобильдер'];existing=cars(w)
            ident=request.form.get('id','').strip().upper()
            if not ident: ident=f'A{max([int(re.sub("[^0-9]","",str(c["id"])) or 0) for c in existing]+[0])+1:03d}'
            if not re.fullmatch(r'[A-Z0-9_-]{2,20}',ident): raise ValueError('ID пішімі дұрыс емес')
            found=next((c for c in existing if str(c['id'])==ident),None)
            if found:
                r=found['row']
            else:
                summary=next((i for i in range(5,s.max_row+1) if str(s.cell(i,1).value or '').strip().upper().startswith('ЖЫЛДЫҚ ЖИЫНТЫҚ')),None)
                if summary:
                    s.insert_rows(summary)
                    r=summary
                else:
                    r=s.max_row+1
            values=[ident,request.form['brand'].strip(),request.form['model'].strip(),num(request.form['year'],True),request.form.get('body','').strip(),request.form.get('engine','').strip(),num(request.form.get('mileage'),True),request.form.get('transmission','').strip(),num(request.form['stock'],True),num(request.form['buy']),num(request.form['sell']),num(request.form['demand'],True)]
            if not values[1] or not values[2] or not 1950<=values[3]<=2100: raise ValueError('Марка, модель немесе жыл қате')
            for i,v in enumerate(values,1): s.cell(r,i,v)
            save(w)
        flash('Автомобиль Excel және Python (prices.py) файлдарына сақталды','success')
    except (ValueError,KeyError,PermissionError) as ex: flash(str(ex),'error')
    return redirect(url_for('car_page'))

@app.route('/cars/delete/<ident>',methods=['POST'])
def car_delete(ident):
    with LOCK:
        w=read();found=next((c for c in cars(w) if str(c['id'])==ident),None)
        if found:
            if any(str(x['id'])==ident for x in sales(w)): flash('Бұл автомобильге сатылым тіркелген, өшіруге болмайды','error')
            else: w['Автомобильдер'].delete_rows(found['row']);save(w);flash('Автомобиль өшірілді','success')
    return redirect(url_for('car_page'))

@app.route('/expenses')
def expense_page():
    with LOCK:
        w=read();return render_template('index.html',page='expenses',expenses=expenses(w),m=metrics(w))

@app.route('/expenses/save',methods=['POST'])
def expense_save():
    try:
        with LOCK:
            w=read();s=w['Шығындар'];name=request.form['name'].strip();amount=num(request.form['monthly'])
            if not name: raise ValueError('Шығын атауы қажет')
            row=request.form.get('row','').strip()
            if row:
                r=int(row)
                if r not in [x['row'] for x in expenses(w)]: raise ValueError('Шығын табылмады')
            else:
                total=next((r for r in range(5,s.max_row+1) if 'БАРЛЫҚ' in str(s.cell(r,1).value or '').upper()),s.max_row+1)
                s.insert_rows(total);r=total
            s.cell(r,1,name);s.cell(r,2,amount);save(w)
        flash('Шығын Excel файлына сақталды','success')
    except (ValueError,KeyError,PermissionError) as ex: flash(str(ex),'error')
    return redirect(url_for('expense_page'))

@app.route('/expenses/delete/<int:row>',methods=['POST'])
def expense_delete(row):
    with LOCK:
        w=read()
        if row in [x['row'] for x in expenses(w)]:w['Шығындар'].delete_rows(row);save(w);flash('Шығын өшірілді','success')
    return redirect(url_for('expense_page'))

@app.route('/sales')
def sales_page():
    with LOCK:
        w=read();return render_template('index.html',page='sales',cars=cars(w),sales=sales(w)[::-1],m=metrics(w),today=date.today().isoformat())

@app.route('/sales/save',methods=['POST'])
def sale_save():
    try:
        with LOCK:
            w=read();ident=request.form['car_id'];c=next((x for x in cars(w) if str(x['id'])==ident),None)
            if not c: raise ValueError('Автомобиль табылмады')
            qty=num(request.form['qty'],True);price=num(request.form['price'])
            if qty<1 or qty>c['stock']:raise ValueError('Қоймада жеткілікті автомобиль жоқ')
            day=date.fromisoformat(request.form['date']).isoformat()
            s=w['Сатылымдар'];r=s.max_row+1
            for i,v in enumerate([day,ident,f'{c["brand"]} {c["model"]}',qty,price,c['buy'],f'=D{r}*E{r}',f'=G{r}-D{r}*F{r}'],1):s.cell(r,i,v)
            w['Автомобильдер'].cell(c['row'],9,int(c['stock'])-qty)
            save(w)
        flash('Сатылым сақталды, қойма саны азайтылды және Excel жаңартылды','success')
    except (ValueError,KeyError,PermissionError) as ex:flash(str(ex),'error')
    return redirect(url_for('sales_page'))

@app.route('/analytics')
def analytics():
    with LOCK:
        w=read();return render_template('index.html',page='analytics',m=metrics(w),months=MONTHS,sales=sales(w),expenses=expenses(w))

@app.route('/excel')
def excel_page():
    with LOCK:
        w=read();return render_template('index.html',page='excel',m=metrics(w),sheets=[{'name':s.title,'rows':s.max_row} for s in w])

@app.route('/excel/download')
def excel_download():
    with LOCK:
        data=FILE.read_bytes()
    return send_file(BytesIO(data),as_attachment=True,download_name='AutoFlow_esep.xlsx',mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/python/download')
def python_download():
    with LOCK:
        data=PRICE_FILE.read_bytes()
    return send_file(BytesIO(data),as_attachment=True,download_name='prices.py',mimetype='text/x-python')

@app.route('/settings/tax',methods=['POST'])
def tax_save():
    try:
        rate=num(request.form['tax_rate'])
        if rate>100:raise ValueError('Мөлшерлеме 100%-дан аспауы тиіс')
        with LOCK:
            w=read();w['Баптаулар']['B2']=rate/100;save(w)
        flash('Салық мөлшерлемесі сақталды','success')
    except (ValueError,KeyError,PermissionError) as ex:flash(str(ex),'error')
    return redirect(url_for('excel_page'))

with LOCK:
    initial=read();save(initial)
if __name__=='__main__':app.run(debug=True,host='127.0.0.1',port=5000)
