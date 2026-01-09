from flask import Flask,render_template,request,redirect,url_for,send_file,make_response
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func
import pandas as pd
import io
from fpdf import FPDF

app=Flask(__name__)

#DataBase
app.config['SQLALCHEMY_DATABASE_URI']='mysql+pymysql://root:ruban%40rukesh@localhost/expense_db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS']=False
db=SQLAlchemy(app)


class Expense(db.Model):
    expense_id=db.Column(db.Integer,primary_key=True)
    date=db.Column(db.String(20),nullable=False)
    category=db.Column(db.String(50),nullable=False)
    amount=db.Column(db.Float,nullable=False)
    description=db.Column(db.String(200))
    payment_mode=db.Column(db.String(50))
    merchant_name=db.Column(db.String(100))
    location=db.Column(db.String(100))
    notes=db.Column(db.Text)
    created_by=db.Column(db.String(50))

with app.app_context():
    db.create_all()

@app.route('/')
def index():
    all_expenses=Expense.query.order_by(Expense.date.desc()).all()
    summary=db.session.query(Expense.category,func.sum(Expense.amount)).group_by(Expense.category).all()
    return render_template('index.html',expenses=all_expenses,summary=summary)

@app.route('/add_page')
def add_page():
    return render_template('add.html')

@app.route('/add',methods=['POST'])
def add_expense():
    new_data=Expense(
        date=request.form['date'],
        category=request.form['category'],
        amount=float(request.form['amount']),
        description=request.form.get('description'),
        payment_mode=request.form.get('payment_mode'),
        merchant_name=request.form.get('merchant_name'),
        location=request.form.get('location'),
        notes=request.form.get('notes'),
        created_by=request.form.get('created_by')
    )
    db.session.add(new_data)
    db.session.commit()
    return redirect(url_for('index'))

@app.route('/edit/<int:id>',methods=['GET', 'POST'])
def edit_expense(id):
    e=Expense.query.get_or_404(id)
    if request.method=='POST':
        e.date=request.form['date']
        e.category=request.form['category']
        e.amount=float(request.form['amount'])
        e.description=request.form.get('description')
        e.payment_mode=request.form.get('payment_mode')
        e.merchant_name=request.form.get('merchant_name')
        e.location=request.form.get('location')
        e.notes=request.form.get('notes')
        e.created_by=request.form.get('created_by')
        
        db.session.commit()
        return redirect('/')
    return render_template('edit_page.html',e=e)

@app.route('/delete/<int:id>')
def delete_expense(id):
    expense=Expense.query.get_or_404(id)
    db.session.delete(expense)
    db.session.commit()
    return redirect(url_for('index'))


@app.route('/report/excel')
def export_excel():
    try:
        expenses=Expense.query.all()
        data = [{
            "ID":e.expense_id,"Date":e.date,"Category":e.category, 
            "Amount":e.amount,"Description":e.description,"Payment Mode":e.payment_mode,
            "Merchant":e.merchant_name,"Location":e.location,"Notes":e.notes,"Created By":e.created_by
        } for e in expenses]
        
        df=pd.DataFrame(data)
        output=io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer,index=False,sheet_name='Expenses')
        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="expense_report.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as err:
        return f"Excel Error:{str(err)}"
@app.route('/report/pdf')
def export_pdf():
    try:
        expenses = Expense.query.all()
        pdf=FPDF('L','mm','A4')
        pdf.add_page()
        pdf.set_font("Arial",'B',10)
        
        headers=['ID','Date','Category','Amt','Desc','Mode','Merchant','Place','Notes','User']
        widths=[10,25,30,20,40,30,35,30,35,25]
        
        for i in range(len(headers)):
            pdf.cell(widths[i],10,headers[i],border=1,align='C')
        pdf.ln()
        
        pdf.set_font("Arial",'',8)
        for e in expenses:
            pdf.cell(widths[0],10,str(e.expense_id),border=1)
            pdf.cell(widths[1],10,str(e.date),border=1)
            pdf.cell(widths[2],10,str(e.category)[:15],border=1)
            pdf.cell(widths[3],10,str(e.amount),border=1)
            pdf.cell(widths[4],10,(str(e.description)[:20] if e.description else ""),border=1)
            pdf.cell(widths[5],10,(str(e.payment_mode) if e.payment_mode else ""),border=1)
            pdf.cell(widths[6],10,(str(e.merchant_name)[:15] if e.merchant_name else ""),border=1)
            pdf.cell(widths[7],10,(str(e.location)[:15] if e.location else ""),border=1)
            pdf.cell(widths[8],10,(str(e.notes)[:20] if e.notes else ""),border=1)
            pdf.cell(widths[9],10,(str(e.created_by) if e.created_by else ""),border=1)
            pdf.ln()
        
        pdf_output=pdf.output(dest='S')
        response=make_response(pdf_output.encode('latin-1'))
        response.headers['Content-Type']='application/pdf'
        response.headers['Content-Disposition']='attachment;filename=expense_report.pdf'
        return response
        
    except Exception as err:
        return f"PDF Error:{str(err)}"

if __name__=='__main__':
    app.run(debug=True)