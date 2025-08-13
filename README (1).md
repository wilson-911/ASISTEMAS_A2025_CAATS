
# CAATs Auditor App (versión robusta)

Incluye validaciones de lectura y formatos .csv / .xlsx. Evita .xls a menos que instales `xlrd==1.2.0`.

## Uso local
pip install -r requirements.txt
streamlit run app.py

## Datos mínimos por módulo
- Facturas: invoice_id, supplier, date, amount
- A/B: txn_id, amount (ideal: date, account)
- Logs: timestamp, user
- Timesheets: employee_id, date, overtime_hours
- Aprobaciones: employee_id, date, approved_overtime_hours, approved
