from app import db, RegistroImpresion, app
from datetime import datetime

with app.app_context():
    registros = RegistroImpresion.query.all()
    print(f"Checking {len(registros)} records...")
    for r in registros:
        try:
            datetime.strptime(r.fecha, '%d-%m-%y')
        except ValueError:
            print(f"BAD DATE: ID={r.id}, Usuario={r.usuario}, Fecha={r.fecha}")
    print("Check complete.")
