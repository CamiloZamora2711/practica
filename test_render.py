import os
import traceback
from app import app
from flask import render_template, flash

if __name__ == '__main__':
    with app.test_request_context():
        flash('Test message', 'success')
        try:
            rendered = render_template('index.html', 
                usuarios=['User1'],
                registros=[{'id': 1, 'Usuario': 'User1', 'Cantidad': 10, 'Servicio': 'Impresión', 'Tipo de Hoja': 'Oficio', 'Fecha': '2024-03-18'}],
                fechas_grafico=['18/03/2026'],
                datos_impresion=[10],
                datos_fotocopia=[0],
                datos_escaner=[0],
                datos_resmas=[0],
                total_impresiones_hoy=10,
                filtro_usuario='',
                filtro_fecha_inicio='',
                filtro_fecha_fin='',
                filtro_servicio='',
                total_filtrado=10,
                cantidades_por_servicio={'Impresión': 10},
                servicio_mas_usado='Impresión'
            )
            print("RENDER SUCCESS")
        except Exception as e:
            print(f"RENDER ERROR: {e}")
            traceback.print_exc()
