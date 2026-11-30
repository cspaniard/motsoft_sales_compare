# -*- coding: utf-8 -*-
{
    'name': 'Motsoft - Comparativa de ventas por producto',
    'summary': 'Exporta a XLSX una comparativa de unidades vendidas por producto (año seleccionado vs. anterior)',
    'description': """
Comparativa de ventas por producto (XLSX)
=========================================

Asistente que genera un informe en Excel (.xlsx) comparando las unidades
vendidas por producto entre el año de estudio y el año anterior.

Características
---------------
* Origen de datos: pedidos de venta confirmados (estados "Pedido de venta"
  y "Bloqueado") de la empresa seleccionada.
* Comparativa anual, trimestral o mensual, con columna de total acumulado.
* Agrupación por dirección de entrega o por nombre del cliente.
* Columnas opcionales de diferencia en unidades y diferencia porcentual.
* Filtros por direcciones de cliente y por comerciales (vacío = todos).
* Subtotales por cliente/dirección y TOTAL GENERAL al final.
* Las fechas se asignan al periodo según la zona horaria del usuario.
* Colores opcionales (verde para incrementos, rojo para descensos).
* Formato Arial 11, cabeceras fijas, orientación horizontal y repetición de
  la cabecera al imprimir.
* Nombres sin acentos (se conserva la ñ) para mayor compatibilidad.

Uso
---
Ventas > Informes > Comparativa de ventas por producto. Elija la
configuración y pulse "Exportar" para descargar el archivo.    
    """,

    'author': 'Motsoft',
    'website': "",

    # Categories can be used to filter modules in modules listing
    # Check https://github.com/odoo/odoo/blob/15.0/odoo/addons/base/data/ir_module_category_data.xml
    # for the full list
    'category': 'Sales',
    'version': '15.0.8.0',
    'depends': [
        'sale'
    ],
    'external_dependencies': {'python': ['xlsxwriter']},

    'data': [
        'security/ir.model.access.csv',
        'wizard/sales_compare_wizard_views.xml',
    ],
    'license': 'LGPL-3',
    'installable': True,
    'application': False,
}
