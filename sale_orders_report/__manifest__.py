{
    'name': 'تقرير أوامر البيع والتسليم والفواتير',
    'name_ar': 'تقرير أوامر البيع والتسليم والفواتير',
    'summary': 'تقرير يجمع أوامر البيع وحالة التسليم وقيمة الأمر والمفوتر والمتبقي',
    'version': '20.0.1.0.0',
    'category': 'Sales/Sales',
    'author': 'Omar',
    'license': 'LGPL-3',
    'depends': ['sale_management', 'sale_stock'],
    'data': [
        'security/ir.model.access.csv',
        'security/security.xml',
        'views/sale_orders_report_views.xml',
    ],
    'installable': True,
    'application': False,
}
