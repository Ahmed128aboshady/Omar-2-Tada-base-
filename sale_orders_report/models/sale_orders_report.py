import base64
import io

import xlsxwriter

from odoo import fields, models, tools


class SaleOrdersReport(models.Model):
    _name = 'sale.orders.report'
    _description = 'تقرير أوامر البيع والتسليم والفواتير'
    _auto = False
    _order = 'date_order desc, id desc'

    order_id = fields.Many2one('sale.order', string='أمر البيع', readonly=True)
    name = fields.Char(string='رقم الأمر', readonly=True)
    date_order = fields.Datetime(string='تاريخ الأمر', readonly=True)
    partner_id = fields.Many2one('res.partner', string='العميل', readonly=True)
    user_id = fields.Many2one('res.users', string='مندوب المبيعات', readonly=True)
    team_id = fields.Many2one('crm.team', string='فريق المبيعات', readonly=True)
    company_id = fields.Many2one('res.company', string='الشركة', readonly=True)
    currency_id = fields.Many2one('res.currency', string='العملة', readonly=True)
    state = fields.Selection([
        ('draft', 'عرض سعر'),
        ('sent', 'عرض سعر مرسل'),
        ('sale', 'أمر بيع'),
        ('cancel', 'ملغي'),
    ], string='حالة الأمر', readonly=True)
    delivered = fields.Selection([
        ('yes', 'تم التسليم بالكامل'),
        ('no', 'لم يتم التسليم بالكامل'),
    ], string='التسليم للعميل', readonly=True)
    delivery_status = fields.Selection([
        ('pending', 'لم يتم التسليم'),
        ('started', 'بدأ'),
        ('partial', 'تسليم جزئي'),
        ('full', 'تم التسليم'),
    ], string='حالة التسليم', readonly=True)
    invoice_status = fields.Selection([
        ('upselling', 'فرصة بيع إضافي'),
        ('invoiced', 'تمت الفوترة بالكامل'),
        ('to invoice', 'للفوترة'),
        ('no', 'لا يوجد ما يُفوتر'),
    ], string='حالة الفوترة', readonly=True)
    amount_untaxed = fields.Monetary(string='القيمة قبل الضريبة', readonly=True)
    amount_total = fields.Monetary(string='قيمة أمر البيع', readonly=True)
    invoiced_amount = fields.Monetary(string='المفوتر (فواتير مرحّلة)', readonly=True)
    to_invoice_amount = fields.Monetary(string='المتبقي للفوترة', readonly=True)
    invoice_count = fields.Integer(string='عدد الفواتير', readonly=True)

    def action_export_xlsx(self):
        """تصدير السجلات المحددة (أو كل نتائج الفلتر) إلى ملف Excel."""
        records = self.sudo().search([('id', 'in', self.ids)], order='date_order desc, id desc')
        sel = {
            name: dict(self._fields[name]._description_selection(self.env))
            for name in ('state', 'delivered', 'delivery_status', 'invoice_status')
        }

        output = io.BytesIO()
        wb = xlsxwriter.Workbook(output, {'in_memory': True})
        ws = wb.add_worksheet('تقرير أوامر البيع')
        ws.right_to_left()
        head = wb.add_format({'bold': True, 'bg_color': '#714B67', 'font_color': '#FFFFFF',
                              'border': 1, 'align': 'center'})
        money = wb.add_format({'num_format': '#,##0.00', 'border': 1})
        text = wb.add_format({'border': 1})
        total_fmt = wb.add_format({'bold': True, 'num_format': '#,##0.00', 'border': 1,
                                   'bg_color': '#F2F2F2'})
        total_lbl = wb.add_format({'bold': True, 'border': 1, 'bg_color': '#F2F2F2'})

        headers = ['رقم الأمر', 'التاريخ', 'العميل', 'المندوب', 'حالة الأمر',
                   'التسليم للعميل', 'حالة التسليم', 'حالة الفوترة', 'عدد الفواتير',
                   'العملة', 'القيمة قبل الضريبة', 'قيمة أمر البيع', 'المفوتر',
                   'المتبقي للفوترة']
        for col, title in enumerate(headers):
            ws.write(0, col, title, head)

        row = 0
        sums = [0.0, 0.0, 0.0, 0.0]
        for row, rec in enumerate(records, start=1):
            date = fields.Datetime.context_timestamp(self, rec.date_order).strftime('%Y-%m-%d %H:%M') \
                if rec.date_order else ''
            values = [
                rec.name or '', date, rec.partner_id.display_name or '',
                rec.user_id.name or '', sel['state'].get(rec.state, ''),
                sel['delivered'].get(rec.delivered, ''),
                sel['delivery_status'].get(rec.delivery_status, ''),
                sel['invoice_status'].get(rec.invoice_status, ''),
            ]
            for col, val in enumerate(values):
                ws.write(row, col, val, text)
            ws.write(row, 8, rec.invoice_count, text)
            ws.write(row, 9, rec.currency_id.name or '', text)
            nums = [rec.amount_untaxed, rec.amount_total, rec.invoiced_amount,
                    rec.to_invoice_amount]
            for i, num in enumerate(nums):
                ws.write_number(row, 10 + i, num, money)
                sums[i] += num

        total_row = row + 1
        ws.write(total_row, 0, 'الإجمالي', total_lbl)
        for col in range(1, 10):
            ws.write(total_row, col, '', total_lbl)
        for i, num in enumerate(sums):
            ws.write_number(total_row, 10 + i, num, total_fmt)

        ws.set_column(0, 0, 16)
        ws.set_column(1, 1, 18)
        ws.set_column(2, 3, 26)
        ws.set_column(4, 9, 18)
        ws.set_column(10, 13, 20)
        ws.freeze_panes(1, 0)
        wb.close()

        # حذف ملفات التصدير القديمة لنفس المستخدم ثم إنشاء الجديد
        self.env['ir.attachment'].search([
            ('res_model', '=', self._name),
            ('create_uid', '=', self.env.uid),
            ('name', '=like', 'تقرير_أوامر_البيع_%'),
        ]).unlink()
        filename = 'تقرير_أوامر_البيع_%s.xlsx' % fields.Date.context_today(self)
        attachment = self.env['ir.attachment'].create({
            'name': filename,
            'type': 'binary',
            'datas': base64.b64encode(output.getvalue()),
            'res_model': self._name,
            'mimetype': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        })
        return {
            'type': 'ir.actions.act_url',
            'url': '/web/content/%s?download=true' % attachment.id,
            'target': 'self',
        }

    def init(self):
        tools.drop_view_if_exists(self.env.cr, self._table)
        self.env.cr.execute("""
            CREATE OR REPLACE VIEW %s AS (
                SELECT
                    so.id AS id,
                    so.id AS order_id,
                    so.name AS name,
                    so.date_order AS date_order,
                    so.partner_id AS partner_id,
                    so.user_id AS user_id,
                    so.team_id AS team_id,
                    so.company_id AS company_id,
                    so.currency_id AS currency_id,
                    so.state AS state,
                    CASE WHEN so.delivery_status = 'full' THEN 'yes' ELSE 'no' END AS delivered,
                    so.delivery_status AS delivery_status,
                    so.invoice_status AS invoice_status,
                    so.amount_untaxed AS amount_untaxed,
                    so.amount_total AS amount_total,
                    COALESCE(inv.invoiced_amount, 0) AS invoiced_amount,
                    so.amount_total - COALESCE(inv.invoiced_amount, 0) AS to_invoice_amount,
                    COALESCE(inv.invoice_count, 0) AS invoice_count
                FROM sale_order so
                LEFT JOIN (
                    SELECT
                        sol.order_id AS order_id,
                        SUM(
                            CASE WHEN am.move_type = 'out_refund'
                                 THEN -aml.price_total
                                 ELSE aml.price_total END
                        ) AS invoiced_amount,
                        COUNT(DISTINCT am.id) AS invoice_count
                    FROM sale_order_line sol
                    JOIN sale_order_line_invoice_rel rel ON rel.order_line_id = sol.id
                    JOIN account_move_line aml ON aml.id = rel.invoice_line_id
                    JOIN account_move am ON am.id = aml.move_id
                    WHERE am.state = 'posted'
                    GROUP BY sol.order_id
                ) inv ON inv.order_id = so.id
            )
        """ % self._table)
