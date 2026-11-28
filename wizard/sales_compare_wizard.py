# -*- coding: utf-8 -*-
import base64
import io
from collections import defaultdict
from datetime import date, datetime, timedelta
import unicodedata

import pytz

from odoo import _, api, fields, models
from odoo.exceptions import UserError
from odoo.tools.misc import format_date

try:
    import xlsxwriter
except ImportError:  # pragma: no cover
    xlsxwriter = None

MAX_COL = 16383  # última columna de Excel (XFD)
HEADER_BG = '#D9D9D9'
HEADER_DIFF_BG = '#BFBFBF'
COLOR_POS = '#00863D'
COLOR_NEG = '#C00000'
COLOR_ALT_BG = '#AAFFFF'
COLOR_GRID = '#BFBFBF'

# Formato base de TODAS las celdas (usadas o no)
BASE_FORMAT = {
    'font_name': 'Arial',
    'font_size': 11,
    'valign': 'vcenter',
}


def _strip_accents(text):
    """Quita acentos pero conserva ñ/Ñ: 'Ángel Muñoz' -> 'Angel Muñoz'."""
    text = (text or '').replace('ñ', '\x00a').replace('Ñ', '\x00b')
    text = unicodedata.normalize('NFD', text)
    text = ''.join(c for c in text if unicodedata.category(c) != 'Mn')
    return text.replace('\x00a', 'ñ').replace('\x00b', 'Ñ')


class MotsoftSalesCompareWizard(models.TransientModel):
    _name = 'motsoft.sales.compare.wizard'
    _description = 'Asistente comparativa de ventas por producto'

    state = fields.Selection([('choose', 'Configuración'), ('done', 'Hecho')],
                             default='choose')
    company_id = fields.Many2one('res.company', string='Empresa', required=True,
                                 default=lambda self: self.env.company)
    group_by = fields.Selection([
        ('shipping', 'Dirección de entrega'),
        ('partner', 'Nombre del cliente'),
    ], string='Agrupar por', required=True, default='shipping')
    granularity = fields.Selection([
        ('year', 'Anual'),
        ('quarter', 'Trimestral'),
        ('month', 'Mensual'),
    ], string='Comparativa', required=True, default='quarter')
    year = fields.Integer(string='Año de estudio', required=True,
                          default=lambda self: fields.Date.context_today(self).year)
    partner_ids = fields.Many2many(
        'res.partner', 'motsoft_scw_partner_rel', 'wizard_id', 'partner_id',
        string='Direcciones de cliente',
        help='Se filtra por la dirección de entrega del pedido. Vacío = todas.')
    user_ids = fields.Many2many(
        'res.users', 'motsoft_scw_user_rel', 'wizard_id', 'user_id',
        string='Comerciales', domain=[('share', '=', False)],
        help='Vacío = todos los comerciales.')
    show_diff_units = fields.Boolean(string='Columna diferencia en unidades', default=True)
    show_diff_pct = fields.Boolean(string='Columna diferencia porcentual', default=True)
    use_colors = fields.Boolean(string='Usar colores', default=True)
    alt_highlight = fields.Boolean(
        string='Resaltar grupos alternos', default=True,
        help='Aplica un color de fondo alterno a los grupos de comparación '
             '(trimestres/meses).')

    file_data = fields.Binary(string='Archivo', readonly=True)
    file_name = fields.Char(readonly=True)

    # ------------------------------------------------------------------
    # Datos
    # ------------------------------------------------------------------
    def _period_index(self, month):
        if self.granularity == 'month':
            return month - 1
        if self.granularity == 'quarter':
            return (month - 1) // 3
        return 0

    def _period_labels(self):
        if self.granularity == 'month':
            return [format_date(self.env, date(2000, m, 1), date_format='LLLL').capitalize()
                    for m in range(1, 13)]
        if self.granularity == 'quarter':
            return [_('T%s') % q for q in range(1, 5)]
        return ['']

    def _collect_data(self):
        """Devuelve (data, hay_decimales).

        data[grupo][producto][(0|1, indice_periodo)] = unidades
        0 = año anterior, 1 = año de estudio.
        """
        self.ensure_one()
        year = self.year
        tz = pytz.timezone(self.env.user.tz or 'UTC')
        # Margen de un día para no perder pedidos por la zona horaria;
        # el año real se decide después en hora local del usuario.
        start = datetime(year - 1, 1, 1) - timedelta(days=1)
        end = datetime(year + 1, 1, 1) + timedelta(days=1)
        domain = [
            ('state', 'in', ('sale', 'done')),
            ('date_order', '>=', start),
            ('date_order', '<', end),
            ('company_id', '=', self.company_id.id),
        ]
        if self.partner_ids:
            domain.append(('partner_shipping_id', 'in', self.partner_ids.ids))
        if self.user_ids:
            domain.append(('user_id', 'in', self.user_ids.ids))
        orders = self.env['sale.order'].search(domain)
        lines = self.env['sale.order.line'].search([
            ('order_id', 'in', orders.ids),
            ('display_type', '=', False),
            ('product_id', '!=', False),
        ])

        order_cache = {}
        product_names = {}
        data = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
        decimals = False
        for line in lines:
            order = line.order_id
            info = order_cache.get(order.id)
            if info is None:
                local = pytz.utc.localize(order.date_order).astimezone(tz)

                if local.year == year:
                    col = 1
                elif local.year == year - 1:
                    col = 0
                else:
                    col = None

                if self.group_by == 'shipping':
                    partner = order.partner_shipping_id or order.partner_id
                    key = partner.display_name
                else:
                    key = order.partner_id.name
                info = order_cache[order.id] = (
                    col, self._period_index(local.month),
                    _strip_accents(key) or _('(Sin nombre)'))

            col, idx, key = info
            if col is None:
                continue
            pid = line.product_id.id

            if pid not in product_names:
                product_names[pid] = _strip_accents(
                    line.product_id.with_context(
                        display_default_code=False).display_name)

            qty = line.product_uom_qty
            if qty != int(qty):
                decimals = True
            data[key][product_names[pid]][(col, idx)] += qty
        return data, decimals

    # ------------------------------------------------------------------
    # XLSX
    # ------------------------------------------------------------------
    def _build_xlsx(self, data, decimals):
        self.ensure_one()
        year = self.year

        output = io.BytesIO()
        wb = xlsxwriter.Workbook(output, {
            'in_memory': True,
            'default_format_properties': dict(BASE_FORMAT),
        })
        ws = wb.add_worksheet(_('Comparativa'))
        colors = self.use_colors
        alt = self.alt_highlight and len(self._period_labels()) > 1
        cache = {}

        def F(**kw):
            props = dict(BASE_FORMAT)
            props.update(kw)
            k = tuple(sorted(props.items()))
            if k not in cache:
                cache[k] = wb.add_format(props)
            return cache[k]

        def grid(top):
            """Bordes: cuadrícula gris, salvo el superior negro si `top`."""
            return {
                'left': 1, 'right': 1, 'bottom': 1,
                'left_color': COLOR_GRID,
                'right_color': COLOR_GRID,
                'bottom_color': COLOR_GRID,
                'top': 1,
                'top_color': '#000000' if top else COLOR_GRID,
            }

        num_fmt = '#,##0.00' if decimals else '#,##0'
        pct_fmt = '0.0%'
        labels = self._period_labels()
        n_periods = len(labels)
        per = 2 + int(self.show_diff_units) + int(self.show_diff_pct)

        # Cabecera superior
        ws.write(0, 0, _('Empresa: %s') % self.company_id.name, F(bold=True, font_size=12))
        ws.write(1, 0, _('Periodo: %s-%s') % (year - 1, year), F(bold=True))

        # Cabeceras de columnas
        hrow = 3

        def H(diff=False):
            return F(bold=True, bg_color=HEADER_DIFF_BG if diff else HEADER_BG,
                     border=1, align='center', valign='vcenter', text_wrap=True)

        ws.set_row(hrow, 30)
        ws.write(hrow, 0, _('Cliente / Producto') if self.group_by == 'partner'
                 else _('Dirección / Producto'), H())

        def write_headers(col, label):
            sep = (label + ' ') if label else ''
            ws.write(hrow, col, '%s%s' % (sep, year - 1), H())
            ws.write(hrow, col + 1, '%s%s' % (sep, year), H())
            c = col + 2
            if self.show_diff_units:
                ws.write(hrow, c, _('Dif. uds.'), H(True))
                c += 1
            if self.show_diff_pct:
                ws.write(hrow, c, _('Dif. %'), H(True))

        for i, label in enumerate(labels):
            write_headers(1 + i * per, label)
        total_col = 1 + n_periods * per
        has_total = n_periods > 1
        if has_total:
            write_headers(total_col, _('Total'))
        last_col = total_col + per - 1 if has_total else total_col - 1

        # Escritura de filas
        def diff_format(value, bold, top, is_pct=False, shade=False):
            kw = {'num_format': pct_fmt if is_pct else num_fmt, 'bold': bold}
            kw.update(grid(top))
            if shade:
                kw['bg_color'] = COLOR_ALT_BG
            if colors:
                if value > 0:
                    kw['font_color'] = COLOR_POS
                elif value < 0:
                    kw['font_color'] = COLOR_NEG
            return F(**kw)

        def write_period(row, col, prev, curr, bold, top, shade=False):
            qkw = {'num_format': num_fmt, 'bold': bold}
            qkw.update(grid(top))
            if shade:
                qkw['bg_color'] = COLOR_ALT_BG
            qfmt = F(**qkw)
            for off, val in ((0, prev), (1, curr)):
                if val:
                    ws.write_number(row, col + off, val, qfmt)
                else:
                    ws.write_blank(row, col + off, None, qfmt)
            c = col + 2
            if self.show_diff_units:
                d = round(curr - prev, 6)
                ws.write_number(row, c, d, diff_format(d, bold, top, False, shade))
                c += 1
            if self.show_diff_pct:
                if prev:
                    p = (curr - prev) / prev
                    ws.write_number(row, c, p, diff_format(p, bold, top, True, shade))
                else:
                    ws.write_blank(row, c, None, diff_format(0, bold, top, True, shade))

        def write_row(row, label, vals, bold=False, top=False, indent=0):
            ws.write(row, 0, label, F(bold=bold, indent=indent, **grid(top)))
            tp = tc = 0.0
            for i in range(n_periods):
                p = vals.get((0, i), 0.0)
                c = vals.get((1, i), 0.0)
                tp += p
                tc += c
                # Grupos pares (0, 2, 4...) con fondo; impares sin fondo
                write_period(row, 1 + i * per, p, c, bold, top, shade=(alt and i % 2 == 0))
            if has_total:
                # El Total continúa la alternancia
                write_period(row, total_col, tp, tc, bold, top, shade=(alt and n_periods % 2 == 0))

        row = hrow + 1
        grand = defaultdict(float)
        for key in sorted(data, key=lambda k: k.lower()):
            products = data[key]
            totals = defaultdict(float)
            for vals in products.values():
                for k, v in vals.items():
                    totals[k] += v
                    grand[k] += v
            write_row(row, key, totals, bold=True, top=True)
            row += 1
            for pname in sorted(products, key=lambda k: k.lower()):
                write_row(row, pname, products[pname], indent=2)
                row += 1
        write_row(row + 1, _('TOTAL GENERAL'), grand, bold=True, top=True)

        base_fmt = F()

        ws.set_column(0, 0, 48, base_fmt)
        if last_col >= 1:
            ws.set_column(1, last_col, 13, base_fmt)
        ws.set_column(last_col + 1, MAX_COL, None, base_fmt)

        ws.set_default_row(15)  # alto acorde a Arial 11 en las filas no usadas
        ws.freeze_panes(hrow + 1, 1)
        ws.set_paper(9)  # A4
        ws.set_landscape()
        ws.set_margins(left=0.20, right=0.20, top=0.20, bottom=0.20)  # márgenes en pulgadas (opcional)
        ws.fit_to_pages(1, 0)
        ws.repeat_rows(hrow)
        wb.close()

        return output.getvalue()

    # ------------------------------------------------------------------
    # Acción
    # ------------------------------------------------------------------
    def action_export(self):
        self.ensure_one()
        if xlsxwriter is None:
            raise UserError(_('Falta la librería python xlsxwriter.'))
        if self.year < 1900 or self.year > 2200:
            raise UserError(_('El año de estudio no es válido.'))
        data, decimals = self._collect_data()
        if not data:
            raise UserError(_('No hay pedidos de venta confirmados con esos filtros '
                              'en %s-%s.') % (self.year - 1, self.year))
        content = self._build_xlsx(data, decimals)
        self.write({
            'file_data': base64.b64encode(content),
            'file_name': 'comparativa_ventas_%s_%s.xlsx' % (self.year - 1, self.year),
        })
        return {
            'type': 'ir.actions.act_url',
            'url': '/web/content/?model=%s&id=%s&field=file_data'
                   '&filename_field=file_name&download=true' % (self._name, self.id),
            'target': 'self',
        }
