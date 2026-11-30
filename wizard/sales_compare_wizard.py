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

MAX_COLUMN_INDEX = 16383  # última columna de Excel (XFD)
HEADER_BACKGROUND = '#D9D9D9'
HEADER_DIFFERENCE_BACKGROUND = '#BFBFBF'
COLOR_POSITIVE = '#00863D'
COLOR_NEGATIVE = '#C00000'
COLOR_ALTERNATE_BACKGROUND = '#AAFFFF'
COLOR_GRID = '#BFBFBF'

# Formato base de TODAS las celdas (usadas o no)
BASE_FORMAT = {
    'font_name': 'Arial',
    'font_size': 11,
    'valign': 'vcenter',
}

# Índices de las dos columnas de año dentro de los datos
PREVIOUS_YEAR = 0
STUDY_YEAR = 1


def _strip_accents(text):
    """Quita acentos pero conserva ñ/Ñ: 'Ángel Muñoz' -> 'Angel Muñoz'."""
    text = (text or '').replace('ñ', '\x00a').replace('Ñ', '\x00b')
    text = unicodedata.normalize('NFD', text)
    text = ''.join(char for char in text if unicodedata.category(char) != 'Mn')
    return text.replace('\x00a', 'ñ').replace('\x00b', 'Ñ')


class MotsoftSalesCompareWizard(models.TransientModel):
    _name = 'motsoft.sales.compare.wizard'
    _description = 'Asistente comparativa de ventas por producto'

    state = fields.Selection([('choose', 'Configuración'), ('done', 'Hecho')], default='choose')

    company_id = fields.Many2one('res.company', string='Empresa', required=True,
                                 default=lambda self: self.env.company)

    group_by = fields.Selection([
        ('shipping', 'Dirección de entrega'),
        ('partner', 'Nombre del cliente'),
    ], string='Agrupar por', required=True, default='shipping')

    include_child_contacts = fields.Boolean(
        string='Incluir contactos hijos',
        default=True,
        help='Agrupa por cliente sumando los datos de sus contactos hijos '
             '(direcciones de entrega, contactos, etc.) para estudiar al cliente en su conjunto.')

    granularity = fields.Selection([
        ('year', 'Anual'),
        ('quarter', 'Trimestral'),
        ('month', 'Mensual'),
    ], string='Comparativa', required=True, default='quarter')

    year = fields.Integer(string='Año de estudio', required=True,
                          default=lambda self: fields.Date.context_today(self).year)

    customer_ids = fields.Many2many(
        'res.partner', 'motsoft_scw_customer_rel', 'wizard_id', 'customer_id',
        string='Clientes',
        domain=['|',
                ('customer_rank', '>', 0),
                ('parent_id.customer_rank', '>', 0),
        ],
        help='Se filtra por el cliente del pedido. Vacío = todos.')

    partner_ids = fields.Many2many(
        'res.partner', 'motsoft_scw_partner_rel', 'wizard_id', 'partner_id',
        string='Direcciones de cliente',
        domain=['|',
                ('customer_rank', '>', 0),
                ('parent_id.customer_rank', '>', 0),
        ],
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

    @api.onchange('group_by')
    def _onchange_group_by(self):
        self.include_child_contacts = self.group_by == 'partner'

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
            return [format_date(self.env, date(2000, month, 1), date_format='LLLL').capitalize()
                    for month in range(1, 13)]
        if self.granularity == 'quarter':
            return [_('T%s') % quarter for quarter in range(1, 5)]
        return ['']

    def _collect_data(self):
        """Devuelve (quantities, has_decimals).

        quantities[grupo][producto][(PREVIOUS_YEAR | STUDY_YEAR, indice_periodo)] = unidades
        """
        self.ensure_one()

        study_year = self.year
        user_timezone = pytz.timezone(self.env.user.tz or 'UTC')

        # Margen de un día para no perder pedidos por la zona horaria;
        # el año real se decide después en hora local del usuario.
        date_from = datetime(study_year - 1, 1, 1) - timedelta(days=1)
        date_to = datetime(study_year + 1, 1, 1) + timedelta(days=1)

        order_domain = [
            ('state', 'in', ('sale', 'done')),
            ('date_order', '>=', date_from),
            ('date_order', '<', date_to),
            ('company_id', '=', self.company_id.id),
        ]

        if self.partner_ids:
            order_domain.append(('partner_shipping_id', 'in', self.partner_ids.ids))

        if self.user_ids:
            order_domain.append(('user_id', 'in', self.user_ids.ids))

        is_consolidated_by_customer = (self.group_by == 'partner' and
                                       self.include_child_contacts)

        if self.customer_ids:
            # Agrupando por dirección o consolidando por cliente, se incluyen los
            # pedidos de los contactos hijos del cliente seleccionado.
            # Agrupando solo por cliente, únicamente los del propio cliente.
            customer_operator = ('child_of'
                                 if self.group_by == 'shipping' or is_consolidated_by_customer
                                 else 'in')

            order_domain.append(('partner_id', customer_operator, self.customer_ids.ids))

        orders = self.env['sale.order'].search(order_domain)

        order_lines = self.env['sale.order.line'].search([
            ('order_id', 'in', orders.ids),
            ('display_type', '=', False),
            ('product_id', '!=', False),
        ])

        order_info_cache = {}
        product_names = {}
        quantities = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
        has_decimals = False

        for order_line in order_lines:
            order = order_line.order_id
            order_info = order_info_cache.get(order.id)

            if order_info is None:
                local_order_date = pytz.utc.localize(order.date_order).astimezone(user_timezone)

                if local_order_date.year == study_year:
                    year_slot = STUDY_YEAR
                elif local_order_date.year == study_year - 1:
                    year_slot = PREVIOUS_YEAR
                else:
                    year_slot = None

                if self.group_by == 'shipping':
                    partner = order.partner_shipping_id or order.partner_id
                    raw_group_name = partner.display_name
                elif is_consolidated_by_customer:
                    # Cliente "padre" (commercial partner): suma todos sus contactos hijos
                    raw_group_name = order.partner_id.commercial_partner_id.name
                else:
                    raw_group_name = order.partner_id.name

                order_info = order_info_cache[order.id] = (
                    year_slot,
                    self._period_index(local_order_date.month),
                    _strip_accents(raw_group_name) or _('(Sin nombre)'))

            year_slot, period_index, group_name = order_info
            if year_slot is None:
                continue
            product_id = order_line.product_id.id

            if product_id not in product_names:
                product_names[product_id] = _strip_accents(
                    order_line.product_id.with_context(
                        display_default_code=False).display_name)

            quantity = order_line.product_uom_qty

            if quantity != int(quantity):
                has_decimals = True
            quantities[group_name][product_names[product_id]][(year_slot, period_index)] += quantity

        return quantities, has_decimals

    # ------------------------------------------------------------------
    # XLSX
    # ------------------------------------------------------------------
    def _build_xlsx(self, quantities, has_decimals):
        self.ensure_one()
        study_year = self.year
        previous_year = study_year - 1

        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output, {
            'in_memory': True,
            'default_format_properties': dict(BASE_FORMAT),
        })
        worksheet = workbook.add_worksheet(_('Comparativa'))
        use_colors = self.use_colors
        period_labels = self._period_labels()
        period_count = len(period_labels)
        use_alternate_shading = self.alt_highlight and period_count > 1
        format_cache = {}

        def get_cell_format(**format_properties):
            """Devuelve un formato de celda reutilizable (con caché)."""
            properties = dict(BASE_FORMAT)
            properties.update(format_properties)
            cache_key = tuple(sorted(properties.items()))

            if cache_key not in format_cache:
                format_cache[cache_key] = workbook.add_format(properties)
            return format_cache[cache_key]

        def get_grid_borders(has_top_border):
            """Bordes: cuadrícula gris, salvo el superior negro si `has_top_border`."""
            return {
                'left': 1, 'right': 1, 'bottom': 1,
                'left_color': COLOR_GRID,
                'right_color': COLOR_GRID,
                'bottom_color': COLOR_GRID,
                'top': 1,
                'top_color': '#000000' if has_top_border else COLOR_GRID,
            }

        number_format = '#,##0.00' if has_decimals else '#,##0'
        percent_format = '#,##0.0%'
        columns_per_period = 2 + int(self.show_diff_units) + int(self.show_diff_pct)

        # Cabecera superior
        worksheet.write(0, 0, _('Empresa: %s') % self.company_id.name,
                        get_cell_format(bold=True, font_size=12))
        worksheet.write(1, 0, _('Periodo: %s-%s') % (previous_year, study_year),
                        get_cell_format(bold=True))

        # Cabeceras de columnas
        header_row = 3

        def get_header_format(is_difference=False):
            background = HEADER_DIFFERENCE_BACKGROUND if is_difference else HEADER_BACKGROUND
            return get_cell_format(bold=True, bg_color=background, border=1,
                                   align='center', valign='vcenter', text_wrap=True)

        worksheet.set_row(header_row, 30)

        first_header = (_('Cliente / Producto') if self.group_by == 'partner'
                        else _('Dirección / Producto'))

        worksheet.write(header_row, 0, first_header, get_header_format())

        def write_period_headers(first_column, label):
            prefix = (label + ' ') if label else ''
            worksheet.write(header_row, first_column,
                            '%s%s' % (prefix, previous_year), get_header_format())
            worksheet.write(header_row, first_column + 1,
                            '%s%s' % (prefix, study_year), get_header_format())
            column = first_column + 2
            if self.show_diff_units:
                worksheet.write(header_row, column, _('Dif. uds.'), get_header_format(True))
                column += 1
            if self.show_diff_pct:
                worksheet.write(header_row, column, _('Dif. %'), get_header_format(True))

        for period_position, label in enumerate(period_labels):
            write_period_headers(1 + period_position * columns_per_period, label)
        total_first_column = 1 + period_count * columns_per_period
        has_total_block = period_count > 1
        if has_total_block:
            write_period_headers(total_first_column, _('Total'))
        last_used_column = (total_first_column + columns_per_period - 1
                            if has_total_block else total_first_column - 1)

        # Escritura de filas
        def get_difference_format(value, is_bold, has_top_border,
                                  is_percent=False, is_shaded=False):
            format_properties = {
                'num_format': percent_format if is_percent else number_format,
                'bold': is_bold,
            }

            format_properties.update(get_grid_borders(has_top_border))

            if is_shaded:
                format_properties['bg_color'] = COLOR_ALTERNATE_BACKGROUND
            if use_colors:
                if value > 0:
                    format_properties['font_color'] = COLOR_POSITIVE
                elif value < 0:
                    format_properties['font_color'] = COLOR_NEGATIVE

            return get_cell_format(**format_properties)

        def write_period_cells(row, first_column, previous_quantity, current_quantity,
                               is_bold, has_top_border, is_shaded=False):

            quantity_properties = {'num_format': number_format, 'bold': is_bold}
            quantity_properties.update(get_grid_borders(has_top_border))

            if is_shaded:
                quantity_properties['bg_color'] = COLOR_ALTERNATE_BACKGROUND
            quantity_format = get_cell_format(**quantity_properties)

            for year_offset, value in ((0, previous_quantity), (1, current_quantity)):
                if value:
                    worksheet.write_number(row, first_column + year_offset, value, quantity_format)
                else:
                    worksheet.write_blank(row, first_column + year_offset, None, quantity_format)

            column = first_column + 2
            if self.show_diff_units:
                difference_units = round(current_quantity - previous_quantity, 6)
                worksheet.write_number(
                    row, column, difference_units,
                    get_difference_format(difference_units, is_bold, has_top_border,
                                          False, is_shaded))
                column += 1
            if self.show_diff_pct:
                if previous_quantity:
                    difference_percent = (current_quantity - previous_quantity) / previous_quantity
                    worksheet.write_number(
                        row, column, difference_percent,
                        get_difference_format(difference_percent, is_bold, has_top_border,
                                              True, is_shaded))
                else:
                    worksheet.write_blank(
                        row, column, None,
                        get_difference_format(0, is_bold, has_top_border, True, is_shaded))

        def write_data_row(row, label, quantities_by_period,
                           is_bold=False, has_top_border=False, indent=0):
            worksheet.write(row, 0, label,
                            get_cell_format(bold=is_bold, indent=indent,
                                            **get_grid_borders(has_top_border)))
            total_previous = total_current = 0.0
            for period_position in range(period_count):
                previous_quantity = quantities_by_period.get((PREVIOUS_YEAR, period_position), 0.0)
                current_quantity = quantities_by_period.get((STUDY_YEAR, period_position), 0.0)
                total_previous += previous_quantity
                total_current += current_quantity
                # Grupos pares (0, 2, 4...) con fondo; impares sin fondo
                write_period_cells(
                    row, 1 + period_position * columns_per_period,
                    previous_quantity, current_quantity, is_bold, has_top_border,
                    is_shaded=(use_alternate_shading and period_position % 2 == 0))
            if has_total_block:
                # El Total continúa la alternancia
                write_period_cells(
                    row, total_first_column, total_previous, total_current,
                    is_bold, has_top_border,
                    is_shaded=(use_alternate_shading and period_count % 2 == 0))

        current_row = header_row + 1
        grand_totals = defaultdict(float)
        for group_name in sorted(quantities, key=lambda name: name.lower()):
            quantities_by_product = quantities[group_name]
            group_totals = defaultdict(float)
            for quantities_by_period in quantities_by_product.values():
                for period_key, quantity in quantities_by_period.items():
                    group_totals[period_key] += quantity
                    grand_totals[period_key] += quantity
            write_data_row(current_row, group_name, group_totals,
                           is_bold=True, has_top_border=True)
            current_row += 1
            for product_name in sorted(quantities_by_product, key=lambda name: name.lower()):
                write_data_row(current_row, product_name,
                               quantities_by_product[product_name], indent=2)
                current_row += 1
        write_data_row(current_row + 1, _('TOTAL GENERAL'), grand_totals,
                       is_bold=True, has_top_border=True)

        default_format = get_cell_format()

        worksheet.set_column(0, 0, 48, default_format)
        if last_used_column >= 1:
            worksheet.set_column(1, last_used_column, 13, default_format)
        worksheet.set_column(last_used_column + 1, MAX_COLUMN_INDEX, None, default_format)

        worksheet.set_default_row(15)  # alto acorde a Arial 11 en las filas no usadas
        worksheet.freeze_panes(header_row + 1, 1)
        worksheet.set_paper(9)  # A4
        worksheet.set_landscape()
        worksheet.set_margins(left=0.20, right=0.20, top=0.20, bottom=0.20)  # pulgadas
        worksheet.fit_to_pages(1, 0)
        worksheet.repeat_rows(header_row)
        workbook.close()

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

        quantities, has_decimals = self._collect_data()

        if not quantities:
            raise UserError(_('No hay pedidos de venta confirmados con esos filtros '
                              'en %s-%s.') % (self.year - 1, self.year))

        xlsx_content = self._build_xlsx(quantities, has_decimals)
        self.write({
            'file_data': base64.b64encode(xlsx_content),
            'file_name': 'comparativa_ventas_%s_%s.xlsx' % (self.year - 1, self.year),
        })

        return {
            'type': 'ir.actions.act_url',
            'url': '/web/content/?model=%s&id=%s&field=file_data'
                   '&filename_field=file_name&download=true' % (self._name, self.id),
            'target': 'self',
        }
