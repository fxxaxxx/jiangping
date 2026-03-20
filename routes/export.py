import io
from flask import Blueprint, request, send_file
from models import db, Supplier, PurchaseOrder, PurchaseItem
import pandas as pd

bp = Blueprint('export', __name__, url_prefix='/export')

@bp.route('/excel')
def export_excel():
    supplier_id = request.args.get('supplier_id', type=int)
    date_from = request.args.get('date_from')
    date_to = request.args.get('date_to')
    query = db.session.query(PurchaseItem).join(PurchaseOrder).join(Supplier)
    if supplier_id:
        query = query.filter(PurchaseOrder.supplier_id == supplier_id)
    if date_from:
        query = query.filter(PurchaseOrder.po_date >= date_from)
    if date_to:
        query = query.filter(PurchaseOrder.po_date <= date_to)
    items = query.order_by(Supplier.short_name, PurchaseOrder.po_date).all()
    supplier_data = {}
    for item in items:
        order = item.order
        supplier = order.supplier
        key = supplier.short_name or supplier.name
        if key not in supplier_data:
            supplier_data[key] = []
        supplier_data[key].append({
            '日期': order.po_date.strftime('%Y-%m-%d') if order.po_date else '',
            '采购单号': order.po_no,
            '货号': item.product_code or '',
            '货品名称': item.product_name or '',
            '数量': item.quantity,
            '单位RMB': item.unit,
            '单价RMB': float(item.unit_price or 0),
            '金额RMB': float(item.amount or 0),
            '交货期': order.delivery_date.strftime('%Y-%m-%d') if order.delivery_date else '',
            '备注': item.remarks or '',
        })
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        if not supplier_data:
            pd.DataFrame().to_excel(writer, sheet_name='无数据', index=False)
        for sheet_name, rows in supplier_data.items():
            df = pd.DataFrame(rows)
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    output.seek(0)
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='采购数据.xlsx'
    )
