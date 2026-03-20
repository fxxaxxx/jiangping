from flask import Blueprint, render_template, request, jsonify, flash, redirect, url_for
from models import db, PurchaseOrder, PurchaseItem, Supplier

bp = Blueprint('purchase', __name__, url_prefix='/purchases')

@bp.route('/')
def list_purchases():
    suppliers = Supplier.query.order_by(Supplier.short_name).all()
    return render_template('purchases.html', suppliers=suppliers)

@bp.route('/api/list')
def api_list():
    query = PurchaseOrder.query.join(Supplier)
    supplier_id = request.args.get('supplier_id', type=int)
    if supplier_id:
        query = query.filter(PurchaseOrder.supplier_id == supplier_id)
    date_from = request.args.get('date_from')
    if date_from:
        query = query.filter(PurchaseOrder.po_date >= date_from)
    date_to = request.args.get('date_to')
    if date_to:
        query = query.filter(PurchaseOrder.po_date <= date_to)
    po_no = request.args.get('po_no', '').strip()
    if po_no:
        query = query.filter(PurchaseOrder.po_no.contains(po_no))
    orders = query.order_by(PurchaseOrder.po_date.desc()).all()
    result = []
    for o in orders:
        result.append({
            'id': o.id, 'po_no': o.po_no,
            'po_date': o.po_date.strftime('%Y-%m-%d') if o.po_date else '',
            'supplier': o.supplier.short_name or o.supplier.name,
            'total_amount': float(o.total_amount or 0),
            'delivery_date': o.delivery_date.strftime('%Y-%m-%d') if o.delivery_date else '',
            'item_count': o.items.count(),
        })
    return jsonify({'data': result})

@bp.route('/<int:order_id>')
def detail(order_id):
    order = PurchaseOrder.query.get_or_404(order_id)
    items = order.items.all()
    return render_template('purchase_detail.html', order=order, items=items)

@bp.route('/<int:order_id>/delete', methods=['POST'])
def delete_order(order_id):
    order = PurchaseOrder.query.get_or_404(order_id)
    db.session.delete(order)
    db.session.commit()
    flash(f'采购单 {order.po_no} 已删除', 'success')
    return redirect(url_for('purchase.list_purchases'))

@bp.route('/item/<int:item_id>/update', methods=['POST'])
def update_item(item_id):
    item = PurchaseItem.query.get_or_404(item_id)
    data = request.get_json()
    for field in ['product_code', 'product_name', 'specification', 'quantity', 'unit', 'unit_price', 'amount', 'remarks']:
        if field in data:
            setattr(item, field, data[field])
    db.session.commit()
    return jsonify({'success': True})
