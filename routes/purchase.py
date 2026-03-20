from flask import Blueprint, render_template
bp = Blueprint('purchase', __name__, url_prefix='/purchases')
@bp.route('/')
def list_purchases():
    return render_template('purchases.html')
