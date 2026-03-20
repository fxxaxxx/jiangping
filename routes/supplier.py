from flask import Blueprint, render_template
bp = Blueprint('supplier', __name__, url_prefix='/suppliers')
@bp.route('/')
def list_suppliers():
    return render_template('suppliers.html')
