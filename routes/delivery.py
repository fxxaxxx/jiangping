from flask import Blueprint, render_template
bp = Blueprint('delivery', __name__, url_prefix='/delivery')
@bp.route('/')
def delivery_page():
    return render_template('delivery.html')
