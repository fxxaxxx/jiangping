from flask import Blueprint, render_template
bp = Blueprint('upload', __name__, url_prefix='/upload')
@bp.route('/')
def upload_page():
    return render_template('upload.html')
