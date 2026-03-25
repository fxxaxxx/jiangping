import os
from flask import Flask
from config import Config
from models import db

def create_app():
    app = Flask(__name__)
    app.config.from_object(Config)
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    db.init_app(app)
    with app.app_context():
        db.create_all()
    from routes.upload import bp as upload_bp
    from routes.purchase import bp as purchase_bp
    from routes.supplier import bp as supplier_bp
    from routes.delivery import bp as delivery_bp
    from routes.export import bp as export_bp
    from routes.dashboard import bp as dashboard_bp
    from routes.delivery_mgmt import bp as delivery_mgmt_bp
    app.register_blueprint(upload_bp)
    app.register_blueprint(purchase_bp)
    app.register_blueprint(supplier_bp)
    app.register_blueprint(delivery_bp)
    app.register_blueprint(export_bp)
    app.register_blueprint(dashboard_bp)
    app.register_blueprint(delivery_mgmt_bp)
    @app.route('/')
    def index():
        from flask import redirect, url_for
        return redirect(url_for('upload.upload_page'))
    return app

if __name__ == '__main__':
    app = create_app()
    app.run(debug=True, port=5001)
