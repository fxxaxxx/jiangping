# 采购管理系统 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a web-based purchase order management system that imports PDF purchase orders, stores data in SQLite, and provides querying, statistics, reconciliation, and Excel export.

**Architecture:** Flask app with SQLAlchemy models, pdfplumber for PDF parsing, Bootstrap 5 + DataTables for UI, Chart.js for dashboards. Single-user, no auth. Blueprint-based route organization.

**Tech Stack:** Python 3, Flask, SQLAlchemy, SQLite, pdfplumber, Pandas, openpyxl, Bootstrap 5, DataTables, Chart.js, Bootstrap Icons

---

## File Structure

```
jiangping/
├── app.py                      # Flask app factory, register blueprints, create_app()
├── config.py                   # Config class (DB path, upload folder, secret key)
├── models.py                   # Supplier, PurchaseOrder, PurchaseItem, DeliveryRecord
├── requirements.txt            # All Python dependencies
├── parser/
│   ├── __init__.py
│   └── pdf_parser.py           # parse_purchase_pdf(filepath) → dict
├── routes/
│   ├── __init__.py
│   ├── upload.py               # Blueprint: /upload
│   ├── purchase.py             # Blueprint: /purchases
│   ├── supplier.py             # Blueprint: /suppliers
│   ├── delivery.py             # Blueprint: /delivery
│   ├── export.py               # Blueprint: /export
│   └── dashboard.py            # Blueprint: /dashboard
├── templates/
│   ├── base.html               # Sidebar nav + content area layout
│   ├── upload.html             # Drag-drop upload + preview table
│   ├── purchases.html          # Purchase order list with DataTables
│   ├── purchase_detail.html    # Single PO detail with items table
│   ├── suppliers.html          # Supplier list + edit modal
│   ├── delivery.html           # Reconciliation view
│   └── dashboard.html          # Chart.js dashboard
├── static/
│   ├── css/
│   │   └── style.css           # Custom styles (sidebar, cards)
│   └── js/
│       └── app.js              # Shared JS (AJAX helpers, DataTables init)
├── uploads/                    # Uploaded PDF files
└── tests/
    ├── __init__.py
    ├── test_pdf_parser.py      # PDF parser unit tests
    ├── test_models.py          # Model tests
    └── test_routes.py          # Route integration tests
```

---

### Task 1: Project Setup & Dependencies

**Files:**
- Create: `requirements.txt`
- Create: `config.py`
- Create: `app.py`
- Create: `models.py`
- Create: `parser/__init__.py`
- Create: `routes/__init__.py`
- Create: `tests/__init__.py`

- [ ] **Step 1: Create requirements.txt**

```
Flask==3.1.1
Flask-SQLAlchemy==3.1.1
pdfplumber==0.11.6
pandas==2.2.3
openpyxl==3.1.5
```

- [ ] **Step 2: Install dependencies**

Run: `pip install -r requirements.txt`

- [ ] **Step 3: Create config.py**

```python
import os

BASE_DIR = os.path.abspath(os.path.dirname(__file__))


class Config:
    SECRET_KEY = os.environ.get('SECRET_KEY', 'huadeng-jiangping-2026')
    SQLALCHEMY_DATABASE_URI = 'sqlite:///' + os.path.join(BASE_DIR, 'data.db')
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
    MAX_CONTENT_LENGTH = 16 * 1024 * 1024  # 16MB max upload
```

- [ ] **Step 4: Create models.py**

```python
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime, date
from decimal import Decimal

db = SQLAlchemy()


class Supplier(db.Model):
    __tablename__ = 'suppliers'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), unique=True, nullable=False)
    short_name = db.Column(db.String(50))
    contact = db.Column(db.String(50))
    tel = db.Column(db.String(50))
    fax = db.Column(db.String(50))
    address = db.Column(db.String(300))
    orders = db.relationship('PurchaseOrder', backref='supplier', lazy='dynamic')


class PurchaseOrder(db.Model):
    __tablename__ = 'purchase_orders'
    id = db.Column(db.Integer, primary_key=True)
    po_no = db.Column(db.String(50), unique=True, nullable=False)
    po_date = db.Column(db.Date)
    supplier_id = db.Column(db.Integer, db.ForeignKey('suppliers.id'))
    delivery_date = db.Column(db.Date)
    receiver = db.Column(db.String(50))
    total_amount = db.Column(db.Numeric(12, 2), default=0)
    pdf_filename = db.Column(db.String(200))
    created_at = db.Column(db.DateTime, default=datetime.now)
    items = db.relationship('PurchaseItem', backref='order',
                            lazy='dynamic', cascade='all, delete-orphan')


class PurchaseItem(db.Model):
    __tablename__ = 'purchase_items'
    id = db.Column(db.Integer, primary_key=True)
    purchase_order_id = db.Column(db.Integer,
                                  db.ForeignKey('purchase_orders.id'),
                                  nullable=False)
    material_code = db.Column(db.String(50))
    product_code = db.Column(db.String(50))
    product_name = db.Column(db.String(200))
    specification = db.Column(db.String(200))
    quantity = db.Column(db.Integer, default=0)
    unit = db.Column(db.String(20), default='PCS')
    unit_price = db.Column(db.Numeric(10, 4), default=0)
    amount = db.Column(db.Numeric(12, 2), default=0)
    remarks = db.Column(db.String(200))
    deliveries = db.relationship('DeliveryRecord', backref='purchase_item',
                                 lazy='dynamic', cascade='all, delete-orphan')


class DeliveryRecord(db.Model):
    __tablename__ = 'delivery_records'
    id = db.Column(db.Integer, primary_key=True)
    purchase_item_id = db.Column(db.Integer,
                                 db.ForeignKey('purchase_items.id'),
                                 nullable=False)
    delivery_date = db.Column(db.Date)
    delivered_quantity = db.Column(db.Integer, default=0)
    remarks = db.Column(db.String(200))
    created_at = db.Column(db.DateTime, default=datetime.now)
```

- [ ] **Step 5: Create app.py**

```python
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

    # Register blueprints
    from routes.upload import bp as upload_bp
    from routes.purchase import bp as purchase_bp
    from routes.supplier import bp as supplier_bp
    from routes.delivery import bp as delivery_bp
    from routes.export import bp as export_bp
    from routes.dashboard import bp as dashboard_bp

    app.register_blueprint(upload_bp)
    app.register_blueprint(purchase_bp)
    app.register_blueprint(supplier_bp)
    app.register_blueprint(delivery_bp)
    app.register_blueprint(export_bp)
    app.register_blueprint(dashboard_bp)

    @app.route('/')
    def index():
        from flask import redirect, url_for
        return redirect(url_for('upload.upload_page'))

    return app


if __name__ == '__main__':
    app = create_app()
    app.run(debug=True, port=5000)
```

- [ ] **Step 6: Create empty __init__.py files**

Create empty files: `parser/__init__.py`, `routes/__init__.py`, `tests/__init__.py`

- [ ] **Step 7: Create stub blueprints for all routes**

Each route file (`routes/upload.py`, `routes/purchase.py`, `routes/supplier.py`, `routes/delivery.py`, `routes/export.py`, `routes/dashboard.py`) starts with a minimal stub:

```python
# routes/upload.py
from flask import Blueprint, render_template
bp = Blueprint('upload', __name__, url_prefix='/upload')

@bp.route('/')
def upload_page():
    return render_template('upload.html')
```

```python
# routes/purchase.py
from flask import Blueprint, render_template
bp = Blueprint('purchase', __name__, url_prefix='/purchases')

@bp.route('/')
def list_purchases():
    return render_template('purchases.html')
```

```python
# routes/supplier.py
from flask import Blueprint, render_template
bp = Blueprint('supplier', __name__, url_prefix='/suppliers')

@bp.route('/')
def list_suppliers():
    return render_template('suppliers.html')
```

```python
# routes/delivery.py
from flask import Blueprint, render_template
bp = Blueprint('delivery', __name__, url_prefix='/delivery')

@bp.route('/')
def delivery_page():
    return render_template('delivery.html')
```

```python
# routes/export.py
from flask import Blueprint
bp = Blueprint('export', __name__, url_prefix='/export')
```

```python
# routes/dashboard.py
from flask import Blueprint, render_template
bp = Blueprint('dashboard', __name__, url_prefix='/dashboard')

@bp.route('/')
def dashboard_page():
    return render_template('dashboard.html')
```

- [ ] **Step 8: Create base.html template**

```html
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{% block title %}采购管理系统{% endblock %}</title>
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
    <link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
    <link href="https://cdn.datatables.net/1.13.8/css/dataTables.bootstrap5.min.css" rel="stylesheet">
    <link href="{{ url_for('static', filename='css/style.css') }}" rel="stylesheet">
    {% block extra_css %}{% endblock %}
</head>
<body>
    <div class="d-flex">
        <!-- Sidebar -->
        <nav id="sidebar" class="bg-dark text-white vh-100 position-fixed" style="width: 220px;">
            <div class="p-3">
                <h5 class="text-center mb-4">采购管理系统</h5>
                <ul class="nav flex-column">
                    <li class="nav-item mb-2">
                        <a class="nav-link text-white {% if request.path.startswith('/upload') %}active bg-primary rounded{% endif %}"
                           href="{{ url_for('upload.upload_page') }}">
                            <i class="bi bi-cloud-upload me-2"></i>PDF导入
                        </a>
                    </li>
                    <li class="nav-item mb-2">
                        <a class="nav-link text-white {% if request.path.startswith('/purchases') %}active bg-primary rounded{% endif %}"
                           href="{{ url_for('purchase.list_purchases') }}">
                            <i class="bi bi-cart me-2"></i>采购管理
                        </a>
                    </li>
                    <li class="nav-item mb-2">
                        <a class="nav-link text-white {% if request.path.startswith('/suppliers') %}active bg-primary rounded{% endif %}"
                           href="{{ url_for('supplier.list_suppliers') }}">
                            <i class="bi bi-building me-2"></i>供应商管理
                        </a>
                    </li>
                    <li class="nav-item mb-2">
                        <a class="nav-link text-white {% if request.path.startswith('/delivery') %}active bg-primary rounded{% endif %}"
                           href="{{ url_for('delivery.delivery_page') }}">
                            <i class="bi bi-clipboard-check me-2"></i>收货对账
                        </a>
                    </li>
                    <li class="nav-item mb-2">
                        <a class="nav-link text-white {% if request.path.startswith('/dashboard') %}active bg-primary rounded{% endif %}"
                           href="{{ url_for('dashboard.dashboard_page') }}">
                            <i class="bi bi-bar-chart me-2"></i>统计图表
                        </a>
                    </li>
                </ul>
            </div>
        </nav>
        <!-- Main Content -->
        <main class="flex-grow-1" style="margin-left: 220px;">
            <div class="container-fluid p-4">
                {% with messages = get_flashed_messages(with_categories=true) %}
                {% if messages %}
                {% for category, message in messages %}
                <div class="alert alert-{{ category }} alert-dismissible fade show">
                    {{ message }}
                    <button type="button" class="btn-close" data-bs-dismiss="alert"></button>
                </div>
                {% endfor %}
                {% endif %}
                {% endwith %}
                {% block content %}{% endblock %}
            </div>
        </main>
    </div>
    <script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
    <script src="https://code.jquery.com/jquery-3.7.1.min.js"></script>
    <script src="https://cdn.datatables.net/1.13.8/js/jquery.dataTables.min.js"></script>
    <script src="https://cdn.datatables.net/1.13.8/js/dataTables.bootstrap5.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js"></script>
    <script src="{{ url_for('static', filename='js/app.js') }}"></script>
    {% block extra_js %}{% endblock %}
</body>
</html>
```

- [ ] **Step 9: Create minimal page templates**

Each page template extends base.html with a placeholder:

```html
<!-- templates/upload.html -->
{% extends "base.html" %}
{% block title %}PDF导入{% endblock %}
{% block content %}
<h2>PDF导入</h2>
<p>上传功能开发中...</p>
{% endblock %}
```

Same pattern for `purchases.html`, `suppliers.html`, `delivery.html`, `dashboard.html`.

- [ ] **Step 10: Create static files**

Create `static/css/style.css` (empty for now) and `static/js/app.js` (empty for now).

- [ ] **Step 11: Verify app starts**

Run: `python app.py`
Expected: Server starts on http://127.0.0.1:5000, redirects to /upload, sidebar shows all nav links.

- [ ] **Step 12: Commit**

```bash
git init
git add -A
git commit -m "feat: project setup with Flask, models, base layout, stub routes"
```

---

### Task 2: PDF Parser

**Files:**
- Create: `parser/pdf_parser.py`
- Create: `tests/test_pdf_parser.py`
- Reference PDF: `C:\Users\1\OneDrive\Desktop\华登\江平\采购FDJA20260158-01.pdf`

- [ ] **Step 1: Create test file with test using real PDF**

```python
# tests/test_pdf_parser.py
import os
import pytest
from parser.pdf_parser import parse_purchase_pdf

TEST_PDF = r'C:\Users\1\OneDrive\Desktop\华登\江平\采购FDJA20260158-01.pdf'


@pytest.mark.skipif(not os.path.exists(TEST_PDF), reason='Test PDF not found')
class TestPdfParser:
    def test_parse_header(self):
        result = parse_purchase_pdf(TEST_PDF)
        assert result['po_no'] == 'FDJA20260158'
        assert '华茂' in result['supplier_name']
        assert result['po_date'] == '2026-03-18'
        assert result['delivery_date'] == '2026-03-31'
        assert result['receiver'] == '江平'

    def test_parse_items_count(self):
        result = parse_purchase_pdf(TEST_PDF)
        # 2 pages: page1 has 8 items, page2 has 3 items = 11 total
        assert len(result['items']) == 11

    def test_parse_first_item(self):
        result = parse_purchase_pdf(TEST_PDF)
        item = result['items'][0]
        assert item['product_code'] == 'JWC2269'
        assert 'XS' in item['product_name']
        assert item['quantity'] == 5000
        assert item['unit'] == 'PCS'
        assert item['unit_price'] == 0.452
        assert item['amount'] == 2260.0
        assert item['material_code'] == '08010804'

    def test_parse_total_amount(self):
        result = parse_purchase_pdf(TEST_PDF)
        # Page 1 total: 19928, Page 2 total: 5319
        # Combined total = 25247
        total = sum(item['amount'] for item in result['items'])
        assert total == 25247.0

    def test_parse_specification(self):
        result = parse_purchase_pdf(TEST_PDF)
        item = result['items'][0]
        assert '350G' in item['specification']
```

- [ ] **Step 2: Run test to verify it fails**

Run: `python -m pytest tests/test_pdf_parser.py -v`
Expected: FAIL — ImportError, module not found

- [ ] **Step 3: Implement pdf_parser.py**

```python
# parser/pdf_parser.py
import re
import pdfplumber


def parse_purchase_pdf(filepath):
    """Parse a Huadeng purchase order PDF and return structured data."""
    with pdfplumber.open(filepath) as pdf:
        all_items = []
        header = {}

        for page_idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ''

            # Extract header info from first page
            if page_idx == 0:
                header = _extract_header(text)

            # Extract table items from every page
            tables = page.extract_tables()
            for table in tables:
                items = _extract_items_from_table(table)
                all_items.extend(items)

            # Extract delivery date and receiver from every page (last one wins)
            delivery_info = _extract_delivery_info(text)
            if delivery_info.get('delivery_date'):
                header['delivery_date'] = delivery_info['delivery_date']
            if delivery_info.get('receiver'):
                header['receiver'] = delivery_info['receiver']

        header['items'] = all_items
        return header


def _extract_header(text):
    """Extract header fields from first page text."""
    header = {}

    # Supplier name: line starting with 供應商/供应商
    supplier_match = re.search(r'供[應应]商[：:]\s*(.+)', text)
    if supplier_match:
        header['supplier_name'] = supplier_match.group(1).strip()

    # PO number: FDJA + digits pattern, possibly with -XX suffix
    po_match = re.search(r'(FDJA\d+)', text)
    if po_match:
        header['po_no'] = po_match.group(1).strip()

    # Date: 2026年03月18日
    date_match = re.search(r'(\d{4})年(\d{2})月(\d{2})日', text)
    if date_match:
        header['po_date'] = f'{date_match.group(1)}-{date_match.group(2)}-{date_match.group(3)}'

    # Contact
    contact_match = re.search(r'聯繫人[：:]\s*(.+)', text)
    if not contact_match:
        contact_match = re.search(r'联系人[：:]\s*(.+)', text)
    if contact_match:
        header['supplier_contact'] = contact_match.group(1).strip()

    # Supplier TEL
    tel_match = re.search(r'TEL[：:]\s*([\d\-]+)', text)
    if tel_match:
        header['supplier_tel'] = tel_match.group(1).strip()

    # Supplier Fax
    fax_match = re.search(r'Fax[：:]\s*([\d\-]+)', text)
    if fax_match:
        header['supplier_fax'] = fax_match.group(1).strip()

    return header


def _extract_delivery_info(text):
    """Extract delivery date and receiver from page text."""
    info = {}

    # Delivery date: 2026年03月31日 前交货
    delivery_match = re.search(r'(\d{4})年(\d{2})月(\d{2})日\s*前交货', text)
    if delivery_match:
        info['delivery_date'] = f'{delivery_match.group(1)}-{delivery_match.group(2)}-{delivery_match.group(3)}'

    # Receiver: 收货人：江平
    receiver_match = re.search(r'收货人[：:]\s*(.+?)[\s\n]', text)
    if receiver_match:
        info['receiver'] = receiver_match.group(1).strip()

    return info


def _extract_items_from_table(table):
    """Extract purchase items from a parsed table."""
    items = []
    if not table:
        return items

    for row in table:
        if not row or len(row) < 5:
            continue

        # Skip header rows and empty rows
        row_text = ' '.join(str(c) for c in row if c)
        if any(keyword in row_text for keyword in ['貨號', '货号', '貨物名稱', '货物名称',
                                                     '數量', '单价', '金額', '货币',
                                                     '合計', '合计']):
            continue

        # Try to find a row with numeric quantity and price
        item = _parse_item_row(row)
        if item:
            items.append(item)

    return items


def _parse_item_row(row):
    """Parse a single table row into a purchase item dict."""
    # Clean row cells
    cells = [str(c).strip() if c else '' for c in row]

    # Find the quantity (integer) and unit price (float) cells
    quantity = None
    unit = None
    unit_price = None
    amount = None
    product_name_raw = None
    material_code = None

    # The table structure from PDF:
    # [货号(empty)] [货物名称+规格] [数量] [PCS] [单价] [金额] [物料编号]
    # We need to find numeric cells for quantity, price, amount
    numeric_cells = []
    for i, cell in enumerate(cells):
        cell_clean = cell.replace(',', '').replace('，', '')
        try:
            val = float(cell_clean)
            numeric_cells.append((i, val))
        except (ValueError, TypeError):
            pass

    if len(numeric_cells) < 3:
        return None

    # Typically: quantity, unit_price, amount are the 3 numeric values
    quantity_val = numeric_cells[0][1]
    unit_price_val = numeric_cells[1][1]
    amount_val = numeric_cells[2][1]

    # Validate: quantity * unit_price should ≈ amount
    if abs(quantity_val * unit_price_val - amount_val) > 1:
        # Try other combinations if the first doesn't match
        for i in range(len(numeric_cells)):
            for j in range(i + 1, len(numeric_cells)):
                for k in range(j + 1, len(numeric_cells)):
                    q, p, a = numeric_cells[i][1], numeric_cells[j][1], numeric_cells[k][1]
                    if abs(q * p - a) < 1:
                        quantity_val, unit_price_val, amount_val = q, p, a
                        break

    quantity = int(quantity_val)

    # Find unit (PCS, KG, etc.) - text cell near quantity
    for cell in cells:
        if cell.upper() in ('PCS', 'KG', 'SET', 'Y', 'M'):
            unit = cell.upper()
            break
    if not unit:
        unit = 'PCS'

    # Find product name - longest text cell that's not a keyword
    text_cells = [(i, c) for i, c in enumerate(cells)
                  if c and not c.replace(',', '').replace('.', '').replace('-', '').isdigit()
                  and c.upper() not in ('PCS', 'KG', 'SET', 'Y', 'M')]
    if text_cells:
        # Product name is usually the longest text
        product_name_raw = max(text_cells, key=lambda x: len(x[1]))[1]

    # Find material code (8-digit number pattern)
    for cell in cells:
        if re.match(r'^\d{8}$', cell.strip()):
            material_code = cell.strip()
            break

    if not product_name_raw:
        return None

    # Split product name into code, name, specification
    product_code, product_name, specification = _split_product_name(product_name_raw)

    return {
        'product_code': product_code,
        'product_name': product_name,
        'specification': specification,
        'quantity': quantity,
        'unit': unit,
        'unit_price': unit_price_val,
        'amount': amount_val,
        'material_code': material_code or '',
    }


def _split_product_name(raw_name):
    """Split raw product name into (product_code, name, specification).

    Examples:
        "JWC2269-彩卡（XS码）\n350G粉灰 4C+光油" → ("JWC2269", "彩卡XS码", "350G粉灰 4C+光油")
        "JWC4336-彩卡-R04（XS码）\n350G粉灰 4C+光油" → ("JWC4336", "彩卡-R04 XS码", "350G粉灰 4C+光油")
    """
    # Split specification by newline
    parts = raw_name.split('\n')
    name_part = parts[0].strip()
    specification = parts[1].strip() if len(parts) > 1 else ''

    # Extract product code (letters + digits at the start, before first -)
    code_match = re.match(r'^([A-Za-z]+\d+)', name_part)
    product_code = code_match.group(1) if code_match else ''

    # Get the rest as product name
    if product_code and '-' in name_part:
        product_name = name_part[name_part.index('-') + 1:].strip()
    else:
        product_name = name_part

    # Clean up parentheses: （XS码） → XS码
    product_name = product_name.replace('（', '').replace('）', '')
    product_name = product_name.replace('(', '').replace(')', '')

    return product_code, product_name, specification
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `python -m pytest tests/test_pdf_parser.py -v`
Expected: All tests PASS. If any fail, debug by examining actual parsed output and adjust parsing logic.

- [ ] **Step 5: Commit**

```bash
git add parser/ tests/
git commit -m "feat: PDF parser with pdfplumber for Huadeng purchase orders"
```

---

### Task 3: PDF Upload & Preview

**Files:**
- Modify: `routes/upload.py`
- Modify: `templates/upload.html`

- [ ] **Step 1: Implement upload route**

```python
# routes/upload.py
import os
from datetime import datetime
from flask import Blueprint, render_template, request, jsonify, current_app, flash, redirect, url_for
from werkzeug.utils import secure_filename
from parser.pdf_parser import parse_purchase_pdf
from models import db, Supplier, PurchaseOrder, PurchaseItem


def _parse_date(date_str):
    """Parse date string 'YYYY-MM-DD' to date object."""
    if not date_str:
        return None
    try:
        return datetime.strptime(date_str, '%Y-%m-%d').date()
    except (ValueError, TypeError):
        return None

bp = Blueprint('upload', __name__, url_prefix='/upload')


@bp.route('/')
def upload_page():
    return render_template('upload.html')


@bp.route('/parse', methods=['POST'])
def parse_pdf():
    """Upload and parse PDF, return parsed data as JSON for preview."""
    if 'file' not in request.files:
        return jsonify({'error': '没有选择文件'}), 400

    file = request.files['file']
    if not file.filename.lower().endswith('.pdf'):
        return jsonify({'error': '请上传PDF文件'}), 400

    filename = secure_filename(file.filename)
    # Preserve Chinese filename
    original_name = file.filename
    filepath = os.path.join(current_app.config['UPLOAD_FOLDER'], original_name)
    file.save(filepath)

    try:
        data = parse_purchase_pdf(filepath)
        data['pdf_filename'] = original_name

        # Check if PO already exists
        existing = PurchaseOrder.query.filter_by(po_no=data.get('po_no', '')).first()
        if existing:
            data['warning'] = f"采购单 {data['po_no']} 已存在，保存将覆盖原有数据"

        return jsonify(data)
    except Exception as e:
        return jsonify({'error': f'PDF解析失败: {str(e)}'}), 400


@bp.route('/save', methods=['POST'])
def save_parsed():
    """Save parsed PDF data to database."""
    data = request.get_json()
    if not data:
        return jsonify({'error': '无数据'}), 400

    po_no = data.get('po_no', '')

    # Find or create supplier
    supplier_name = data.get('supplier_name', '')
    supplier = Supplier.query.filter_by(name=supplier_name).first()
    if not supplier:
        supplier = Supplier(
            name=supplier_name,
            short_name=supplier_name[:2] if supplier_name else '',
            contact=data.get('supplier_contact', ''),
            tel=data.get('supplier_tel', ''),
            fax=data.get('supplier_fax', ''),
        )
        db.session.add(supplier)
        db.session.flush()

    # Delete existing PO if overwriting
    existing = PurchaseOrder.query.filter_by(po_no=po_no).first()
    if existing:
        db.session.delete(existing)
        db.session.flush()

    # Create PurchaseOrder
    order = PurchaseOrder(
        po_no=po_no,
        po_date=_parse_date(data.get('po_date')),
        supplier_id=supplier.id,
        delivery_date=_parse_date(data.get('delivery_date')),
        receiver=data.get('receiver', ''),
        total_amount=sum(item.get('amount', 0) for item in data.get('items', [])),
        pdf_filename=data.get('pdf_filename', ''),
    )
    db.session.add(order)
    db.session.flush()

    # Create PurchaseItems
    for item_data in data.get('items', []):
        item = PurchaseItem(
            purchase_order_id=order.id,
            material_code=item_data.get('material_code', ''),
            product_code=item_data.get('product_code', ''),
            product_name=item_data.get('product_name', ''),
            specification=item_data.get('specification', ''),
            quantity=item_data.get('quantity', 0),
            unit=item_data.get('unit', 'PCS'),
            unit_price=item_data.get('unit_price', 0),
            amount=item_data.get('amount', 0),
            remarks=item_data.get('remarks', ''),
        )
        db.session.add(item)

    db.session.commit()
    return jsonify({'success': True, 'message': f'采购单 {po_no} 已保存，共 {len(data.get("items", []))} 条明细'})
```

- [ ] **Step 2: Create upload.html with drag-drop and preview**

```html
{% extends "base.html" %}
{% block title %}PDF导入{% endblock %}
{% block content %}
<h2><i class="bi bi-cloud-upload me-2"></i>PDF导入</h2>

<!-- Upload Area -->
<div id="dropZone" class="border border-3 border-dashed rounded p-5 text-center mb-4"
     style="border-color: #dee2e6 !important; cursor: pointer;">
    <i class="bi bi-file-earmark-pdf" style="font-size: 3rem; color: #dc3545;"></i>
    <p class="mt-3 mb-1">拖拽PDF文件到此处，或点击选择文件</p>
    <p class="text-muted small">支持批量上传多个采购单PDF</p>
    <input type="file" id="fileInput" accept=".pdf" multiple class="d-none">
</div>

<!-- Parse Result Preview -->
<div id="previewSection" class="d-none">
    <div class="card mb-3">
        <div class="card-header bg-primary text-white d-flex justify-content-between align-items-center">
            <span><i class="bi bi-eye me-2"></i>解析预览</span>
            <span id="warningBadge" class="badge bg-warning text-dark d-none"></span>
        </div>
        <div class="card-body">
            <!-- Header Info -->
            <div class="row mb-3">
                <div class="col-md-3"><strong>采购单号：</strong><span id="previewPoNo"></span></div>
                <div class="col-md-3"><strong>日期：</strong><span id="previewDate"></span></div>
                <div class="col-md-3"><strong>供应商：</strong><span id="previewSupplier"></span></div>
                <div class="col-md-3"><strong>交货期：</strong><span id="previewDelivery"></span></div>
            </div>
            <!-- Items Table -->
            <table class="table table-sm table-bordered table-hover">
                <thead class="table-light">
                    <tr>
                        <th>#</th>
                        <th>物料编号</th>
                        <th>货号</th>
                        <th>货品名称</th>
                        <th>规格</th>
                        <th>数量</th>
                        <th>单位</th>
                        <th>单价</th>
                        <th>金额</th>
                    </tr>
                </thead>
                <tbody id="previewBody"></tbody>
                <tfoot>
                    <tr class="table-warning">
                        <td colspan="8" class="text-end"><strong>合计</strong></td>
                        <td><strong id="previewTotal"></strong></td>
                    </tr>
                </tfoot>
            </table>
            <div class="text-end">
                <button id="btnSave" class="btn btn-success"><i class="bi bi-check-lg me-1"></i>确认保存</button>
                <button id="btnCancel" class="btn btn-secondary ms-2"><i class="bi bi-x-lg me-1"></i>取消</button>
            </div>
        </div>
    </div>
</div>

<!-- Processing Status -->
<div id="statusSection" class="d-none">
    <div id="statusList"></div>
</div>
{% endblock %}

{% block extra_js %}
<script>
const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
let currentParsedData = null;

// Drag & drop
dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('border-primary'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('border-primary'));
dropZone.addEventListener('drop', e => {
    e.preventDefault();
    dropZone.classList.remove('border-primary');
    handleFiles(e.dataTransfer.files);
});
fileInput.addEventListener('change', () => handleFiles(fileInput.files));

function handleFiles(files) {
    for (let file of files) {
        uploadAndParse(file);
    }
}

function uploadAndParse(file) {
    const formData = new FormData();
    formData.append('file', file);

    fetch('/upload/parse', { method: 'POST', body: formData })
        .then(r => r.json())
        .then(data => {
            if (data.error) {
                alert(data.error);
                return;
            }
            currentParsedData = data;
            showPreview(data);
        })
        .catch(err => alert('上传失败: ' + err));
}

function showPreview(data) {
    document.getElementById('previewSection').classList.remove('d-none');
    document.getElementById('previewPoNo').textContent = data.po_no || '';
    document.getElementById('previewDate').textContent = data.po_date || '';
    document.getElementById('previewSupplier').textContent = data.supplier_name || '';
    document.getElementById('previewDelivery').textContent = data.delivery_date || '';

    if (data.warning) {
        const badge = document.getElementById('warningBadge');
        badge.textContent = data.warning;
        badge.classList.remove('d-none');
    }

    const tbody = document.getElementById('previewBody');
    tbody.innerHTML = '';
    let total = 0;
    data.items.forEach((item, idx) => {
        total += item.amount || 0;
        tbody.innerHTML += `<tr>
            <td>${idx + 1}</td>
            <td>${item.material_code || ''}</td>
            <td>${item.product_code || ''}</td>
            <td>${item.product_name || ''}</td>
            <td>${item.specification || ''}</td>
            <td>${item.quantity || 0}</td>
            <td>${item.unit || 'PCS'}</td>
            <td>${item.unit_price || 0}</td>
            <td>${(item.amount || 0).toFixed(2)}</td>
        </tr>`;
    });
    document.getElementById('previewTotal').textContent = total.toFixed(2);
}

document.getElementById('btnSave').addEventListener('click', () => {
    if (!currentParsedData) return;
    fetch('/upload/save', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(currentParsedData)
    })
    .then(r => r.json())
    .then(data => {
        if (data.success) {
            alert(data.message);
            document.getElementById('previewSection').classList.add('d-none');
            currentParsedData = null;
        } else {
            alert(data.error || '保存失败');
        }
    });
});

document.getElementById('btnCancel').addEventListener('click', () => {
    document.getElementById('previewSection').classList.add('d-none');
    currentParsedData = null;
});
</script>
{% endblock %}
```

- [ ] **Step 3: Verify upload flow works end-to-end**

Run: `python app.py`
Test: Upload the sample PDF via browser, verify preview table shows correct data, click save, check database.

- [ ] **Step 4: Commit**

```bash
git add routes/upload.py templates/upload.html
git commit -m "feat: PDF upload with parse preview and save to database"
```

---

### Task 4: Purchase Data Management

**Files:**
- Modify: `routes/purchase.py`
- Modify: `templates/purchases.html`
- Create: `templates/purchase_detail.html`

- [ ] **Step 1: Implement purchase routes**

```python
# routes/purchase.py
from flask import Blueprint, render_template, request, jsonify, flash, redirect, url_for
from models import db, PurchaseOrder, PurchaseItem, Supplier

bp = Blueprint('purchase', __name__, url_prefix='/purchases')


@bp.route('/')
def list_purchases():
    suppliers = Supplier.query.order_by(Supplier.short_name).all()
    return render_template('purchases.html', suppliers=suppliers)


@bp.route('/api/list')
def api_list():
    """Return purchase orders as JSON for DataTables."""
    query = PurchaseOrder.query.join(Supplier)

    # Filters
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
            'id': o.id,
            'po_no': o.po_no,
            'po_date': o.po_date.strftime('%Y-%m-%d') if o.po_date else '',
            'supplier': o.supplier.short_name or o.supplier.name,
            'total_amount': o.total_amount or 0,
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
    for field in ['product_code', 'product_name', 'specification',
                  'quantity', 'unit', 'unit_price', 'amount', 'remarks']:
        if field in data:
            setattr(item, field, data[field])
    db.session.commit()
    return jsonify({'success': True})
```

- [ ] **Step 2: Create purchases.html**

```html
{% extends "base.html" %}
{% block title %}采购管理{% endblock %}
{% block content %}
<h2><i class="bi bi-cart me-2"></i>采购管理</h2>

<!-- Filters -->
<div class="card mb-3">
    <div class="card-body">
        <form id="filterForm" class="row g-3">
            <div class="col-md-3">
                <label class="form-label">供应商</label>
                <select id="filterSupplier" class="form-select">
                    <option value="">全部</option>
                    {% for s in suppliers %}
                    <option value="{{ s.id }}">{{ s.short_name or s.name }}</option>
                    {% endfor %}
                </select>
            </div>
            <div class="col-md-2">
                <label class="form-label">开始日期</label>
                <input type="date" id="filterDateFrom" class="form-control">
            </div>
            <div class="col-md-2">
                <label class="form-label">结束日期</label>
                <input type="date" id="filterDateTo" class="form-control">
            </div>
            <div class="col-md-3">
                <label class="form-label">采购单号</label>
                <input type="text" id="filterPoNo" class="form-control" placeholder="输入单号搜索">
            </div>
            <div class="col-md-2 d-flex align-items-end">
                <button type="button" id="btnFilter" class="btn btn-primary w-100">
                    <i class="bi bi-search me-1"></i>查询
                </button>
            </div>
        </form>
    </div>
</div>

<!-- Data Table -->
<table id="purchaseTable" class="table table-striped table-hover" style="width:100%">
    <thead>
        <tr>
            <th>采购单号</th>
            <th>日期</th>
            <th>供应商</th>
            <th>金额(RMB)</th>
            <th>交货期</th>
            <th>明细数</th>
            <th>操作</th>
        </tr>
    </thead>
</table>
{% endblock %}

{% block extra_js %}
<script>
let table = $('#purchaseTable').DataTable({
    ajax: { url: '/purchases/api/list', dataSrc: 'data' },
    columns: [
        { data: 'po_no' },
        { data: 'po_date' },
        { data: 'supplier' },
        { data: 'total_amount', render: v => v.toFixed(2) },
        { data: 'delivery_date' },
        { data: 'item_count' },
        { data: null, render: d => `
            <a href="/purchases/${d.id}" class="btn btn-sm btn-outline-primary"><i class="bi bi-eye"></i></a>
            <button class="btn btn-sm btn-outline-danger btn-delete" data-id="${d.id}" data-po="${d.po_no}"><i class="bi bi-trash"></i></button>
        `}
    ],
    language: { url: '//cdn.datatables.net/plug-ins/1.13.8/i18n/zh.json' },
    order: [[1, 'desc']]
});

document.getElementById('btnFilter').addEventListener('click', () => {
    const params = new URLSearchParams({
        supplier_id: document.getElementById('filterSupplier').value,
        date_from: document.getElementById('filterDateFrom').value,
        date_to: document.getElementById('filterDateTo').value,
        po_no: document.getElementById('filterPoNo').value,
    });
    table.ajax.url('/purchases/api/list?' + params).load();
});

$('#purchaseTable').on('click', '.btn-delete', function() {
    const id = $(this).data('id');
    const po = $(this).data('po');
    if (confirm(`确定删除采购单 ${po} 吗？`)) {
        fetch(`/purchases/${id}/delete`, { method: 'POST' })
            .then(() => table.ajax.reload());
    }
});
</script>
{% endblock %}
```

- [ ] **Step 3: Create purchase_detail.html**

```html
{% extends "base.html" %}
{% block title %}采购单详情 - {{ order.po_no }}{% endblock %}
{% block content %}
<div class="d-flex justify-content-between align-items-center mb-3">
    <h2><i class="bi bi-file-text me-2"></i>{{ order.po_no }}</h2>
    <a href="{{ url_for('purchase.list_purchases') }}" class="btn btn-outline-secondary">
        <i class="bi bi-arrow-left me-1"></i>返回列表
    </a>
</div>

<div class="row mb-3">
    <div class="col-md-3"><strong>供应商：</strong>{{ order.supplier.name }}</div>
    <div class="col-md-2"><strong>日期：</strong>{{ order.po_date }}</div>
    <div class="col-md-2"><strong>交货期：</strong>{{ order.delivery_date }}</div>
    <div class="col-md-2"><strong>收货人：</strong>{{ order.receiver }}</div>
    <div class="col-md-3"><strong>合计：</strong>¥{{ "%.2f"|format(order.total_amount or 0) }}</div>
</div>

<table class="table table-bordered table-hover">
    <thead class="table-light">
        <tr>
            <th>#</th><th>物料编号</th><th>货号</th><th>货品名称</th><th>规格</th>
            <th>数量</th><th>单位</th><th>单价</th><th>金额</th><th>备注</th>
        </tr>
    </thead>
    <tbody>
        {% for item in items %}
        <tr>
            <td>{{ loop.index }}</td>
            <td>{{ item.material_code }}</td>
            <td>{{ item.product_code }}</td>
            <td>{{ item.product_name }}</td>
            <td>{{ item.specification }}</td>
            <td>{{ item.quantity }}</td>
            <td>{{ item.unit }}</td>
            <td>{{ item.unit_price }}</td>
            <td>{{ "%.2f"|format(item.amount or 0) }}</td>
            <td>{{ item.remarks or '' }}</td>
        </tr>
        {% endfor %}
    </tbody>
</table>
{% endblock %}
```

- [ ] **Step 4: Verify purchase management works**

Run: `python app.py`
Test: Navigate to /purchases, verify DataTables loads, filters work, click detail shows items.

- [ ] **Step 5: Commit**

```bash
git add routes/purchase.py templates/purchases.html templates/purchase_detail.html
git commit -m "feat: purchase data management with list, detail, filter, delete"
```

---

### Task 5: Supplier Management

**Files:**
- Modify: `routes/supplier.py`
- Modify: `templates/suppliers.html`

- [ ] **Step 1: Implement supplier routes**

```python
# routes/supplier.py
from flask import Blueprint, render_template, request, jsonify
from models import db, Supplier, PurchaseOrder
from sqlalchemy import func

bp = Blueprint('supplier', __name__, url_prefix='/suppliers')


@bp.route('/')
def list_suppliers():
    suppliers = db.session.query(
        Supplier,
        func.count(PurchaseOrder.id).label('order_count'),
        func.coalesce(func.sum(PurchaseOrder.total_amount), 0).label('total_amount')
    ).outerjoin(PurchaseOrder).group_by(Supplier.id).order_by(Supplier.short_name).all()
    return render_template('suppliers.html', suppliers=suppliers)


@bp.route('/<int:supplier_id>/update', methods=['POST'])
def update_supplier(supplier_id):
    supplier = Supplier.query.get_or_404(supplier_id)
    data = request.get_json()
    for field in ['name', 'short_name', 'contact', 'tel', 'fax', 'address']:
        if field in data:
            setattr(supplier, field, data[field])
    db.session.commit()
    return jsonify({'success': True})
```

- [ ] **Step 2: Create suppliers.html**

```html
{% extends "base.html" %}
{% block title %}供应商管理{% endblock %}
{% block content %}
<h2><i class="bi bi-building me-2"></i>供应商管理</h2>

<table id="supplierTable" class="table table-striped table-hover">
    <thead>
        <tr>
            <th>简称</th><th>全称</th><th>联系人</th><th>电话</th>
            <th>订单数</th><th>总金额(RMB)</th><th>操作</th>
        </tr>
    </thead>
    <tbody>
        {% for s, order_count, total_amount in suppliers %}
        <tr>
            <td>{{ s.short_name or '' }}</td>
            <td>{{ s.name }}</td>
            <td>{{ s.contact or '' }}</td>
            <td>{{ s.tel or '' }}</td>
            <td>{{ order_count }}</td>
            <td>{{ "%.2f"|format(total_amount) }}</td>
            <td>
                <button class="btn btn-sm btn-outline-primary btn-edit"
                        data-id="{{ s.id }}"
                        data-name="{{ s.name }}"
                        data-short="{{ s.short_name or '' }}"
                        data-contact="{{ s.contact or '' }}"
                        data-tel="{{ s.tel or '' }}"
                        data-fax="{{ s.fax or '' }}"
                        data-address="{{ s.address or '' }}">
                    <i class="bi bi-pencil"></i>
                </button>
            </td>
        </tr>
        {% endfor %}
    </tbody>
</table>

<!-- Edit Modal -->
<div class="modal fade" id="editModal" tabindex="-1">
    <div class="modal-dialog">
        <div class="modal-content">
            <div class="modal-header">
                <h5 class="modal-title">编辑供应商</h5>
                <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
            </div>
            <div class="modal-body">
                <input type="hidden" id="editId">
                <div class="mb-3"><label class="form-label">全称</label><input type="text" id="editName" class="form-control"></div>
                <div class="mb-3"><label class="form-label">简称</label><input type="text" id="editShort" class="form-control"></div>
                <div class="mb-3"><label class="form-label">联系人</label><input type="text" id="editContact" class="form-control"></div>
                <div class="mb-3"><label class="form-label">电话</label><input type="text" id="editTel" class="form-control"></div>
                <div class="mb-3"><label class="form-label">传真</label><input type="text" id="editFax" class="form-control"></div>
                <div class="mb-3"><label class="form-label">地址</label><input type="text" id="editAddress" class="form-control"></div>
            </div>
            <div class="modal-footer">
                <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">取消</button>
                <button type="button" id="btnSaveSupplier" class="btn btn-primary">保存</button>
            </div>
        </div>
    </div>
</div>
{% endblock %}

{% block extra_js %}
<script>
$('#supplierTable').DataTable({
    language: { url: '//cdn.datatables.net/plug-ins/1.13.8/i18n/zh.json' },
    order: [[0, 'asc']]
});

$('.btn-edit').click(function() {
    const btn = $(this);
    $('#editId').val(btn.data('id'));
    $('#editName').val(btn.data('name'));
    $('#editShort').val(btn.data('short'));
    $('#editContact').val(btn.data('contact'));
    $('#editTel').val(btn.data('tel'));
    $('#editFax').val(btn.data('fax'));
    $('#editAddress').val(btn.data('address'));
    new bootstrap.Modal('#editModal').show();
});

$('#btnSaveSupplier').click(function() {
    const id = $('#editId').val();
    fetch(`/suppliers/${id}/update`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
            name: $('#editName').val(),
            short_name: $('#editShort').val(),
            contact: $('#editContact').val(),
            tel: $('#editTel').val(),
            fax: $('#editFax').val(),
            address: $('#editAddress').val(),
        })
    }).then(() => location.reload());
});
</script>
{% endblock %}
```

- [ ] **Step 3: Verify and commit**

Run: `python app.py`, test supplier list and edit modal.

```bash
git add routes/supplier.py templates/suppliers.html
git commit -m "feat: supplier management with list and edit"
```

---

### Task 6: Excel Export

**Files:**
- Modify: `routes/export.py`
- Modify: `templates/purchases.html` (add export button)

- [ ] **Step 1: Implement export route**

```python
# routes/export.py
import io
from flask import Blueprint, request, send_file
from models import db, Supplier, PurchaseOrder, PurchaseItem
import pandas as pd

bp = Blueprint('export', __name__, url_prefix='/export')


@bp.route('/excel')
def export_excel():
    """Export purchase data as Excel with one sheet per supplier."""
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

    # Group by supplier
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
            '单价RMB': item.unit_price,
            '金额RMB': item.amount,
            '交货期': order.delivery_date.strftime('%Y-%m-%d') if order.delivery_date else '',
            '备注': item.remarks or '',
        })

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for sheet_name, rows in supplier_data.items():
            df = pd.DataFrame(rows)
            # Truncate sheet name to 31 chars (Excel limit)
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)

    output.seek(0)
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='采购数据.xlsx'
    )
```

- [ ] **Step 2: Add export button to purchases.html**

Add after the filter form card, before the DataTable:

```html
<div class="mb-3 text-end">
    <button id="btnExport" class="btn btn-success">
        <i class="bi bi-file-earmark-excel me-1"></i>导出Excel
    </button>
</div>
```

Add JS for export button:

```javascript
document.getElementById('btnExport').addEventListener('click', () => {
    const params = new URLSearchParams({
        supplier_id: document.getElementById('filterSupplier').value,
        date_from: document.getElementById('filterDateFrom').value,
        date_to: document.getElementById('filterDateTo').value,
    });
    window.location.href = '/export/excel?' + params;
});
```

- [ ] **Step 3: Verify export and commit**

Test: Click export, verify Excel file has correct sheets and data format.

```bash
git add routes/export.py templates/purchases.html
git commit -m "feat: Excel export by supplier with date filtering"
```

---

### Task 7: Delivery Reconciliation (Stub)

**Files:**
- Modify: `routes/delivery.py`
- Modify: `templates/delivery.html`

- [ ] **Step 1: Implement basic delivery view and manual entry**

```python
# routes/delivery.py
from flask import Blueprint, render_template, request, jsonify
from models import db, PurchaseOrder, PurchaseItem, DeliveryRecord, Supplier
from sqlalchemy import func

bp = Blueprint('delivery', __name__, url_prefix='/delivery')


@bp.route('/')
def delivery_page():
    suppliers = Supplier.query.order_by(Supplier.short_name).all()
    return render_template('delivery.html', suppliers=suppliers)


@bp.route('/api/reconciliation')
def api_reconciliation():
    """Return reconciliation data: purchase items with delivery status."""
    supplier_id = request.args.get('supplier_id', type=int)
    po_no = request.args.get('po_no', '').strip()

    query = db.session.query(PurchaseItem).join(PurchaseOrder).join(Supplier)

    if supplier_id:
        query = query.filter(PurchaseOrder.supplier_id == supplier_id)
    if po_no:
        query = query.filter(PurchaseOrder.po_no.contains(po_no))

    items = query.order_by(PurchaseOrder.po_date.desc()).all()
    result = []
    for item in items:
        delivered_qty = db.session.query(
            func.coalesce(func.sum(DeliveryRecord.delivered_quantity), 0)
        ).filter(DeliveryRecord.purchase_item_id == item.id).scalar()

        diff = delivered_qty - item.quantity
        if delivered_qty == 0:
            status = 'undelivered'
        elif diff < 0:
            status = 'partial'
        elif diff == 0:
            status = 'complete'
        else:
            status = 'over'

        result.append({
            'item_id': item.id,
            'po_no': item.order.po_no,
            'po_date': item.order.po_date.strftime('%Y-%m-%d') if item.order.po_date else '',
            'supplier': item.order.supplier.short_name or item.order.supplier.name,
            'product_code': item.product_code,
            'product_name': item.product_name,
            'quantity': item.quantity,
            'delivered_qty': delivered_qty,
            'diff': diff,
            'status': status,
            'delivery_date': item.order.delivery_date.strftime('%Y-%m-%d') if item.order.delivery_date else '',
        })
    return jsonify({'data': result})


@bp.route('/api/record', methods=['POST'])
def add_delivery_record():
    """Add a delivery record for a purchase item."""
    data = request.get_json()
    record = DeliveryRecord(
        purchase_item_id=data['item_id'],
        delivery_date=data.get('delivery_date'),
        delivered_quantity=data.get('delivered_quantity', 0),
        remarks=data.get('remarks', ''),
    )
    db.session.add(record)
    db.session.commit()
    return jsonify({'success': True})
```

- [ ] **Step 2: Create delivery.html**

```html
{% extends "base.html" %}
{% block title %}收货对账{% endblock %}
{% block content %}
<h2><i class="bi bi-clipboard-check me-2"></i>收货对账</h2>

<div class="card mb-3">
    <div class="card-body">
        <form class="row g-3">
            <div class="col-md-4">
                <label class="form-label">供应商</label>
                <select id="filterSupplier" class="form-select">
                    <option value="">全部</option>
                    {% for s in suppliers %}
                    <option value="{{ s.id }}">{{ s.short_name or s.name }}</option>
                    {% endfor %}
                </select>
            </div>
            <div class="col-md-4">
                <label class="form-label">采购单号</label>
                <input type="text" id="filterPoNo" class="form-control">
            </div>
            <div class="col-md-4 d-flex align-items-end">
                <button type="button" id="btnFilter" class="btn btn-primary w-100">
                    <i class="bi bi-search me-1"></i>查询
                </button>
            </div>
        </form>
    </div>
</div>

<table id="deliveryTable" class="table table-bordered table-hover" style="width:100%">
    <thead>
        <tr>
            <th>采购单号</th><th>供应商</th><th>货号</th><th>货品名称</th>
            <th>采购数量</th><th>已交数量</th><th>差异</th><th>状态</th><th>操作</th>
        </tr>
    </thead>
</table>

<!-- Add Delivery Modal -->
<div class="modal fade" id="deliveryModal" tabindex="-1">
    <div class="modal-dialog">
        <div class="modal-content">
            <div class="modal-header"><h5 class="modal-title">录入交货</h5><button type="button" class="btn-close" data-bs-dismiss="modal"></button></div>
            <div class="modal-body">
                <input type="hidden" id="deliveryItemId">
                <div class="mb-3"><label class="form-label">交货日期</label><input type="date" id="deliveryDate" class="form-control"></div>
                <div class="mb-3"><label class="form-label">交货数量</label><input type="number" id="deliveryQty" class="form-control"></div>
                <div class="mb-3"><label class="form-label">备注</label><input type="text" id="deliveryRemarks" class="form-control"></div>
            </div>
            <div class="modal-footer">
                <button type="button" class="btn btn-secondary" data-bs-dismiss="modal">取消</button>
                <button type="button" id="btnSaveDelivery" class="btn btn-primary">保存</button>
            </div>
        </div>
    </div>
</div>
{% endblock %}

{% block extra_js %}
<script>
const statusMap = {
    undelivered: '<span class="badge bg-danger">未交</span>',
    partial: '<span class="badge bg-warning text-dark">少交</span>',
    complete: '<span class="badge bg-success">已完成</span>',
    over: '<span class="badge bg-info">超交</span>'
};

let table = $('#deliveryTable').DataTable({
    ajax: { url: '/delivery/api/reconciliation', dataSrc: 'data' },
    columns: [
        { data: 'po_no' },
        { data: 'supplier' },
        { data: 'product_code' },
        { data: 'product_name' },
        { data: 'quantity' },
        { data: 'delivered_qty' },
        { data: 'diff' },
        { data: 'status', render: v => statusMap[v] || v },
        { data: null, render: d => `<button class="btn btn-sm btn-outline-success btn-deliver" data-id="${d.item_id}"><i class="bi bi-plus-circle"></i></button>` }
    ],
    language: { url: '//cdn.datatables.net/plug-ins/1.13.8/i18n/zh.json' }
});

$('#btnFilter').click(() => {
    const params = new URLSearchParams({
        supplier_id: $('#filterSupplier').val(),
        po_no: $('#filterPoNo').val(),
    });
    table.ajax.url('/delivery/api/reconciliation?' + params).load();
});

$('#deliveryTable').on('click', '.btn-deliver', function() {
    $('#deliveryItemId').val($(this).data('id'));
    $('#deliveryDate').val(new Date().toISOString().slice(0, 10));
    new bootstrap.Modal('#deliveryModal').show();
});

$('#btnSaveDelivery').click(() => {
    fetch('/delivery/api/record', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
            item_id: parseInt($('#deliveryItemId').val()),
            delivery_date: $('#deliveryDate').val(),
            delivered_quantity: parseInt($('#deliveryQty').val()),
            remarks: $('#deliveryRemarks').val(),
        })
    }).then(() => {
        bootstrap.Modal.getInstance('#deliveryModal').hide();
        table.ajax.reload();
    });
});
</script>
{% endblock %}
```

- [ ] **Step 3: Verify and commit**

```bash
git add routes/delivery.py templates/delivery.html
git commit -m "feat: delivery reconciliation with status tracking and manual entry"
```

---

### Task 8: Statistics Dashboard

**Files:**
- Modify: `routes/dashboard.py`
- Modify: `templates/dashboard.html`

- [ ] **Step 1: Implement dashboard API routes**

```python
# routes/dashboard.py
from flask import Blueprint, render_template, request, jsonify
from models import db, PurchaseOrder, PurchaseItem, Supplier, DeliveryRecord
from sqlalchemy import func, extract

bp = Blueprint('dashboard', __name__, url_prefix='/dashboard')


@bp.route('/')
def dashboard_page():
    return render_template('dashboard.html')


@bp.route('/api/by_supplier')
def by_supplier():
    """Purchase amount grouped by supplier."""
    rows = db.session.query(
        Supplier.short_name,
        func.sum(PurchaseOrder.total_amount).label('total')
    ).join(PurchaseOrder).group_by(Supplier.id).order_by(func.sum(PurchaseOrder.total_amount).desc()).all()
    return jsonify({
        'labels': [r[0] or '未知' for r in rows],
        'data': [float(r[1] or 0) for r in rows]
    })


@bp.route('/api/by_month')
def by_month():
    """Monthly purchase trend."""
    rows = db.session.query(
        func.strftime('%Y-%m', PurchaseOrder.po_date).label('month'),
        func.sum(PurchaseOrder.total_amount).label('total')
    ).group_by('month').order_by('month').all()
    return jsonify({
        'labels': [r[0] for r in rows],
        'data': [float(r[1] or 0) for r in rows]
    })


@bp.route('/api/by_product')
def by_product():
    """Top N products by quantity."""
    n = request.args.get('n', 20, type=int)
    rows = db.session.query(
        PurchaseItem.product_code,
        func.sum(PurchaseItem.quantity).label('total_qty'),
        func.sum(PurchaseItem.amount).label('total_amount')
    ).group_by(PurchaseItem.product_code).order_by(func.sum(PurchaseItem.quantity).desc()).limit(n).all()
    return jsonify({
        'labels': [r[0] or '未知' for r in rows],
        'quantities': [int(r[1] or 0) for r in rows],
        'amounts': [float(r[2] or 0) for r in rows]
    })


@bp.route('/api/delivery_stats')
def delivery_stats():
    """Delivery status statistics."""
    items = PurchaseItem.query.all()
    stats = {'on_time': 0, 'late': 0, 'undelivered': 0, 'partial': 0}
    for item in items:
        delivered_qty = db.session.query(
            func.coalesce(func.sum(DeliveryRecord.delivered_quantity), 0)
        ).filter(DeliveryRecord.purchase_item_id == item.id).scalar()

        if delivered_qty == 0:
            stats['undelivered'] += 1
        elif delivered_qty < item.quantity:
            stats['partial'] += 1
        else:
            # Check if on time
            last_delivery = DeliveryRecord.query.filter_by(
                purchase_item_id=item.id
            ).order_by(DeliveryRecord.delivery_date.desc()).first()
            if last_delivery and item.order.delivery_date and last_delivery.delivery_date <= item.order.delivery_date:
                stats['on_time'] += 1
            else:
                stats['late'] += 1

    return jsonify(stats)


@bp.route('/api/period_compare')
def period_compare():
    """Compare purchase amounts between two time periods."""
    p1_from = request.args.get('p1_from')
    p1_to = request.args.get('p1_to')
    p2_from = request.args.get('p2_from')
    p2_to = request.args.get('p2_to')

    def get_period_data(date_from, date_to):
        rows = db.session.query(
            Supplier.short_name,
            func.sum(PurchaseOrder.total_amount).label('total')
        ).join(PurchaseOrder).filter(
            PurchaseOrder.po_date >= date_from,
            PurchaseOrder.po_date <= date_to
        ).group_by(Supplier.id).all()
        return {r[0] or '未知': float(r[1] or 0) for r in rows}

    data1 = get_period_data(p1_from, p1_to) if p1_from and p1_to else {}
    data2 = get_period_data(p2_from, p2_to) if p2_from and p2_to else {}
    all_suppliers = sorted(set(list(data1.keys()) + list(data2.keys())))

    return jsonify({
        'labels': all_suppliers,
        'period1': [data1.get(s, 0) for s in all_suppliers],
        'period2': [data2.get(s, 0) for s in all_suppliers],
    })
```

- [ ] **Step 2: Create dashboard.html**

```html
{% extends "base.html" %}
{% block title %}统计图表{% endblock %}
{% block content %}
<h2><i class="bi bi-bar-chart me-2"></i>统计图表</h2>

<div class="row mb-4">
    <div class="col-md-6">
        <div class="card">
            <div class="card-header">按供应商采购金额</div>
            <div class="card-body"><canvas id="chartSupplier"></canvas></div>
        </div>
    </div>
    <div class="col-md-6">
        <div class="card">
            <div class="card-header">按月采购趋势</div>
            <div class="card-body"><canvas id="chartMonthly"></canvas></div>
        </div>
    </div>
</div>
<div class="row mb-4">
    <div class="col-md-6">
        <div class="card">
            <div class="card-header">按货号采购量 Top 20</div>
            <div class="card-body"><canvas id="chartProduct"></canvas></div>
        </div>
    </div>
    <div class="col-md-6">
        <div class="card">
            <div class="card-header">交货情况</div>
            <div class="card-body"><canvas id="chartDelivery"></canvas></div>
        </div>
    </div>
</div>
<div class="row mb-4">
    <div class="col-12">
        <div class="card">
            <div class="card-header">按时间段对比</div>
            <div class="card-body">
                <div class="row mb-3">
                    <div class="col-md-2"><label class="form-label">时段1 开始</label><input type="date" id="p1From" class="form-control"></div>
                    <div class="col-md-2"><label class="form-label">时段1 结束</label><input type="date" id="p1To" class="form-control"></div>
                    <div class="col-md-2"><label class="form-label">时段2 开始</label><input type="date" id="p2From" class="form-control"></div>
                    <div class="col-md-2"><label class="form-label">时段2 结束</label><input type="date" id="p2To" class="form-control"></div>
                    <div class="col-md-2 d-flex align-items-end"><button id="btnCompare" class="btn btn-primary w-100">对比</button></div>
                </div>
                <canvas id="chartCompare"></canvas>
            </div>
        </div>
    </div>
</div>
{% endblock %}

{% block extra_js %}
<script>
// Supplier chart
fetch('/dashboard/api/by_supplier').then(r => r.json()).then(data => {
    new Chart('chartSupplier', {
        type: 'bar',
        data: {
            labels: data.labels,
            datasets: [{ label: '采购金额(RMB)', data: data.data, backgroundColor: 'rgba(54, 162, 235, 0.7)' }]
        },
        options: { indexAxis: 'y', responsive: true }
    });
});

// Monthly chart
fetch('/dashboard/api/by_month').then(r => r.json()).then(data => {
    new Chart('chartMonthly', {
        type: 'line',
        data: {
            labels: data.labels,
            datasets: [{ label: '月度采购金额(RMB)', data: data.data, borderColor: '#198754', fill: false, tension: 0.3 }]
        }
    });
});

// Product chart
fetch('/dashboard/api/by_product').then(r => r.json()).then(data => {
    new Chart('chartProduct', {
        type: 'bar',
        data: {
            labels: data.labels,
            datasets: [{ label: '采购数量', data: data.quantities, backgroundColor: 'rgba(255, 159, 64, 0.7)' }]
        }
    });
});

// Delivery chart
fetch('/dashboard/api/delivery_stats').then(r => r.json()).then(data => {
    new Chart('chartDelivery', {
        type: 'doughnut',
        data: {
            labels: ['准时交货', '延迟交货', '未交货', '部分交货'],
            datasets: [{ data: [data.on_time, data.late, data.undelivered, data.partial],
                backgroundColor: ['#198754', '#dc3545', '#6c757d', '#ffc107'] }]
        }
    });
});

// Period comparison chart
let compareChart = null;
document.getElementById('btnCompare').addEventListener('click', () => {
    const params = new URLSearchParams({
        p1_from: document.getElementById('p1From').value,
        p1_to: document.getElementById('p1To').value,
        p2_from: document.getElementById('p2From').value,
        p2_to: document.getElementById('p2To').value,
    });
    fetch('/dashboard/api/period_compare?' + params).then(r => r.json()).then(data => {
        if (compareChart) compareChart.destroy();
        compareChart = new Chart('chartCompare', {
            type: 'bar',
            data: {
                labels: data.labels,
                datasets: [
                    { label: '时段1', data: data.period1, backgroundColor: 'rgba(54,162,235,0.7)' },
                    { label: '时段2', data: data.period2, backgroundColor: 'rgba(255,99,132,0.7)' }
                ]
            }
        });
    });
});
</script>
{% endblock %}
```

- [ ] **Step 3: Verify and commit**

```bash
git add routes/dashboard.py templates/dashboard.html
git commit -m "feat: statistics dashboard with supplier, monthly, product, delivery, period comparison charts"
```

---

### Task 9: Final Polish & Testing

**Files:**
- Modify: `static/css/style.css`
- Modify: `static/js/app.js`

- [ ] **Step 1: Add CSS styles**

```css
/* static/css/style.css */
#sidebar .nav-link:hover {
    background-color: rgba(255, 255, 255, 0.1);
    border-radius: 0.375rem;
}

.border-dashed {
    border-style: dashed !important;
}

#dropZone.border-primary {
    background-color: rgba(13, 110, 253, 0.05);
}
```

- [ ] **Step 2: Add app.js with DataTables defaults**

```javascript
// static/js/app.js
// DataTables default settings
if ($.fn.DataTable) {
    $.extend($.fn.DataTable.defaults, {
        pageLength: 25,
        responsive: true,
    });
}
```

- [ ] **Step 3: End-to-end test**

Run: `python app.py`
Test the full flow:
1. Upload PDF → preview → save
2. View purchase list → filter → detail
3. Supplier list → edit
4. Delivery reconciliation → add record
5. Dashboard charts render
6. Export Excel

- [ ] **Step 4: Commit**

```bash
git add static/
git commit -m "feat: styles and JS polish for final release"
```
