# 采购管理系统设计文档

## 概述

为东莞华登塑胶制品有限公司构建一个采购管理Web系统。核心功能是导入PDF格式的采购单，自动解析并存储数据，提供查询、统计、对账、导出等功能。单人使用，无需登录。

## 技术栈

- **后端**: Flask + SQLAlchemy (SQLite) + Pandas (Excel导入/导出)
- **前端**: Bootstrap 5 + DataTables + Chart.js + Bootstrap Icons
- **PDF解析**: pdfplumber（文本提取，非OCR）

## PDF采购单格式

所有供应商采购单格式统一（东莞华登采购单模板），包含以下字段：

- 头部信息：供应商名称、供应商联系人、供应商电话/传真、采购单编号、日期、华登联系人
- 明细表格：货号（PDF中为空列，货号嵌入在货物名称中）、货物名称（含规格如350G粉灰 4C+光油）、数量/单位、单价、金额、物料位置/物料编号、备注
- 底部信息：合计金额、交货日期、收货人

PDF可能有多页（如FDJA20260158有2页），需合并所有页的明细。

## 数据模型

### Supplier（供应商）

| 字段 | 类型 | 说明 |
|------|------|------|
| id | Integer PK | 主键 |
| name | String | 供应商名称（如：深圳市华茂纸品有限公司） |
| short_name | String | 简称（如：华茂）用于sheet名 |
| contact | String | 联系人 |
| tel | String | 电话 |
| fax | String | 传真 |
| address | String | 地址 |

### PurchaseOrder（采购单）

| 字段 | 类型 | 说明 |
|------|------|------|
| id | Integer PK | 主键 |
| po_no | String Unique | 采购单编号（如：FDJA20260158） |
| po_date | Date | 采购日期 |
| supplier_id | FK → Supplier | 供应商 |
| delivery_date | Date | 交货期限 |
| receiver | String | 收货人 |
| total_amount | Decimal | 合计金额 |
| pdf_filename | String | 原始PDF文件名 |
| created_at | DateTime | 导入时间 |

### PurchaseItem（采购明细）

| 字段 | 类型 | 说明 |
|------|------|------|
| id | Integer PK | 主键 |
| purchase_order_id | FK → PurchaseOrder | 所属采购单 |
| material_code | String | 物料编号（如：08010804） |
| product_code | String | 货号（如：JWC2269） |
| product_name | String | 货品名称（如：彩卡XS码） |
| specification | String | 规格（如：350G粉灰 4C+光油） |
| quantity | Integer | 数量 |
| unit | String | 单位（如：PCS） |
| unit_price | Decimal | 单价 |
| amount | Decimal | 金额 |
| remarks | String | 备注 |

### DeliveryRecord（交货记录）

| 字段 | 类型 | 说明 |
|------|------|------|
| id | Integer PK | 主键 |
| purchase_item_id | FK → PurchaseItem | 对应采购明细 |
| delivery_date | Date | 实际交货日期 |
| delivered_quantity | Integer | 交货数量 |
| remarks | String | 备注 |
| created_at | DateTime | 记录创建时间 |

## 功能模块

### 1. PDF导入

- 上传页面支持拖拽或选择PDF文件，支持批量上传
- 使用pdfplumber解析PDF，提取头部信息和明细表格
- 解析后在页面上预览表格数据，确认无误后保存入库
- 自动识别供应商（按名称匹配），不存在则自动创建
- 同一采购单编号不重复导入（提示已存在）
- PDF文件保存到uploads/目录

### 2. 采购数据管理

- 采购单列表：显示所有采购单，支持按供应商/日期范围/采购单号筛选
- 采购明细：点击采购单查看明细
- 支持手动编辑、删除采购单及明细
- DataTables提供分页、搜索、排序功能

### 3. 供应商管理

- 供应商列表，显示名称、联系人、电话等
- 支持编辑供应商信息（含简称，用于Excel导出的sheet名）
- 显示每个供应商的采购汇总（总金额、订单数）

### 4. 收货对账

- 导入交货表格（格式待定，后续补充）
- 对比视图：采购数量 vs 实际交货数量
- 差异标记：未交（红）、少交（黄）、已完成（绿）、超交（蓝）
- 按供应商/采购单号筛选对账记录

### 5. 统计图表

使用Chart.js实现以下图表：

- **按供应商汇总采购金额**：柱状图/饼图
- **按月采购趋势**：折线图
- **按货号统计采购量**：柱状图，支持筛选Top N
- **按时间段对比**：选择两个时间段，对比采购金额
- **交货情况跟踪**：准时率、延迟统计

### 6. Excel导出

按供应商分sheet导出，每个sheet表头：

`日期 | 采购单号 | 货号 | 货品名称 | 数量 | 单位RMB | 单价RMB | 金额RMB | 交货期 | 备注`

- 支持按时间范围筛选导出
- 支持导出单个供应商或全部

## 项目结构

```
jiangping/
├── app.py                  # Flask应用入口
├── config.py               # 配置文件
├── models.py               # SQLAlchemy数据模型
├── requirements.txt
├── parser/
│   └── pdf_parser.py       # pdfplumber PDF解析逻辑
├── routes/
│   ├── upload.py           # PDF上传与导入
│   ├── purchase.py         # 采购数据管理（CRUD）
│   ├── supplier.py         # 供应商管理
│   ├── delivery.py         # 收货对账
│   ├── export.py           # Excel导出
│   └── dashboard.py        # 统计图表
├── templates/
│   ├── base.html           # 基础布局（Bootstrap 5侧边栏导航）
│   ├── upload.html         # 上传页面
│   ├── purchases.html      # 采购列表
│   ├── purchase_detail.html # 采购单详情
│   ├── suppliers.html      # 供应商管理
│   ├── delivery.html       # 收货对账
│   └── dashboard.html      # 统计图表
├── static/
│   ├── css/
│   │   └── style.css
│   └── js/
│       └── app.js
└── uploads/                # PDF文件存储
```

## 页面布局

- 左侧固定侧边栏导航（Bootstrap Icons图标）
  - PDF导入
  - 采购管理
  - 供应商管理
  - 收货对账
  - 统计图表
- 右侧主内容区

## PDF解析规则

基于pdfplumber对统一格式的华登采购单解析：

1. 从第一页提取头部信息：供应商名称、联系人、电话、传真、采购单编号、日期、联系人
2. 从所有页提取明细表格行：货物名称、数量、单位、单价、金额、物料编号
3. 从底部提取合计金额、交货日期、收货人
4. 货物名称中包含货号和规格，需拆分：
   - 格式为 `[货号]-[品名]（[码数]）\n[规格]`，如 "JWC2269-彩卡（XS码）\n350G粉灰 4C+光油"
   - 也可能为 `[货号]-[品名]-[版本]（[码数]）\n[规格]`，如 "JWC4336-彩卡-R04（XS码）\n350G粉灰 4C+光油"
   - 按第一个 `-` 分割获取货号，按 `\n` 分割获取规格
5. 多页PDF合并所有明细行
6. 每页底部都有合计金额和交货信息，以第一页为准（或取最后一页）
7. 解析失败时显示错误信息，支持手动修正后重新导入
