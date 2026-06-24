const express = require('express');
const cors = require('cors');
const ExcelJS = require('exceljs');
const path = require('path');
const fs = require('fs');
const initSqlJs = require('sql.js');

const app = express();
const PORT = 3000;

app.use(cors());
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

// ---------- 数据库初始化 ----------
const DB_FILE = path.join(__dirname, 'orders.db');
let db;

async function initDB() {
  const wasmPath = path.join(__dirname, 'sql-wasm.wasm');
  const SQL = await initSqlJs({ locateFile: () => wasmPath });

  if (fs.existsSync(DB_FILE)) {
    const fileBuffer = fs.readFileSync(DB_FILE);
    db = new SQL.Database(fileBuffer);
  } else {
    db = new SQL.Database();
  }

  // 基础表
  db.run(`CREATE TABLE IF NOT EXISTS order_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_number TEXT NOT NULL,
    item_name TEXT NOT NULL,
    unit_price REAL NOT NULL,
    quantity INTEGER NOT NULL,
    details TEXT DEFAULT '',
    profit REAL NOT NULL
  )`);

  // 补充所有字段（兼容旧表）
  try { db.run(`ALTER TABLE order_items ADD COLUMN unit_cost REAL DEFAULT 0`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN logistics TEXT DEFAULT ''`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN purchaser TEXT DEFAULT ''`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN total_price REAL DEFAULT 0`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN color TEXT DEFAULT ''`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN purchase_quantity INTEGER DEFAULT 0`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN purchase_amount REAL DEFAULT 0`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN order_date TEXT DEFAULT ''`); } catch(e) {}
  try { db.run(`ALTER TABLE order_items ADD COLUMN order_color TEXT DEFAULT '#ffffff'`); } catch(e) {}  // 新增

  saveDB();
  console.log('数据库初始化完成（含 order_color 字段）');
}

function saveDB() {
  const data = db.export();
  const buffer = Buffer.from(data);
  fs.writeFileSync(DB_FILE, buffer);
}

function queryAll(sql, params = []) {
  const stmt = db.prepare(sql);
  if (params.length) stmt.bind(params);
  const rows = [];
  while (stmt.step()) rows.push(stmt.getAsObject());
  stmt.free();
  return rows;
}

function run(sql, params = []) {
  db.run(sql, params);
  saveDB();
  return { changes: db.getRowsModified() };
}

// ---------- API 路由 ----------

app.get('/api/order-items', (req, res) => {
  try {
    const rows = queryAll('SELECT * FROM order_items ORDER BY order_number, id');
    res.json(rows);
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.post('/api/order-items', (req, res) => {
  try {
    const { order_number, item_name, color, unit_cost, unit_price, quantity, total_price,
            purchase_quantity, purchase_amount, details, logistics, purchaser, order_date, order_color, profit } = req.body;
    if (!order_number || !item_name || unit_price == null || quantity == null || profit == null) {
      return res.status(400).json({ error: '缺少必填字段' });
    }
    run(
      `INSERT INTO order_items (order_number, item_name, color, unit_cost, unit_price, quantity, total_price,
        purchase_quantity, purchase_amount, details, logistics, purchaser, order_date, order_color, profit)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      [order_number, item_name, color || '', unit_cost || 0, unit_price, quantity, total_price || 0,
       purchase_quantity || 0, purchase_amount || 0, details || '', logistics || '', purchaser || '', order_date || '', order_color || '#ffffff', profit]
    );
    res.json({ message: '添加成功' });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.put('/api/order-items/:id', (req, res) => {
  try {
    const { id } = req.params;
    const { order_number, item_name, color, unit_cost, unit_price, quantity, total_price,
            purchase_quantity, purchase_amount, details, logistics, purchaser, order_date, order_color, profit } = req.body;
    run(
      `UPDATE order_items SET order_number=?, item_name=?, color=?, unit_cost=?, unit_price=?, quantity=?, total_price=?,
       purchase_quantity=?, purchase_amount=?, details=?, logistics=?, purchaser=?, order_date=?, order_color=?, profit=? WHERE id=?`,
      [order_number, item_name, color || '', unit_cost || 0, unit_price, quantity, total_price || 0,
       purchase_quantity || 0, purchase_amount || 0, details || '', logistics || '', purchaser || '', order_date || '', order_color || '#ffffff', profit, id]
    );
    res.json({ message: '更新成功' });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.delete('/api/order-items/:id', (req, res) => {
  try {
    const { id } = req.params;
    run('DELETE FROM order_items WHERE id=?', [id]);
    res.json({ message: '删除成功' });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

app.delete('/api/orders/:orderNumber', (req, res) => {
  try {
    const { orderNumber } = req.params;
    run('DELETE FROM order_items WHERE order_number=?', [orderNumber]);
    res.json({ message: `订单 ${orderNumber} 已删除` });
  } catch (err) { res.status(500).json({ error: err.message }); }
});

// 导出 Excel（新增订单颜色列）
app.get('/api/export', async (req, res) => {
  try {
    const rows = queryAll('SELECT * FROM order_items ORDER BY order_number, id');
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('订单统计报表');

    const headerRow = sheet.addRow([
      '采购订单号', '物品名称', '颜色/规格', '采购数量', '出货单价', '金额',
      '入货单价', '出货总数', '入货总金额', '出货物流', '出货详细', '采购人', '采购日期', '订单颜色', '总利润'
    ]);
    headerRow.font = { bold: true, size: 12 };
    headerRow.alignment = { horizontal: 'center' };
    headerRow.eachCell(cell => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } };
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    });

    const orderMap = new Map();
    rows.forEach(item => {
      if (!orderMap.has(item.order_number)) orderMap.set(item.order_number, []);
      orderMap.get(item.order_number).push(item);
    });

    let grandTotal = 0;
    Array.from(orderMap.keys()).sort().forEach(orderNumber => {
      const items = orderMap.get(orderNumber);
      let orderProfit = 0;
      items.forEach(item => {
        sheet.addRow([
          item.order_number,
          item.item_name,
          item.color || '',
          item.purchase_quantity || 0,
          item.unit_price,
          item.total_price || 0,
          item.unit_cost || 0,
          item.quantity,
          item.purchase_amount || 0,
          item.logistics || '',
          item.details || '',
          item.purchaser || '',
          item.order_date || '',
          item.order_color || '#ffffff',
          item.profit
        ]);
        orderProfit += item.profit;
      });
      const summaryRow = sheet.addRow([`${orderNumber} 汇总`, '', '', '', '', '', '', '', '', '', '', '', '', '', orderProfit]);
      summaryRow.font = { bold: true, color: { argb: 'FF0070C0' } };
      summaryRow.eachCell(cell => cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E2F3' } });
      grandTotal += orderProfit;
      sheet.addRow([]);
    });

    const totalRow = sheet.addRow(['总计', '', '', '', '', '', '', '', '', '', '', '', '', '', grandTotal]);
    totalRow.font = { bold: true, size: 14, color: { argb: 'FFFFFFFF' } };
    totalRow.eachCell(cell => cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF002060' } });

    sheet.columns = [
      { width: 22 }, { width: 24 }, { width: 14 }, { width: 12 }, { width: 16 },
      { width: 16 }, { width: 14 }, { width: 14 }, { width: 16 }, { width: 20 },
      { width: 30 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 18 }
    ];

    const filename = '订单统计报表.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${encodeURIComponent(filename)}"; filename*=UTF-8''${encodeURIComponent(filename)}`);
    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error('导出失败:', err);
    res.status(500).json({ error: '导出失败：' + err.message });
  }
});

// 批量导入（支持订单颜色）
app.post('/api/import', (req, res) => {
  try {
    const items = req.body;
    if (!Array.isArray(items) || items.length === 0) {
      return res.status(400).json({ error: '数据为空' });
    }
    const stmt = db.prepare(
      `INSERT INTO order_items (order_number, item_name, color, unit_cost, unit_price, quantity, total_price,
        purchase_quantity, purchase_amount, details, logistics, purchaser, order_date, order_color, profit)
       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`
    );
    db.run('BEGIN TRANSACTION');
    for (const item of items) {
      stmt.run([
        item.order_number,
        item.item_name,
        item.color || '',
        item.unit_cost || 0,
        item.unit_price,
        item.quantity,
        item.total_price || 0,
        item.purchase_quantity || 0,
        item.purchase_amount || 0,
        item.details || '',
        item.logistics || '',
        item.purchaser || '',
        item.order_date || '',
        item.order_color || '#ffffff',
        item.profit
      ]);
    }
    db.run('COMMIT');
    stmt.free();
    saveDB();
    res.json({ message: `成功导入 ${items.length} 条记录` });
  } catch (err) {
    db.run('ROLLBACK');
    res.status(500).json({ error: err.message });
  }
});

// ---------- 启动服务器 ----------
initDB().then(() => {
  app.listen(PORT, () => {
    console.log(`✅ 服务器运行在 http://localhost:${PORT}`);
  });
}).catch(err => {
  console.error('数据库初始化失败:', err);
  process.exit(1);
});