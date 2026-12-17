const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const mysql = require('mysql2/promise');
const chokidar = require('chokidar');
const fs = require('fs');
const path = require('path');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.static('public'));
app.use(express.json({ limit: '50mb' }));

// ==========================================
// 1. ตั้งค่าเชื่อมต่อ MySQL (ใส่รหัสผ่านที่ตั้งไว้ตรงนี้)
// ==========================================
const dbConfig = {
    host: 'localhost',
    user: 'root',
    password: '1234', // <-- รหัสผ่าน MySQL ที่ตั้งไว้
    database: 'pk_tracking_db',
    waitForConnections: true,
    connectionLimit: 10
};

let pool;
let lastAutoEvent = null;

(async () => {
    try {
        pool = mysql.createPool(dbConfig);
        const conn = await pool.getConnection();
        console.log('Connected to MySQL successfully');
        conn.release();
    } catch (err) {
        console.warn('MySQL connection warning:', err.message);
    }
})();

// ==========================================
// 2. ตั้งค่าโฟลเดอร์สำหรับ Watch Folder
// ==========================================
const WATCH_DIR = path.join(__dirname, 'watch_input');
const PROCESSED_DIR = path.join(__dirname, 'watch_processed');
const ERROR_DIR = path.join(__dirname, 'watch_error');

[WATCH_DIR, PROCESSED_DIR, ERROR_DIR].forEach(dir => {
    if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
});

// ฟังก์ชันแปลงวันที่จาก Excel (แก้ปัญหา DD/MM/YYYY สลับเป็น MM/DD/YYYY)
function parseExcelDate(val) {
    if (!val) return null;
    if (typeof val === 'number') {
        const d = XLSX.SSF.parse_date_code(val);
        if (!d) return null;
        return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`;
    }
    if (typeof val === 'string' && val.includes('/')) {
        const [day, month, year] = val.trim().split('/');
        if (day && month && year) {
            return `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
        }
    }
    const str = String(val).slice(0, 10);
    return /^\d{4}-\d{2}-\d{2}$/.test(str) ? str : null;
}

// แปลงรหัส SECT เป็นชื่อหมวดสินค้า
function getSectName(sect) {
    const map = {
        '7110': 'Tool',
        '711D': 'Die',
        '711A': 'Bit',
        '711C': 'Grindingstone'
    };
    return map[sect] || sect;
}

// ฟังก์ชันประมวลผลข้อมูล Excel
function processWorkbook(buffer, reportMonth) {
    const workbook = XLSX.read(buffer, { type: 'buffer' });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const sheetRows = XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        range: 0,
        blankrows: false,
        defval: ''
    });
    const requiredHeaders = [
        'TYPE', 'LOT_NO', 'ORDER', 'CLOSE_DATE', 'CUST', 'NAME',
        'DO_NO', 'LASTGOOD_QTY', 'SECT', 'LAST_PROCESS', 'DUE_DATE', 'MAIN_LOT'
    ];
    const normalizeHeader = value => String(value).trim().toUpperCase();
    const headerIndex = sheetRows.findIndex(values => {
        const headers = values.map(normalizeHeader);
        return requiredHeaders.every(header => headers.includes(header));
    });
    if (headerIndex === -1) {
        throw new Error(`ไม่พบแถวหัวตารางที่มีคอลัมน์: ${requiredHeaders.join(', ')}`);
    }
    const headers = sheetRows[headerIndex].map(normalizeHeader);

    const rawRows = sheetRows.slice(headerIndex + 1).map(values => {
        const row = {};
        headers.forEach((header, index) => {
            if (header) row[header] = values[index];
        });
        return row;
    });

    const knownMainLots = new Set(
        rawRows
            .map(r => (r.MAIN_LOT ? String(r.MAIN_LOT).trim() : ''))
            .filter(m => m.length >= 5)
    );

    return rawRows.map(row => {
        const lotNo = String(row.LOT_NO || '').trim();
        const mainLot = row.MAIN_LOT ? String(row.MAIN_LOT).trim() : '';
        const type = String(row.TYPE || '').trim();
        const sect = String(row.SECT || '').trim();
        const cust = String(row.CUST || '').trim();
        const dueDate = parseExcelDate(row.DUE_DATE);
        const closeDate = parseExcelDate(row.CLOSE_DATE);

        let isSublot = false;
        if (/\+\d+$/.test(lotNo)) {
            isSublot = true;
        } else if (mainLot && mainLot !== lotNo) {
            isSublot = true;
        } else if (!mainLot) {
            for (const m of knownMainLots) {
                if (lotNo.startsWith(m) && lotNo.length > m.length) {
                    isSublot = true;
                    break;
                }
            }
            if (!isSublot && type === 'A' && /\d{3}$/.test(lotNo)) {
                isSublot = true;
            }
        }

        const isOversea = /^(155|199|555)/.test(cust);
        const dueMonth = dueDate ? dueDate.slice(0, 7) : '';
        const isNextMonth = Boolean(dueMonth && dueMonth > reportMonth);

        let actionGroup = 'SALE';
        let subCategory = 'DUE_DATE';
        let destination = 'PK (แพ็กส่งขาย)';

        if (isSublot) {
            actionGroup = 'STORAGE';
            subCategory = 'SUBLOT_PC';
            destination = 'PC (ส่งเก็บประกอบ)';
        } else if (isNextMonth) {
            actionGroup = 'STORAGE';
            subCategory = 'NEXT_MONTH_FG';
            destination = 'FG (เก็บเข้าคลังเดือนหน้า)';
        } else if (isOversea) {
            actionGroup = 'SALE';
            subCategory = 'OVERSEA';
            destination = 'PK - Oversea (ส่งออก)';
        }

        return {
            lot_no: lotNo,
            main_lot: mainLot || '-',
            product_type: type || '-',
            sect_code: sect,
            sect_name: getSectName(sect),
            order_no: row.ORDER || '-',
            part_name: row.NAME || '-',
            cust_code: cust,
            do_no: row.DO_NO || '-',
            qty: Number(row.LASTGOOD_QTY || 0),
            last_process: row.LAST_PROCESS || '-',
            close_date: closeDate,
            due_date: dueDate,
            action_group: actionGroup,
            sub_category: subCategory,
            destination
        };
    });
}

// บันทึก Batch ลง MySQL
async function saveProcessedBatch(fileName, reportMonth, data) {
    const totalQty = data.reduce((sum, r) => sum + (r.qty || 0), 0);
    let batchId = null;

    if (pool) {
        const conn = await pool.getConnection();
        try {
            await conn.beginTransaction();
            const [batchResult] = await conn.execute(
                'INSERT INTO import_batches (file_name, report_month, total_lots, total_qty) VALUES (?, ?, ?, ?)',
                [fileName, reportMonth, data.length, totalQty]
            );
            batchId = batchResult.insertId;

            const sql = `INSERT INTO production_lots
                (batch_id, lot_no, main_lot, product_type, sect_code, sect_name, order_no, part_name, cust_code, do_no, qty, last_process, close_date, due_date, action_group, sub_category, destination)
                VALUES ?`;

            const values = data.map(r => [
                batchId, r.lot_no, r.main_lot, r.product_type, r.sect_code, r.sect_name,
                r.order_no, r.part_name, r.cust_code, r.do_no, r.qty, r.last_process,
                r.close_date, r.due_date, r.action_group, r.sub_category, r.destination
            ]);

            const chunkSize = 100;
            for (let i = 0; i < values.length; i += chunkSize) {
                await conn.query(sql, [values.slice(i, i + chunkSize)]);
            }
            await conn.commit();
        } catch (dbErr) {
            try {
                await conn.rollback();
            } catch (rollbackErr) {
                console.error('MySQL rollback failed:', rollbackErr.message);
            }
            throw dbErr;
        } finally {
            conn.release();
        }
    }
    return batchId;
}

// ==========================================
// 3. ระบบเฝ้าดูโฟลเดอร์ watch_input อัตโนมัติ
// ==========================================
const watcher = chokidar.watch(WATCH_DIR, {
    ignored: /(^|[\/\\])\../,
    persistent: true,
    ignoreInitial: false,
    awaitWriteFinish: {
        stabilityThreshold: 1500,
        pollInterval: 200
    }
});

watcher.on('add', async (filePath) => {
    const ext = path.extname(filePath).toLowerCase();
    if (!['.xlsx', '.xls'].includes(ext)) return;

    const baseName = path.basename(filePath);
    console.log(`[Watch Folder] พบไฟล์ใหม่: ${baseName} กำลังประมวลผล...`);

    try {
        const buffer = fs.readFileSync(filePath);
        const now = new Date();
        const defaultMonth = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;

        const data = processWorkbook(buffer, defaultMonth);
        const batchId = await saveProcessedBatch(baseName, defaultMonth, data);

        const stamp = Date.now();
        fs.renameSync(filePath, path.join(PROCESSED_DIR, `${stamp}_${baseName}`));

        lastAutoEvent = {
            id: stamp,
            batchId,
            fileName: baseName,
            totalLots: data.length,
            processedAt: new Date().toLocaleTimeString('th-TH')
        };
        console.log(`[Watch Folder] ประมวลผลสำเร็จ: ${baseName} (Batch #${batchId}, ${data.length} lots)`);
    } catch (err) {
        console.error(`[Watch Folder] ประมวลผลล้มเหลว (${baseName}):`, err.message);
        try {
            fs.renameSync(filePath, path.join(ERROR_DIR, `${Date.now()}_${baseName}`));
        } catch (_) {}
    }
});

// ==========================================
// 4. API Routes
// ==========================================
app.get('/api/watch-status', (req, res) => {
    res.json({
        watchFolder: WATCH_DIR,
        processedFolder: PROCESSED_DIR,
        latestEvent: lastAutoEvent
    });
});

app.post('/api/upload', upload.single('file'), async (req, res) => {
    try {
        if (!req.file) {
            return res.status(400).json({ success: false, message: 'ไม่พบไฟล์ที่อัปโหลด' });
        }
        const reportMonth = req.body.reportMonth || '2026-11';
        const data = processWorkbook(req.file.buffer, reportMonth);
        const batchId = await saveProcessedBatch(req.file.originalname, reportMonth, data);

        res.json({ success: true, batchId, total: data.length, data });
    } catch (err) {
        res.status(500).json({ success: false, message: err.message });
    }
});

app.get('/api/batches', async (req, res) => {
    try {
        if (!pool) return res.json({ success: true, batches: [] });
        const [rows] = await pool.query('SELECT * FROM import_batches ORDER BY batch_id DESC LIMIT 20');
        res.json({ success: true, batches: rows });
    } catch (err) {
        res.status(500).json({ success: false, message: err.message });
    }
});

app.get('/api/lots/:batchId', async (req, res) => {
    try {
        if (!pool) return res.status(400).json({ success: false, message: 'ไม่ได้เชื่อมต่อ MySQL' });
        const [rows] = await pool.query('SELECT * FROM production_lots WHERE batch_id = ? ORDER BY id ASC', [req.params.batchId]);
        res.json({ success: true, total: rows.length, data: rows });
    } catch (err) {
        res.status(500).json({ success: false, message: err.message });
    }
});

app.post('/api/export', (req, res) => {
    try {
        const { rows = [], sheetLabel = 'Export', fileName = 'report.xlsx' } = req.body;
        const formatted = rows.map((r, idx) => ({
            'ลำดับ': idx + 1,
            'Lot No.': r.lot_no,
            'Main Lot': r.main_lot,
            'รหัสแผนก (SECT)': r.sect_code,
            'ประเภทสินค้า': r.sect_name,
            'Order No.': r.order_no,
            'ชื่องาน (NAME)': r.part_name,
            'รหัสลูกค้า (CUST)': r.cust_code,
            'DO No.': r.do_no,
            'จำนวน (Qty)': r.qty,
            'Due Date': r.due_date || '-',
            'หมวดหมู่': r.sub_category,
            'ปลายทางส่งงาน': r.destination
        }));

        const wb = XLSX.utils.book_new();
        const ws = XLSX.utils.json_to_sheet(formatted);
        XLSX.utils.book_append_sheet(wb, ws, sheetLabel.slice(0, 31));
        const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });

        res.setHeader('Content-Disposition', `attachment; filename="${fileName}"`);
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.send(buf);
    } catch (err) {
        res.status(500).json({ success: false, message: err.message });
    }
});

const PORT = 3000;
app.listen(PORT, () => {
    console.log(`Server running at http://localhost:${PORT}`);
    console.log(`Watching folder: ${WATCH_DIR}`);
});