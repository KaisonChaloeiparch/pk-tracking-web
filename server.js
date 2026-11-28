const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const path = require('path');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.static('public'));
app.use(express.json());

// ฟังก์ชันแปลงวันที่จาก Excel (แก้ปัญหา DD/MM/YYYY สลับเป็น MM/DD/YYYY)
function parseExcelDate(val) {
    if (!val) return null;
    if (typeof val === 'number') {
        const d = XLSX.SSF.parse_date_code(val);
        // ถ้าวันที่ <= 12 ระบบ GV6 มักถูก Excel อ่านสลับวันกับเดือน
        if (d.d <= 12) {
            return `${d.y}-${String(d.d).padStart(2, '0')}-${String(d.m).padStart(2, '0')}`;
        }
        return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`;
    }
    if (typeof val === 'string' && val.includes('/')) {
        const [day, month, year] = val.trim().split('/');
        return `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
    }
    return String(val).slice(0, 10);
}

// แปลงรหัส SECT เป็นชื่อหมวดสินค้า
function getSectName(sect) {
    const map = {
        '7110': 'Tool',
        '711D': 'Die',
        '711C': 'Grindingstone',
        '711A': 'Bit'
    };
    return map[sect] || sect;
}

app.post('/api/upload', upload.single('file'), (req, res) => {
    try {
        const workbook = XLSX.read(req.file.buffer, { type: 'buffer' });
        const sheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[sheetName];
        
        // อ่านข้อมูลโดยข้าม Row 0 (หัวรายงาน) ใช้ Row 1 เป็น Header
        const rawRows = XLSX.utils.sheet_to_json(sheet, { range: 1 });

        // รวบรวม Main Lot ทั้งหมดที่มีในไฟล์ เพื่อใช้เช็ก Sublot ต่อท้าย (เช่น TA3562008 -> TA3562)
        const knownMainLots = new Set(
            rawRows
                .map(r => (r.MAIN_LOT ? String(r.MAIN_LOT).trim() : ''))
                .filter(m => m.length >= 5)
        );

        // หาเดือนอ้างอิงปัจจุบันของรายงาน (จากค่าสูงสุดของ CLOSE_DATE หรือเดือนปัจจุบัน)
        const reportMonth = req.body.reportMonth || '2026-11';

        const processedData = rawRows.map(row => {
            const lotNo = String(row.LOT_NO || '').trim();
            const mainLot = row.MAIN_LOT ? String(row.MAIN_LOT).trim() : '';
            const type = String(row.TYPE || '').trim();
            const sect = String(row.SECT || '').trim();
            const cust = String(row.CUST || '').trim();
            const dueDate = parseExcelDate(row.DUE_DATE);
            const closeDate = parseExcelDate(row.CLOSE_DATE);

            // 1. ตรวจสอบ Sublot (+01, +02... หรือต่อท้าย Main Lot เช่น TA3562008)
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

            // 2. ตรวจสอบ Oversea (รหัสลูกค้าขึ้นต้นด้วย 155, 199, 555)
            const isOversea = /^(155|199|555)/.test(cust);

            // 3. ตรวจสอบ Next Month (Due Date เดือนถัดไป)
            const dueMonth = dueDate ? dueDate.slice(0, 7) : '';
            const isNextMonth = dueMonth > reportMonth;

            // จัดกลุ่มงานขาย vs งานเก็บ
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
                destination: destination
            };
        });

        res.json({ success: true, total: processedData.length, data: processedData });
    } catch (err) {
        res.status(500).json({ success: false, message: err.message });
    }
});

app.listen(3000, () => console.log('Server running at http://localhost:3000'));