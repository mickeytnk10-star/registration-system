<!DOCTYPE html>
<html lang="th">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ระบบลงทะเบียนหนังสือส่ง</title>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.min.js"></script>
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            padding: 20px;
        }

        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            border-radius: 15px;
            box-shadow: 0 10px 40px rgba(0, 0, 0, 0.3);
            padding: 40px;
        }

        h1 {
            text-align: center;
            color: #333;
            margin-bottom: 30px;
            font-size: 2.5em;
            border-bottom: 4px solid #667eea;
            padding-bottom: 20px;
        }

        .form-section {
            background: #f8f9fa;
            padding: 30px;
            border-radius: 12px;
            margin-bottom: 30px;
            border-left: 6px solid #667eea;
        }

        .form-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(280px, 1fr));
            gap: 20px;
            margin-bottom: 20px;
        }

        .form-group {
            display: flex;
            flex-direction: column;
        }

        label {
            font-weight: 700;
            color: #333;
            margin-bottom: 10px;
            font-size: 1em;
        }

        input[type="text"],
        input[type="date"],
        textarea {
            padding: 14px;
            border: 2.5px solid #e0e0e0;
            border-radius: 8px;
            font-size: 1em;
            font-family: inherit;
            transition: all 0.3s ease;
        }

        input[type="text"]:focus,
        input[type="date"]:focus,
        textarea:focus {
            outline: none;
            border-color: #667eea;
            box-shadow: 0 0 15px rgba(102, 126, 234, 0.2);
            background-color: #f0f4ff;
        }

        textarea {
            resize: vertical;
            min-height: 80px;
            grid-column: span 2;
        }

        .button-group {
            display: flex;
            gap: 12px;
            margin-bottom: 20px;
            flex-wrap: wrap;
        }

        button {
            padding: 14px 28px;
            border: none;
            border-radius: 8px;
            font-size: 1em;
            font-weight: 700;
            cursor: pointer;
            transition: all 0.3s ease;
        }

        .btn-submit {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }

        .btn-submit:hover {
            transform: translateY(-3px);
            box-shadow: 0 8px 20px rgba(102, 126, 234, 0.4);
        }

        .btn-clear {
            background: #999;
            color: white;
        }

        .btn-clear:hover {
            background: #888;
        }

        .btn-export-pdf {
            background: #ef5350;
            color: white;
        }

        .btn-export-pdf:hover {
            background: #e53935;
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(239, 83, 80, 0.4);
        }

        .btn-export-excel {
            background: #66bb6a;
            color: white;
        }

        .btn-export-excel:hover {
            background: #4caf50;
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(102, 187, 106, 0.4);
        }

        .btn-print {
            background: #29b6f6;
            color: white;
        }

        .btn-print:hover {
            background: #0288d1;
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(41, 182, 246, 0.4);
        }

        .btn-delete {
            background: #ef5350;
            color: white;
            padding: 8px 16px;
            font-size: 0.9em;
            border-radius: 6px;
        }

        .btn-delete:hover {
            background: #e53935;
        }

        .table-section {
            margin-top: 40px;
        }

        .table-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 20px;
        }

        .table-header h2 {
            color: #333;
            font-size: 1.8em;
        }

        table {
            width: 100%;
            border-collapse: collapse;
            background: white;
            box-shadow: 0 3px 12px rgba(0, 0, 0, 0.1);
            border-radius: 10px;
            overflow: hidden;
        }

        thead {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
        }

        th {
            padding: 18px;
            text-align: left;
            font-weight: 700;
            font-size: 1.05em;
        }

        td {
            padding: 16px 18px;
            border-bottom: 1px solid #e0e0e0;
        }

        tbody tr:nth-child(even) {
            background: #f8f9fa;
        }

        tbody tr:hover {
            background: #eff2ff;
            transition: background 0.2s ease;
        }

        .empty-state {
            text-align: center;
            padding: 60px 20px;
            color: #999;
            font-size: 1.2em;
        }

        .success-message {
            background: linear-gradient(135deg, #c8e6c9 0%, #a5d6a7 100%);
            color: #2e7d32;
            padding: 18px;
            border-radius: 8px;
            margin-bottom: 20px;
            display: none;
            animation: slideIn 0.3s ease;
            border-left: 5px solid #4caf50;
            font-weight: 600;
        }

        @keyframes slideIn {
            from {
                opacity: 0;
                transform: translateY(-15px);
            }
            to {
                opacity: 1;
                transform: translateY(0);
            }
        }

        .stats {
            display: flex;
            gap: 20px;
            margin-bottom: 30px;
            flex-wrap: wrap;
        }

        .stat-box {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 25px;
            border-radius: 12px;
            text-align: center;
            flex: 1;
            min-width: 180px;
            box-shadow: 0 5px 20px rgba(102, 126, 234, 0.3);
        }

        .stat-number {
            font-size: 2.5em;
            font-weight: 800;
        }

        .stat-label {
            font-size: 1em;
            opacity: 0.95;
            margin-top: 8px;
        }

        .status-bar {
            background: #f0f4ff;
            padding: 15px;
            border-radius: 8px;
            margin-bottom: 20px;
            border-left: 5px solid #667eea;
            display: flex;
            justify-content: space-between;
            align-items: center;
        }

        .status-text {
            color: #667eea;
            font-weight: 600;
        }

        @media print {
            body {
                background: white;
            }
            .form-section,
            .button-group,
            button,
            .status-bar {
                display: none;
            }
            table {
                box-shadow: none;
                border: 1px solid #ddd;
            }
        }

        @media (max-width: 768px) {
            .container {
                padding: 20px;
            }
            
            h1 {
                font-size: 1.8em;
                margin-bottom: 20px;
                padding-bottom: 15px;
            }

            .form-grid {
                grid-template-columns: 1fr;
                gap: 15px;
            }

            textarea {
                grid-column: span 1;
            }

            table {
                font-size: 0.9em;
            }

            th, td {
                padding: 10px 12px;
            }

            .button-group {
                flex-direction: column;
            }

            button {
                width: 100%;
            }
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>📋 ระบบลงทะเบียนหนังสือส่ง</h1>

        <div class="status-bar">
            <span class="status-text">✓ ระบบพร้อมใช้งาน</span>
            <span class="status-text">ข้อมูลเก็บใน Browser Storage</span>
        </div>

        <div class="success-message" id="successMessage">
            ✓ บันทึกข้อมูลสำเร็จ
        </div>

        <div class="form-section">
            <form id="registrationForm">
                <div class="form-grid">
                    <div class="form-group">
                        <label for="docNumber">เลขทะเบียนส่ง *</label>
                        <input type="text" id="docNumber" placeholder="เช่น ส.1/2568" required>
                    </div>
                    <div class="form-group">
                        <label for="location">ที่ *</label>
                        <input type="text" id="location" placeholder="เช่น สำนักอธิการบดี" required>
                    </div>
                    <div class="form-group">
                        <label for="date">วันที่ลง *</label>
                        <input type="date" id="date" required>
                    </div>
                    <div class="form-group">
                        <label for="fromPerson">จาก *</label>
                        <input type="text" id="fromPerson" placeholder="เช่น นาย ก. ล้อม" required>
                    </div>
                    <div class="form-group">
                        <label for="toPerson">ถึง *</label>
                        <input type="text" id="toPerson" placeholder="เช่น นาย ส. วิทย์" required>
                    </div>
                    <div class="form-group">
                        <label for="subject">เรื่อง *</label>
                        <input type="text" id="subject" placeholder="เรื่องหนังสือที่ส่ง" required>
                    </div>
                    <div class="form-group">
                        <label for="action">การปฏิบัติ</label>
                        <input type="text" id="action" placeholder="เช่น อนุมัติแล้ว">
                    </div>
                    <div class="form-group">
                        <label for="remarks">หมายเหตุ</label>
                        <textarea id="remarks" placeholder="หมายเหตุเพิ่มเติม (ถ้ามี)"></textarea>
                    </div>
                </div>

                <div class="button-group">
                    <button type="submit" class="btn-submit">✓ บันทึกข้อมูล</button>
                    <button type="reset" class="btn-clear">🔄 ล้างแบบฟอร์ม</button>
                </div>
            </form>
        </div>

        <div class="stats">
            <div class="stat-box">
                <div class="stat-number" id="totalRecords">0</div>
                <div class="stat-label">จำนวนการลงทะเบียน</div>
            </div>
        </div>

        <div class="button-group">
            <button class="btn-export-pdf" onclick="exportToPDF()">📄 ส่งออก PDF</button>
            <button class="btn-export-excel" onclick="exportToExcel()">📊 ส่งออก Excel</button>
            <button class="btn-print" onclick="window.print()">🖨️ พิมพ์</button>
        </div>

        <div class="table-section">
            <div class="table-header">
                <h2>รายการลงทะเบียน</h2>
            </div>
            <table id="dataTable">
                <thead>
                    <tr>
                        <th>เลขทะเบียนส่ง</th>
                        <th>ที่</th>
                        <th>วันที่ลง</th>
                        <th>จาก</th>
                        <th>ถึง</th>
                        <th>เรื่อง</th>
                        <th>การปฏิบัติ</th>
                        <th>หมายเหตุ</th>
                        <th>การจัดการ</th>
                    </tr>
                </thead>
                <tbody id="tableBody">
                </tbody>
            </table>
            <div id="emptyState" class="empty-state">ยังไม่มีข้อมูลการลงทะเบียน กรุณากรอกแบบฟอร์มและบันทึกข้อมูล</div>
        </div>
    </div>

    <script>
        // ตั้งค่าวันที่ปัจจุบัน
        document.getElementById('date').valueAsDate = new Date();

        // โหลดข้อมูลจาก localStorage
        function loadData() {
            const data = JSON.parse(localStorage.getItem('registrationData')) || [];
            displayTable(data);
            updateStats(data);
        }

        // บันทึกข้อมูลลง localStorage
        function saveData(data) {
            localStorage.setItem('registrationData', JSON.stringify(data));
        }

        // แสดงตารางข้อมูล
        function displayTable(data) {
            const tableBody = document.getElementById('tableBody');
            const emptyState = document.getElementById('emptyState');

            if (data.length === 0) {
                tableBody.innerHTML = '';
                emptyState.style.display = 'block';
                return;
            }

            emptyState.style.display = 'none';
            tableBody.innerHTML = data.map((item, index) => `
                <tr>
                    <td><strong>${escapeHtml(item.docNumber)}</strong></td>
                    <td>${escapeHtml(item.location)}</td>
                    <td>${formatDate(item.date)}</td>
                    <td>${escapeHtml(item.fromPerson)}</td>
                    <td>${escapeHtml(item.toPerson)}</td>
                    <td>${escapeHtml(item.subject)}</td>
                    <td>${escapeHtml(item.action)}</td>
                    <td>${escapeHtml(item.remarks)}</td>
                    <td>
                        <button class="btn-delete" onclick="deleteRecord(${index})">ลบ</button>
                    </td>
                </tr>
            `).join('');
        }

        // ลบแถวข้อมูล
        function deleteRecord(index) {
            if (confirm('ยืนยันการลบข้อมูลนี้ใช่หรือไม่?')) {
                const data = JSON.parse(localStorage.getItem('registrationData')) || [];
                data.splice(index, 1);
                saveData(data);
                loadData();
                showSuccessMessage('ลบข้อมูลสำเร็จ');
            }
        }

        // อัดเดทสถิติ
        function updateStats(data) {
            document.getElementById('totalRecords').textContent = data.length;
        }

        // แสดงข้อความสำเร็จ
        function showSuccessMessage(message) {
            const msg = document.getElementById('successMessage');
            msg.textContent = '✓ ' + message;
            msg.style.display = 'block';
            setTimeout(() => {
                msg.style.display = 'none';
            }, 3000);
        }

        // ส่งออก PDF
        function exportToPDF() {
            const element = document.querySelector('.table-section');
            const opt = {
                margin: 10,
                filename: 'registration_' + new Date().toISOString().slice(0, 10) + '.pdf',
                image: { type: 'jpeg', quality: 0.98 },
                html2canvas: { scale: 2 },
                jsPDF: { orientation: 'landscape', unit: 'mm', format: 'a4' }
            };
            html2pdf().set(opt).from(element).save();
        }

        // ส่งออก Excel
        function exportToExcel() {
            const data = JSON.parse(localStorage.getItem('registrationData')) || [];
            if (data.length === 0) {
                alert('ไม่มีข้อมูลที่จะส่งออก');
                return;
            }

            const wsData = [
                ['เลขทะเบียนส่ง', 'ที่', 'วันที่ลง', 'จาก', 'ถึง', 'เรื่อง', 'การปฏิบัติ', 'หมายเหตุ'],
                ...data.map(item => [
                    item.docNumber,
                    item.location,
                    item.date,
                    item.fromPerson,
                    item.toPerson,
                    item.subject,
                    item.action,
                    item.remarks
                ])
            ];

            const ws = XLSX.utils.aoa_to_sheet(wsData);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, 'Registration');
            XLSX.writeFile(wb, 'registration_' + new Date().toISOString().slice(0, 10) + '.xlsx');
        }

        // ฟังก์ชันทั่วไป
        function escapeHtml(text) {
            const div = document.createElement('div');
            div.textContent = text;
            return div.innerHTML;
        }

        function formatDate(dateString) {
            const date = new Date(dateString + 'T00:00:00');
            return date.toLocaleDateString('th-TH', {
                year: 'numeric',
                month: 'long',
                day: 'numeric'
            });
        }

        // จัดการการส่งฟอร์ม
        document.getElementById('registrationForm').addEventListener('submit', function (e) {
            e.preventDefault();

            const data = JSON.parse(localStorage.getItem('registrationData')) || [];
            
            const newRecord = {
                docNumber: document.getElementById('docNumber').value,
                location: document.getElementById('location').value,
                date: document.getElementById('date').value,
                fromPerson: document.getElementById('fromPerson').value,
                toPerson: document.getElementById('toPerson').value,
                subject: document.getElementById('subject').value,
                action: document.getElementById('action').value,
                remarks: document.getElementById('remarks').value
            };

            data.push(newRecord);
            saveData(data);
            loadData();
            showSuccessMessage('บันทึกข้อมูลสำเร็จ');
            this.reset();
            document.getElementById('date').valueAsDate = new Date();
        });

        // โหลดข้อมูลเมื่อหน้าเว็บโหลด
        window.addEventListener('load', loadData);
    </script>
</body>
</html>
