const express = require('express');
const ExcelJS = require('exceljs');
const path = require('path');

const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

app.post('/export', async (req, res) => {
  const classData = Array.isArray(req.body && req.body.data) ? req.body.data : [];

  try {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Medical Social Services');

    worksheet.addTable({
      name: 'MedicalTable',
      ref: 'A1',
      headerRow: true,
      totalsRow: false,
      style: { theme: 'TableStyleMedium9', showRowStripes: true },
      columns: [
        { name: '#', filterButton: true },
        { name: 'Patient Full Name', filterButton: true },
        { name: 'Patient Valid ID Number', filterButton: true },
        { name: 'Total Bill', filterButton: true },
        { name: 'Class Selected', filterButton: true },
        { name: 'Timestamp', filterButton: true },
      ],
      rows: (classData || []).map(item => [
        item.counter || '',
        item.fullName || '',
        item.idNumber || '',
        item.totalBill || '',
        item.className || '',
        item.timestamp || ''
      ])
    });

    worksheet.columns.forEach(col => col.width = 25);

    // Set headers
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="medical_social_services.xlsx"');

    // Write workbook to response properly as a Buffer to avoid encoding/stream issues
    const buffer = await workbook.xlsx.writeBuffer();
    res.setHeader('Content-Length', buffer.length);
    return res.status(200).send(Buffer.from(buffer));
  } catch (err) {
    console.error('Error generating Excel:', err);
    return res.status(500).json({ error: 'Failed to generate Excel file' });
  }
});

app.listen(PORT, () => {
  console.log(`Server listening on http://localhost:${PORT}`);
});
