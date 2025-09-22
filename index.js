// backend/index.js
const express = require('express');
const cors = require('cors');
const PDFDocument = require('pdfkit');
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const app = express();
app.use(cors());
app.use(express.json());

app.get('/api/templates', (req, res) => {
  res.json({
    templates: ['checklist', 'sop', 'compliance', 'spreadsheet'],
  });
});

app.post('/api/generate-checklist', (req, res) => {
  const { equipmentName, frequency, tasks } = req.body;
  const doc = new PDFDocument();
  const fileName = `checklist-${Date.now()}.pdf`;
  const filePath = path.join(__dirname, 'public', fileName);

  if (!fs.existsSync(path.join(__dirname, 'public'))) {
    fs.mkdirSync(path.join(__dirname, 'public'));
  }

  const stream = fs.createWriteStream(filePath);
  doc.pipe(stream);

  doc.fontSize(20).text('Equipment Maintenance Checklist', { align: 'center' });
  doc.moveDown();
  doc.fontSize(14).text(`Equipment: ${equipmentName}`);
  doc.text(`Frequency: ${frequency}`);
  doc.moveDown();
  doc.text('Tasks:');
  tasks.split(',').forEach((task) => {
    doc.text(`- ${task.trim()}`);
  });

  doc.end();
  stream.on('finish', () => {
    res.json({ pdfUrl: `http://localhost:5000/${fileName}` });
  });
});

app.post('/api/generate-sop', (req, res) => {
  const { title, steps, responsible } = req.body;
  const doc = new PDFDocument();
  const fileName = `sop-${Date.now()}.pdf`;
  const filePath = path.join(__dirname, 'public', fileName);

  const stream = fs.createWriteStream(filePath);
  doc.pipe(stream);

  doc.fontSize(20).text('Standard Operating Procedure', { align: 'center' });
  doc.moveDown();
  doc.fontSize(14).text(`Title: ${title}`);
  doc.text(`Responsible: ${responsible}`);
  doc.moveDown();
  doc.text('Steps:');
  steps.split('\n').forEach((step, index) => {
    doc.text(`${index + 1}. ${step.trim()}`);
  });

  doc.end();
  stream.on('finish', () => {
    res.json({ pdfUrl: `http://localhost:5000/${fileName}` });
  });
});

app.post('/api/generate-spreadsheet', (req, res) => {
  const { assetName, purchaseDate, maintenanceSchedule, decommissionDate } = req.body;
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Lifecycle');

  worksheet.columns = [
    { header: 'Asset Name', key: 'assetName', width: 20 },
    { header: 'Purchase Date', key: 'purchaseDate', width: 15 },
    { header: 'Maintenance Schedule', key: 'maintenanceSchedule', width: 30 },
    { header: 'Decommission Date', key: 'decommissionDate', width: 15 },
  ];

  worksheet.addRow({
    assetName,
    purchaseDate,
    maintenanceSchedule: maintenanceSchedule.split(',').join(', '),
    decommissionDate,
  });

  const fileName = `lifecycle-${Date.now()}.xlsx`;
  const filePath = path.join(__dirname, 'public', fileName);

  if (!fs.existsSync(path.join(__dirname, 'public'))) {
    fs.mkdirSync(path.join(__dirname, 'public'));
  }

  workbook.xlsx.writeFile(filePath).then(() => {
    res.json({ xlsxUrl: `http://localhost:5000/${fileName}` });
  }).catch((error) => {
    console.error('Error generating spreadsheet:', error);
    res.status(500).json({ error: 'Failed to generate spreadsheet' });
  });
});

app.post('/api/generate-compliance', (req, res) => {
  const { title, regulation, sections } = req.body;
  const doc = new PDFDocument();
  const fileName = `compliance-${Date.now()}.pdf`;
  const filePath = path.join(__dirname, 'public', fileName);

  if (!fs.existsSync(path.join(__dirname, 'public'))) {
    fs.mkdirSync(path.join(__dirname, 'public'));
  }

  const stream = fs.createWriteStream(filePath);
  doc.pipe(stream);

  doc.fontSize(20).text('Compliance Documentation', { align: 'center' });
  doc.moveDown();
  doc.fontSize(14).text(`Title: ${title}`);
  doc.text(`Regulation: ${regulation}`);
  doc.moveDown();
  doc.text('Sections:');
  sections.split('\n').forEach((section, index) => {
    doc.text(`${index + 1}. ${section.trim()}`);
  });

  doc.end();
  stream.on('finish', () => {
    res.json({ pdfUrl: `http://localhost:5000/${fileName}` });
  });
});

app.use(express.static('public'));

app.listen(5000, () => {
  console.log('Backend running on http://localhost:5000');
});