const express = require('express');
const bodyParser = require('body-parser');
const XLSX = require('xlsx');
const nodemailer = require('nodemailer');
const path = require('path');

const app = express();
app.use(bodyParser.json());
app.use(express.static(__dirname)); // Para servir index.html y style.css

const excelFile = path.join(__dirname, 'reparaciones.xlsx');

// Inicializa archivo Excel si no existe
function initExcel() {
  try {
    XLSX.readFile(excelFile);
  } catch (e) {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
      ['Fecha Ingreso', 'Nro Abonado', 'Modelo', 'IMEI', 'Falla', 'Presupuesto', 'Email', 'Estado', 'Fecha Entrega']
    ]), 'Reparaciones');
    XLSX.writeFile(wb, excelFile);
  }
}
initExcel();

// API para registrar reparación
app.post('/api/registrar', (req, res) => {
  const { fechaIngreso, nroAbonado, modelo, imei, falla, presupuesto, email } = req.body;
  const wb = XLSX.readFile(excelFile);
  const ws = wb.Sheets['Reparaciones'];
  const data = XLSX.utils.sheet_to_json(ws, { header:1 });
  data.push([fechaIngreso, nroAbonado, modelo, imei, falla, presupuesto, email, 'Pendiente', '']);
  wb.Sheets['Reparaciones'] = XLSX.utils.aoa_to_sheet(data);
  XLSX.writeFile(wb, excelFile);
  res.send({ ok: true });
});

// API para marcar entregada (simula WhatsApp)
app.post('/api/entregar', (req, res) => {
  const { nroAbonado } = req.body;
  const wb = XLSX.readFile(excelFile);
  const ws = wb.Sheets['Reparaciones'];
  const data = XLSX.utils.sheet_to_json(ws, { header:1 });
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === nroAbonado) {
      data[i][7] = 'Entregada';
      data[i][8] = new Date().toISOString().split('T')[0];
      // Aquí iría la API de WhatsApp real
    }
  }
  wb.Sheets['Reparaciones'] = XLSX.utils.aoa_to_sheet(data);
  XLSX.writeFile(wb, excelFile);
  res.send({ ok: true });
});

// API para exportar Excel
app.get('/api/exportar', (req, res) => {
  res.download(excelFile);
});

// API para enviar orden por email (solo estructura básica)
app.post('/api/enviar-orden', async (req, res) => {
  const { email, orden } = req.body;
  // Configura tu transporter (requiere datos reales para funcionar)
  /*
  const transporter = nodemailer.createTransport({
    service: 'gmail',
    auth: { user: 'TU_EMAIL', pass: 'TU_PASS' }
  });
  await transporter.sendMail({
    from: '"Taller" <taller@example.com>',
    to: email,
    subject: 'Orden de trabajo',
    text: orden,
  });
  */
  res.send({ ok: true });
});

app.listen(3000, () => console.log('Servidor iniciado en http://localhost:3000'));