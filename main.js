// send.js
require('dotenv').config();
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const nodemailer = require('nodemailer');
const Handlebars = require('handlebars');

const {
  SMTP_HOST,
  SMTP_PORT,
  SMTP_USER,
  SMTP_PASS,
  SMTP_FROM,
  SUBJECT,
  EXCEL_FILE,
  SHEET_NAME,
  TEMPLATE_FILE,
  DRY_RUN,
  BATCH_SIZE,
  DELAY_MS,
  MAX_RETRIES,
} = process.env;

function sleep(ms) {
  return new Promise(res => setTimeout(res, ms));
}

function compileTemplate(templatePath) {
  const content = fs.readFileSync(templatePath, 'utf8');
  return Handlebars.compile(content);
}

function loadRows(xlsxFile, sheetName) {
  const wb = XLSX.readFile(xlsxFile);
  const ws = wb.Sheets[sheetName || wb.SheetNames[0]];
  if (!ws) throw new Error(`No se encontró la hoja "${sheetName}"`);
  const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
  return rows.map((r, idx) => {
    const email = r.email;
    if (!email) {
      throw new Error(`Fila ${idx + 2}: falta columna "Email"`);
    }
    return { ...r, email: email };
  });
}

async function createTransport() {
  // SMTP (Gmail u otro proveedor)
  return nodemailer.createTransport({
    host: SMTP_HOST,
    port: Number(SMTP_PORT || 465),
    secure: Number(SMTP_PORT || 465) === 465, // true para 465
    auth: {
      user: SMTP_USER,
      pass: SMTP_PASS,
    },
  });
}

async function sendWithRetry(transport, mailOptions, retries) {
  let attempt = 0;
  /* eslint-disable no-constant-condition */
  while (true) {
    try {
      return await transport.sendMail(mailOptions);
    } catch (err) {
      attempt++;
      if (attempt > retries) throw err;
      await sleep(1000 * attempt); // backoff lineal
    }
  }
}

(async function main() {
  try {
    const dryRun = String(DRY_RUN).toLowerCase() === 'true';
    const batchSize = Number(BATCH_SIZE);
    const delayMs = Number(DELAY_MS);
    const retries = Number(MAX_RETRIES);

    // 1) Cargar plantilla y datos
    const template = compileTemplate(path.resolve(TEMPLATE_FILE));
    const rows = loadRows(path.resolve(EXCEL_FILE), SHEET_NAME);

    console.log(`Registros cargados: ${rows.length}`);
    console.log(`Dry run: ${dryRun ? 'ACTIVADO (no se envían correos)' : 'DESACTIVADO (se envían correos)'}`);

    // 2) Crear transporter
    const transport = dryRun ? null : await createTransport();
    if (!dryRun) {
      // Verificación de credenciales
      await transport.verify().catch(() => {}); // algunos SMTP no soportan verify()
      console.log('Transporte SMTP listo.');
    }

    // 3) Enviar por lotes
    let sent = 0, failed = 0;
    for (let i = 0; i < rows.length; i++) {
      const data = rows[i];
      const to = data.email;

      // Render de plantilla
      const html = template(data);

      // Opcional: versión de texto plano
      const text = html
        .replace(/<\/?[^>]+(>|$)/g, '')
        .replace(/&nbsp;/g, ' ');

      const mailOptions = {
        from: SMTP_FROM || SMTP_USER,
        to,
        subject: SUBJECT,
        html,
        text,
        // attachments: [{ filename: 'agenda.pdf', path: './docs/agenda.pdf' }]
      };

      // Logging de vista previa
      console.log(`\n[${i + 1}/${rows.length}] ${to}`);
      if (dryRun) {
        console.log('— Vista previa —');
        console.log(`Asunto: ${mailOptions.subject}`);
        console.log(`HTML: ${html.substring(0, 200)}…`);
      } else {
        try {
          await sendWithRetry(transport, mailOptions, retries);
          console.log('- Enviado');
          sent++;
        } catch (err) {
          console.error('- Error:', err.message);
          failed++;
        }
        // Throttle
        if ((i + 1) % batchSize === 0) {
          console.log(`Pausa de ${(delayMs / 1000).toFixed(1)}s después de ${batchSize} envíos...`);
          await sleep(delayMs);
        }
      }
    }

    console.log('\n-----------------------------------');
    console.log('------------- RESUMEN -------------');
    console.log('-----------------------------------');
    console.log(`- Total:  ${rows.length}`);
    console.log(`- Enviados: ${sent}`);
    console.log(`- Fallidos: ${failed}`);
    console.log('-----------------------------------');
  } catch (e) {
    console.error('Error:', e.message);
    process.exit(1);
  }
})();
