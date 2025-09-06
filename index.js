const http = require('http');
const ExcelJS = require('exceljs');

const PORT = 3000;
const ROUTE = '/reporte';

const HINT_TEXT = 'Visita /reporte para descargar el Excel';

function sendText(res, status, text) {
  res.writeHead(status, { 'Content-Type': 'text/plain; charset=utf-8' });
  res.end(text);
}

async function handleReporte(req, res) {
  res.writeHead(200, {
    'Content-Type':
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': 'attachment; filename="reporte.xlsx"',
    'Cache-Control': 'no-store',
  });

  try {
    const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({
      stream: res,
      useStyles: true,
      useSharedStrings: true,
    });

    const ws = workbook.addWorksheet('Ventas');

    ws.columns = [
      { header: 'Producto', key: 'producto', width: 30 },
      { header: 'Cantidad', key: 'cantidad', width: 12 },
      { header: 'Precio', key: 'precio', width: 12 },
    ];

    for (let i = 1; i <= 20; i++) {
      const row = {
        producto: `Producto ${i}`,
        cantidad: Math.floor(Math.random() * 10) + 1,
        precio: (Math.random() * 100 + 1).toFixed(2),
      };
      ws.addRow(row).commit(); 
    }

    ws.commit();
    await workbook.commit(); 
    
  } catch (err) {
    console.error('Error al generar/streaming del Excel:', err);
    
    if (!res.headersSent) {
      sendText(res, 500, 'Error del servidor generando el Excel');
    } else {
     
      res.destroy(err);
    }
  }
}

const server = http.createServer(async (req, res) => {
  try {
    if (req.method !== 'GET') {
      return sendText(res, 405, HINT_TEXT);
    }

    // Validación de ruta
    if (req.url === ROUTE) {
      return handleReporte(req, res);
    }

    // Cualquier otra ruta
    return sendText(res, 200, HINT_TEXT);
  } catch (err) {
    console.error('Error inesperado en el servidor:', err);
    if (!res.headersSent) {
      sendText(res, 500, 'Error interno del servidor');
    } else {
      res.destroy(err);
    }
  }
});

// Manejo de errores del servidor
server.on('error', (err) => {
  console.error('Error del servidor HTTP:', err);
});

server.listen(PORT, () => {
  console.log(`Servidor listo en http://localhost:${PORT}  → visita ${ROUTE}`);
});
