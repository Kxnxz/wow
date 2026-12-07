const inputFiles = document.getElementById('excelFiles');
const btnProcesar = document.getElementById('btnProcesar');
const btnExportExcel = document.getElementById('btnExportExcel');
const btnExportPng = document.getElementById('btnExportPng');
const btnExportPdf = document.getElementById('btnExportPdf');
const statusEl = document.getElementById('status');
const tableContainer = document.getElementById('table-container');
const captureArea = document.getElementById('capture-area');

// Guarda la estructura procesada para exportar a Excel
let datosConsolidados = {
headers: [],
rows: []
};

// Extrae un valor usable incluso si la celda en el Excel origen tenía fórmula o hipervínculo
function normalizarValorCelda(cellValue) {
if (cellValue === null || cellValue === undefined) return '';
if (typeof cellValue === 'object') {
if ('result' in cellValue && cellValue.result !== undefined) return cellValue.result;
if ('text' in cellValue) return cellValue.text;
if ('richText' in cellValue && Array.isArray(cellValue.richText)) {
return cellValue.richText.map((part) => part.text || '').join('');
}
}
return cellValue;
}

async function leerArchivosExcel(fileList) {
const archivos = Array.from(fileList);

return Promise.all(
archivos.map(async (file) => {
const buffer = await file.arrayBuffer();
const workbook = new ExcelJS.Workbook();
await workbook.xlsx.load(buffer);

const sheet = workbook.worksheets[0];
const filas = [];

sheet.eachRow((row) => {
// row.values tiene un elemento vacío en el índice 0
const valores = row.values.slice(1).map(normalizarValorCelda);
// Ignora filas completamente vacías
const tieneContenido = valores.some((v) => v !== '' && v !== null && v !== undefined);
if (tieneContenido) {
filas.push(valores);
}
});

return { nombre: file.name, filas };
})
);
}

function consolidarDatos(archivosLeidos) {
let headers = [];
const rows = [];

archivosLeidos.forEach((archivo, idxArchivo) => {
if (!archivo.filas.length) return;

if (idxArchivo === 0) {
headers = [...archivo.filas[0], 'Archivo Origen'];
for (let i = 1; i < archivo.filas.length; i++) {
rows.push([...archivo.filas[i], archivo.nombre]);
}
} else {
// Omite la fila de encabezado de los archivos siguientes
for (let i = 1; i < archivo.filas.length; i++) {
rows.push([...archivo.filas[i], archivo.nombre]);
}
}
});

return { headers, rows };
}

function renderizarTabla({ headers, rows }) {
if (!headers.length || !rows.length) {
tableContainer.innerHTML = '<p>No se encontraron datos válidos en los archivos.</p>';
return;
}

// Calcula totales numéricos por columna (excepto la última columna "Archivo Origen")
const totales = headers.map((_, colIdx) => {
if (colIdx === 0) return 'TOTAL';
if (colIdx === headers.length - 1) return '';

let suma = 0;
let tieneNumero = false;

for (const fila of rows) {
const num = Number(fila[colIdx]);
if (fila[colIdx] !== '' && !Number.isNaN(num)) {
suma += num;
tieneNumero = true;
}
}
return tieneNumero ? suma : '';
});

const theadHtml = `<thead><tr>${headers.map((h) => `<th>${h}</th>`).join('')}</tr></thead>`;
const tbodyHtml = `
<tbody>
${rows
.map(
(fila) =>
`<tr>${headers
.map((_, idx) => `<td>${fila[idx] !== undefined ? fila[idx] : ''}</td>`)
.join('')}</tr>`
)
.join('')}
<tr class="total-row">
${totales.map((t) => `<td>${t}</td>`).join('')}
</tr>
</tbody>
`;

tableContainer.innerHTML = `<table>${theadHtml}${tbodyHtml}</table>`;
}

// Convierte índice de columna (0 -> A, 1 -> B...) a letra de Excel
function indiceALetraColumna(index) {
let letra = '';
let num = index + 1;
while (num > 0) {
const mod = (num - 1) % 26;
letra = String.fromCharCode(65 + mod) + letra;
num = Math.floor((num - mod) / 26);
}
return letra;
}

async function exportarAExcel() {
const { headers, rows } = datosConsolidados;
if (!rows.length) return;

const workbook = new ExcelJS.Workbook();
const sheet = workbook.addWorksheet('Consolidado');

// Fila 1: encabezados
const headerRow = sheet.addRow(headers);
headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
headerRow.fill = {
type: 'pattern',
pattern: 'solid',
fgColor: { argb: 'FF1E3A8A' }
};

// Filas de datos
rows.forEach((fila) => {
const filaFormateada = headers.map((_, colIdx) => {
const val = fila[colIdx] ?? '';
if (colIdx > 0 && colIdx < headers.length - 1 && val !== '' && !Number.isNaN(Number(val))) {
return Number(val);
}
return val;
});
sheet.addRow(filaFormateada);
});

// Fila final con fórmula SUM dinámica en columnas numéricas
const primeraFilaDatos = 2;
const ultimaFilaDatos = rows.length + 1;
const filaTotal = [];

headers.forEach((_, colIdx) => {
if (colIdx === 0) {
filaTotal.push('TOTAL');
} else if (colIdx < headers.length - 1) {
const colLetra = indiceALetraColumna(colIdx);
const tieneValores = rows.some(
(r) => r[colIdx] !== '' && !Number.isNaN(Number(r[colIdx]))
);
filaTotal.push(
tieneValores ? { formula: `SUM(${colLetra}${primeraFilaDatos}:${colLetra}${ultimaFilaDatos})` } : ''
);
} else {
filaTotal.push('');
}
});

const totalRow = sheet.addRow(filaTotal);
totalRow.font = { bold: true };

// Autoajuste simple de ancho de columnas
sheet.columns.forEach((col) => {
col.width = 18;
});

const buffer = await workbook.xlsx.writeBuffer();
const blob = new Blob([buffer], {
type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
});
descargarBlob(blob, 'reporte_consolidado.xlsx');
}

async function exportarAPng() {
const canvas = await html2canvas(captureArea, { scale: 2, backgroundColor: '#ffffff' });
canvas.toBlob((blob) => {
if (blob) descargarBlob(blob, 'tabla_reporte.png');
}, 'image/png');
}

async function exportarAPdf() {
const canvas = await html2canvas(captureArea, { scale: 2, backgroundColor: '#ffffff' });
const imgData = canvas.toDataURL('image/png');

const { jsPDF } = window.jspdf;
const pdf = new jsPDF({ orientation: 'landscape', unit: 'pt', format: 'a4' });

const pageWidth = pdf.internal.pageSize.getWidth();
const pageHeight = pdf.internal.pageSize.getHeight();
const margin = 24;
const maxWidth = pageWidth - margin * 2;
const imgHeight = (canvas.height * maxWidth) / canvas.width;

const finalWidth = imgHeight > pageHeight - margin * 2 ? (canvas.width * (pageHeight - margin * 2)) / canvas.height : maxWidth;
const finalHeight = imgHeight > pageHeight - margin * 2 ? pageHeight - margin * 2 : imgHeight;

pdf.addImage(imgData, 'PNG', margin, margin, finalWidth, finalHeight);
pdf.save('tabla_reporte.pdf');
}

function descargarBlob(blob, nombreArchivo) {
const url = URL.createObjectURL(blob);
const a = document.createElement('a');
a.href = url;
a.download = nombreArchivo;
document.body.appendChild(a);
a.click();
a.remove();
setTimeout(() => URL.revokeObjectURL(url), 1000);
}

btnProcesar.addEventListener('click', async () => {
if (!inputFiles.files.length) {
statusEl.textContent = 'Selecciona al menos un archivo .xlsx antes de procesar.';
return;
}

try {
statusEl.textContent = 'Leyendo archivos...';
const archivosLeidos = await leerArchivosExcel(inputFiles.files);
datosConsolidados = consolidarDatos(archivosLeidos);
renderizarTabla(datosConsolidados);

const habilitar = datosConsolidados.rows.length > 0;
btnExportExcel.disabled = !habilitar;
btnExportPng.disabled = !habilitar;
btnExportPdf.disabled = !habilitar;

statusEl.textContent = `Listo: ${archivosLeidos.length} archivo(s) procesado(s), ${datosConsolidados.rows.length} fila(s) en total.`;
} catch (error) {
console.error(error);
statusEl.textContent = `Error al leer los archivos: ${error.message}`;
}
});

btnExportExcel.addEventListener('click', exportarAExcel);
btnExportPng.addEventListener('click', exportarAPng);
btnExportPdf.addEventListener('click', exportarAPdf);
