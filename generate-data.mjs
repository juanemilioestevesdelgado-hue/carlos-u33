import pkg from 'xlsx';
const { readFile, utils } = pkg;
import * as fs from 'fs';

// Read the excel file
const workbook = readFile('I-166-U-33.xlsx');
const sheetName = workbook.SheetNames[0];
const worksheet = workbook.Sheets[sheetName];

// Convert to JSON
const data = utils.sheet_to_json(worksheet, { header: 1 });

// Skip headers and process data
const items = [];
const headers = data[0]; // Wait, the image shows headers: CODIGO SICAFI PF DESCRIPCION_BIEN NOMBRE_UBICACION_N3 MARCA MODELO SERIE ESTADO

for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length === 0 || !row[0]) continue;
    
    // Excel might have different column indices based on empty columns
    // I-166-U-33 image headers: CODIGO(0), SICAFI(1), PF(2), DESCRIPCION_BIEN(3), NOMBRE_UBICACION_N3(4), MARCA(5), MODELO(6), SERIE(7), ESTADO(8)
    
    items.push({
        codigo: String(row[0] || "").trim(),
        sicafi: String(row[1] || "").trim(),
        pf: String(row[2] || "").trim(),
        descripcion: String(row[3] || "").trim(),
        ubicacion: String(row[4] || "I-166-U-33").trim(),
        marca: String(row[5] || "").trim(),
        modelo: String(row[6] || "").trim(),
        serie: String(row[7] || "").trim(),
        estado: String(row[8] || "").trim()
    });
}

// Generate data.js content
const jsContent = `export const fullInventory = ${JSON.stringify(items, null, 4)};`;
fs.writeFileSync('data.js', jsContent);
console.log('data.js updated with ' + items.length + ' items.');
