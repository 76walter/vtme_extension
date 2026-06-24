const fs = require('fs');

// The xlsx.full.min.js is a browser bundle - use a different approach
// Read the file as a buffer and analyze its structure
const buf = fs.readFileSync('./planilha.xlsx');
console.log('File size:', buf.length, 'bytes');
console.log('First 4 bytes (magic):', buf.slice(0, 4).toString('hex'));

// xlsx files are ZIP files - check if it's a valid xlsx
if (buf[0] === 0x50 && buf[1] === 0x4B) {
    console.log('Valid xlsx/zip file detected');
} else {
    console.log('NOT a valid xlsx file - might be HTML error page');
    console.log('First 200 chars:', buf.slice(0, 200).toString('utf8'));
}
