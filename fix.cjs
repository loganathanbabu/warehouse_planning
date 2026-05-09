const fs = require('fs');
let code = fs.readFileSync('c:/Users/Monica/Downloads/warehouse_copilot.jsx', 'utf8');
code = code.split('\\$').join('$');
code = code.split('\\`').join('`');
fs.writeFileSync('c:/Users/Monica/Downloads/warehouse_copilot.jsx', code);
