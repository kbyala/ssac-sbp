import fs from 'node:fs';
const html=fs.readFileSync(new URL('../template.html',import.meta.url),'utf8');
fs.mkdirSync(new URL('../docs',import.meta.url),{recursive:true});
fs.writeFileSync(new URL('../docs/index.html',import.meta.url),html.replace('</head>','<script src="./config.js"></script>\n</head>'));
fs.writeFileSync(new URL('../docs/.nojekyll',import.meta.url),'');
console.log('Built GitHub Pages frontend in docs/');

fs.writeFileSync(new URL('../index.html',import.meta.url),html.replace('</head>','<script src="./docs/config.js"></script>\n</head>'));
