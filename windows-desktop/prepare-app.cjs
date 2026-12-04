const fs = require('fs');
const path = require('path');

const sourcePath = path.resolve(__dirname, '..', '節能測試.html');
const outputPath = path.resolve(__dirname, 'app.html');
const projectCorePath = path.resolve(__dirname, '..', 'energy-import', 'dist', 'project-core.js');
const source = fs.readFileSync(sourcePath, 'utf8');
const marker = '<script src="desktop-bridge.js"></script>';
const layoutMarker = '<script id="desktop-heading-layout">document.addEventListener("DOMContentLoaded",()=>{const heading=document.querySelector(".heading"),actions=document.querySelector(".page-action-stack");if(heading&&actions)heading.append(actions)});</script>';

if (!source.includes('<body>') || !source.includes('</head>') || !source.includes('<section class="content">')) throw new Error('找不到原始 HTML 的桌面版插入位置。');
const desktopHtml = source.replace('<body>', `<body>${marker}${layoutMarker}`);
fs.writeFileSync(outputPath, desktopHtml);
fs.copyFileSync(projectCorePath, path.resolve(__dirname, 'project-core.js'));

console.log(`Desktop HTML prepared from: ${sourcePath}`);
console.log(`Original HTML remains unchanged; generated: ${outputPath}`);
