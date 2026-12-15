// Kütüphaneleri node_modules'tan app/vendor klasörüne kopyalar (internetsiz çalışma için).
const fs = require('fs');
const path = require('path');
const nm = (...p) => path.join(__dirname, '..', 'node_modules', ...p);
const v = (...p) => path.join(__dirname, '..', 'app', 'vendor', ...p);
fs.mkdirSync(v('fontawesome'), { recursive: true });
fs.copyFileSync(nm('xlsx', 'dist', 'xlsx.full.min.js'), v('xlsx.full.min.js'));
fs.copyFileSync(nm('three', 'build', 'three.min.js'), v('three.min.js'));
fs.copyFileSync(nm('chart.js', 'dist', 'chart.umd.js'), v('chart.umd.js'));
fs.cpSync(nm('@fortawesome', 'fontawesome-free', 'css'), v('fontawesome', 'css'), { recursive: true });
fs.cpSync(nm('@fortawesome', 'fontawesome-free', 'webfonts'), v('fontawesome', 'webfonts'), { recursive: true });
console.log('Kütüphaneler kopyalandı.');
