// Rebuilds ADMIN/LoanAgreementGenerator.html from app.jsx after an edit.
// One-time setup in this folder:  npm i tailwindcss@3.4.16 @babel/core @babel/preset-react
// Then from the repo root:        node tools/agreement-generator/build.js
const fs = require('fs'), path = require('path'), { execSync } = require('child_process');
const dir = __dirname, page = path.join(dir, '..', '..', 'ADMIN', 'LoanAgreementGenerator.html');
const babel = require(path.join(dir, 'node_modules', '@babel', 'core'));
let html = fs.readFileSync(page, 'utf8');
const js = babel.transformSync(fs.readFileSync(path.join(dir, 'app.jsx'), 'utf8'),
  { presets: [[require.resolve('@babel/preset-react', { paths: [dir] }), { runtime: 'classic' }]], comments: false }).code;
fs.writeFileSync(path.join(dir, '.page.html'), html);
fs.writeFileSync(path.join(dir, '.tw.config.js'), "module.exports={darkMode:'class',content:['" + path.join(dir, '.page.html') + "','" + path.join(dir, 'app.jsx') + "'],theme:{extend:{}}}");
fs.writeFileSync(path.join(dir, '.in.css'), '@tailwind base;\n@tailwind components;\n@tailwind utilities;\n');
execSync('npx tailwindcss -c .tw.config.js -i .in.css -o .out.css --minify', { cwd: dir, stdio: 'inherit' });
const css = fs.readFileSync(path.join(dir, '.out.css'), 'utf8');
html = html.replace(/(Rebuild if you add new classes\. -->\n<style>)[\s\S]*?(<\/style>)/, (m, a, b) => a + css + b);
html = html.replace(/(pre-compiled with Babel \(preset-react\)\. -->\n<script>\n)[\s\S]*?(\n<\/script>)/, (m, a, b) => a + js + b);
fs.writeFileSync(page, html);
['.page.html', '.tw.config.js', '.in.css', '.out.css'].forEach(f => fs.unlinkSync(path.join(dir, f)));
console.log('Rebuilt', page);
