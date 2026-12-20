// يبني ملف HTML واحد مستقل (يعمل بدون إنترنت باستثناء خط Tajawal)
import { build } from 'esbuild';
import fs from 'fs';
const r = await build({ entryPoints: ['src/main.js'], bundle: true, minify: true, format: 'iife', target: 'es2020', write: false, legalComments: 'none' });
const js = r.outputFiles[0].text.replace(/<\/script/gi, '<\\/script');
// رابط تطبيق الويب من Google Apps Script (اتركه فارغاً للعمل محلياً فقط)
const cfg = fs.existsSync('config.json') ? JSON.parse(fs.readFileSync('config.json', 'utf8')) : {};
const cfgTag = `<script>window.KASHF_API_URL=${JSON.stringify(cfg.apiUrl || '').replace(/</g, '\\u003c')};</script>`;
const html = fs.readFileSync('src/index.html', 'utf8').replace('<!--APP_CONFIG-->', () => cfgTag).replace('<!--APP_SCRIPT-->', () => `<script>${js}</script>`);
fs.mkdirSync('dist', { recursive: true });
fs.writeFileSync('dist/index.html', html);
console.log('dist/index.html', (html.length / 1024).toFixed(0) + ' KB');
