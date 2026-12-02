// 用 Edge 无头模式逐页截图 HTML 版本，检查排版
const { execFileSync } = require('child_process');
const fs = require('fs');
const path = require('path');

const EDGE = 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe';
const ROOT = 'D:/WorkBuddy/2026-12-02-08-01-14/smart-campus-burden';
const WEB = path.join(ROOT, 'web');
const URL = 'file:///' + path.join(WEB, 'index.html').replace(/\\/g, '/');

// 每页用一个带 hash 的包装页，通过 JS 控制显示第 N 页
const pages = [1, 2, 3, 4, 5, 6, 7, 8, 9];
const outDir = path.join(ROOT, '.shots');
fs.mkdirSync(outDir, { recursive: true });

// 截图用的副本放在 .shots 下，需要把 assets 也复制过去，保证相对路径可用
const assetsDst = path.join(outDir, 'assets');
fs.mkdirSync(assetsDst, { recursive: true });
for (const f of fs.readdirSync(path.join(ROOT, 'assets'))) {
  fs.copyFileSync(path.join(ROOT, 'assets', f), path.join(assetsDst, f));
}

for (const p of pages) {
  // 生成临时 html：加载 index.html 内容并注入自动翻页脚本
  const html = fs.readFileSync(path.join(WEB, 'index.html'), 'utf8');
  const inject = `<script>
    window.addEventListener('load', function(){
      setTimeout(function(){
        var slides = document.querySelectorAll('.slide');
        slides.forEach(function(s,i){ s.classList.remove('active'); s.style.opacity=''; });
        slides[${p - 1}].classList.add('active');
        slides[${p - 1}].style.opacity = '1';
      }, 500);
    });
  </script>`;
  const tmp = path.join(outDir, `p${p}.html`);
  fs.writeFileSync(tmp, html.replace('</body>', inject + '</body>'));

  const out = path.join(outDir, `p${p}.png`);
  try {
    execFileSync(EDGE, [
      '--headless=new', '--disable-gpu', '--no-sandbox',
      '--user-data-dir=C:/ProgramData/edge-headless-profile',
      `--screenshot=${out}`,
      '--window-size=1280,720',
      '--hide-scrollbars',
      '--virtual-time-budget=2500',
      'file:///' + path.join(outDir, `p${p}.html`).replace(/\\/g, '/'),
    ], { stdio: 'ignore', timeout: 60000 });
    console.log('OK  P' + p + ' -> ' + out);
  } catch (e) {
    console.log('FAIL P' + p + ': ' + e.message.slice(0, 120));
  }
}
console.log('done');
