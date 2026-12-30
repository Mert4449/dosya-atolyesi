// Site sürümüne özel: ana ekrana ekleme ve internetsiz çalışma
const b = document.getElementById('install'), alone = matchMedia('(display-mode: standalone)').matches || navigator.standalone;
const ios = /iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
let ask; const all = () => navigator.serviceWorker?.ready.then(r => r.active.postMessage('hepsi'));
addEventListener('beforeinstallprompt', e => { e.preventDefault(); ask = e; b.textContent = 'Uygulamayı yükle'; b.hidden = false; b.onclick = async () => { b.hidden = true; ask.prompt(); const { outcome } = await ask.userChoice; if (outcome !== 'accepted') b.hidden = false; }; });
addEventListener('appinstalled', () => { b.hidden = true; all(); });
if (ios && !alone) { b.textContent = 'Ana ekrana ekle'; b.hidden = false; b.onclick = () => { const t = document.getElementById('droptip'); t.textContent = 'Tarayıcının Paylaş menüsünü aç ve Ana Ekrana Ekle’ye bas.'; t.style.display = 'block'; }; }
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').then(() => { if (alone) all(); }).catch(console.warn);
