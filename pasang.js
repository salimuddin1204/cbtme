// tombol "Pasang Aplikasi" di halaman login
(() => {
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('/sw.js').catch(() => {});
  if (matchMedia('(display-mode: standalone)').matches || navigator.standalone) return; // sudah terpasang

  const ios = /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const tombol = document.createElement('button');
  tombol.type = 'button';
  tombol.textContent = 'Pasang Aplikasi';
  tombol.className = 'w-full mt-3 py-3 rounded-xl border-2 border-royal-600 text-royal-600 font-bold text-sm';
  const petunjuk = document.createElement('p');
  petunjuk.className = 'text-center text-xs text-slate-500 mt-2';
  petunjuk.hidden = true;
  document.querySelector('#view-login .p-8').append(tombol, petunjuk);

  let tawaran = null;
  addEventListener('beforeinstallprompt', e => { e.preventDefault(); tawaran = e; });
  addEventListener('appinstalled', () => { tombol.remove(); petunjuk.remove(); });
  tombol.addEventListener('click', async () => {
    if (tawaran) { tawaran.prompt(); await tawaran.userChoice; tawaran = null; return; }
    petunjuk.textContent = ios ? 'Di Safari: ketuk tombol Bagikan, lalu "Tambah ke Layar Utama".'
      : 'Buka menu browser, lalu pilih "Instal aplikasi" atau "Tambahkan ke layar utama".';
    petunjuk.hidden = false;
  });
})();
