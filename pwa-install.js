// pwa-install.js
// Module kiểm tra và đề xuất "Cài đặt web app" khi người dùng mở link.
//
// Cách dùng:
//   <script type="module">
//     import { initPWAInstall } from '/pwa-install.js';
//     initPWAInstall();
//   </script>

const STORAGE_KEY = 'pwa-install-dismissed-at';
const BANNER_ID = 'pwa-install-banner';

const defaults = {
  appName: document.title || 'Web app',
  snoozeDays: 7, // sau khi bấm "Để sau", sau bao nhiêu ngày thì hỏi lại
  serviceWorkerUrl: '/sw.js', // đặt null nếu không muốn tự đăng ký service worker
  delayMs: 1500, // chờ một chút rồi mới hiện banner cho đỡ gây phiền
};

let deferredPrompt = null;

// ---------- Kiểm tra môi trường ----------

export function isInstalled() {
  return (
    window.matchMedia('(display-mode: standalone)').matches ||
    window.navigator.standalone === true
  );
}

function isIOS() {
  return (
    /iphone|ipad|ipod/i.test(navigator.userAgent) ||
    (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)
  );
}

function isSnoozed(days) {
  try {
    const t = Number(localStorage.getItem(STORAGE_KEY));
    return t && Date.now() - t < days * 24 * 60 * 60 * 1000;
  } catch {
    return false;
  }
}

function snooze() {
  try {
    localStorage.setItem(STORAGE_KEY, String(Date.now()));
  } catch {
    /* bỏ qua nếu trình duyệt chặn localStorage */
  }
}

// ---------- Giao diện banner ----------

function removeBanner() {
  document.getElementById(BANNER_ID)?.remove();
}

function showBanner({ appName, message, actionLabel, onAction, onDismiss }) {
  if (document.getElementById(BANNER_ID)) return;

  const banner = document.createElement('div');
  banner.id = BANNER_ID;
  banner.setAttribute('role', 'dialog');
  banner.setAttribute('aria-label', 'Cài đặt ứng dụng');
  banner.style.cssText = [
    'position:fixed',
    'left:12px',
    'right:12px',
    'bottom:12px',
    'z-index:2147483647',
    'max-width:420px',
    'margin:0 auto',
    'padding:14px 16px',
    'background:#111',
    'color:#fff',
    'border-radius:14px',
    'box-shadow:0 8px 30px rgba(0,0,0,.35)',
    'font:14px/1.45 system-ui,-apple-system,sans-serif',
  ].join(';');

  const title = document.createElement('div');
  title.textContent = `Cài đặt ${appName}`;
  title.style.cssText = 'font-weight:600;margin-bottom:4px';

  const text = document.createElement('div');
  text.textContent = message;
  text.style.cssText = 'opacity:.85;margin-bottom:12px';

  const row = document.createElement('div');
  row.style.cssText = 'display:flex;gap:8px;justify-content:flex-end';

  const later = document.createElement('button');
  later.type = 'button';
  later.textContent = actionLabel ? 'Để sau' : 'Đã hiểu';
  later.style.cssText =
    'padding:8px 14px;border:0;border-radius:8px;background:#333;color:#fff;font:inherit;cursor:pointer';
  later.addEventListener('click', () => {
    removeBanner();
    onDismiss?.();
  });
  row.appendChild(later);

  if (actionLabel) {
    const install = document.createElement('button');
    install.type = 'button';
    install.textContent = actionLabel;
    install.style.cssText =
      'padding:8px 14px;border:0;border-radius:8px;background:#fff;color:#111;font:inherit;font-weight:600;cursor:pointer';
    install.addEventListener('click', onAction);
    row.appendChild(install);
  }

  banner.append(title, text, row);
  document.body.appendChild(banner);
}

// ---------- Cài đặt ----------

// Có thể gọi hàm này từ nút "Cài ứng dụng" của riêng bạn.
export async function promptInstall() {
  if (!deferredPrompt) return 'unavailable';
  deferredPrompt.prompt();
  const { outcome } = await deferredPrompt.userChoice; // 'accepted' | 'dismissed'
  deferredPrompt = null;
  removeBanner();
  if (outcome === 'dismissed') snooze();
  return outcome;
}

// ---------- Khởi tạo ----------

export function initPWAInstall(options = {}) {
  const cfg = { ...defaults, ...options };

  // Đã cài và đang mở dưới dạng app: không làm gì thêm.
  if (isInstalled()) return;

  // Đăng ký service worker (Chrome/Edge/Android cần để cho phép cài đặt).
  if (cfg.serviceWorkerUrl && 'serviceWorker' in navigator) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register(cfg.serviceWorkerUrl).catch(() => {});
    });
  }

  // Android / Chrome / Edge / trình duyệt Chromium trên máy tính.
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault(); // chặn mini-infobar mặc định, dùng banner của mình
    deferredPrompt = e;
    if (isSnoozed(cfg.snoozeDays)) return;
    setTimeout(() => {
      if (!deferredPrompt || isInstalled()) return;
      showBanner({
        appName: cfg.appName,
        message: 'Thêm vào màn hình chính để mở nhanh hơn, toàn màn hình như một ứng dụng.',
        actionLabel: 'Cài đặt',
        onAction: promptInstall,
        onDismiss: snooze,
      });
    }, cfg.delayMs);
  });

  // Người dùng cài xong (kể cả cài từ menu trình duyệt).
  window.addEventListener('appinstalled', () => {
    deferredPrompt = null;
    removeBanner();
  });

  // iPhone / iPad: Safari không có sự kiện cài đặt, chỉ hướng dẫn thủ công.
  if (isIOS() && !isSnoozed(cfg.snoozeDays)) {
    setTimeout(() => {
      if (isInstalled()) return;
      showBanner({
        appName: cfg.appName,
        message: 'Nhấn nút Chia sẻ (hình vuông có mũi tên lên) rồi chọn "Thêm vào Màn hình chính".',
        actionLabel: null,
        onDismiss: snooze,
      });
    }, cfg.delayMs);
  }
}
