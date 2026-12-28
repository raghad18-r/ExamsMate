(function () {
  const STORAGE_PREFIX = "examsmate_offline_";
  let deferredPrompt = null;

  function saveResult(key, payload) {
    try {
      localStorage.setItem(
        STORAGE_PREFIX + key,
        JSON.stringify({ savedAt: Date.now(), payload })
      );
    } catch (_) {}
  }

  function loadResult(key) {
    try {
      const raw = localStorage.getItem(STORAGE_PREFIX + key);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      return parsed && parsed.payload ? parsed.payload : null;
    } catch (_) {
      return null;
    }
  }

  window.ExamsMateOffline = { saveResult, loadResult };

  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("/sw.js").catch(() => {});
    });
  }

  window.addEventListener("beforeinstallprompt", (e) => {
    e.preventDefault();
    deferredPrompt = e;
    const btn = document.getElementById("em-install-btn");
    if (btn) btn.hidden = false;
  });

  document.addEventListener("DOMContentLoaded", () => {
    const btn = document.getElementById("em-install-btn");
    if (btn) {
      btn.addEventListener("click", async () => {
        if (!deferredPrompt) return;
        deferredPrompt.prompt();
        await deferredPrompt.userChoice.catch(() => {});
        deferredPrompt = null;
        btn.hidden = true;
      });
    }

    const indicator = document.getElementById("em-saved-indicator");
    const saved = loadResult("latest_result");
    if (saved && indicator) {
      indicator.hidden = false;
    }

    // استرجاع آخر نتيجة محفوظة تلقائياً إذا انقطع النت
    if (!navigator.onLine && saved && typeof window.__emRestoreOfflineResult === "function") {
      window.__emRestoreOfflineResult(saved);
    }
  });
})();