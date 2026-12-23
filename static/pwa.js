(function () {
  const buttons = document.querySelectorAll("[data-install-app]");
  let deferredPrompt = null;
  buttons.forEach(button => { button.hidden = false; });
  window.addEventListener("beforeinstallprompt", event => {
    event.preventDefault();
    deferredPrompt = event;
    buttons.forEach(button => button.hidden = false);
  });
  buttons.forEach(button => button.addEventListener("click", async event => {
    if (deferredPrompt) {
      deferredPrompt.prompt();
      await deferredPrompt.userChoice;
      deferredPrompt = null;
      return;
    }
    const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent);
    const isStandalone = window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone;
    if (isIOS && !isStandalone) {
      alert("Install NICA on iPhone: open this page in Safari (not inside another app), tap Share, choose Add to Home Screen, turn on 'Open as Web App' if shown, then tap Add.");
    } else if (!isStandalone) {
      alert("To install NICA: open this page in Chrome or your browser menu, then choose 'Install app' or 'Add to Home screen'.");
    }
  }));
  if ("serviceWorker" in navigator && (location.protocol === "https:" || location.hostname === "localhost" || location.hostname === "127.0.0.1")) {
    window.addEventListener("load", () => navigator.serviceWorker.register("/service-worker.js").catch(() => {}));
  }
})();
