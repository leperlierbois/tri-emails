/* Écran de déblocage par code d'abonnement.
 *
 * Pour changer le code : calculez l'empreinte SHA-256 du nouveau code
 * (par ex. sur https://emn178.github.io/online-tools/sha256.html) et collez-la
 * ci-dessous, entre les guillemets. Laissez vide pour désactiver le verrou.
 *
 * Limite : le site est statique, la vérification se fait dans le navigateur.
 * Le code n'apparaît pas en clair, mais une personne qui sait lire le code
 * source peut contourner l'écran. Cela suffit à filtrer l'accès, pas à
 * protéger des données sensibles.
 */
(function () {
  "use strict";
  var ACCESS_HASH = "6a8e4f2c6f4f8a6902d0cf32ce331125b7deaa88ce5c16cc691f3cea829c1051"; // empreinte SHA-256 du code, en minuscules

  var KEY = "tri-emails-unlock";
  function remembered() {
    try { return localStorage.getItem(KEY) === ACCESS_HASH; } catch (e) { return false; }
  }
  // Surveille la version en ligne : si le code change, les pages déjà ouvertes
  // sont rechargées et l'écran de déblocage réapparaît, sans action du visiteur.
  async function checkOnline() {
    try {
      var res = await fetch("lock.js?check=" + Date.now(), { cache: "no-store" });
      if (!res.ok) return;
      var m = (await res.text()).match(/var ACCESS_HASH = "([0-9a-f]*)"/);
      if (m && m[1] !== ACCESS_HASH) location.reload();
    } catch (e) { /* hors ligne : on réessaiera */ }
  }
  setInterval(checkOnline, 60000);
  document.addEventListener("visibilitychange", function () { if (!document.hidden) checkOnline(); });

  if (!ACCESS_HASH || remembered()) return;

  document.documentElement.classList.add("locked");

  async function sha256(text) {
    var buf = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text));
    return Array.from(new Uint8Array(buf)).map(function (b) { return b.toString(16).padStart(2, "0"); }).join("");
  }

  document.addEventListener("DOMContentLoaded", function () {
    var box = document.createElement("div");
    box.className = "lock-screen";
    box.innerHTML =
      '<form class="lock-card" id="lock-form" autocomplete="off">' +
      '<div class="lock-icon" aria-hidden="true"><svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="4" y="11" width="16" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg></div>' +
      "<h1>Tri d'emails marketing</h1>" +
      '<label for="lock-code">Veuillez entrer le mot de passe de déblocage d\'abonnement</label>' +
      '<input type="password" id="lock-code" required autofocus>' +
      '<button type="submit" class="btn primary">Débloquer</button>' +
      '<p class="lock-error" id="lock-error" hidden>Mot de passe incorrect. Vérifiez-le et réessayez.</p>' +
      "</form>";
    document.body.prepend(box);
    var input = document.getElementById("lock-code");
    input.focus();

    document.getElementById("lock-form").addEventListener("submit", async function (e) {
      e.preventDefault();
      var err = document.getElementById("lock-error");
      var ok = (await sha256(input.value.trim())) === ACCESS_HASH;
      if (!ok) {
        err.hidden = false;
        input.value = "";
        input.focus();
        return;
      }
      try { localStorage.setItem(KEY, ACCESS_HASH); } catch (e2) { /* mémorisation impossible : on débloque quand même */ }
      box.remove();
      document.documentElement.classList.remove("locked");
    });
  });
})();
