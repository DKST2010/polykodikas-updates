// ΠΟΛΥΚΩΔΙΚΑΣ — λειτουργία χωρίς internet (service worker).
// Η σελίδα (index.html) και οι νόμοι (site.json): πρώτα από το internet, αλλιώς τα αποθηκευμένα.
// Συνημμένα (att/…) και εικονίδια: από την αποθήκευση, αλλιώς από το internet.
const CORE = "pk-core-v2";
const ATT = "pk-att";
const CORE_FILES = ["./", "index.html", "site.json", "manifest.webmanifest", "icon-192.png", "icon-512.png"];

self.addEventListener("install", e => {
  e.waitUntil(caches.open(CORE).then(c => Promise.all(CORE_FILES.map(u =>
    fetch(u, {cache: "no-cache"}).then(r => r.ok && c.put(u === "./" ? "index.html" : u, r)).catch(() => {})))));
  self.skipWaiting();
});

self.addEventListener("activate", e => {
  e.waitUntil(caches.keys().then(ks => Promise.all(ks.filter(k => k !== CORE && k !== ATT).map(k => caches.delete(k))))
    .then(() => self.clients.claim()));
});

function key(url) {
  const p = url.pathname.replace(/^.*\//, "");
  if (p === "" || p === "index.html") return "index.html";
  return p;
}

function networkFirst(req, k) {
  return fetch(req, {cache: "no-cache"}).then(r => {
    if (r && r.ok) { const cp = r.clone(); caches.open(CORE).then(c => c.put(k, cp)); }
    return r;
  }).catch(() => caches.open(CORE).then(c => c.match(k)).then(r => r || Response.error()));
}

self.addEventListener("fetch", e => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin !== location.origin) return;            // GitHub (exe) κ.λπ.: κανονικά
  const k = key(url);
  // άνοιγμα της ίδιας της εφαρμογής (/ ή /index.html)· άλλα αρχεία (π.χ. PDF οδηγιών) ανοίγουν κανονικά
  if (req.mode === "navigate" && k === "index.html") { e.respondWith(networkFirst(new Request(url.origin + "/index.html"), "index.html")); return; }
  if (req.mode === "navigate" && url.pathname.indexOf("/att/") < 0) { e.respondWith(networkFirst(req, k)); return; }
  if (k === "index.html" || k === "site.json") { e.respondWith(networkFirst(req, k)); return; }
  if (url.pathname.indexOf("/att/") >= 0) {
    e.respondWith(caches.open(ATT).then(c => c.match(req).then(hit => hit || fetch(req).then(r => {
      if (r && r.ok) c.put(req, r.clone());
      return r;
    }))));
    return;
  }
  // εικονίδια, manifest κ.λπ.: αποθηκευμένο αμέσως, ανανέωση στο παρασκήνιο
  e.respondWith(caches.open(CORE).then(c => c.match(k).then(hit => {
    const net = fetch(req).then(r => { if (r && r.ok) c.put(k, r.clone()); return r; }).catch(() => hit);
    return hit || net;
  })));
});
