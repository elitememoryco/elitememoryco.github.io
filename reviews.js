/* Approved customer reviews, read from the order system (Reviews tab, Status = Approved). */
window.EMReviews = (function () {
  const URL_ = "https://script.google.com/macros/s/AKfycbyuCLBevc5W6Sylb74DdRyS99O0gO_aZPWgaiMj0r6Gr2GUShtwVVL2CaPf56TqconOYg/exec";
  const L = {
    en: { own: "Ordered from EliteMemory.Co", gift: "Received as a gift", stars: "out of 5 stars", photo: "Photo of the magnets, shared by " },
    fr: { own: "Commandé chez EliteMemory.Co", gift: "Reçu en cadeau", stars: "étoiles sur 5", photo: "Photo des aimants, partagée par " }
  };
  const ask = async data => { const r = await fetch(URL_, { method: "POST", body: JSON.stringify(data) }); const j = await r.json(); if (!j.ok) throw new Error(j.error); return j; };
  const photos = {};                       // each photo is downloaded once, when its card comes into view
  const photo = id => photos[id] || (photos[id] = ask({ action: "reviewPhoto", id }).then(j => j.data));
  const seen = "IntersectionObserver" in window ? new IntersectionObserver((es, o) => es.forEach(e => { if (e.isIntersecting) { o.unobserve(e.target); e.target.load(); } }), { rootMargin: "300px" }) : null;
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
  const star = on => '<svg viewBox="0 0 24 24" aria-hidden="true"' + (on ? ' class="f"' : "") + '><path d="m12 2.8 2.8 5.9 6.4.8-4.7 4.4 1.2 6.4-5.7-3.1-5.7 3.1 1.2-6.4L2.8 9.5l6.4-.8z"/></svg>';
  function card(v, lang) {
    const t = L[lang] || L.en, a = el("article", "rv"), s = el("div", "st"), n = Math.max(1, Math.min(5, +v.stars || 5));
    s.setAttribute("role", "img"); s.setAttribute("aria-label", n + " " + t.stars); s.innerHTML = [1, 2, 3, 4, 5].map(i => star(i <= n)).join(""); a.append(s);
    if (v.photo) {
      const p = el("div", "ph"), box = el("div"); p.append(box); a.append(p);
      box.load = () => photo(v.id).then(d => { const i = new Image(); i.alt = t.photo + v.name; i.src = d; box.replaceChildren(i); }).catch(() => p.remove());
      seen ? seen.observe(box) : box.load();
    }
    const q = el("blockquote", "", v.text || ""); if (v.lang) q.lang = v.lang; a.append(q);
    const f = el("footer"); f.append(el("b", "", v.name)); if (!v.gift) f.append(el("span", "", t.own)); a.append(f);
    return a;
  }
  return { list: () => ask({ action: "reviews" }).then(j => j.reviews || []), card };
})();
