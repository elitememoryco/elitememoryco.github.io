// Adds the Visitors tab to the admin app's Index.html. Throws if the file is not what is expected.
function patchIndex(h, P) {
  const r = (a, b) => { if (h.split(a).length !== 2) throw new Error('expected once: ' + a.slice(0, 60)); h = h.split(a).join(b); };
  r("[hidden]{display:none!important}\n", "[hidden]{display:none!important}\n" + P.css);
  r(".switch{display:grid;grid-template-columns:repeat(3,1fr)", ".switch{display:grid;grid-template-columns:repeat(4,auto)");
  r("font-size:10px;font-weight:600;padding:10px;cursor:pointer}\n.switch button.on", "font-size:9px;letter-spacing:1px;font-weight:600;padding:11px 4px;cursor:pointer}\n.switch button.on");
  r('<button class="w" data-v="collabs">Collabs</button></div>', '<button class="w" data-v="collabs">Collabs</button><button class="w" data-v="visits">Visitors</button></div>');
  r('<div id="inv" hidden></div>\n', P.view + '\n<div id="inv" hidden></div>\n');
  r("['vBoard','vDone','vCollabs'].forEach", "['vBoard','vDone','vCollabs','vVisits'].forEach");
  r("document.getElementById('vDone').hidden=view!=='done';\n", "document.getElementById('vDone').hidden=view!=='done';document.getElementById('vVisits').hidden=view!=='visits';\n if(view==='visits'&&!vGot)loadV();\n");
  r("view==='collabs'?loadC():0}", "view==='collabs'?loadC():view==='visits'?loadV():0}");
  r("\n/* ---------- Collabs ---------- */\n", "\n" + P.js + "/* ---------- Collabs ---------- */\n");
  return h;
}
