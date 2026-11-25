// Plugin sistem (tanpa tampilan) "Navigasi Tracklog".
// Panel Tracklog di aplikasi utama mengirim postMessage { clm: "tracklog-goto", requestId, searchText, paragraphIndex,
// paragraphText, occurrence } ke iframe editor (diteruskan ke semua frame). Plugin ini lalu memilih (select) teks tsb di
// dokumen sehingga editor menggulir ke sana, dan melapor balik { clm: "tracklog-located", requestId, status }.
//
// Keterbatasan (jujur):
//  - Penyorotan memakai SELEKSI editor, bukan warna highlight: memberi warna lewat API akan tercatat sebagai perubahan
//    format (track changes) di dokumen hukum — itu tidak boleh terjadi hanya karena seseorang menelusuri riwayat.
//  - Fungsi Search/GetAllParagraphs bergantung versi Document Server; bila tidak ada, plugin jatuh ke paragraf (GetElement).
//  - Teks dalam tampilan "markup" juga memuat teks yang dicoret; pencarian bisa mengenai teks coretan bila sama persis.
(function (window) {
  var ready = false, queue = [];
  function postHost(msg) { try { window.top.postMessage(msg, "*"); } catch (e) { try { window.parent.postMessage(msg, "*"); } catch (e2) {} } }

  function locate(req) {
    window.Asc.scope.req = {
      text: String(req.searchText || "").slice(0, 250),
      para: typeof req.paragraphIndex === "number" ? req.paragraphIndex : -1,
      paraText: String(req.paragraphText || "").slice(0, 120),
      occurrence: typeof req.occurrence === "number" ? req.occurrence : 0,
    };
    window.Asc.plugin.callCommand(function () {
      var q = Asc.scope.req, doc = Api.GetDocument();
      function paras() {
        try { if (doc.GetAllParagraphs) return doc.GetAllParagraphs() || []; } catch (e) {}
        var out = [], n = 0; try { n = doc.GetElementsCount(); } catch (e2) {}
        for (var i = 0; i < n; i++) { var el = doc.GetElement(i); try { if (el && el.GetClassType && el.GetClassType() === "paragraph") out.push(el); } catch (e3) {} }
        return out;
      }
      function sel(r) { try { r.Select(); return true; } catch (e) { return false; } }
      var all = paras(), p = q.para >= 0 && q.para < all.length ? all[q.para] : null;
      // Paragraf menurut indeks tidak cocok (struktur bergeser)? Cari paragraf lewat potongan teksnya.
      if (q.paraText && (!p || String(p.GetText ? p.GetText() : "").indexOf(q.paraText.slice(0, 40)) < 0)) {
        p = null;
        for (var k = 0; k < all.length; k++) { try { if (String(all[k].GetText()).indexOf(q.paraText.slice(0, 40)) >= 0) { p = all[k]; break; } } catch (e4) {} }
      }
      if (q.text) {
        try {
          if (p && p.Search) { var rp = p.Search(q.text, true) || []; if (rp.length && sel(rp[Math.min(q.occurrence, rp.length - 1)])) return "text"; }
        } catch (e5) {}
        try {
          if (doc.Search) { var rd = doc.Search(q.text, true) || []; if (rd.length && sel(rd[0])) return p ? "text_other" : "text"; }
        } catch (e6) {}
      }
      if (p) { try { if (sel(p.GetRange())) return "paragraph"; } catch (e7) {} }
      return "not_found";
    }, false, false, function (status) {
      postHost({ clm: "tracklog-located", requestId: req.requestId, status: status || "not_found" });
    });
  }

  window.Asc.plugin.init = function () {
    ready = true;
    while (queue.length) locate(queue.shift());
  };
  window.Asc.plugin.button = function () {};
  window.addEventListener("message", function (ev) {
    var d = ev && ev.data;
    if (!d || typeof d !== "object" || d.clm !== "tracklog-goto") return;
    if (ready) locate(d); else queue.push(d);
  });
})(window);
