// Extrae adjuntos y enlaces de la descripción de una tarjeta
var CardLinks = (function () {
  function host(u) { try { return new URL(u).hostname.replace(/^www\./, ''); } catch (e) { return u; } }
  function fromDesc(desc) {
    var out = [], seen = {};
    (desc || '').replace(/\[([^\]]+)\]\((https?:\/\/[^)\s]+)\)|(https?:\/\/[^\s<>()\]"']+)/g, function (m, txt, u1, u2) {
      var url = (u1 || u2).replace(/[.,;:!?]+$/, '');
      if (!seen[url]) { seen[url] = 1; out.push({ name: txt && txt !== url ? txt : host(url), url: url, host: host(url) }); }
    });
    return out;
  }
  function get(t) {
    return t.card('attachments', 'desc').then(function (c) {
      var att = (c.attachments || []).map(function (a) {
        return { name: a.name || host(a.url), url: a.url, host: host(a.url), file: !!a.isUpload || /trello\.com\/1\/cards|trello-attachments/.test(a.url) };
      });
      var known = {}; att.forEach(function (a) { known[a.url] = 1; });
      return { attachments: att, links: fromDesc(c.desc).filter(function (l) { return !known[l.url]; }) };
    });
  }
  return { get: get, host: host };
})();
