/* APIA 抽選システム 共通設定 */
window.LOT = {
  // ★ Apps Script を「ウェブアプリ」としてデプロイして得たURLに書き換えてください
  API: 'https://script.google.com/macros/s/AKfycbxUqiarxLu3dao0pxLq009ul3U7lk6wGbPOU5k4FifjOIuonT8QGbK3gzXXIJhAo2Bf/exec'
};

/** APIを呼ぶ（混雑時は自動で再試行） */
window.api = async function (params, tries) {
  tries = tries || 4;
  var url = LOT.API + '?' + new URLSearchParams(params).toString();
  for (var i = 0; i < tries; i++) {
    try {
      var r = await fetch(url, { redirect: 'follow' });
      return await r.json();
    } catch (e) {
      await new Promise(function (res) { setTimeout(res, 700 * (i + 1) + Math.random() * 900); });
    }
  }
  return { ok: false, error: 'network' };
};

window.qs = function (k) { return new URLSearchParams(location.search).get(k) || ''; };
window.pageUrl = function (file, ev) {
  return new URL(file + '?e=' + encodeURIComponent(ev), location.href).toString();
};
