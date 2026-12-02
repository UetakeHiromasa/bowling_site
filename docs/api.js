// Apps Script へのリクエスト。Content-Type を text/plain にすると、ブラウザの事前確認（CORS プリフライト）が発生せずに送れます
window.callApi = async function (action, payload = {}) {
  const url = window.API_URL || '';
  if (!/^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/.test(url)) {
    throw new Error('config.js に Apps Script のURL（…/exec）が設定されていません');
  }
  let r;
  try {
    r = await fetch(url, { method: 'POST', headers: { 'content-type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ ...payload, action }) });
  } catch (e) {
    throw new Error('サーバーにつながりませんでした。通信環境を確認してください');
  }
  let j;
  try { j = await r.json(); } catch (e) { throw new Error('サーバーの応答を読めませんでした（Apps Script の公開設定を確認してください）'); }
  if (!j.ok) { const err = new Error(j.error || 'エラーが起きました'); err.status = j.status; throw err; }
  return j;
};
