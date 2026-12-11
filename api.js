// Calls the Google Sheet backend, retrying while it is busy.
async function api(data, onWait) {
  for (let attempt = 0; ; attempt++) {
    let out = null;
    try {
      const r = await fetch(API_URL, {method: 'POST', headers: {'Content-Type': 'text/plain;charset=utf-8'}, body: JSON.stringify(data)});
      out = await r.json();
    } catch (e) { /* network problem or server overloaded */ }
    if (out && out.error) throw new Error(out.error);
    if (out && !out.busy) return out;
    // never repeat "create" blindly: it could make two meetings
    if (attempt >= 25 || data.action === 'create') throw new Error('The server is not responding. Check your connection and try again.');
    if (onWait) onWait();
    await new Promise(ok => setTimeout(ok, Math.min(2000 + attempt * 1000, 10000) * (0.5 + Math.random())));
  }
}
