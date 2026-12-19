/* GitHub 同步：把账本 JSON 保存到（私有）仓库的一个文件里，多台设备共用。
 * 令牌（fine-grained PAT）只保存在本浏览器 localStorage，只发送给 api.github.com。
 */
(function (root) {
  'use strict';
  const SKEY = 'expense-tracker-sync';
  const API = 'https://api.github.com';
  let cfg = loadCfg();
  let hooks = null;          // { getData, setData, onStatus }
  let timer = null, busy = false, status = { state: 'off', msg: '未连接' };

  function loadCfg() {
    const base = { owner: 'zhengxr566', repo: 'expense-tracker-data', path: 'data.json', branch: 'main', token: '', sha: null, dirty: false, lastSync: null };
    try { return { ...base, ...(JSON.parse(localStorage.getItem(SKEY)) || {}) }; } catch (e) { return base; }
  }
  function saveCfg() { localStorage.setItem(SKEY, JSON.stringify(cfg)); }
  const enabled = () => !!(cfg.token && cfg.owner && cfg.repo && cfg.path);
  function setStatus(state, msg) { status = { state, msg }; if (hooks) hooks.onStatus(status); }

  // ---- base64 <-> UTF-8
  function b64encode(str) {
    const bytes = new TextEncoder().encode(str);
    let bin = '';
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }
  function b64decode(b64) {
    const bin = atob(b64.replace(/\s/g, ''));
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return new TextDecoder().decode(bytes);
  }

  async function gh(method, url, body) {
    const res = await fetch(API + url, {
      method, cache: 'no-store',
      headers: { Authorization: `Bearer ${cfg.token}`, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28', ...(body ? { 'Content-Type': 'application/json' } : {}) },
      body: body ? JSON.stringify(body) : undefined,
    });
    let json = null; try { json = await res.json(); } catch (e) { /* empty */ }
    return { status: res.status, json };
  }
  const fileUrl = () => `/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${cfg.path.split('/').map(encodeURIComponent).join('/')}`;

  // 仓库必须是私有的
  async function checkRepo() {
    const r = await gh('GET', `/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}`);
    if (r.status === 401) throw new Error('令牌无效或已过期');
    if (r.status === 404) throw new Error('找不到仓库，或令牌没有该仓库的权限');
    if (r.status !== 200) throw new Error(`GitHub 返回 ${r.status}`);
    if (!r.json.private) throw new Error('该仓库是公开的！任何人都能看到上传的账本。请先在 GitHub 把仓库设为 Private');
    return r.json;
  }
  async function getRemote() {
    const r = await gh('GET', `${fileUrl()}?ref=${encodeURIComponent(cfg.branch)}`);
    if (r.status === 404) return null;
    if (r.status !== 200) throw new Error(r.status === 401 ? '令牌无效或已过期' : `读取失败（${r.status}）`);
    return { sha: r.json.sha, data: JSON.parse(b64decode(r.json.content)) };
  }
  async function putRemote(data, sha) {
    const body = { message: `update ${new Date().toISOString().slice(0, 16).replace('T', ' ')}`, content: b64encode(JSON.stringify(data, null, 1)), branch: cfg.branch };
    if (sha) body.sha = sha;
    const r = await gh('PUT', fileUrl(), body);
    if (r.status === 200 || r.status === 201) return r.json.content.sha;
    if (r.status === 409 || r.status === 422) return 'CONFLICT';
    if (r.status === 403 || r.status === 404) throw new Error('没有写入权限（令牌需要该仓库的 Contents: Read and write）');
    throw new Error(`上传失败（${r.status}）`);
  }

  const countMonths = (d) => Object.keys((d && d.months) || {}).length;

  // 拉取：远端有更新 → 本地无改动则直接采用；有改动则询问
  async function pull(opts = {}) {
    if (!enabled() || busy) return;
    busy = true; setStatus('busy', '同步中…');
    try {
      const remote = await getRemote();
      if (!remote) { busy = false; if (cfg.dirty || opts.force) await push(); else setStatus('ok', '远端无文件'); return; }
      if (remote.sha === cfg.sha && !opts.force) {
        busy = false;
        if (cfg.dirty) await push(); else setStatus('ok', '已同步');
        return;
      }
      // 远端已被其他设备更新
      const local = hooks.getData();
      let useRemote = true;
      if (cfg.dirty && countMonths(local)) {
        useRemote = confirm(`其他设备已更新云端账本，而本机也有未上传的修改。\n\n确定 = 使用云端版本（放弃本机修改）\n取消 = 用本机版本覆盖云端`);
      }
      if (useRemote) {
        cfg.sha = remote.sha; cfg.dirty = false; cfg.lastSync = Date.now(); saveCfg();
        hooks.setData(remote.data);
        setStatus('ok', '已从云端更新');
      } else {
        cfg.sha = remote.sha; saveCfg(); busy = false;
        await push(); return;
      }
    } catch (e) { setStatus('err', e.message); }
    busy = false;
  }

  async function push() {
    if (!enabled()) return;
    if (busy) { schedule(); return; }
    busy = true; setStatus('busy', '上传中…');
    try {
      const sha = await putRemote(hooks.getData(), cfg.sha);
      busy = false;
      if (sha === 'CONFLICT') { await pull(); return; }
      cfg.sha = sha; cfg.dirty = false; cfg.lastSync = Date.now(); saveCfg();
      setStatus('ok', '已同步');
    } catch (e) { busy = false; setStatus('err', e.message); }
  }
  function schedule() { clearTimeout(timer); timer = setTimeout(push, 1500); }

  function markDirty() {
    if (!enabled()) return;
    cfg.dirty = true; saveCfg();
    setStatus('pending', '待上传');
    schedule();
  }

  // 首次连接：检查私有 → 云端有数据则询问用哪个
  async function connect(newCfg) {
    const old = cfg;
    cfg = { ...cfg, ...newCfg, sha: null, dirty: false };
    try {
      setStatus('busy', '连接中…');
      await checkRepo();
      const remote = await getRemote();
      const local = hooks.getData();
      if (remote && countMonths(remote.data)) {
        const useRemote = !countMonths(local) || confirm(`云端已有账本（${countMonths(remote.data)} 个月）。\n\n确定 = 载入云端账本（替换本机 ${countMonths(local)} 个月）\n取消 = 用本机账本覆盖云端`);
        cfg.sha = remote.sha; saveCfg();
        if (useRemote) { cfg.lastSync = Date.now(); saveCfg(); hooks.setData(remote.data); setStatus('ok', '已连接，已载入云端账本'); return; }
      } else if (remote) { cfg.sha = remote.sha; }
      saveCfg();
      await push();
    } catch (e) {
      cfg = old; saveCfg();
      setStatus(enabled() ? 'err' : 'off', e.message);
      throw e;
    }
  }
  function disconnect() { cfg = { ...cfg, token: '', sha: null, dirty: false }; saveCfg(); setStatus('off', '未连接'); }

  function init(h) {
    hooks = h;
    // 切回页面 / 恢复联网时检查其他设备的更新（未连接时 pull 什么也不做）
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') pull(); });
    window.addEventListener('online', () => pull());
    if (!enabled()) { setStatus('off', '未连接'); return; }
    setStatus(cfg.dirty ? 'pending' : 'ok', cfg.dirty ? '待上传' : '已同步');
    pull();
  }

  root.Sync = { init, markDirty, pull, push, connect, disconnect, enabled, cfg: () => ({ ...cfg, token: cfg.token ? '••••' + cfg.token.slice(-4) : '' }), status: () => status };
})(window);
