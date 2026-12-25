/**
 * BACKEND — Form Approval TF Internasional Komputer
 * Tempel di: Spreadsheet "DATABASE APPROVAL TF" > Ekstensi > Apps Script
 * Script properties (Setelan project > Properti skrip):
 *   PIN          : PIN akses aplikasi (wajib)
 *   GROQ_KEY     : (atau GROQ_API_KEY) API key Groq (console.groq.com > API Keys) — baca foto paling cepat, dicoba PERTAMA
 *   GROQ_MODEL   : opsional, paksa model vision Groq tertentu (mis. qwen/qwen3.8-27b)
 *   GEMINI_KEY   : (atau GEMINI_API_KEY) API key Google AI Studio (cadangan jika Groq penuh / kuota habis)
 *   GEMINI_MODEL : opsional, kosongkan agar model Flash terbaru dipilih otomatis
 *   AI_ORDER     : opsional, urutan layanan, default "groq,gemini" (bisa "gemini,groq")
 *   CLAUDE_KEY   : opsional, cadangan berbayar terakhir
 * Laporan otomatis: jalankan pasangJadwalLaporan() sekali (kirim tiap tanggal 1 jam 07.00 WIB).
 * Deploy: Terapkan > Deployment baru > Aplikasi web
 *   Jalankan sebagai: Saya | Yang memiliki akses: Siapa saja
 */
var VERSION = '1.3.4';
var TZ = 'Asia/Jakarta';
var DEF_EMAIL = 'internasionalkomp.karanganyar@gmail.com';
var SHEETS = {
  requests: { name: 'REQUESTS', head: ['id','no','tanggal','jenis','supplier / rekanan','nominal','status','diajukan oleh','rekening','pesan_wa','updatedAt','data_json'] },
  rekening: { name: 'REKENING', head: ['id','nama','bank','nomor','atas_nama','kategori','updatedAt'] },
  settings: { name: 'SETTINGS', head: ['id','data_json'] }
};
var STATUS_LABEL = { wait:'Menunggu ACC', acc:'ACC Manager', tf:'Sudah TF', no:'Ditolak' };
var STATUS_KEY = { 'MENUNGGU ACC':'wait', 'ACC MANAGER':'acc', 'ACC':'acc', 'SUDAH TF':'tf', 'DITOLAK':'no' };

function doGet() {
  return out_({ ok: true, app: 'Approval TF', version: VERSION, info: 'Gunakan POST dengan PIN.' });
}

function doPost(e) {
  var req = {};
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (x) { return out_({ ok: false, error: 'Format permintaan salah' }); }
  var pin = PropertiesService.getScriptProperties().getProperty('PIN');
  if (!pin) return out_({ ok: false, error: 'PIN belum diatur di Script properties', code: 'no_pin' });
  if (String(req.pin || '') !== String(pin)) return out_({ ok: false, error: 'PIN salah', code: 'bad_pin' });
  try {
    switch (req.action) {
      case 'ping': var pp = PropertiesService.getScriptProperties(); return out_({ ok: true, version: VERSION, ai: !!(key_('GROQ') || key_('GEMINI')) });
      case 'load': return out_({ ok: true, data: loadAll_(), ts: Date.now() });
      case 'set': case 'update': case 'delete': return out_(write_(req));
      case 'ai': var r = ai_(req.prompt, req.images || []); return out_({ ok: true, text: r.text, meta: r.meta });
      case 'aiInfo': return out_({ ok: true, info: aiInfo_() });
      case 'sendReport': return out_(kirimLaporan_(req.month || bulanIni_()));
      default: return out_({ ok: false, error: 'Aksi tidak dikenal' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

/** API key: terima beberapa nama properti (GROQ_KEY / GROQ_API_KEY, GEMINI_KEY / GEMINI_API_KEY). */
function key_(name) { var p = PropertiesService.getScriptProperties(); return (p.getProperty(name + '_KEY') || p.getProperty(name + '_API_KEY') || '').trim(); }

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function sheet_(key) {
  var cfg = SHEETS[key], ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(cfg.name);
  if (!sh) {
    sh = ss.insertSheet(cfg.name);
    sh.getRange(1, 1, 1, cfg.head.length).setValues([cfg.head]).setFontWeight('bold').setBackground('#0d47a1').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(key) {
  var sh = sheet_(key), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SHEETS[key].head.length).getValues();
}

function loadAll_() {
  var req = {}, rek = {}, set = {};
  rows_('requests').forEach(function (r) {
    if (!r[0]) return;
    var d = {}; try { d = JSON.parse(r[11] || '{}'); } catch (x) {}
    var st = STATUS_KEY[String(r[6] || '').toUpperCase().trim()];
    if (st) d.status = st;               // status boleh diubah langsung di sheet
    req[r[0]] = d;
  });
  rows_('rekening').forEach(function (r) {
    if (!r[0] && !r[1]) return;
    var id = r[0] || slug_(r[1]);
    rek[id] = { nama: up_(r[1]), bank: up_(r[2]), nomor: String(r[3] || '').replace(/[^\d]/g, ''), an: up_(r[4]), kategori: String(r[5] || 'Supplier'), updatedAt: Number(r[6]) || 0 };
  });
  rows_('settings').forEach(function (r) { if (r[0]) { try { set[r[0]] = JSON.parse(r[1] || '{}'); } catch (x) {} } });
  return { requests: req, rekening: rek, settings: set };
}

/** Isi 1 baris sheet -> objek data (sama dengan loadAll_). */
function rowData_(key, r) {
  if (key === 'requests') {
    var d = {}; try { d = JSON.parse(r[11] || '{}'); } catch (x) {}
    var st = STATUS_KEY[String(r[6] || '').toUpperCase().trim()]; if (st) d.status = st;
    return d;
  }
  if (key === 'rekening') return { nama: up_(r[1]), bank: up_(r[2]), nomor: String(r[3] || '').replace(/[^\d]/g, ''), an: up_(r[4]), kategori: String(r[5] || 'Supplier'), updatedAt: Number(r[6]) || 0 };
  var o = {}; try { o = JSON.parse(r[1] || '{}'); } catch (x) {} return o;
}

function toRow_(key, id, d) {
  if (key === 'requests') {
    return [id, d.no || '', d.createdAt ? new Date(d.createdAt) : '', d.typeLabel || '', d.tag || '', Number(d.nominal) || 0,
      STATUS_LABEL[d.status] || d.status || '', d.pengaju || '', d.rek || '', d.wa || '', d.updatedAt || Date.now(), JSON.stringify(d)];
  }
  if (key === 'rekening') {
    return [id, d.nama || '', d.bank || '', d.nomor ? "'" + d.nomor : '', d.an || '', d.kategori || '', d.updatedAt || Date.now()];
  }
  return [id, JSON.stringify(d)];
}

function write_(req) {
  var key = req.col;
  if (!SHEETS[key]) return { ok: false, error: 'Koleksi tidak dikenal' };
  var id = String(req.id || '');
  if (!id) return { ok: false, error: 'ID kosong' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_(key), n = sh.getLastRow(), row = -1;
    if (n >= 2) {
      var ids = sh.getRange(2, 1, n - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) { row = i + 2; break; }
    }
    if (req.action === 'delete') {
      if (row > 0) sh.deleteRow(row);
      return { ok: true };
    }
    var data = req.data || {};
    if (req.action === 'update') {
      if (row < 0) return { ok: false, error: 'Data tidak ditemukan' };
      var cur = rowData_(key, sh.getRange(row, 1, 1, SHEETS[key].head.length).getValues()[0]);   // cukup baca 1 baris (lebih cepat)
      for (var k in data) cur[k] = data[k];
      data = cur;
    }
    var vals = toRow_(key, id, data);
    if (row > 0) sh.getRange(row, 1, 1, vals.length).setValues([vals]);
    else sh.appendRow(vals);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* ---------------- Baca foto: Groq (cepat) -> Gemini -> Claude (opsional) -> OCR Drive ---------------- */
var AI_TOTAL_MS_ = 38000;   // batas total mencoba Groq + Gemini
var AI_ONCE_S_ = 18;        // batas tunggu satu kali percobaan (bawaan Google: 360 detik!)

/** Sisa waktu untuk satu percobaan (detik). */
function sisa_(t0) { return Math.max(4, Math.min(AI_ONCE_S_, Math.ceil((AI_TOTAL_MS_ - (Date.now() - t0)) / 1000))); }

/** UrlFetchApp dengan batas waktu. Macet / gagal sambung -> code 0, bukan menunggu terus. */
function http_(url, opt, detik) {
  opt = opt || {}; opt.muteHttpExceptions = true; opt.timeoutSeconds = detik || AI_ONCE_S_;
  try { var r = UrlFetchApp.fetch(url, opt); return { code: r.getResponseCode(), text: r.getContentText(), wait: tunggu_(r) }; }
  catch (e) { return { code: 0, text: String(e && e.message || e) }; }
}
function tunggu_(r) { try { var h = r.getHeaders(); return Math.ceil(Number(h['retry-after'] || h['Retry-After'] || 0)) || 0; } catch (e) { return 0; } }

/** Pesan error singkat tanpa API key / ID akun. */
function alasan_(code, text) {
  var m = text; try { var j = JSON.parse(text); m = (j.error && j.error.message) || text; } catch (e) {}
  m = String(m || '').replace(/key=[^\s&"')]+/gi, 'key=***').replace(/\b(gsk_|AIza|org_)[\w-]+/g, '***').replace(/\s+/g, ' ').slice(0, 110);
  return (code || 'macet') + (m ? ': ' + m : '');
}
/** Istirahatkan model sementara + ingat alasannya (tampil di Cek Model AI & riwayat percobaan). */
function parkir_(cache, id, detik, r) { cache.put('tfbad:' + id, alasan_(r.code, r.text), Math.max(20, Math.min(21600, detik))); }
function habisHarian_(t) { return /per ?day|\bTPD\b|\bRPD\b|limit: 0\b/i.test(t); }

function ai_(prompt, images) {
  var p = PropertiesService.getScriptProperties(), cache = CacheService.getScriptCache();
  var t0 = Date.now(), stat = {}, skipped = 0, tried = [];
  function note(c) { stat[c] = (stat[c] || 0) + 1; }
  function ringkas() { var a = Object.keys(stat).map(function (k) { return k + '×' + stat[k]; }); if (skipped) a.push(skipped + ' model dilewati'); return a.join(', ') || 'tanpa API key'; }
  function done(text, provider, model) { return { text: text, meta: { provider: provider, model: model, ms: Date.now() - t0, tried: tried } }; }
  images = (images || []).filter(function (im) { return im && im.b64; }).slice(0, 5);
  var order = String(p.getProperty('AI_ORDER') || 'groq,gemini').toLowerCase().split(/[ ,>]+/);

  for (var o = 0; o < order.length; o++) {
    if (Date.now() - t0 > AI_TOTAL_MS_ - 4000) break;                     // jangan membuat pengguna menunggu terlalu lama
    if (order[o] === 'groq' && key_('GROQ')) {
      var g = groqRead_(key_('GROQ'), prompt, images, cache, note, tried, t0);
      if (g.skipped) skipped += g.skipped;
      if (g.text) return done(g.text, 'Groq', g.model);
    }
    if (order[o] === 'gemini' && key_('GEMINI')) {
      var m = geminiRead_(key_('GEMINI'), prompt, images, cache, note, tried, t0);
      if (m.skipped) skipped += m.skipped;
      if (m.text) return done(m.text, 'Gemini', m.model);
    }
  }
  var ckey = p.getProperty('CLAUDE_KEY');
  if (ckey) { try { var cm = p.getProperty('CLAUDE_MODEL') || 'claude-sonnet-5-5'; return done(claude_(ckey, prompt, images), 'Claude', cm); } catch (e) { note('claude gagal'); } }

  // Jaring terakhir, gratis & tanpa API key: OCR Google Drive. Teks mentah dikirim ke dashboard untuk diisi sebisanya.
  if (images.length) {
    var teks = '';
    try { teks = driveOcr_(images); } catch (e) { note('OCR Drive gagal: ' + String(e.message || e).slice(0, 80)); }
    if (teks) {
      var rapi = Date.now() - t0 < 58000 ? rapikanTeks_(prompt, teks, tried) : null;     // teks OCR dirapikan AI teks (kuotanya terpisah dari AI foto)
      if (rapi) return done(rapi.text, 'OCR Google Drive + Groq', rapi.model);
    }
    if (teks) return done(JSON.stringify({ _ocr: teks, _why: ringkas() }), 'OCR Google Drive', 'drive-ocr');
  }
  throw new Error('Semua layanan baca otomatis gagal (' + ringkas() + '), ' + Math.round((Date.now() - t0) / 1000) + ' detik. Coba lagi beberapa menit, atau isi form manual. Percobaan: ' + tried.join(' → '));
}

/** Teks OCR -> JSON rapi memakai model teks Groq. Gagal = null (dashboard merapikan sendiri). */
function rapikanTeks_(prompt, teks, tried) {
  var key = key_('GROQ'), ms = ['openai/gpt-oss-120b', 'openai/gpt-oss-20b']; if (!key) return null;
  for (var i = 0; i < ms.length; i++) {
    var s = Date.now(), r = http_('https://api.groq.com/openai/v1/chat/completions', { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + key },
      payload: JSON.stringify({ model: ms[i], temperature: 0.1, max_completion_tokens: 2000, reasoning_effort: 'low', response_format: { type: 'json_object' },
        messages: [{ role: 'user', content: String(prompt || '') + '\n\nGambar sudah diubah menjadi teks OCR (urutan baris bisa acak):\n' + teks.slice(0, 6000) }] }) }, 8);
    tried.push('groq-teks:' + ms[i] + ' ' + (r.code === 200 ? 200 : alasan_(r.code, r.text)) + ' ' + Math.round((Date.now() - s) / 100) / 10 + 's');
    if (r.code === 200) { try { var t = JSON.parse(r.text).choices[0].message.content; JSON.parse(t); return { text: t, model: ms[i] }; } catch (e) {} }
    if (r.code === 401 || r.code === 403) return null;
  }
  return null;
}

/* ---------- Groq (OpenAI-compatible) ---------- */
var GROQ_DEFAULT_ = ['qwen/qwen3.8-27b', 'qwen/qwen3.6-27b', 'meta-models/muse-spark-open', 'meta-llama/llama-4-scout-17b-16e-instruct', 'meta-llama/llama-4-maverick-17b-128e-instruct'];
function groqMaxImg_(m) { return /qwen/i.test(m) ? 3 : 5; }

/** Model vision Groq yang aktif untuk key ini (daftar dicek ulang tiap 1 hari). */
function groqModels_(key) {
  var p = PropertiesService.getScriptProperties(), list = GROQ_DEFAULT_.slice();
  var forced = p.getProperty('GROQ_MODEL');
  var cached = p.getProperty('GROQ_MODELS'), at = Number(p.getProperty('GROQ_MODEL_AT') || 0);
  if (cached && Date.now() - at < 864e5) list = JSON.parse(cached);
  else {
    try {
      var r = http_('https://api.groq.com/openai/v1/models', { headers: { Authorization: 'Bearer ' + key } }, 8);
      if (r.code === 200) {
        var ids = (JSON.parse(r.text).data || []).filter(function (m) { return m.active !== false; }).map(function (m) { return m.id; });
        var known = GROQ_DEFAULT_.filter(function (m) { return ids.indexOf(m) > -1; });
        var extra = ids.filter(function (m) { return known.indexOf(m) < 0 && /vision|vl\b|-vl-|llama-4|muse|qwen3\.\d+-\d+b/i.test(m); });
        list = known.concat(extra);
        if (list.length) { p.setProperty('GROQ_MODELS', JSON.stringify(list)); p.setProperty('GROQ_MODEL_AT', String(Date.now())); }
        else list = GROQ_DEFAULT_.slice();
      }
    } catch (e) {}
  }
  if (forced) list.unshift(forced);
  return list.filter(function (m, i) { return m && list.indexOf(m) === i; });
}

function groqRead_(key, prompt, images, cache, note, tried, t0) {
  var out = { text: '', model: '', skipped: 0 }, models = groqModels_(key);
  for (var i = 0; i < models.length; i++) {
    var m = models[i];
    if (Date.now() - t0 > 25000) break;
    var bad = cache.get('tfbad:groq:' + m); if (bad) { out.skipped++; tried.push('groq:' + m + ' dilewati (' + bad + ')'); continue; }
    if (images.length > groqMaxImg_(m)) { out.skipped++; tried.push('groq:' + m + ' dilewati (maks ' + groqMaxImg_(m) + ' foto)'); continue; }          // terlalu banyak foto untuk model ini
    var content = [{ type: 'text', text: String(prompt || '') }];
    images.forEach(function (im) { content.push({ type: 'image_url', image_url: { url: 'data:' + (im.mime || 'image/jpeg') + ';base64,' + im.b64 } }); });
    var body = { model: m, temperature: 0.1, max_completion_tokens: 2000, messages: [{ role: 'user', content: content }], response_format: { type: 'json_object' } };
    if (/qwen/i.test(m)) body.reasoning_effort = 'none';                     // tanpa "berpikir" panjang = jauh lebih cepat
    for (var t = 0; t < 3; t++) {
      var s = Date.now(), r = http_('https://api.groq.com/openai/v1/chat/completions', { method: 'post', contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + key }, payload: JSON.stringify(body) }, sisa_(t0));
      var code = r.code, txt = r.text;
      tried.push('groq:' + m + ' ' + (code === 200 ? 200 : alasan_(code, txt)) + ' ' + Math.round((Date.now() - s) / 100) / 10 + 's');
      if (code === 200) {
        var j = JSON.parse(txt), c = j.choices && j.choices[0], ans = c && c.message ? String(c.message.content || '') : '';
        ans = ans.replace(/<think>[\s\S]*?<\/think>/g, '').trim();
        if (ans) { out.text = ans; out.model = m; return out; }
        note('groq kosong'); break;
      }
      note(code ? 'groq ' + code : 'groq macet');
      if (!code) { parkir_(cache, 'groq:' + m, 120, r); break; }           // tidak menjawab -> langsung layanan berikutnya
      if (code === 400 && body.reasoning_effort && /reasoning/i.test(txt)) { delete body.reasoning_effort; continue; }
      if (code === 400 && body.response_format && /response_format|json/i.test(txt)) { delete body.response_format; continue; }
      if (code === 404 || (code === 400 && /decommission|does not exist|not support/i.test(txt))) { parkir_(cache, 'groq:' + m, 1800, r); PropertiesService.getScriptProperties().deleteProperty('GROQ_MODEL_AT'); break; }
      if (code === 401 || code === 403) { note('GROQ_KEY ditolak'); return out; }
      if (code === 429) { parkir_(cache, 'groq:' + m, r.wait || (habisHarian_(txt) ? 3600 : 60), r); break; }   // ikuti waktu tunggu dari Groq
      parkir_(cache, 'groq:' + m, code >= 500 ? 60 : 120, r);                   // lainnya: istirahat sebentar, langsung layanan berikutnya
      break;
    }
  }
  return out;
}

/* ---------- Gemini ---------- */
function geminiRead_(key, prompt, images, cache, note, tried, t0) {
  var p = PropertiesService.getScriptProperties(), out = { text: '', model: '', skipped: 0 }, models = [];
  try { models = modelList_(key); } catch (e) { note('daftar model gagal'); tried.push('gemini: ' + String(e.message || e).slice(0, 160)); }
  if (p.getProperty('GEMINI_MODEL')) models.unshift(p.getProperty('GEMINI_MODEL'));
  models = models.filter(function (m, i) { return m && models.indexOf(m) === i; });
  var parts = [{ text: String(prompt || '') }];
  images.forEach(function (im) { parts.push({ inline_data: { mime_type: im.mime || 'image/jpeg', data: im.b64 } }); });
  for (var i = 0; i < models.length; i++) {
    var m = models[i];
    if (Date.now() - t0 > AI_TOTAL_MS_ - 4000) break;
    var bad = cache.get('tfbad:' + m); if (bad) { out.skipped++; tried.push('gemini:' + m + ' dilewati (' + bad + ')'); continue; }
    var cfg = /gemma/i.test(m) ? { temperature: 0.1 } : { temperature: 0.1, responseMimeType: 'application/json' };
    var th = thinkingCfg_(m); if (th) cfg.thinkingConfig = th;                // matikan / kecilkan "berpikir" = jauh lebih cepat
    for (var t = 0; t < 3; t++) {
      var s = Date.now(), res = callGemini_(key, m, { contents: [{ role: 'user', parts: parts }], generationConfig: cfg }, sisa_(t0));
      tried.push('gemini:' + m + ' ' + (res.code === 200 ? 200 : alasan_(res.code, res.text)) + ' ' + Math.round((Date.now() - s) / 100) / 10 + 's');
      if (res.code === 200) {
        var j = JSON.parse(res.text), c = j.candidates && j.candidates[0];
        var txt = c && c.content && c.content.parts ? c.content.parts.filter(function (x) { return !x.thought; }).map(function (x) { return x.text || ''; }).join('') : '';
        if (txt) { out.text = txt; out.model = m; return out; }
        note('kosong'); break;
      }
      note(res.code || 'gemini macet');
      if (!res.code) { parkir_(cache, m, 120, res); break; }
      if (res.code === 400 && cfg.thinkingConfig && /thinking/i.test(res.text)) {                    // tingkat "minimal" ditolak -> pakai "low", bukan bawaan (lama)
        if (cfg.thinkingConfig.thinkingLevel === 'minimal') cfg.thinkingConfig = { thinkingLevel: 'low' }; else delete cfg.thinkingConfig; continue; }
      if (res.code === 400 && cfg.responseMimeType && /mime|json/i.test(res.text)) { delete cfg.responseMimeType; continue; }   // model tanpa mode JSON
      if (res.code === 404) { p.deleteProperty('GEMINI_MODEL_AT'); parkir_(cache, m, 1800, res); break; }                     // model sudah diganti Google
      if (/api key/i.test(res.text) && res.code < 429) { note('GEMINI_KEY ditolak'); return out; }
      if (res.code === 429) { parkir_(cache, m, habisHarian_(res.text) ? 3600 : 90, res); break; }                            // kuota habis -> model lain
      parkir_(cache, m, res.code >= 500 ? 60 : 300, res);                                                                    // server penuh -> langsung model lain
      break;
    }
  }
  return out;
}

/** Gemini 3.x: thinkingLevel paling rendah; Gemini 2.5 Flash: thinkingBudget 0. */
function thinkingCfg_(m) {
  if (/gemma/i.test(m)) return null;
  if (/gemini-([3-9]|\d\d)/i.test(m)) return { thinkingLevel: ver_(m) >= 308 && !/lite/i.test(m) ? 'low' : 'minimal' };   // 3.8 Flash ke atas tidak menerima "minimal"
  if (/gemini-2\.5-flash/i.test(m)) return { thinkingBudget: 0 };
  return null;
}

/** Info untuk Pengaturan: layanan & model yang akan dipakai. */
function aiInfo_() {
  var p = PropertiesService.getScriptProperties(), info = { order: String(p.getProperty('AI_ORDER') || 'groq,gemini'), groq: null, gemini: null, claude: !!p.getProperty('CLAUDE_KEY') };
  if (key_('GROQ')) { try { info.groq = groqModels_(key_('GROQ')); } catch (e) { info.groq = ['(gagal cek: ' + e.message + ')']; } }
  if (key_('GEMINI')) {
    try { var g = modelList_(key_('GEMINI')); if (p.getProperty('GEMINI_MODEL')) g.unshift(p.getProperty('GEMINI_MODEL')); info.gemini = g; }
    catch (e) { info.gemini = ['(' + e.message + ')']; }
  }
  var c = CacheService.getScriptCache(); info.istirahat = [];
  (info.groq || []).forEach(function (m) { var b = c.get('tfbad:groq:' + m); if (b) info.istirahat.push(m + ' — ' + b); });
  (info.gemini || []).forEach(function (m) { var b = c.get('tfbad:' + m); if (b) info.istirahat.push(m + ' — ' + b); });
  return info;
}

/** OCR gratis lewat Google Drive: gambar diubah jadi Google Doc sementara, teksnya diambil, lalu dihapus. */
function driveOcr_(images) {
  if (typeof Drive === 'undefined') throw new Error('layanan Drive API belum aktif (Editor > Layanan > + > Drive API)');
  var out = [];
  images.forEach(function (im, i) {
    var blob = Utilities.newBlob(Utilities.base64Decode(im.b64), im.mime || 'image/jpeg', 'tf-ocr-' + i);
    var f = Drive.Files.create({ name: 'tf-ocr-sementara', mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'id', fields: 'id' });
    try {
      var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + f.id + '/export?mimeType=text/plain',
        { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true, timeoutSeconds: 15 });
      if (r.getResponseCode() === 200) out.push(r.getContentText().replace(/^﻿/, '').trim());
    } finally { try { Drive.Files.remove(f.id); } catch (e) {} }
  });
  return out.join('\n\n').trim();
}

/** Cadangan opsional: Claude API (berbayar). Aktif hanya jika properti CLAUDE_KEY diisi. */
function claude_(ckey, prompt, images) {
  var content = [];
  (images || []).slice(0, 4).forEach(function (im) { if (im && im.b64) content.push({ type: 'image', source: { type: 'base64', media_type: im.mime || 'image/jpeg', data: im.b64 } }); });
  content.push({ type: 'text', text: String(prompt || '') });
  var model = PropertiesService.getScriptProperties().getProperty('CLAUDE_MODEL') || 'claude-sonnet-5-5';
  var r = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', { method: 'post', timeoutSeconds: 20, contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': ckey, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: model, max_tokens: 2000, temperature: 0.1, messages: [{ role: 'user', content: content }] }) });
  if (r.getResponseCode() !== 200) throw new Error('Claude gagal (' + r.getResponseCode() + ')');
  var j = JSON.parse(r.getContentText());
  return (j.content || []).map(function (x) { return x.text || ''; }).join('');
}

function callGemini_(key, model, body, detik) {
  return http_('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + encodeURIComponent(key),
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(body) }, detik);
}

/** Urutan model (disimpan 7 hari): Flash terbaru, Flash-Lite (kuota gratis lebih besar), lalu Gemma (kuota terpisah, key yang sama). */
function modelList_(key) {
  var p = PropertiesService.getScriptProperties(), cached = p.getProperty('GEMINI_MODELS2'), at = Number(p.getProperty('GEMINI_MODEL_AT') || 0);
  if (cached && Date.now() - at < 7 * 864e5) return JSON.parse(cached);
  var r = http_('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200&key=' + encodeURIComponent(key), {}, 8);
  if (r.code !== 200) {
    var msg = ''; try { msg = (JSON.parse(r.text).error || {}).message || ''; } catch (x) {}
    var bad = /api key|API_KEY|expired|invalid/i.test(msg) || r.code === 400 || r.code === 403;
    throw new Error(bad ? 'GEMINI_KEY tidak valid / sudah dihapus (' + r.code + ': ' + msg.slice(0, 90) + '). Buat key baru di aistudio.google.com/apikey dengan akun yang sekarang, lalu ganti nilai GEMINI_KEY.'
                        : 'Gagal membaca daftar model Gemini (' + r.code + ': ' + msg.slice(0, 90) + ')');
  }
  var all = (JSON.parse(r.text).models || []).filter(function (m) { return (m.supportedGenerationMethods || []).indexOf('generateContent') > -1; })
    .map(function (m) { return m.name.replace('models/', ''); });
  var flash = all.filter(function (n) { return /flash/i.test(n) && !/tts|image|audio|live|preview|exp|embed|thinking|latest|\d{3}$/i.test(n); });
  var byVer = function (a, b) { return ver_(b) - ver_(a); };
  var full = flash.filter(function (n) { return !/lite/i.test(n); }).sort(byVer).slice(0, 2);
  var lite = flash.filter(function (n) { return /lite/i.test(n); }).sort(byVer).slice(0, 2);
  var size = function (n) { var m = n.match(/(\d+)b\b/i); return m ? Number(m[1]) : 0; };
  var gemma = all.filter(function (n) { return /^gemma/i.test(n) && size(n) >= 4; }).sort(function (a, b) { return ver_(b) - ver_(a) || size(b) - size(a); }).slice(0, 2);
  var list = full.concat(lite, gemma);
  if (!list.length) throw new Error('Tidak ada model Gemini yang tersedia untuk API key ini');
  p.setProperty('GEMINI_MODELS2', JSON.stringify(list)); p.setProperty('GEMINI_MODEL_AT', String(Date.now()));
  return list;
}

/** Jalankan dari editor untuk melihat kondisi tiap layanan baca foto (lihat Log eksekusi). */
function tesBacaFoto() {
  var p = PropertiesService.getScriptProperties(), key = key_('GEMINI'), gk = key_('GROQ');
  if (gk) {
    p.deleteProperty('GROQ_MODEL_AT');
    groqModels_(gk).forEach(function (m) {
      var s = Date.now(), r = http_('https://api.groq.com/openai/v1/chat/completions', { method: 'post', contentType: 'application/json',
        headers: { Authorization: 'Bearer ' + gk }, payload: JSON.stringify({ model: m, max_completion_tokens: 20, messages: [{ role: 'user', content: 'Balas satu kata: OK' }] }) });
      Logger.log('GROQ ' + m + ' -> ' + r.code + ' (' + ((Date.now() - s) / 1000).toFixed(1) + ' detik)' + (r.code === 200 ? '' : ' ' + r.text.replace(/\s+/g, ' ').slice(0, 160)));
      CacheService.getScriptCache().remove('tfbad:groq:' + m);
    });
  } else Logger.log('GROQ_KEY belum diatur');
  if (key) {
    p.deleteProperty('GEMINI_MODEL_AT');
    modelList_(key).forEach(function (m) {
      var s = Date.now(), th = thinkingCfg_(m), r = callGemini_(key, m, { contents: [{ role: 'user', parts: [{ text: 'Balas satu kata: OK' }] }], generationConfig: th ? { thinkingConfig: th } : {} });
      var ket = r.code === 200 ? 'OK' : r.code === 429 ? 'kuota habis / terlalu sering' : r.code === 503 ? 'server Google penuh' : r.code === 0 ? 'macet, tidak menjawab' : 'gagal';
      Logger.log('GEMINI ' + m + ' -> ' + r.code + ' (' + ket + ', ' + ((Date.now() - s) / 1000).toFixed(1) + ' detik)' + (r.code === 200 ? '' : ' ' + r.text.replace(/\s+/g, ' ').slice(0, 160)));
      CacheService.getScriptCache().remove('tfbad:' + m);
    });
  } else Logger.log('GEMINI_KEY belum diatur');
  try { Logger.log('OCR Drive -> OK, terbaca: "' + driveOcr_([{ mime: 'image/png', b64: TES_PNG_ }]).replace(/\s+/g, ' ') + '"'); }
  catch (e) { Logger.log('OCR Drive -> GAGAL: ' + e.message); }
}
var TES_PNG_ = 'iVBORw0KGgoAAAANSUhEUgAAAWgAAABaAQAAAAC9W/FqAAACZklEQVR42u2WMW7XMBjFf84/aiJRkYxsyQEYOjIgJUfgCD1GByQ8MDD2CH9uEvUE5QZGYoDNSBVyJdePwW6TP+rCCMq3OX56ft/z+6wY8RdVsaN39I7e0f8v+sEswI8eHjYUMvC5X5cRuIIPnkaSNZJjcAySbht5hgSSbxJMK40HkJXliIdvoIvILR6webcoCYADSLBgwZHAUAN3wHKiu338cge3AkYEIj6d7P7o0gqgcSQSgMVQY0JisK6wVxxkdNXJGjz4tg/xYK6ZAL2OnJ2Bu3xkrAHRPunpW6h59wUrzO0L3ggDYBuaQAV5WeSNdQwt/cgMVEV3j+o/PHmmUp2pPOX06kmJLLDMVfLr1UUQwJh6uD/fKvm0YS0m5PM5Zit/FW4Ae29X9LjKrPhqlzACspk7/DTAcUMuayFFSMABZoBlvcuZ7xv0jSlKYo17wEcAtyoZOdFdlS5Dy4h1H2FaNl2+2qSCkXOgqsH3wGLALGPpMgBNjsdj3eVEchwZrLsB6H3mbjuVgK83U5TYGS6fmcuXwAxVD7i3yl0KC71/qO8t7cbvXEsCD+OBnJN0yEHJ+Sh+sw1XALAWUk2sn6bwJCdWFYwu1u22hdA+cqeCzqTXJMAHiBwd8wJEfE/Ce0DW90gy8p1UhYPkm6WLvO/ctExSarRg4mQHxSZ2dkASCvABDpKHIUHnJjdI0C0QYFJsYnlPDHnkaziH0ZyOhKlPXzaRnW6hgjm/J73fODsXe1cHFy7AWGO55GJcLVXEWOCAIXcZYIpGknwnRSM3haboNpoHKTZyncz+r7mjd/SO3tH/JPo3PDcdIlvv+T8AAAAASUVORK5CYII=';

function ver_(n) { var m = n.match(/(\d+)(?:\.(\d+))?/); return m ? Number(m[1]) * 100 + Number(m[2] || 0) : 0; }

function up_(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toUpperCase(); }
function slug_(s) { return up_(s).replace(/[^A-Z0-9 ]/g, '').replace(/ /g, '-').toLowerCase() || 'x'; }

/* ================= LAPORAN BULANAN OTOMATIS ================= */
var BLN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
var LOGNM = { buat:'Dibuat', wait:'Menunggu ACC', acc:'ACC', tf:'TF', no:'Ditolak' };
function bulanIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM'); }
function bulanLalu_() { var d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1); return Utilities.formatDate(d, TZ, 'yyyy-MM'); }
function label_(k) { var p = k.split('-'); return BLN[Number(p[1]) - 1] + ' ' + p[0]; }
function rp_(n) { return 'Rp ' + String(Math.round(n || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function tagOf_(d) { if (d.tag) return up_(d.tag); var f = d.fields || {}; return up_(f.suplier || f.rekanan || f.platform || f.karyawan || ''); }
function names_(s) { var o = []; String(s || '').toUpperCase().split(/\s*(?:,|&|\/|\bDAN\b)\s*/).forEach(function (n) { n = up_(n).replace(/^(T|M|MKT|TEK|K)\s*[.:]\s*/, ''); if (n && o.indexOf(n) < 0) o.push(n); }); return o.join(', '); }

function dataBulan_(k) {
  var all = loadAll_(), list = [];
  Object.keys(all.requests).forEach(function (id) {
    var d = all.requests[id]; if (!d || !d.createdAt) return;
    if (Utilities.formatDate(new Date(d.createdAt), TZ, 'yyyy-MM') !== k) return;
    list.push(d);
  });
  list.sort(function (a, b) { return a.createdAt - b.createdAt; });
  var act = list.filter(function (d) { return d.status !== 'no'; });
  var sum = function (a) { return a.reduce(function (s, d) { return s + (Number(d.nominal) || 0); }, 0); };
  function grp(fn) { var m = {}; act.forEach(function (d) { var g = fn(d) || '(tanpa nama)'; if (!m[g]) m[g] = { nama: g, n: 0, tot: 0, tf: 0, blm: 0 };
      var v = Number(d.nominal) || 0; m[g].n++; m[g].tot += v; if (d.status === 'tf') m[g].tf += v; else m[g].blm += v; });
    return Object.keys(m).map(function (g) { return m[g]; }).sort(function (a, b) { return b.tot - a.tot; }); }
  var set = (all.settings.pic2) || {};
  return { key: k, label: label_(k), list: list, set: set,
    kpi: { n: list.length, total: sum(act), tf: sum(act.filter(function (d) { return d.status === 'tf'; })),
      blm: sum(act.filter(function (d) { return d.status !== 'tf'; })), tolak: sum(list.filter(function (d) { return d.status === 'no'; })) },
    bySup: grp(tagOf_), byJenis: grp(function (d) { return String(d.typeLabel || '').replace('Request TF ', ''); }) };
}

function buatFileLaporan_(D) {
  var ss = SpreadsheetApp.create('Laporan TF ' + D.label), id = ss.getId();
  ss.setSpreadsheetTimeZone(TZ);
  var HB = '#1565c0', HD = '#0d47a1', ZB = '#f5f9ff', RP = '"Rp"#,##0;-"Rp"#,##0;"-"';
  var STL = { wait: 'Menunggu ACC', acc: 'ACC Manager', tf: 'Sudah TF', no: 'Ditolak' }, STC = { wait: '#a16207', acc: '#15803d', tf: '#1e6fd9', no: '#dc2626' };
  /* RINGKASAN */
  var s = ss.getSheets()[0]; s.setName('RINGKASAN'); s.setHiddenGridlines(true);
  [4, 300, 70, 130, 130, 130, 70].forEach(function (w, i) { s.setColumnWidth(i + 1, w); });
  s.getRange('B1').setValue('LAPORAN BULANAN REQUEST TF').setFontSize(16).setFontWeight('bold').setFontColor(HD);
  s.getRange('B2').setValue('Internasional Komputer Karanganyar').setFontWeight('bold');
  s.getRange('B3').setValue('Periode ' + D.label + '  ·  Dikirim otomatis ' + Utilities.formatDate(new Date(), TZ, 'd MMM yyyy, HH:mm')).setFontColor('#5b6c86').setFontSize(9);
  var r = 5;
  function sec(t) { s.getRange(r, 2, 1, 6).merge().setValue(t).setFontWeight('bold').setFontColor(HD).setBorder(null, null, true, null, null, null, HB, SpreadsheetApp.BorderStyle.SOLID_MEDIUM); r++; }
  sec('RINGKASAN ' + D.label.toUpperCase());
  [['Jumlah request (semua status)', D.kpi.n, '0', HD], ['Total pengajuan (tanpa ditolak)', D.kpi.total, RP, HD], ['Sudah ditransfer', D.kpi.tf, RP, '#1e6fd9'],
   ['Belum ditransfer (Menunggu ACC + ACC Manager)', D.kpi.blm, RP, '#a16207'], ['Ditolak', D.kpi.tolak, RP, '#dc2626']].forEach(function (k, i) {
    s.getRange(r, 2, 1, 3).merge().setValue(k[0]);
    s.getRange(r, 5, 1, 2).merge().setValue(k[1]).setNumberFormat(k[2]).setFontWeight('bold').setFontColor(k[3]).setHorizontalAlignment('right');
    s.getRange(r, 2, 1, 5).setBackground(i % 2 ? ZB : '#ffffff').setBorder(true, true, true, true, true, true, '#c9d8ee', SpreadsheetApp.BorderStyle.SOLID); r++; });
  r++;
  function tabel(t, items) {
    sec(t);
    s.getRange(r, 2, 1, 6).setValues([['Nama', 'Req', 'Total', 'Sudah TF', 'Belum TF', 'Porsi']]).setBackground(HB).setFontColor('#ffffff').setFontWeight('bold'); r++;
    if (!items.length) { s.getRange(r, 2).setValue('Belum ada data').setFontStyle('italic'); r += 2; return; }
    var rows = items.map(function (x) { return [x.nama, x.n, x.tot, x.tf, x.blm, D.kpi.total ? x.tot / D.kpi.total : 0]; });
    var tot = items.reduce(function (a, x) { return [a[0] + x.n, a[1] + x.tot, a[2] + x.tf, a[3] + x.blm]; }, [0, 0, 0, 0]);
    rows.push(['TOTAL', tot[0], tot[1], tot[2], tot[3], 1]);
    var rg = s.getRange(r, 2, rows.length, 6); rg.setValues(rows).setBorder(true, true, true, true, true, true, '#c9d8ee', SpreadsheetApp.BorderStyle.SOLID);
    s.getRange(r, 4, rows.length, 3).setNumberFormat(RP); s.getRange(r, 7, rows.length, 1).setNumberFormat('0.0%'); s.getRange(r, 3, rows.length, 1).setHorizontalAlignment('center');
    s.getRange(r, 5, rows.length - 1, 1).setFontColor('#1e6fd9'); s.getRange(r, 6, rows.length - 1, 1).setFontColor('#a16207');
    s.getRange(r + rows.length - 1, 2, 1, 6).setBackground(HD).setFontColor('#ffffff').setFontWeight('bold');
    r += rows.length + 1;
  }
  tabel('REKAP PER SUPPLIER / REKANAN / PLATFORM', D.bySup);
  tabel('REKAP PER JENIS REQUEST', D.byJenis);
  sec('PENGESAHAN');
  var nm = function (x) { return String(x || '').replace(/^@/, '').replace(/\s*\(.*\)$/, '').trim().toUpperCase(); };
  s.getRange(r, 2, 1, 5).setValues([['Dibuat oleh', '', 'Diperiksa oleh', '', 'Disetujui oleh']]).setFontColor('#5b6c86').setHorizontalAlignment('center');
  s.getRange(r + 4, 2, 1, 5).setValues([[nm(D.set.req || 'Nisa'), '', [nm(D.set.tf1 || 'Fachri'), nm(D.set.tf2)].filter(String).join(' / '), '', nm(D.set.acc || 'Azzam Muhammad')]])
    .setFontWeight('bold').setFontLine('underline').setHorizontalAlignment('center');
  /* DETAIL */
  var w = ss.insertSheet('DETAIL');
  var head = ['No', 'Tanggal', 'No Request', 'Jenis', 'Supplier / Rekanan', 'Nama Barang', 'Keterangan', 'No Nota', 'Karyawan Order', 'Diajukan', 'Status', 'Nominal', 'Jejak Status'];
  [36, 110, 120, 120, 170, 170, 260, 150, 130, 80, 95, 110, 260].forEach(function (x, i) { w.setColumnWidth(i + 1, x); });
  w.getRange(1, 1).setValue('DETAIL REQUEST TF — ' + D.label.toUpperCase()).setFontSize(14).setFontWeight('bold').setFontColor(HD);
  w.getRange(3, 1, 1, head.length).setValues([head]).setBackground(HB).setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  w.setFrozenRows(3);
  var body = D.list.map(function (d, i) {
    var f = d.fields || {};
    return [i + 1, Utilities.formatDate(new Date(d.createdAt), TZ, 'dd/MM/yyyy HH:mm'), d.no || '', String(d.typeLabel || '').replace('Request TF ', ''), tagOf_(d),
      up_(f.barang), String(f.ket || '').replace(/[*_]/g, '').replace(/\s*\n\s*/g, ' | '), up_(f.nota), names_(f.order || f.karyawan), up_(d.pengaju),
      STL[d.status] || d.status || '', Number(d.nominal) || 0,
      (d.log || []).map(function (e) { return (LOGNM[e.a] || e.a) + (e.by ? ' ' + e.by : '') + ' ' + Utilities.formatDate(new Date(e.at), TZ, 'dd/MM HH:mm'); }).join(' → ')];
  });
  if (body.length) {
    var br = w.getRange(4, 1, body.length, head.length);
    br.setValues(body).setVerticalAlignment('top').setWrap(true).setBorder(true, true, true, true, true, true, '#c9d8ee', SpreadsheetApp.BorderStyle.SOLID);
    w.getRange(4, 12, body.length, 1).setNumberFormat(RP);
    body.forEach(function (b, i) { var d = D.list[i]; w.getRange(4 + i, 11).setFontColor(STC[d.status] || '#a16207').setFontWeight('bold'); if (i % 2) w.getRange(4 + i, 1, 1, head.length).setBackground(ZB); });
    w.getRange(4 + body.length, 11, 1, 2).setValues([['TOTAL', D.kpi.total]]).setBackground(HD).setFontColor('#ffffff').setFontWeight('bold');
    w.getRange(4 + body.length, 12).setNumberFormat(RP);
  } else w.getRange(4, 1).setValue('Belum ada request bulan ini.');
  SpreadsheetApp.flush();
  return ss;
}

function export_(id, q) {
  var url = 'https://docs.google.com/spreadsheets/d/' + id + '/export?' + q;
  var r = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Gagal ekspor laporan (' + r.getResponseCode() + ')');
  return r.getBlob();
}

function penerima_(D) {
  var e = String(D.set.emails || DEF_EMAIL).split(/[,;\s]+/).map(function (x) { return x.trim(); }).filter(function (x) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x); });
  return e.length ? e : [DEF_EMAIL];
}

function kirimLaporan_(k) {
  var D = dataBulan_(k), ss = buatFileLaporan_(D), id = ss.getId(), nama = 'Laporan TF ' + D.label;
  try {
    var pdf = export_(id, 'format=pdf&size=A4&portrait=false&fitw=true&gridlines=false&printtitle=false&sheetnames=false&pagenum=CENTER&top_margin=0.4&bottom_margin=0.4&left_margin=0.4&right_margin=0.4').setName(nama + '.pdf');
    var xls = export_(id, 'format=xlsx').setName(nama + '.xlsx');
    var top = D.bySup.slice(0, 5).map(function (x) { return '<tr><td style="padding:4px 10px 4px 0">' + x.nama + '</td><td style="padding:4px 10px;text-align:right">' + x.n + 'x</td><td style="padding:4px 0;text-align:right;font-weight:bold">' + rp_(x.tot) + '</td></tr>'; }).join('');
    var html = '<div style="font-family:Segoe UI,Arial,sans-serif;color:#13223a;max-width:560px">' +
      '<div style="background:#0d47a1;color:#fff;padding:16px 18px;border-radius:12px 12px 0 0"><b style="font-size:17px">Laporan Bulanan Request TF</b><br><span style="opacity:.85">Internasional Komputer Karanganyar · ' + D.label + '</span></div>' +
      '<div style="border:1px solid #dbe6f5;border-top:0;padding:16px 18px;border-radius:0 0 12px 12px">' +
      '<table style="width:100%;font-size:14px;border-collapse:collapse">' +
      '<tr><td>Jumlah request</td><td style="text-align:right;font-weight:bold">' + D.kpi.n + '</td></tr>' +
      '<tr><td>Total pengajuan</td><td style="text-align:right;font-weight:bold">' + rp_(D.kpi.total) + '</td></tr>' +
      '<tr><td>Sudah ditransfer</td><td style="text-align:right;font-weight:bold;color:#1e6fd9">' + rp_(D.kpi.tf) + '</td></tr>' +
      '<tr><td>Belum ditransfer</td><td style="text-align:right;font-weight:bold;color:#a16207">' + rp_(D.kpi.blm) + '</td></tr>' +
      '<tr><td>Ditolak</td><td style="text-align:right;font-weight:bold;color:#dc2626">' + rp_(D.kpi.tolak) + '</td></tr></table>' +
      (top ? '<p style="margin:16px 0 6px;font-weight:bold;color:#0d47a1">Top supplier / rekanan</p><table style="font-size:13.5px;border-collapse:collapse">' + top + '</table>' : '') +
      '<p style="font-size:12px;color:#5b6c86;margin-top:16px">Lampiran: PDF &amp; Excel lengkap. Email ini dikirim otomatis oleh Dashboard Form Approval TF · SG.</p></div></div>';
    var to = penerima_(D);
    MailApp.sendEmail({ to: to.join(','), subject: 'Laporan TF ' + D.label + ' — Internasional Komputer Karanganyar', htmlBody: html, attachments: [pdf, xls], name: 'Dashboard Form Approval TF' });
    return { ok: true, label: D.label, to: to.join(', '), n: D.kpi.n };
  } finally {
    DriveApp.getFileById(id).setTrashed(true);
  }
}

/** Dipanggil pemicu tiap tanggal 1: kirim laporan bulan sebelumnya. */
function kirimLaporanOtomatis() { kirimLaporan_(bulanLalu_()); }

/** Jalankan SEKALI dari editor untuk memasang jadwal tanggal 1 pukul 07.00. */
function pasangJadwalLaporan() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'kirimLaporanOtomatis') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('kirimLaporanOtomatis').timeBased().onMonthDay(1).atHour(7).inTimezone(TZ).create();
  Logger.log('Jadwal laporan terpasang: tiap tanggal 1 sekitar pukul 07.00 WIB');
}

/** Uji kirim laporan bulan ini ke penerima di Pengaturan. */
function tesKirimLaporan() { Logger.log(JSON.stringify(kirimLaporan_(bulanIni_()))); }

/** Jalankan sekali dari editor untuk mengecek setelan (lihat Log eksekusi). */
function tesSetelan() {
  ['requests', 'rekening', 'settings'].forEach(sheet_);
  var p = PropertiesService.getScriptProperties();
  Logger.log('PIN: ' + (p.getProperty('PIN') ? 'sudah diatur' : 'BELUM diatur'));
  Logger.log('GROQ_KEY / GROQ_API_KEY: ' + (key_('GROQ') ? 'sudah diatur' : 'BELUM diatur'));
  if (key_('GROQ')) { p.deleteProperty('GROQ_MODEL_AT'); try { Logger.log('Model Groq: ' + groqModels_(key_('GROQ')).join(' → ')); } catch (e) { Logger.log('⚠ Groq: ' + e.message); } }
  Logger.log('GEMINI_KEY: ' + (key_('GEMINI') ? 'sudah diatur' : 'BELUM diatur'));
  if (key_('GEMINI')) { p.deleteProperty('GEMINI_MODEL_AT'); p.deleteProperty('GEMINI_MODELS2');
    try { Logger.log('Urutan model Gemini: ' + modelList_(key_('GEMINI')).join(' → ')); } catch (e) { Logger.log('⚠ ' + e.message + ' (baca foto tetap jalan lewat Groq)'); } }
  Logger.log('Untuk cek kondisi baca foto, jalankan fungsi tesBacaFoto');
  Logger.log('Data: ' + JSON.stringify(Object.keys(loadAll_().requests).length) + ' request');
}
