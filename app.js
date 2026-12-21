const { createClient } = supabase;
const db = createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

let contactsPage = 0;
const PAGE_SIZE = 100;
let lastExportRows = [];
let lastExportPrefix = 'Lead';
let selectedContacts = new Set();

// ===== AUTH =====
async function init() {
  const { data } = await db.auth.getSession();
  if (data.session) showApp();
  else document.getElementById('login-screen').style.display = 'flex';
}

async function handleLogin() {
  const email = document.getElementById('login-email').value.trim();
  const password = document.getElementById('login-password').value;
  const errEl = document.getElementById('login-error');
  errEl.style.display = 'none';
  const { error } = await db.auth.signInWithPassword({ email, password });
  if (error) { errEl.textContent = error.message; errEl.style.display = 'block'; return; }
  showApp();
}

async function handleLogout() {
  await db.auth.signOut();
  location.reload();
}

function showApp() {
  document.getElementById('login-screen').style.display = 'none';
  document.getElementById('app-screen').style.display = 'block';
  refreshDashboard();
}

// ===== NAV =====
function showScreen(name) {
  document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
  document.getElementById('screen-' + name).classList.add('active');
  document.querySelectorAll('.nav button').forEach(b => b.classList.toggle('active', b.dataset.screen === name));
  if (name === 'contacts') loadContacts();
  if (name === 'groups') loadGroups();
  if (name === 'batches') loadBatches();
  if (name === 'history') loadExportHistory(true);
  if (name === 'export') { loadGroupsForExport(); previewExportCount(); }
}

function toast(msg, isError = false) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.className = 'toast show' + (isError ? ' error' : '');
  setTimeout(() => el.classList.remove('show'), 2500);
}

// ===== DASHBOARD =====
async function refreshDashboard() {
  const { count: total } = await db.from('contacts').select('id', { count: 'exact', head: true });
  const { count: newC } = await db.from('contacts').select('id', { count: 'exact', head: true }).eq('export_count', 0).is('marketing_allocated_at', null).is('last_exported', null);
  const { count: usedC } = await db.from('contacts').select('id', { count: 'exact', head: true }).or('export_count.gt.0,marketing_allocated_at.not.is.null,last_exported.not.is.null');
  const { count: groupsC } = await db.from('groups').select('id', { count: 'exact', head: true }).eq('status', 'active');
  document.getElementById('stat-total').textContent = total ?? 0;
  document.getElementById('stat-new').textContent = newC ?? 0;
  document.getElementById('stat-used').textContent = usedC ?? 0;
  document.getElementById('stat-groups').textContent = groupsC ?? 0;
}

// ===== HELPERS =====
function sanitizeFilter(s) {
  return (s || '').replace(/[,()%]/g, '').trim();
}

// ===== CSV PARSER =====
function parseCSV(text) {
  if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
  text = text.replace(/^Ã¯Â»Â¿/, '');
  const lines = text.split(/\r?\n/).filter(l => l.trim());
  const rows = [];
  for (const line of lines) {
    const cells = [];
    let cur = '', inQ = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQ && line[i+1] === '"') { cur += '"'; i++; }
        else inQ = !inQ;
      } else if (ch === ',' && !inQ) { cells.push(cur); cur = ''; }
      else cur += ch;
    }
    cells.push(cur);
    rows.push(cells);
  }
  return rows;
}

// ===== XLSX PARSER =====
async function parseXLSX(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  let rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' });
  rows = rows.map(r => (r || []).map(c => (c == null ? '' : String(c))));
  return rows;
}

function findNumberColumn(header) {
  const lower = header.map(h => String(h).toLowerCase().trim().replace(/^"|"$/g, ''));
  for (let i = 0; i < lower.length; i++) {
    if (lower[i].includes('number') || lower[i].includes('phone')) return i;
  }
  return header.length - 1;
}

// ===== IMPORT =====
async function handleImport() {
  const fileInput = document.getElementById('csv-file');
  const batchInput = document.getElementById('batch-name');
  const btn = document.getElementById('import-btn');
  if (!fileInput.files.length) { toast('Select a file first', true); return; }
  btn.disabled = true; btn.textContent = 'Reading file...';
  try {
    const file = fileInput.files[0];
    let rows;
    if (file.name.toLowerCase().endsWith('.xlsx') || file.name.toLowerCase().endsWith('.xls')) {
      rows = await parseXLSX(file);
    } else {
      const text = await file.text();
      rows = parseCSV(text);
    }
    if (!rows || rows.length < 2) { toast('File empty or no data rows', true); return; }

    const numCol = findNumberColumn(rows[0]);
    if (numCol < 0) { toast('No number/phone column found', true); return; }

    const stats = { total: 0, valid: 0, wrongCountry: 0, invalidFormat: 0, duplicate: 0 };
    const toInsert = [];
    const seenInFile = new Set();

    btn.textContent = 'Validating...';
    for (let i = 1; i < rows.length; i++) {
      const raw = (rows[i][numCol] || '').toString().trim();
      if (!raw) continue;
      stats.total++;
      let parsed;
      try { parsed = libphonenumber.parsePhoneNumber(raw); } catch (e) { stats.invalidFormat++; continue; }
      if (!parsed) { stats.invalidFormat++; continue; }
      if (parsed.countryCallingCode !== '256') { stats.wrongCountry++; continue; }
      if (!parsed.isValid()) { stats.invalidFormat++; continue; }
      const normalized = parsed.number;
      if (seenInFile.has(normalized)) { stats.duplicate++; continue; }
      seenInFile.add(normalized);
      stats.valid++;
      toInsert.push(normalized);
      if (i % 500 === 0) {
        btn.textContent = `Validating ${i}/${rows.length}...`;
        await new Promise(r => setTimeout(r, 0));
      }
    }

    const batchName = (batchInput.value.trim() || `batch_${Date.now()}`).replace(/\s+/g, '_');
    let imported = 0;
    const totalChunks = Math.ceil(toInsert.length / 500);
    for (let i = 0; i < toInsert.length; i += 500) {
      const chunk = toInsert.slice(i, i + 500).map(n => ({ number: n, batch: batchName }));
      const chunkNum = Math.floor(i / 500) + 1;
      btn.textContent = `Inserting ${chunkNum}/${totalChunks}...`;
      const { data, error } = await db
        .from('contacts')
        .upsert(chunk, { onConflict: 'number', ignoreDuplicates: true })
        .select('id');
      if (error) {
        console.error('Chunk failed:', chunkNum, error);
        toast(`Chunk ${chunkNum} failed: ${error.message}`, true);
      } else {
        imported += (data || []).length;
      }
      await new Promise(r => setTimeout(r, 50));
    }

    stats.duplicate += Math.max(0, stats.valid - imported);

    document.getElementById('sum-total').textContent = stats.total;
    document.getElementById('sum-valid').textContent = stats.valid;
    document.getElementById('sum-wrong').textContent = stats.wrongCountry;
    document.getElementById('sum-invalid').textContent = stats.invalidFormat;
    document.getElementById('sum-dup').textContent = stats.duplicate;
    document.getElementById('sum-imported').textContent = imported;
    document.getElementById('import-summary').style.display = 'block';
    toast(`Imported ${imported} contacts`);
    fileInput.value = ''; batchInput.value = '';
    refreshDashboard();
  } catch (e) {
    toast('Error: ' + e.message, true);
    console.error(e);
  } finally {
    btn.disabled = false; btn.textContent = 'Import';
  }
}

// ===== CONTACTS =====
async function loadContacts(reset = true) {
  if (reset) { contactsPage = 0; document.getElementById('contacts-list').innerHTML = ''; }
  const search = document.getElementById('contact-search').value.trim();
  const status = document.getElementById('contact-status-filter').value;
  const used = document.getElementById('contact-used-filter').value;
  let q = db.from('contacts').select('*').order('created_at', { ascending: false });
  if (search) q = q.or(`number.ilike.%${search}%,tags.ilike.%${search}%,batch.ilike.%${search}%`);
  if (status) q = q.eq('status', status);
  if (used === 'new') q = q.eq('export_count', 0).is('marketing_allocated_at', null).is('last_exported', null);
  if (used === 'used') q = q.or('export_count.gt.0,marketing_allocated_at.not.is.null,last_exported.not.is.null');
  const from = contactsPage * PAGE_SIZE;
  const to = from + PAGE_SIZE - 1;
  const { data, error } = await q.range(from, to);
  if (error) { toast(error.message, true); return; }
  const list = document.getElementById('contacts-list');
  if (reset && !data.length) { list.innerHTML = '<div class="empty">No contacts yet</div>'; return; }
  for (const c of data) {
    const row = document.createElement('div');
    row.className = 'contact-row';
    row.innerHTML = `
      <input type="checkbox" class="check" data-id="${c.id}" ${selectedContacts.has(c.id) ? 'checked' : ''} ${Number(c.export_count)>0 || c.marketing_allocated_at || c.last_exported ? 'disabled' : ''} onchange="toggleSelect('${c.id}', this.checked)">
      <div style="min-width:0;flex:1;">
        <div class="num">${c.number}</div>
        <div class="meta">${c.batch || '—'} · ${c.status} · exports: ${c.export_count}${c.sent_to_group ? ' · ' + c.sent_to_group : ''}</div>
      </div>
      <button class="btn btn-secondary" style="padding:6px 10px;font-size:11px;" onclick="editContact('${c.id}')">Edit</button>
    `;
    list.appendChild(row);
  }
  document.getElementById('contacts-load-more').style.display = data.length === PAGE_SIZE ? 'block' : 'none';
  updateSelectedCount();
}

function loadMoreContacts() { contactsPage++; loadContacts(false); }
function toggleSelect(id, checked) { if (checked) selectedContacts.add(id); else selectedContacts.delete(id); updateSelectedCount(); }
function selectAllContacts() { document.querySelectorAll('#contacts-list input.check:not(:disabled)').forEach(cb => { cb.checked = true; selectedContacts.add(cb.dataset.id); }); updateSelectedCount(); }
function updateSelectedCount() { const el = document.getElementById('selected-count'); if (el) el.textContent = `${selectedContacts.size} selected`; }

async function exportSelectedContacts() {
  if (!selectedContacts.size) { toast('Select unexported contacts first', true); return; }
  const ids = Array.from(selectedContacts);
  if (ids.length > 1000) { toast('Export up to 1000 contacts per batch.', true); return; }
  const prefix = prompt('Name prefix for VCF:', 'Lead') || 'Lead';
  const { data, error } = await db.rpc('distributor_export_contacts', { p_contact_ids: ids, p_group: null, p_tag: 'Selected contacts' });
  if (error) { toast(error.message || 'Some selected contacts are no longer available. Refresh and try again.', true); return; }
  const rows = data?.contacts || [];
  if (!rows.length) { toast('No contacts were exported', true); return; }
  lastExportRows = rows; lastExportPrefix = prefix;
  const vcf = buildVCF(rows, prefix);
  const blob = new Blob([vcf], { type: 'text/vcard;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a'); a.href = url; a.download = 'selected_' + Date.now() + '.vcf'; a.click();
  URL.revokeObjectURL(url);
  selectedContacts.clear();
  toast('Exported ' + rows.length + ' new contacts');
  loadContacts(); refreshDashboard(); previewExportCount();
}

async function editContact(id) {
  const { data: c } = await db.from('contacts').select('*').eq('id', id).single();
  if (!c) return;
  const newTags = prompt('Tags:', c.tags || '');
  if (newTags === null) return;
  const newStatus = prompt('Status (active / do_not_add / invalid / cold_exit):', c.status);
  if (newStatus === null) return;
  if (!['active','do_not_add','invalid','cold_exit'].includes(newStatus)) { toast('Invalid status', true); return; }
  const { error } = await db.from('contacts').update({ tags: newTags, status: newStatus }).eq('id', id);
  if (error) toast(error.message, true);
  else { toast('Updated'); loadContacts(); }
}

// ===== EXPORT =====
async function loadGroupsForExport() {
  const { data } = await db.from('groups').select('name').eq('status', 'active').order('name');
  const sel = document.getElementById('export-group');
  sel.innerHTML = '<option value="">— No group (raw export) —</option>';
  (data || []).forEach(g => {
    const opt = document.createElement('option');
    opt.value = g.name; opt.textContent = g.name;
    sel.appendChild(opt);
  });
}

async function previewExportCount() {
  const tagFilter = sanitizeFilter(document.getElementById('export-tag').value);
  let q = db.from('contacts').select('id', { count: 'exact', head: true }).eq('status', 'active').eq('export_count', 0).is('marketing_allocated_at', null).is('last_exported', null);
  if (tagFilter) q = q.or('batch.ilike.%' + tagFilter + '%,tags.ilike.%' + tagFilter + '%');
  const { count, error } = await q;
  if (error) return;
  const el = document.getElementById('export-preview-count');
  if (el) el.textContent = count ?? 0;
}

async function handleExport() {
  const group = document.getElementById('export-group').value || null;
  const tagFilter = sanitizeFilter(document.getElementById('export-tag').value);
  const volume = parseInt(document.getElementById('export-volume').value, 10);
  const prefix = document.getElementById('export-name-prefix').value.trim() || 'Lead';
  if (!volume || volume < 1 || volume > 1000) { toast('Enter a volume between 1 and 1000', true); return; }
  document.getElementById('export-result').style.display = 'none';
  const btn = document.getElementById('export-generate-btn');
  btn.disabled = true; btn.textContent = 'Exporting...';
  try {
    let q = db.from('contacts').select('id,number,batch,created_at').eq('status', 'active').eq('export_count', 0).is('marketing_allocated_at', null).is('last_exported', null).order('created_at', { ascending: true });
    if (tagFilter) q = q.or('batch.ilike.%' + tagFilter + '%,tags.ilike.%' + tagFilter + '%');
    const { data: candidates, error } = await q.limit(volume);
    if (error) { toast(error.message, true); return; }
    if (!candidates?.length) { toast('No unexported contacts match these filters', true); return; }
    const { data: result, error: rpcErr } = await db.rpc('distributor_export_contacts', { p_contact_ids: candidates.map(c => c.id), p_group: group, p_tag: tagFilter || null });
    if (rpcErr) { toast(rpcErr.message || 'Export failed. Refresh and try again.', true); return; }
    lastExportRows = result?.contacts || []; lastExportPrefix = prefix;
    if (!lastExportRows.length) { toast('No contacts were exported', true); return; }
    document.getElementById('export-count').textContent = lastExportRows.length + ' contacts' + (group ? ' → ' + group : '');
    document.getElementById('export-result').style.display = 'block';
    toast('Exported ' + lastExportRows.length + ' new contacts');
    previewExportCount(); refreshDashboard();
  } finally { btn.disabled = false; btn.textContent = 'Generate Export'; }
}

function downloadExport() {
  if (!lastExportRows.length) return;
  const csv = 'number\n' + lastExportRows.map(c => c.number).join('\n');
  const blob = new Blob([csv], { type: 'text/csv' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = `export_${Date.now()}.csv`; a.click();
  URL.revokeObjectURL(url);
}

function buildVCF(rows, prefix) {
  let vcf = '';
  rows.forEach((c, i) => {
    const name = `${prefix} ${i + 1}`;
    vcf += 'BEGIN:VCARD\r\nVERSION:3.0\r\n';
    vcf += `FN:${name}\r\nN:${name};;;;\r\nTEL;TYPE=CELL:${c.number}\r\n`;
    vcf += 'END:VCARD\r\n';
  });
  return vcf;
}

function downloadVCF() {
  if (!lastExportRows.length) return;
  const vcf = buildVCF(lastExportRows, lastExportPrefix || 'Lead');
  const blob = new Blob([vcf], { type: 'text/vcard;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = `contacts_${Date.now()}.vcf`; a.click();
  URL.revokeObjectURL(url);
  toast(`Downloaded ${lastExportRows.length} contacts as VCF`);
}

// ===== GROUPS =====
async function createGroup() {
  const name = document.getElementById('group-name').value.trim();
  const admins = document.getElementById('group-admins').value.trim();
  if (!name) { toast('Group name required', true); return; }
  const { data: existing } = await db.from('groups').select('id').eq('name', name).limit(1);
  if (existing && existing.length) { toast('Group name already exists', true); return; }
  const { error } = await db.from('groups').insert({ name, admins });
  if (error) { toast(error.message, true); return; }
  toast('Group created');
  document.getElementById('group-name').value = '';
  document.getElementById('group-admins').value = '';
  loadGroups();
}

async function loadGroups() {
  const { data, error } = await db.from('groups').select('*').order('created_at', { ascending: false });
  if (error) { toast(error.message, true); return; }
  const list = document.getElementById('groups-list');
  list.innerHTML = '';
  if (!data.length) { list.innerHTML = '<div class="empty">No groups yet</div>'; return; }
  for (const g of data) {
    const row = document.createElement('div');
    row.className = 'contact-row';
    row.innerHTML = `
      <div style="min-width:0;flex:1;">
        <div>${g.name}</div>
        <div class="meta">${g.status} · admins: ${g.admins || '—'}</div>
      </div>
      <div style="display:flex;gap:6px;flex-shrink:0;flex-wrap:wrap;">
        
        <button class="btn btn-secondary" style="padding:6px 8px;font-size:11px;" onclick="editGroupName('${g.id}')">Rename</button>
        <button class="btn btn-secondary" style="padding:6px 8px;font-size:11px;" onclick="toggleGroupStatus('${g.id}')">${g.status === 'active' ? 'Ban' : 'Activate'}</button>
      </div>
    `;
    list.appendChild(row);
  }
}

async function toggleGroupStatus(id) {
  const { data: g } = await db.from('groups').select('*').eq('id', id).single();
  if (!g) return;
  const newStatus = g.status === 'active' ? 'banned' : 'active';
  if (!confirm(`Set group "${g.name}" to ${newStatus}?`)) return;
  const { error } = await db.from('groups').update({ status: newStatus }).eq('id', id);
  if (error) { toast(error.message, true); return; }
  toast(`Group set to ${newStatus}`);
  loadGroups();
  refreshDashboard();
}

async function editGroupName(id) {
  const { data: g } = await db.from('groups').select('*').eq('id', id).single();
  if (!g) return;
  const newName = prompt('New group name:', g.name);
  if (!newName || newName === g.name) return;
  const { data: conflict } = await db.from('groups').select('id').eq('name', newName).limit(1);
  if (conflict && conflict.length) { toast('Name already exists in another group', true); return; }
  const { error } = await db.from('groups').update({ name: newName }).eq('id', id);
  if (error) { toast(error.message, true); return; }
  await db.from('contacts').update({ sent_to_group: newName }).eq('sent_to_group', g.name);
  toast('Renamed');
  loadGroups();
}

async function reAddGroup(groupName) {
  toast('Contacts already exported to a group cannot be exported again.', true);
}

// ===== BATCHES =====
async function loadBatches() {
  const { data, error } = await db.from('contacts').select('batch');
  if (error) { toast(error.message, true); return; }
  const counts = {};
  for (const r of data) {
    const b = r.batch || '(unassigned)';
    counts[b] = (counts[b] || 0) + 1;
  }
  const list = document.getElementById('batches-list');
  list.innerHTML = '';
  const entries = Object.entries(counts).sort((a, b) => b[1] - a[1]);
  if (!entries.length) { list.innerHTML = '<div class="empty">No batches yet</div>'; return; }
  for (const [name, count] of entries) {
    const row = document.createElement('div');
    row.className = 'contact-row';
    row.innerHTML = `
      <div style="min-width:0;flex:1;">
        <div>${name}</div>
        <div class="meta">${count} contacts</div>
      </div>
      <button class="btn btn-secondary" style="padding:6px 8px;font-size:11px;" onclick="renameBatch('${name.replace(/'/g, "\\'")}')">Rename</button>
    `;
    list.appendChild(row);
  }
}

async function renameBatch(oldName) {
  const newName = prompt('New batch name:', oldName === '(unassigned)' ? '' : oldName);
  if (!newName || newName === oldName) return;
  let q = db.from('contacts').update({ batch: newName });
  if (oldName === '(unassigned)') q = q.is('batch', null);
  else q = q.eq('batch', oldName);
  const { error } = await q;
  if (error) toast(error.message, true);
  else { toast('Renamed'); loadBatches(); }
}


 // ===== SHARED EXPORT HISTORY =====
let exportHistoryOffset = 0;
let exportHistoryTotal = 0;
const EXPORT_HISTORY_PAGE_SIZE = 100;

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
}

async function loadExportHistory(reset = true) {
  const list = document.getElementById('export-history-list');
  const more = document.getElementById('export-history-more');
  if (!list) return;
  if (reset) { exportHistoryOffset = 0; list.innerHTML = ''; }
  list.insertAdjacentHTML('beforeend', '<div class="empty" id="history-loading">Loading export history…</div>');
  const { data, error } = await db.rpc('distributor_export_history', { p_offset: exportHistoryOffset, p_limit: EXPORT_HISTORY_PAGE_SIZE });
  document.getElementById('history-loading')?.remove();
  if (error) { toast(error.message || 'Could not load export history', true); return; }
  const batches = data?.batches || [];
  exportHistoryTotal = Number(data?.total || 0);
  if (reset && !batches.length) list.innerHTML = '<div class="empty">No export history yet</div>';
  for (const b of batches) {
    const row = document.createElement('div'); row.className = 'contact-row';
    const title = b.channel === 'affiliate' ? 'Affiliate export' : 'Distributor export';
    row.innerHTML = '<div style="min-width:0;flex:1;">' +
      '<div style="font-weight:700;">' + title + ' · ' + Number(b.quantity || 0).toLocaleString() + ' contacts</div>' +
      '<div class="meta">' + (b.channel === 'affiliate' ? 'Promo: ' + escapeHtml(b.affiliate_code || '—') : 'Promo: —') + ' · ' + escapeHtml(new Date(b.exported_at).toLocaleString()) + '</div>' +
      '<div class="meta">' + (b.group_name ? 'Group: ' + escapeHtml(b.group_name) + ' · ' : '') + (b.tag_filter ? 'Tag: ' + escapeHtml(b.tag_filter) : '') + (b.is_legacy ? ' · Historical record' : '') + '</div>' +
      '<div id="batch-contacts-' + b.id + '" style="display:none;margin-top:8px;font-size:11px;color:#cbd5e1;white-space:pre-wrap;"></div></div>' +
      '<button class="btn btn-secondary" style="padding:6px 9px;font-size:11px;flex-shrink:0;" onclick="toggleExportBatchContacts(\'' + b.id + '\',this)">Contacts</button>';
    list.appendChild(row);
  }
  exportHistoryOffset += batches.length;
  more.style.display = exportHistoryOffset < exportHistoryTotal ? 'block' : 'none';
}

async function toggleExportBatchContacts(batchId, button) {
  const target = document.getElementById('batch-contacts-' + batchId);
  if (!target) return;
  if (target.style.display === 'block') { target.style.display = 'none'; button.textContent = 'Contacts'; return; }
  button.disabled = true; button.textContent = 'Loading…';
  const { data, error } = await db.rpc('distributor_export_batch_contacts', { p_batch_id: batchId });
  button.disabled = false; button.textContent = 'Hide';
  if (error) { toast(error.message, true); return; }
  target.textContent = (data || []).map((x,i) => (i+1) + '. ' + x.number + (x.source_batch ? ' · ' + x.source_batch : '')).join('\n') || 'No contact details recorded.';
  target.style.display = 'block';
}

async function lookupContactExportHistory() {
  const input = document.getElementById('export-history-phone');
  const target = document.getElementById('contact-export-history-result');
  const number = input.value.trim();
  if (!number) { toast('Enter a phone number first', true); return; }
  target.innerHTML = '<div class="empty">Searching…</div>';
  const { data, error } = await db.rpc('distributor_contact_export_history', { p_number: number });
  if (error) { target.textContent = error.message || 'Lookup failed'; return; }
  if (!data?.found) { target.innerHTML = '<div class="empty">No contact found for ' + escapeHtml(data?.number || number) + '.</div>'; return; }
  const events = data.history || [];
  target.innerHTML = '<div class="card"><div style="font-weight:700;font-family:monospace;">' + escapeHtml(data.number) + '</div>' +
    '<div class="meta">Status: ' + escapeHtml(data.status) + ' · Recorded export count: ' + Number(data.export_count || 0) + '</div>' +
    '<div style="font-size:12px;font-weight:700;margin:12px 0 6px;">Export history (' + events.length + ' recorded events)</div>' +
    (events.length ? events.map(e => '<div style="padding:9px 0;border-top:1px solid #334155;"><div style="font-weight:700;">' +
      (e.channel === 'affiliate' ? 'Affiliate export' : 'Distributor export') + '</div><div class="meta">' +
      (e.channel === 'affiliate' ? 'Promo code: ' + escapeHtml(e.affiliate_code || '—') : 'No affiliate promo code') + '</div><div class="meta">' +
      escapeHtml(new Date(e.exported_at).toLocaleString()) + (e.is_legacy ? ' · Historical record' : '') + '</div>' +
      (e.notes ? '<div class="meta">' + escapeHtml(e.notes) + '</div>' : '') + '</div>').join('') :
      '<div class="empty">No export events are recorded for this contact.</div>') + '</div>';
}

init();
