/* Ethan Office private cloud file manager */
import { createAuthClient } from 'https://esm.sh/@neon/neon-js@0.10.3/auth';

(() => {
  'use strict';
  const AUTH_URL = 'https://ep-calm-mountain-bh7yk5jv.neonauth.c-10.eu-central-1.aws.neon.tech/neondb/auth';
  const auth = createAuthClient(AUTH_URL, { basePath: '' });
  const $ = (s) => document.querySelector(s);
  const escapeHtml = (v) => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const sizeLabel = (n) => n < 1024 ? n + ' B' : n < 1048576 ? (n/1024).toFixed(1) + ' KB' : (n/1048576).toFixed(2) + ' MB';
  const dateLabel = (v) => { try { return new Date(v).toLocaleString(); } catch { return ''; } };
  let busy = false;

  async function getToken() {
    const result = await auth.getSession();
    const value = result?.data?.session?.token;
    if (!value) throw new Error('Your Ethan Office session has expired. Please sign in again.');
    return value;
  }
  async function request(method, body, query='') {
    const token = await getToken();
    const response = await fetch('/api/files' + query, {
      method,
      headers: { Authorization: 'Bearer ' + token, ...(body ? {'Content-Type':'application/json'} : {}) },
      body: body ? JSON.stringify(body) : undefined,
      cache: 'no-store'
    });
    const payload = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(payload.error || 'Cloud file request failed.');
    return payload;
  }
  function status(message, bad=false) {
    const el = $('#cloudFilesStatus');
    if (el) { el.textContent = message; el.style.color = bad ? '#b4232f' : '#53657d'; }
  }
  function mount() {
    if (!$('#cloudFilesPanel') || $('#cloudFilesPanel').dataset.ready) return;
    $('#cloudFilesPanel').dataset.ready = '1';
    $('#cloudFilesRefresh').addEventListener('click', refresh);
    $('#cloudFilesUpload').addEventListener('click', upload);
    refresh();
  }
  async function refresh() {
    status('Loading your private cloud files…');
    try {
      const data = await request('GET');
      const files = data.files || [];
      $('#cloudFilesList').innerHTML = files.length ? files.map(file => `
        <div class="cloudFileRow">
          <div class="cloudFileGlyph">▤</div>
          <div class="cloudFileInfo"><b>${escapeHtml(file.filename)}</b><small>${sizeLabel(Number(file.size_bytes)||0)} · ${escapeHtml(dateLabel(file.created_at))}</small></div>
          <button class="btn sm" data-cloud-download="${escapeHtml(file.id)}">Download</button>
          <button class="btn red sm" data-cloud-delete="${escapeHtml(file.id)}">Delete</button>
        </div>`).join('') : '<div class="empty">Your private cloud drive is empty. Upload a file to access it across your devices.</div>';
      $('#cloudFilesList').querySelectorAll('[data-cloud-download]').forEach(button => button.addEventListener('click', () => downloadFile(button.dataset.cloudDownload)));
      $('#cloudFilesList').querySelectorAll('[data-cloud-delete]').forEach(button => button.addEventListener('click', () => deleteFile(button.dataset.cloudDelete)));
      status(files.length + ' private cloud file' + (files.length === 1 ? '' : 's') + ' · synced to your Ethan Office account.');
    } catch (error) { status(error.message || 'Could not load cloud files.', true); }
  }
  async function upload() {
    if (busy) return;
    const input = $('#cloudFilesInput');
    const file = input?.files?.[0];
    if (!file) { status('Choose a file first.', true); return; }
    if (file.size > 8 * 1024 * 1024) { status('Choose a file smaller than 8 MB.', true); return; }
    busy = true; $('#cloudFilesUpload').disabled = true; status('Uploading ' + file.name + '…');
    try {
      const dataUrl = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ''));
        reader.onerror = () => reject(new Error('The selected file could not be read.'));
        reader.readAsDataURL(file);
      });
      await request('POST', { filename: file.name, contentType: file.type || 'application/octet-stream', fileData: dataUrl });
      input.value = '';
      status('Upload complete. Your file is stored privately.');
      await refresh();
    } catch (error) { status(error.message || 'Upload failed.', true); }
    finally { busy = false; $('#cloudFilesUpload').disabled = false; }
  }
  async function downloadFile(id) {
    if (busy) return;
    busy = true; status('Preparing secure download…');
    try {
      const token = await getToken();
      const response = await fetch('/api/files?download=' + encodeURIComponent(id), { headers: { Authorization: 'Bearer ' + token }, cache: 'no-store' });
      if (!response.ok) { const e = await response.json().catch(() => ({})); throw new Error(e.error || 'Download failed.'); }
      const blob = await response.blob();
      const disposition = response.headers.get('Content-Disposition') || '';
      const nameMatch = /filename\*=UTF-8''([^;]+)/i.exec(disposition);
      const filename = nameMatch ? decodeURIComponent(nameMatch[1]) : 'ethan-office-file';
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a'); link.href = url; link.download = filename; document.body.appendChild(link); link.click(); link.remove(); URL.revokeObjectURL(url);
      status('Download ready.');
    } catch (error) { status(error.message || 'Download failed.', true); }
    finally { busy = false; }
  }
  async function deleteFile(id) {
    if (busy || !confirm('Permanently delete this cloud file?')) return;
    busy = true; status('Deleting cloud file…');
    try { await request('DELETE', { id }); status('File deleted.'); await refresh(); }
    catch (error) { status(error.message || 'Delete failed.', true); }
    finally { busy = false; }
  }
  async function boot() {
    try {
      const session = await auth.getSession();
      if (session?.data?.session && session?.data?.user) mount();
    } catch (error) { console.warn('Ethan Office cloud files:', error); }
  }
  boot();
})();
