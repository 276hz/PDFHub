export const escapeHtml = value => String(value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
export const formatBytes = n => n < 1024 ? `${n} B` : n < 1048576 ? `${(n/1024).toFixed(1)} KB` : `${(n/1048576).toFixed(2)} MB`;
export const safeName = name => name.replace(/\.[^.]+$/, '').replace(/[^\p{L}\p{N}_-]+/gu,'-').slice(0,70) || 'document';
export const sleep = ms => new Promise(r => setTimeout(r,ms));
