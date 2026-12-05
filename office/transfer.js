// This single-purpose page accepts a user-selected file from the standalone HTML app.
// Its opener never gets access to the destination's stored workspace.
const token = location.hash.slice(1);
const originWindow = window.opener;
const accept = document.getElementById('accept');
const description = document.getElementById('description');
let offered;
if (originWindow && /^[0-9a-f-]{36}$/.test(token)) {
  originWindow.postMessage({ kind: 'office-transfer-ready', token }, '*');
  window.addEventListener('message', function receive(event) {
    const file = event.data;
    if (event.source !== originWindow || event.origin !== 'null' || file?.token !== token ||
        !Object.hasOwn(officeExtensions, file.extension) || typeof file.name !== 'string' ||
        !(file.blob instanceof Blob) || file.blob.size > 64 * 1024 * 1024) return;
    window.removeEventListener('message', receive);
    window.opener = null;
    offered = { name: file.name.slice(0, 255), extension: file.extension, blob: file.blob };
    if (typeof file.sourceKey === 'string' && file.sourceKey.length <= 192 && /^[a-f0-9]{64}$/.test(file.sourceDigest)) {
      offered.sourceKey = file.sourceKey;
      offered.sourceDigest = file.sourceDigest;
    }
    description.textContent = 'Open “' + offered.name + '” in the full editor. Future visits reopen your saved workspace copy.';
    accept.disabled = false;
  });
} else description.textContent = 'Open a file from your local workspace or go to Home.';
accept.onclick = async () => {
  if (!offered) return;
  accept.disabled = true;
  try {
    const {blob, ...metadata} = offered;
    const bytes = await blob.arrayBuffer();
    await officeStore('readwrite', store => store.add({...metadata, bytes}, 'transfer-' + token));
    location.replace('/#office-transfer=' + token);
  } catch {
    description.textContent = 'This browser could not store the copy. You can export the original from your local workspace.';
    accept.disabled = false;
  }
};
