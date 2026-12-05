// Run against the deployed HTTPS origins using email-bound invitations for disposable accounts.
const assert = require('node:assert/strict');
const { randomBytes } = require('node:crypto');
const { readFile } = require('node:fs/promises');
const { spawnSync } = require('node:child_process');
const { chromium } = require('playwright');
const { ready, dismissIntro, insert } = require('./office-session.cjs');

const button = (page, name) => page.getByRole('button', { name, exact: true });
const nav = (page, name) => button(page.locator('#nav'), name).click();
const freshText = prefix => prefix + ' ' + randomBytes(5).toString('hex');

async function register(browser, address, email) {
  const invite = new URL(address);
  assert.ok(email && invite.protocol === 'https:' && invite.pathname === '/beta/login' && invite.hash.startsWith('#invite='), 'Supply an HTTPS invitation and its disposable recipient email.');
  const page = await browser.newPage({ viewport: { width: 1440, height: 920 } });
  if (process.env.BETA_QA_DEBUG) {
    page.on('response', r => {
      if (r.status() >= 400 || r.request().resourceType() === 'document') console.log(r.status(), new URL(r.url()).pathname);
    });
    page.on('requestfailed', r => console.log('Request failed', new URL(r.url()).pathname, r.failure()?.errorText));
    await page.addInitScript(() => window.addEventListener('message', e => {
      try {
        const m = JSON.parse(e.data);
        if (['Doc_ModifiedStatus', 'Action_Save_Resp'].includes(m.MessageId)) console.info('Editor state', m.MessageId, JSON.stringify(m.Values));
      } catch {}
    }));
    page.on('console', m => { if (m.text().startsWith('Editor state')) console.log(m.text()); });
  }
  await page.goto(invite.href);
  await page.getByLabel('Email', { exact: true }).fill(email);
  await page.getByLabel('Password', { exact: true }).fill(randomBytes(24).toString('base64url'));
  await button(page, 'Create beta account').click();
  await page.locator('#nav button').first().waitFor();
  return page;
}

async function exportedPart(page, extension, member) {
  const download = page.waitForEvent('download', { timeout: 45000 });
  await button(page, 'Export').click();
  const file = await download;
  assert.ok(file.suggestedFilename().endsWith('.' + extension));
  const archive = await readFile(await file.path());
  const python = 'import io,sys,zipfile; sys.stdout.buffer.write(zipfile.ZipFile(io.BytesIO(sys.stdin.buffer.read())).read(sys.argv[1]))';
  const xml = spawnSync('python3', ['-c', python, member], { input: archive, encoding: 'utf8' });
  assert.equal(xml.status, 0, xml.stderr);
  return xml.stdout;
}

async function checkCoediting(browser, owner, firstEdit) {
  const peer = await register(browser, process.env.BETA_QA_PEER_INVITE, process.env.BETA_QA_PEER_EMAIL);
  await button(owner, 'Manage document editors').click();
  await owner.getByLabel('Beta account email').fill(process.env.BETA_QA_PEER_EMAIL);
  await button(owner, 'Grant edit access').click();
  await owner.getByText('Edit access granted.', { exact: false }).waitFor();
  const shared = await owner.getByLabel('Document link').inputValue();
  await button(owner.locator('#file-action-dialog'), 'Close').click();
  await peer.goto(shared);
  const frame = await ready(peer), secondEdit = freshText('Reviewer edit');
  await peer.bringToFront();
  await insert(peer, frame, secondEdit);
  const document = (await exportedPart(peer, 'docx', 'word/document.xml')).replace(/<[^>]+>/g, '');
  assert.ok([firstEdit, secondEdit].every(value => document.includes(value)), 'The reviewer’s DOCX must contain both editors’ contributions.');
  await peer.close();
  console.log('Two invited accounts edited one document through HTTPS and exported both contributions.');
}

async function checkSpreadsheet(page) {
  await nav(page, 'Sheets');
  await button(page, 'Weekly metrics').click();
  const frame = await ready(page);
  await dismissIntro(frame);
  const address = frame.locator('#pos_window-input-address');
  async function enter(cell, value) {
    await address.fill(cell);
    await address.press('Enter');
    await page.keyboard.type(value, { delay: 18 });
    await page.keyboard.press('Enter');
  }
  async function check(value) {
    const xml = await exportedPart(page, 'xlsx', 'xl/worksheets/sheet1.xml');
    const cell = xml.match(/<c\b[^>]*\br="D2"[^>]*>([\s\S]*?)<\/c>/)?.[1];
    assert.ok(cell && cell.includes('XLOOKUP') && cell.includes('<v>' + value + '</v>'), 'Exported D2 must include the XLOOKUP formula and value ' + value);
  }
  await enter('D2', '=XLOOKUP("Revenue",A2:A4,C2:C4)');
  await check(45100);
  await enter('C2', '55555');
  await check(55555);
  console.log('The HTTPS editor exported XLOOKUP and its recalculated value in XLSX.');
}

(async () => {
  const args = [];
  // Private QA routing and a pinned test CA are opt-in. Public deployments use system DNS and TLS.
  if (process.env.BETA_QA_HOST_RULES) args.push('--host-resolver-rules=' + process.env.BETA_QA_HOST_RULES);
  if (process.env.BETA_QA_TLS_PIN) args.push('--ignore-certificate-errors-spki-list=' + process.env.BETA_QA_TLS_PIN);
  assert.equal(Boolean(process.env.BETA_QA_PEER_INVITE), Boolean(process.env.BETA_QA_PEER_EMAIL), 'Supply both peer account settings to verify collaborative editing.');
  const browser = await chromium.launch({ executablePath: process.env.CHROME_PATH || undefined, args });
  try {
    const page = await register(browser, process.env.BETA_QA_INVITE, process.env.BETA_QA_EMAIL);
    await nav(page, 'Docs');
    await button(page, 'Operating plan').click();
    const frame = await ready(page), marker = freshText('HTTPS round trip');
    await insert(page, frame, marker);
    const text = (await exportedPart(page, 'docx', 'word/document.xml')).replace(/<[^>]+>/g, '');
    if (process.env.BETA_QA_DEBUG && !text.includes(marker)) console.log('Expected marker', marker, 'Downloaded disposable fixture', text.slice(-300));
    assert.ok(text.includes(marker), 'The exported DOCX must contain the edit made over HTTPS.');
    console.log('HTTPS invitation, secure sign-in, embedded editor WebSocket, WOPI save and DOCX download passed.');
    if (process.env.BETA_QA_PEER_INVITE) await checkCoediting(browser, page, marker);
    await page.bringToFront();
    await checkSpreadsheet(page);
  } finally {
    await browser.close();
  }
})().catch(error => { console.error(error.message.replace(/#invite=[A-Za-z0-9_-]+/g, '#invite=[redacted]')); process.exitCode = 1; });
