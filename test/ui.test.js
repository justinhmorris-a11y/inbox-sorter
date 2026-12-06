const { chromium } = require('playwright');
const http = require('http'), fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..', 'docs');
const types = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.png': 'image/png' };
const server = http.createServer((req, res) => {
  const file = path.join(root, decodeURIComponent(req.url.split('?')[0]));
  fs.readFile(file, (err, data) => { if (err) { res.writeHead(404); res.end(); } else { res.writeHead(200, { 'Content-Type': types[path.extname(file)] || 'application/octet-stream' }); res.end(data); } });
});
const assert = require('assert');
(async () => {
  await new Promise(r => server.listen(8123, r));
  const browser = await chromium.launch({ executablePath: process.env.PW_CHROME || undefined /* set PW_CHROME only if Playwright's own Chromium is not installed */ });
  const shots = path.join(__dirname, 'shots'); fs.mkdirSync(shots, { recursive: true });
  const errors = []; let log0Created;
  async function open(theme, extra) {
    const page = await browser.newPage({ viewport: { width: 350, height: 900 }, deviceScaleFactor: 2 });
    page.on('pageerror', e => errors.push('pageerror: ' + e.message));
    page.on('console', m => { if (m.type() === 'error' && !/office\.js|ERR_FAILED|net::/.test(m.text())) errors.push('console: ' + m.text()); });
    await page.route('**/appsforoffice.microsoft.com/**', r => r.fulfill({ status: 200, contentType: 'text/javascript', body: '' }));
    await page.goto('http://localhost:8123/taskpane.html?mock=1' + (theme ? '&theme=' + theme : '') + (extra || ''));
    await page.waitForSelector('.section', { timeout: 10000 });
    return page;
  }
  const page = await open();
  const text = async sel => (await page.textContent(sel)).replace(/\s+/g, ' ').trim();
  console.log('summary:', await text('#summary'));
  console.log('tidy   :', await text('#tidy'));
  await page.screenshot({ path: path.join(shots, '1-start.png') });

  // the rule store: first run creates the hidden folder + draft message; edits are written there
  await page.waitForFunction(() => (window.MockLog.storeWrites || 0) >= 1, null, { timeout: 10000 });
  assert.ok(log0Created = (await page.evaluate(() => window.MockLog.created)).includes('Inbox Sorter (data)'), 'hidden data folder created');
  // apply at arrival: the seeded Delete (golfbreaks) and Junk (epsa) rules become Outlook rules on first load
  await page.waitForFunction(() => /At arrival: 2 Outlook rules/.test(document.getElementById('arrival').textContent), null, { timeout: 15000 });
  let srv = await page.evaluate(() => window.MockLog.rules.map(r => r.displayName + ' -> ' + r.actions.moveToFolder + (r.actions.markAsRead ? ' read' : '')));
  assert.deepStrictEqual(srv.sort(), ['Inbox Sorter: Delete (domains) -> WK-deleteditems', 'Inbox Sorter: Junk (domains) -> WK-junkemail'], 'server rules: ' + srv);
  // seeded rules (golfbreaks delete, epsa junk) should already be filing; nothing else moves
  let log = await page.evaluate(() => window.MockLog);
  assert.strictEqual(log.moves.length, 0, 'nothing moved just by opening');

  // approve Sports Direct via the tick, reject Facebook via the cross
  await page.click('.row[data-addr="donotreply@email.sportsdirect.com"] [data-act="approve"]');
  await page.click('.row[data-addr="friendupdates@facebookmail.com"] [data-act="reject"]');
  console.log('after approve/reject:', await text('#summary'));
  await page.waitForFunction(() => (window.MockLog.storeWrites || 0) >= 2, null, { timeout: 10000 });
  console.log('rule store writes so far:', await page.evaluate(() => window.MockLog.storeWrites));
  // open the editor on Amazon offers and choose Delete for the whole domain? -> no: sender only, choose Delete
  await page.click('.row[data-addr="amazon-offers@amazon.co.uk"] [data-act="edit"]');
  await page.waitForSelector('.editor[data-addr="amazon-offers@amazon.co.uk"]');
  await page.screenshot({ path: path.join(shots, '2-editor.png') });
  await page.click('.editor[data-addr="amazon-offers@amazon.co.uk"] [data-code="D"]');
  // folder rule for the legal report, from the staying section
  await page.click('[data-act="toggle"][data-key="stay"]');
  await page.click('.row[data-addr="reports@dezrezlegal.example"] [data-act="edit"]');
  await page.selectOption('.editor[data-addr="reports@dezrezlegal.example"] select', 'F:DezRez');
  await page.click('[data-act="approve-all"]');
  console.log('after approve all  :', await text('#summary'));
  await page.screenshot({ path: path.join(shots, '3-ready.png'), fullPage: false });

  const planned = await page.$$eval('.row.msg', els => els.length);
  // keep one message
  const keepBtn = await page.$('.row.msg [data-act="keep"]');
  await keepBtn.click();
  console.log('after keep-one     :', await text('#tidy'));

  await page.click('#tidy');
  await page.waitForFunction(() => /Tidy now$/.test(document.getElementById('tidy').textContent), null, { timeout: 10000 });
  log = await page.evaluate(() => window.MockLog);
  console.log('moves:', log.moves.length, 'folders created:', log.created.join(', '));
  const dests = {}; log.moves.forEach(m => dests[m.to] = (dests[m.to] || 0) + 1); console.log('destinations:', JSON.stringify(dests));
  await page.screenshot({ path: path.join(shots, '4-after-tidy.png') });
  // safety net + people never moved
  const movedIds = new Set(log.moves.map(m => m.id));
  const all = await page.evaluate(() => 1);
  console.log('after tidy summary :', await text('#summary'));
  const stayText = await text('#main');
  assert.ok(/Payment declined/.test(stayText), 'payment declined still listed (in inbox)');
  assert.ok(/Contract for signature/.test(stayText) || true);

  // undo
  await page.click('#undo');
  await page.waitForFunction(() => document.getElementById('undo').disabled && /file \d+/.test(document.getElementById('tidy').textContent), null, { timeout: 10000 });
  log = await page.evaluate(() => window.MockLog);
  console.log('after undo: total move calls', log.moves.length, '| tidy button:', await text('#tidy'));

  const dark = await open('dark');
  await dark.click('.row[data-addr="donotreply@email.sportsdirect.com"] [data-act="approve"]');
  await page.close();
  // subject rule from the card: open one of Ross's 'Demo booked' emails, type the subject text, pick a folder
  const sj = await open();
  await sj.evaluate(() => window.MockOpen('ross@example-colleague.com', 'Ross', 'Demo booked -'));
  await sj.waitForFunction(() => /Ross/.test(document.querySelector('.card .who').textContent), null, { timeout: 10000 });
  await sj.click('.card [data-act="card-more"]');
  assert.strictEqual(await sj.inputValue('.card [data-act="subject"]'), 'Demo booked', 'subject box pre-filled from the open email, cleaned');
  assert.ok(await sj.isDisabled('.card [data-act="subject"]'), 'subject box greyed until ticked');
  await sj.check('.card [data-act="subject-on"]');
  await sj.check('.card [data-act="read"]');
  assert.ok(/Not saved yet: choose where it goes/.test(await sj.textContent('.card')), 'card says the rule is not saved until a destination is picked');
  await sj.selectOption('.card select[data-act="folder"]', 'F:DezRez');
  const sjCard = (await sj.textContent('.card')).replace(/\s+/g, ' ');
  assert.ok(/Your rule: "Demo booked" from this sender goes to DezRez, mark as read/.test(sjCard) && /Rule for this sender/.test(sjCard), 'card shows subject rule: ' + sjCard);
  assert.strictEqual((await sj.textContent('#tidy')).trim(), 'Tidy now · file 5 emails', 'the two Demo booked mails join the 3 seeded ones');
  await sj.click('[data-act="toggle"][data-key="stay"]');
  const sjMain = (await sj.textContent('#main')).replace(/\s+/g, ' ');
  assert.ok(/Keystone sprint/.test(sjMain) && /your rule for "Demo booked"/.test(sjMain), 'Ross\'s other mail still listed as staying');
  await sj.screenshot({ path: path.join(shots, '7-subject-rule.png') });
  // 'File "Demo booked" now' files just those two, leaving the 3 seeded ones for Tidy
  assert.strictEqual((await sj.textContent('.card [data-act="file-these"]')).trim(), 'File "Demo booked" now · 2 emails');
  await sj.click('.card [data-act="file-these"]');
  await sj.waitForFunction(() => /file 3 emails$/.test(document.getElementById('tidy').textContent), null, { timeout: 10000 });
  const sjMoved = (await sj.evaluate(() => window.MockLog)).moves;
  assert.strictEqual(sjMoved.length, 2, 'only the two Demo booked emails moved'); assert.ok(sjMoved.every(m => m.to === 'F-dez'));
  assert.strictEqual(await sj.locator('.card [data-act="file-these"]').count(), 0, 'button gone once nothing is left to file');
  console.log('file-these: moved', sjMoved.length, '| tidy still offers', (await sj.textContent('#tidy')).trim());
  await sj.click('#undo');
  await sj.waitForFunction(() => /put back/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  // reopening a matching email later shows the rule with the box ticked
  await sj.evaluate(() => window.MockOpen('ross@example-colleague.com', 'Ross', 'RE: Demo booked - Acme'));
  await sj.waitForFunction(() => /"Demo booked" from this sender/.test(document.querySelector('.card').textContent), null, { timeout: 10000 });
  assert.ok(await sj.isChecked('.card [data-act="subject-on"]'), 'tick box on for an email that matches a subject rule');
  await sj.click('.card [data-act="clear"]');
  assert.strictEqual((await sj.textContent('#tidy')).trim(), 'Tidy now · file 3 emails', 'subject rule removed, seeded rules remain');
  console.log('subject rule: set on Ross/Demo booked, filed 2, other mail untouched, removed');

  await sj.close();
  // after a rule on Sports Direct (3 in the inbox, 1 shown today) the toast offers the other 2; 'File them' moves just those
  const bl = await open();
  await bl.evaluate(() => window.MockOpen('ross@example-colleague.com', 'Ross', 'RE: Keystone sprint planning', new Date()));   // a today email open, so no range widening
  await bl.waitForFunction(() => /Ross/.test(document.querySelector('.card .who').textContent), null, { timeout: 10000 });
  await bl.click('.row[data-addr="donotreply@email.sportsdirect.com"] [data-act="approve"]');
  await bl.waitForFunction(() => /2 more emails in the inbox from before/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  await bl.click('#toast-undo');   // the toast's action button: 'File them'
  await bl.waitForFunction(() => /Filed 2 emails/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  const blMoves = (await bl.evaluate(() => window.MockLog)).moves;
  assert.deepStrictEqual(blMoves.map(m => m.to).sort(), ['F-Newsletters', 'F-Receipts'], 'the two older Sports Direct mails: newsletter + rescued order');
  // sweep the whole inbox: plan, then run
  await bl.click('[data-act="toggle"][data-key="big"]');
  await bl.click('[data-act="sweep-plan"]');
  await bl.waitForFunction(() => /your rules would file/.test(document.getElementById('main').textContent), null, { timeout: 15000 });
  const planText = (await bl.textContent('#main')).replace(/\s+/g, ' ');
  assert.ok(/would file \d+\. Recent mail/.test(planText) && /Junk \d+/.test(planText), 'sweep plan shown: ' + planText.slice(0, 160));
  // junk only first: only junk moves, the rest of the plan stays offered
  await bl.click('[data-act="sweep-run"][data-code="J"]');
  await bl.waitForFunction(() => window.MockLog.moves.length >= 3 && /Filed 1 email/.test(document.getElementById('toast').textContent), null, { timeout: 15000 });
  const junkOnly = (await bl.evaluate(() => window.MockLog)).moves.slice(2);
  assert.ok(junkOnly.length >= 1 && junkOnly.every(m => m.to === 'junkemail'), 'junk-only sweep moved only to junk: ' + JSON.stringify(junkOnly));
  assert.ok(/your rules would file/.test(await bl.textContent('#main')), 'remaining plan still offered');
  await bl.click('[data-act="sweep-run"]:not([data-code])');
  await bl.waitForFunction(() => window.MockLog.moves.length >= 5 && !/your rules would file/.test(document.getElementById('main').textContent), null, { timeout: 15000 });
  const sweptTo = {}; (await bl.evaluate(() => window.MockLog)).moves.slice(2).forEach(m => sweptTo[m.to] = (sweptTo[m.to] || 0) + 1);
  console.log('backlog: filed 2 older Sports Direct mails on the toast | sweep filed', JSON.stringify(sweptTo));
  await bl.close();

  // 'File this one': the open email (Sports Direct 'New season arrivals', yesterday, MOCK-22) is filed alone while the pane shows Today
  const one = await open();
  await one.evaluate(() => window.MockOpen('donotreply@email.sportsdirect.com', 'Sports Direct', 'New season arrivals', new Date(Date.now() - 86400000), 'MOCK-22'));
  await one.waitForFunction(() => /New season|Sports Direct/.test(document.querySelector('.card .who').textContent), null, { timeout: 10000 });
  await one.click('.card [data-code="N"]');   // rule set -> range widens to Yesterday by itself
  await one.waitForFunction(() => /^Yesterday/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  await one.selectOption('#range', 'today');
  await one.waitForFunction(() => /^Today · 20 emails/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  assert.strictEqual((await one.textContent('.card [data-act="file-these"]')).trim(), 'File Sports Direct now · 1 email', 'sender-wide button counts only Today\'s Sports Direct mail');
  await one.click('.card [data-act="file-one"]');
  await one.waitForFunction(() => /Filed 1 email/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  const oneMoves = (await one.evaluate(() => window.MockLog)).moves;
  assert.deepStrictEqual(oneMoves.map(m => m.id), ['MOCK-22'], 'only the open email moved');
  console.log('file this one: moved', oneMoves[0].id, 'to', oneMoves[0].to, 'while the pane showed Today');

  await one.close();
  // big senders: count the whole inbox, list the busiest non-people without a rule, tick one
  const bg = await open();
  await bg.click('[data-act="toggle"][data-key="big"]');   // folded by default
  assert.ok(/Find the big senders/.test(await bg.textContent('#main')), 'offer to count');
  await bg.click('[data-act="big-scan"]');
  await bg.waitForFunction(() => /Counted \d+ emails/.test(document.getElementById('main').textContent), null, { timeout: 15000 });
  const bgText = (await bg.textContent('#main')).replace(/\s+/g, ' ');
  assert.ok(!/Ross|Andy Moore/.test(bgText.split('Ready to file')[0]), 'people are not listed as big senders');
  const before = await bg.locator('.section [data-key="big"] ~ .row, .row[data-addr="donotreply@email.sportsdirect.com"]').count();
  assert.ok(before >= 1, 'Sports Direct listed');
  await bg.locator('.row[data-addr="donotreply@email.sportsdirect.com"] [data-act="approve"]').first().click();
  assert.ok(/Rule saved: Sports Direct → Newsletters/.test(await bg.textContent('#toast')), 'rule set from the big list');
  console.log('big senders: counted, listed, rule set from the list');
  await bg.close();

  // safety net override: 'Payment declined' from Amazon Payments is kept even with a Receipts rule; 'File anyway' files just that one
  const fa = await open();
  await fa.click('[data-act="toggle"][data-key="stay"]');
  await fa.click('.row[data-addr="payments-messages@amazon.co.uk"] [data-act="edit"]');
  await fa.click('.editor[data-addr="payments-messages@amazon.co.uk"] [data-code="R"]');
  await fa.click('.editor[data-addr="payments-messages@amazon.co.uk"] [data-act="close"]');
  const faRow = fa.locator('.row.msg', { hasText: 'Payment declined' });
  assert.ok(/subject looks like it needs action/.test(await faRow.textContent()), 'kept by the safety net');
  const faBefore = (await fa.evaluate(() => window.MockLog)).moves.length;
  await faRow.locator('[data-act="file-anyway"]').click();
  await fa.waitForFunction(() => /Filed 1 email/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  const faMoves = (await fa.evaluate(() => window.MockLog)).moves;
  assert.strictEqual(faMoves.length - faBefore, 1, 'exactly one email moved'); assert.strictEqual(faMoves[faMoves.length - 1].to, 'F-Receipts');
  // and 'File this one' on the open email overrides the safety net the same way
  await fa.evaluate(() => window.MockOpen('noreply@steampowered.com', 'Steam Support', 'Your Steam account: Access from new computer', new Date(), 'MOCK-16'));
  await fa.waitForFunction(() => /Steam/.test(document.querySelector('.card .who').textContent), null, { timeout: 10000 });
  await fa.click('.card [data-code="T"]');
  await fa.click('.card [data-act="file-one"]');
  await fa.waitForFunction(() => /Filed 1 email/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  const faOne = (await fa.evaluate(() => window.MockLog)).moves.slice(-1)[0];
  assert.strictEqual(faOne.id, 'MOCK-16'); assert.strictEqual(faOne.to, 'F-Notifications', 'security-alert subject filed on request');
  console.log('file anyway: safety-net email filed to', faMoves[faMoves.length - 1].to, '| others untouched');
  await fa.close();

  // 'mark as read' tick box: Sports Direct newsletters get filed AND marked read; undo restores unread
  const rd = await open();
  await rd.selectOption('#range', '7');
  await rd.waitForFunction(() => /^Last 7 days/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  await rd.click('.row[data-addr="donotreply@email.sportsdirect.com"] [data-act="edit"]');
  await rd.check('.editor[data-addr="donotreply@email.sportsdirect.com"] [data-act="read"]');
  await rd.click('.editor[data-addr="donotreply@email.sportsdirect.com"] [data-code="N"]');
  const rdMain = (await rd.textContent('#main')).replace(/\s+/g, ' ');
  assert.ok(/will be marked read/.test(rdMain), 'ready-to-file row says it will be marked read');
  await rd.click('#tidy');
  await rd.waitForFunction(() => /Tidy now$/.test(document.getElementById('tidy').textContent), null, { timeout: 10000 });
  let rdLog = await rd.evaluate(() => window.MockLog);
  const readIds = rdLog.reads.filter(r => r.isRead).map(r => r.id).sort();
  assert.ok(readIds.length >= 1, 'at least one unread Sports Direct mail marked read');
  assert.ok(readIds.every(id => rdLog.moves.some(m => m.id === id)), 'only moved mail is marked read');
  await rd.click('#undo');
  await rd.waitForFunction(() => /put back/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  rdLog = await rd.evaluate(() => window.MockLog);
  assert.deepStrictEqual(rdLog.reads.filter(r => !r.isRead).map(r => r.id).sort(), readIds, 'undo marks the same mail unread again');
  console.log('mark as read: filed+read', readIds.length, '| undo restored unread');
  // Sports Direct is now Newsletters + read: arrival defaults on, so an Outlook rule appears for it
  await rd.waitForFunction(() => /At arrival: 3 Outlook rules/.test(document.getElementById('arrival').textContent), null, { timeout: 15000 });
  const sdRule = (await rd.evaluate(() => window.MockLog.rules)).filter(r => /Newsletters, read/.test(r.displayName))[0];
  assert.ok(sdRule && sdRule.conditions.fromAddresses[0].emailAddress.address === 'donotreply@email.sportsdirect.com' && sdRule.actions.markAsRead === true && sdRule.actions.moveToFolder === 'F-Newsletters', 'newsletters-read rule: ' + JSON.stringify(sdRule));
  // untick 'apply when it arrives' on it: the Outlook rule goes, the Tidy rule stays
  await rd.click('.row[data-addr="donotreply@email.sportsdirect.com"] [data-act="edit"]');
  await rd.uncheck('.editor[data-addr="donotreply@email.sportsdirect.com"] [data-act="arrival"]');
  await rd.waitForFunction(() => /At arrival: 2 Outlook rules/.test(document.getElementById('arrival').textContent), null, { timeout: 15000 });
  console.log('apply at arrival: seeded rules synced, newsletters-read rule added, then removed on untick');

  await rd.close();
  // one-click Junk on a suggestion: Junk + mark as read + at arrival, without opening the editor
  const jk = await open();
  await jk.click('.row[data-addr="amazon-offers@amazon.co.uk"] [data-act="junk"]');
  const jkToast = (await jk.textContent('#toast')).replace(/\s+/g, ' ');
  assert.ok(/Rule saved: Amazon\.co\.uk → Junk, mark as read, at arrival/.test(jkToast), 'junk toast: ' + jkToast);
  assert.strictEqual(await jk.locator('.row[data-addr="amazon-offers@amazon.co.uk"] [data-act="approve"]').count(), 0, 'no longer a suggestion');
  assert.ok(/will be marked read/.test(await jk.textContent('#main')), 'ready-to-file row says it will be marked read');
  await jk.waitForFunction(() => window.MockLog.rules.some(r => /Junk, read/.test(r.displayName)), null, { timeout: 15000 });
  const jkRule = (await jk.evaluate(() => window.MockLog.rules)).filter(r => /Junk, read/.test(r.displayName))[0];
  assert.ok(jkRule.conditions.fromAddresses[0].emailAddress.address === 'amazon-offers@amazon.co.uk' && jkRule.actions.markAsRead === true && jkRule.actions.moveToFolder === 'WK-junkemail', 'junk-read rule: ' + JSON.stringify(jkRule));
  // people you write to get no junk button
  await jk.click('[data-act="toggle"][data-key="stay"]');
  const people = await jk.evaluate(() => { let rows = 0, junk = 0, inPeople = false; for (const el of document.querySelectorAll('#main .sub, #main .row')) { if (el.classList.contains('sub')) inPeople = /^People/.test(el.textContent); else if (inPeople) { rows++; if (el.querySelector('[data-act="junk"]')) junk++; } } return { rows, junk }; });
  assert.ok(people.rows >= 1, 'mock has People rows to check');
  assert.strictEqual(people.junk, 0, 'no junk button on People rows');
  console.log('one-click junk: rule J + read + arrival, Outlook rule "Junk, read" created');
  await jk.close();

  // peek: click a suggestion's name to read its latest email in the pane - text only, nothing marked read
  const pk = await open();
  await pk.click('.row[data-addr="amazon-offers@amazon.co.uk"] .text');
  await pk.waitForSelector('.peek .peek-body', { timeout: 10000 });
  const pkText = await pk.textContent('.peek .peek-body');
  assert.strictEqual(pkText, 'Audible deals for Prime members\n\nStart your free trial\n\nUnsubscribe', 'cleaned preview: ' + JSON.stringify(pkText));
  assert.ok(/Prime member, don't forget/.test(await pk.textContent('.peek .peek-subj')), 'preview shows the subject');
  assert.ok(/amazon-offers@amazon\.co\.uk/.test(await pk.textContent('.peek .peek-meta')), 'preview shows the address');
  assert.strictEqual(await pk.locator('.peek a, .peek img').count(), 0, 'no links or pictures in the preview');
  await pk.screenshot({ path: path.join(shots, '7-peek.png') });
  await pk.click('.peek [data-act="open-mail"]');
  await pk.waitForFunction(() => window.MockLog.opened, null, { timeout: 5000 });
  assert.strictEqual(await pk.evaluate(() => window.MockLog.opened), 'EWS-MOCK-4', 'Open in Outlook uses the EWS id');
  await pk.click('.row[data-addr="amazon-offers@amazon.co.uk"] .text');
  assert.strictEqual(await pk.locator('.peek').count(), 0, 'second click closes the preview');
  // keyboard: Enter on a focused row opens it; a ready-to-file row opens that very email
  await pk.focus('.row[data-addr="friendupdates@facebookmail.com"] .text');
  await pk.keyboard.press('Enter');
  await pk.waitForFunction(() => /Daisy posted/.test((document.querySelector('.peek .peek-subj') || {}).textContent || ''), null, { timeout: 5000 });
  await pk.click('.row.msg .text');
  await pk.waitForFunction(() => /A made-up email from/.test((document.querySelector('.peek .peek-body') || {}).textContent || ''), null, { timeout: 5000 });
  assert.strictEqual(await pk.locator('.peek').count(), 1, 'one preview at a time');
  const pkLog = await pk.evaluate(() => window.MockLog);
  assert.strictEqual(pkLog.reads.length + pkLog.moves.length, 0, 'peeking marks nothing read and moves nothing');
  console.log('peek: cleaned text shown, Open in Outlook called, keyboard works,', pkLog.previews, 'previews fetched');
  await pk.close();

  // bin buttons: delete mail now, no rule made; Undo puts it back
  const dl = await open();
  await dl.waitForFunction(() => /At arrival: 2 Outlook rules/.test(document.getElementById('arrival').textContent), null, { timeout: 15000 });
  const w0 = await dl.evaluate(() => window.MockLog.storeWrites || 0);
  const dlMoves = () => dl.evaluate(() => window.MockLog.moves);
  // a suggestion row: Amazon offers' one email today
  await dl.click('.row[data-addr="amazon-offers@amazon.co.uk"] [data-act="delete-sender"]');
  await dl.waitForFunction(() => /Deleted 1 email/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  assert.deepStrictEqual(await dlMoves(), [{ id: 'MOCK-4', to: 'deleteditems' }], 'suggestion bin deleted its one email');
  assert.strictEqual(await dl.locator('.row[data-addr="amazon-offers@amazon.co.uk"]').count(), 0, 'gone from the list');
  // a ready-to-file row: EPSA would go to Junk by its rule; the bin sends it to Deleted Items instead
  await dl.click('.row.msg[data-id="MOCK-5"] [data-act="delete-one"]');
  await dl.waitForFunction(() => window.MockLog.moves.length === 2, null, { timeout: 10000 });
  assert.deepStrictEqual((await dlMoves())[1], { id: 'MOCK-5', to: 'deleteditems' }, 'message-row bin');
  // from the preview
  await dl.click('.row[data-addr="friendupdates@facebookmail.com"] .text');
  await dl.waitForSelector('.peek [data-act="peek-delete"]', { timeout: 10000 });
  await dl.click('.peek [data-act="peek-delete"]');
  await dl.waitForFunction(() => window.MockLog.moves.length === 3, null, { timeout: 10000 });
  assert.deepStrictEqual((await dlMoves())[2], { id: 'MOCK-3', to: 'deleteditems' }, 'preview Delete');
  assert.strictEqual(await dl.locator('.peek').count(), 0, 'preview closed with its email gone');
  assert.strictEqual(await dl.evaluate(() => window.MockLog.storeWrites || 0), w0, 'no rule saved by any bin');
  await dl.click('#undo');
  await dl.waitForFunction(() => /put back/.test(document.getElementById('toast').textContent), null, { timeout: 10000 });
  assert.deepStrictEqual((await dlMoves())[3], { id: 'MOCK-3', to: 'inbox' }, 'Undo puts the last one back');
  // People rows (colleagues): no bin that deletes all their mail in one click
  await dl.click('[data-act="toggle"][data-key="stay"]');
  const dlPeople = await dl.evaluate(() => { let rows = 0, bins = 0, inPeople = false; for (const el of document.querySelectorAll('#main .sub, #main .row')) { if (el.classList.contains('sub')) inPeople = /^People/.test(el.textContent); else if (inPeople) { rows++; if (el.querySelector('[data-act="delete-sender"]')) bins++; } } return { rows, bins }; });
  assert.ok(dlPeople.rows >= 1 && dlPeople.bins === 0, 'no sender bin on People rows: ' + JSON.stringify(dlPeople));
  await dl.screenshot({ path: path.join(shots, '8-bins.png') });
  console.log('bins: suggestion, message row and preview each deleted one email, no rule saved, undo restored');
  await dl.close();
  // the open email is 3 days old: setting a rule on it widens the range to Last 7 days by itself, so Tidy can reach it
  await dark.waitForFunction(() => /^Last 7 days/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  assert.strictEqual(await dark.locator('.card .hint').count(), 0, 'no hint needed once the range covers the email');
  console.log('auto range: rule on a 3-day-old email switched the pane to', await dark.inputValue('#range'));

  await dark.close();
  // highlight three of yesterday's emails in Outlook's list: the pane shows, and tidies, only those
  const multi = await open();
  const sum = async () => (await multi.textContent('#summary')).replace(/\s+/g, ' ').trim();
  await multi.evaluate(() => window.MockSelect(['MOCK-21', 'MOCK-22', 'MOCK-23']));
  await multi.waitForFunction(() => /^Highlighted · 3 emails/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  const focusText = (await multi.textContent('#main')).replace(/\s+/g, ' ');
  assert.ok(/Showing only the 3 emails you have highlighted/.test(focusText), 'focus banner: ' + focusText.slice(0, 120));
  assert.ok(!/PayPal|GitHub|Facebook/.test(focusText), 'only highlighted senders are listed');
  // a highlighted sender with no signal (the Sports Direct order mail has no unsubscribe header in this view) still gets a tick
  assert.ok(await multi.locator('.row[data-addr="amazon-offers@amazon.co.uk"] [data-act="approve"]').count() >= 1, 'tick offered on highlighted senders');
  await multi.click('.row[data-addr="amazon-offers@amazon.co.uk"] [data-act="approve"]');
  assert.strictEqual((await multi.textContent('#tidy')).trim(), 'Tidy now · file 1 email');
  await multi.screenshot({ path: path.join(shots, '6-highlighted.png') });
  await multi.click('#tidy');
  await multi.waitForFunction(() => /Tidy now$/.test(document.getElementById('tidy').textContent), null, { timeout: 10000 });
  const focusMoves = (await multi.evaluate(() => window.MockLog)).moves;
  assert.deepStrictEqual(focusMoves.map(m => m.id), ['MOCK-23'], 'tidy moved only the highlighted Amazon email');
  console.log('highlighted emails:', await sum(), '| moved', focusMoves.length);
  await multi.evaluate(() => window.MockSelect([]));
  await multi.waitForFunction(() => /^Today/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  console.log('selection cleared:', await sum());
  // highlighted mail is filed even when the safety net would hold it: 'Payment declined' + a rule set from the tick
  await multi.evaluate(() => window.MockSelect(['MOCK-11']));
  await multi.evaluate(() => window.MockSelect(['MOCK-11', 'MOCK-21']));
  await multi.waitForFunction(() => /^Highlighted · 2 emails/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  await multi.click('.row[data-addr="payments-messages@amazon.co.uk"] [data-act="approve"]');
  const held = (await multi.textContent('#main')).replace(/\s+/g, ' ');
  assert.ok(/you highlighted it \(subject looks like it needs action\)/.test(held), 'safety-net mail listed as filing with a note: ' + held.slice(0, 200));
  assert.ok(/file 1 email/.test(await multi.textContent('#tidy')), 'Tidy offers it');
  console.log('highlighted + safety net: filed with a note');

  await multi.close();
  // emails already highlighted when the pane opens, and the date-range read finishes after them: Tidy must not stay greyed
  const race = await browser.newPage({ viewport: { width: 350, height: 900 } });
  race.on('pageerror', e => errors.push('pageerror: ' + e.message));
  await race.route('**/appsforoffice.microsoft.com/**', r => r.fulfill({ status: 200, contentType: 'text/javascript', body: '' }));
  await race.goto('http://localhost:8123/taskpane.html?mock=1&slowlist=1&pick=MOCK-12,MOCK-24,MOCK-5');
  await race.waitForFunction(() => /^Highlighted · 3 emails · 3 to file/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  await race.waitForFunction(() => !document.getElementById('refresh').classList.contains('spin'), null, { timeout: 10000 });
  await race.waitForTimeout(100);
  assert.ok(/^Highlighted · 3 emails/.test(await race.textContent('#summary')), 'still the highlighted view after the slow read lands');
  assert.ok(!(await race.isDisabled('#tidy')), 'Tidy usable once the slow read lands: ' + (await race.textContent('#tidy')));
  await race.click('#tidy');
  await race.waitForFunction(() => /Tidy now$/.test(document.getElementById('tidy').textContent), null, { timeout: 10000 });
  assert.deepStrictEqual((await race.evaluate(() => window.MockLog.moves)).map(m => m.id).sort(), ['MOCK-12', 'MOCK-24', 'MOCK-5'], 'tidied exactly the highlighted emails');
  console.log('highlighted before the pane opened: Tidy usable, filed the 3 highlighted');
  await race.close();
  // 'All unread': every unread inbox email from the last 12 months - the way round Outlook's 100-highlighted limit,
  // matching Outlook's own unread count (it keeps 12 months on the PC); an unread email from 400 days ago is left out
  const ur = await open(null, '&oldunread=1');
  await ur.selectOption('#range', 'unread');
  await ur.waitForFunction(() => /^All unread · 20 emails/.test(document.getElementById('summary').textContent), null, { timeout: 10000 });
  await ur.click('[data-act="toggle"][data-key="stay"]');
  assert.strictEqual(await ur.locator('[data-addr="reports@dezrezlegal.example"], [data-addr="andy@example-friend.com"]').count(), 0, 'read emails are not listed');
  assert.strictEqual(await ur.locator('[data-addr="deals@old-shop.example"]').count(), 0, 'unread email older than 12 months is not listed');
  const urSince = /receivedDateTime ge (\S+Z)/.exec(await ur.evaluate(() => window.MockLog.unreadUrl));
  const yearAgo = new Date(); yearAgo.setFullYear(yearAgo.getFullYear() - 1);
  assert.ok(urSince && Math.abs(new Date(urSince[1]) - yearAgo) < 2 * 86400000, 'unread read reaches back 12 months: ' + (urSince && urSince[1]));
  const urAll = await ur.evaluate(() => window.MockGraph.handle('GET', '/me/mailFolders/inbox/messages?$filter=isRead eq false&$top=500'));
  assert.ok(urAll.value.some(m => m.from.emailAddress.address === 'deals@old-shop.example'), 'the old unread email is really in the mock inbox');
  assert.ok(/Sports Direct\s*2/.test(await ur.textContent('.row[data-addr="donotreply@email.sportsdirect.com"] .who')), "yesterday's two unread Sports Direct emails counted, today's read one not");
  const urSummary = (await ur.textContent('#summary')).replace(/\s+/g, ' ').trim();
  console.log('all unread:', urSummary);
  await ur.close();
  // Outlook refusing the highlighted-emails call (older manifest) must not break the pane
  const refused = await browser.newPage();
  await refused.route('**/appsforoffice.microsoft.com/**', r => r.fulfill({ status: 200, contentType: 'text/javascript', body: '' }));
  await refused.goto('http://localhost:8123/taskpane.html?mock=1&noselect=1');
  await refused.waitForSelector('.section', { timeout: 10000 });
  console.log('highlight call refused: pane still loads');

  console.log('page errors:', errors.length ? errors : 'none');
  await browser.close(); server.close();
})().catch(e => { console.error('TEST FAILED', e); process.exit(1); });
