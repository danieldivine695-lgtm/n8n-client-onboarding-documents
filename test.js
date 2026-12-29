// Runs the Code steps and key expressions inside workflow.json on sample data with mocked API answers. Run: npm test
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const { DateTime } = require('luxon');

const AsyncFunction = Object.getPrototypeOf(async function () {}).constructor;
const load = () => JSON.parse(fs.readFileSync(path.join(__dirname, 'workflow.json'), 'utf8'));
let $now;
const answer = (data) => ({ json: { type: 'message', stop_reason: 'end_turn', content: [{ type: 'thinking', thinking: '' }, { type: 'text', text: JSON.stringify(data) }] } });
const apiError = { json: { error: { message: 'overloaded' } } };

function checkWiring(wf) {
  const names = new Set(wf.nodes.map((n) => n.name));
  assert.equal(names.size, wf.nodes.length, wf.name + ': duplicate node names');
  for (const [from, c] of Object.entries(wf.connections)) {
    assert.ok(names.has(from), wf.name + ': unknown source ' + from);
    c.main.flat().forEach((t) => assert.ok(names.has(t.node), wf.name + ': unknown target ' + t.node));
  }
  const fed = new Set(Object.values(wf.connections).flatMap((c) => c.main.flat().map((t) => t.node)));
  wf.nodes.filter((n) => !/Trigger$|\.webhook$|\.manualTrigger$|\.stickyNote$/.test(n.type) && !n.type.endsWith('scheduleTrigger') && !n.type.endsWith('telegramTrigger'))
    .forEach((n) => assert.ok(fed.has(n.name), wf.name + ': ' + n.name + ' has no input'));
  wf.nodes.filter((n) => n.type.endsWith('.code')).forEach((n) => new AsyncFunction('$', '$input', '$json', '$now', n.parameters.jsCode));
  assert.equal(new Set(wf.nodes.map((n) => n.id)).size, wf.nodes.length, wf.name + ': duplicate node ids');
  wf.nodes.filter((n) => n.type.endsWith('.httpRequest') && n.parameters.authentication).forEach((n) => assert.ok(n.credentials, n.name + ' has no credential'));
  assert.ok(!/demo/i.test(wf.name), 'workflow name must not say demo');
  assert.ok(!/demo/i.test(JSON.stringify(wf.nodes.map((n) => n.name))), 'node names must not say demo');
  assert.equal(wf.active, false);
}

async function run(wf, name, input, ctx, pairs = {}) {
  const n = wf.nodes.find((x) => x.name === name);
  assert.ok(n, 'no node ' + name);
  const fn = new AsyncFunction('$', '$input', '$json', '$now', n.parameters.jsCode);
  const self = { helpers: {
    getBinaryDataBuffer: async (i, key) => Buffer.from(input[i].binary[key].data, 'base64'),
    prepareBinaryData: async (buf, fileName, mimeType) => ({ data: buf.toString('base64'), fileName, mimeType }),
  } };
  const accessor = (i) => (node) => {
    const out = ctx[node];
    const pick = (k) => (pairs[node] ? pairs[node][k] : (out || [])[k]);
    return { all: () => out || [], first: () => (out || [])[0], isExecuted: !!out, item: pick(i), itemMatching: pick };
  };
  const $input = { all: () => input, first: () => input[0], item: input[0] };
  let out;
  if (n.parameters.mode === 'runOnceForEachItem') {
    out = [];
    for (let i = 0; i < input.length; i++) {
      const one = { ...$input, item: input[i] };
      out.push(await fn.call(self, accessor(i), one, input[i].json, $now));
    }
  } else {
    out = await fn.call(self, accessor(0), $input, undefined, $now);
  }
  ctx[name] = out;
  return out;
}

function expr(wf, name, key, item, ctx, i = 0) {
  const n = wf.nodes.find((x) => x.name === name);
  const raw = key.split('.').reduce((o, k) => o[k], n.parameters);
  assert.ok(raw.startsWith('='), name + '.' + key + ' is not an expression');
  const $ = (node) => ({ first: () => ctx[node][0], all: () => ctx[node], item: ctx[node][i], isExecuted: !!ctx[node] });
  return raw.slice(1).replace(/\{\{([\s\S]+?)\}\}/g, (_, js) => {
    const v = new Function('$', '$json', '$now', 'return (' + js + ');')($, item.json, $now);
    return typeof v === 'string' ? v : JSON.stringify(v);
  });
}
const J = (o) => ({ json: o });

let passed = 0;
const test = async (title, fn) => { await fn(); passed++; console.log('ok  ' + title); };

(async () => {
  const wf = load();
  checkWiring(wf);
  $now = DateTime.fromISO('2026-12-28T09:00:00', { zone: 'Australia/Melbourne' });
  const ctx = {};
  const quoteBody = { quote_number: 'q-24117', site_address: '14 Albert St, Brunswick VIC 3056', client_name: 'Priya Natarajan', client_company: '', client_email: 'Priya.N@example.com',
    client_phone: '0412 555 019', job_type: 'demolition_and_asbestos', client_is_owner: true, start_date_requested: '2027-01-18' };
  const pdf = (t) => ({ json: {}, binary: { data: { data: Buffer.from('%PDF-1.7 ' + t).toString('base64'), mimeType: 'application/pdf', fileName: t } } });
  await test('onboarding: an accepted quote opens a SharePoint folder and sends the welcome pack', async () => {
    ctx['Quote accepted'] = [J({ body: quoteBody })];
    const s = (await run(wf, 'Settings', [], ctx))[0].json;
    assert.equal(s.EVENT, 'accepted');
    assert.equal(s.TODAY, '2026-12-28');
    const q = (await run(wf, 'Read quote', [], ctx))[0].json;
    assert.equal(q.ok, true);
    assert.equal(q.project.quote_number, 'Q-24117');
    assert.equal(q.project.client_email, 'priya.n@example.com');
    assert.equal(q.folder_name, 'Q-24117 - 14 Albert St, Brunswick VIC 3056');
    assert.equal(q.required.length, 7);
    assert.equal(expr(wf, 'SharePoint: create folder', 'url', J(q), ctx), 'https://graph.microsoft.com/v1.0/sites/add-sharepoint-site-id/drive/root:/Projects:/children');
    assert.deepEqual(JSON.parse(expr(wf, 'SharePoint: create folder', 'jsonBody', J(q), ctx)),
      { name: 'Q-24117 - 14 Albert St, Brunswick VIC 3056', folder: {}, '@microsoft.graph.conflictBehavior': 'rename' });
    const pack = await run(wf, 'Pack files', [J({ statusCode: 201, body: { id: 'F01', name: 'Q-24117 - 14 Albert St, Brunswick VIC 3056',
      webUrl: 'https://tenant.sharepoint.com/sites/projects/Shared%20Documents/Projects/Q-24117' } })], ctx);
    assert.equal(pack.length, 3);
    assert.equal(pack[0].json.folder.ok, true);
    assert.equal(expr(wf, 'SharePoint: pack file', 'url', pack[1], ctx), 'https://graph.microsoft.com/v1.0/sites/add-sharepoint-site-id/drive/items/add-sharepoint-item-id-2/content');
    const w = (await run(wf, 'Welcome email', [pdf('info'), pdf('contract'), pdf('access')], ctx))[0].json;
    assert.equal(w.ok, true);
    const m = w.email.message;
    assert.equal(m.toRecipients[0].emailAddress.address, 'priya.n@example.com');
    assert.equal(m.attachments.length, 3);
    assert.equal(m.attachments[1].name, 'Demolition and removal contract.pdf');
    assert.equal(Buffer.from(m.attachments[1].contentBytes, 'base64').toString(), '%PDF-1.7 contract');
    assert.match(m.subject, /^Q-24117: welcome pack and the documents we need/);
    assert.match(m.body.content, /^Hi Priya,/);
    assert.match(m.body.content, /- Asbestos register or hazardous materials survey \(from a licensed assessor\)/);
    assert.equal(w.row.status, 'awaiting_documents');
    assert.equal(w.row.folder_id, 'F01');
    const bad = await run(wf, 'Pack files', [J({ statusCode: 403, body: { error: { message: 'Access denied' } } })], { ...ctx });
    assert.equal(bad[0].json.folder.ok, false);
    assert.match((await run(wf, 'Folder problem', bad, { ...ctx }))[0].json.teams.body.content, /HTTP 403 "Access denied"/);
    const w2 = (await run(wf, 'Welcome email', [pdf('info'), J({ error: { message: 'itemNotFound' } }), pdf('access')], { ...ctx }))[0].json;
    assert.equal(w2.ok, false);
    assert.match(w2.teams.body.content, /Demolition and removal contract\.pdf/);
    const sent = (await run(wf, 'Welcome sent', [J({ statusCode: 202, body: '' })], ctx))[0].json;
    assert.equal(sent.row.quote_number, 'Q-24117');
    assert.match(sent.teams.body.content, /New project Q-24117, 14 Albert St/);
    const failed = (await run(wf, 'Welcome sent', [J({ statusCode: 401, body: {} })], { ...ctx }))[0].json;
    assert.equal(failed.row, null);
    const inv = (await run(wf, 'Read quote', [], { ...ctx, 'Quote accepted': [J({ body: { quote_number: '', client_email: 'nope', job_type: 'roofing', site_address: '' } })] }))[0].json;
    assert.equal(inv.ok, false);
    assert.equal(inv.problems.length, 4);
  });
  const ictx = {};
  await test('onboarding: client emails are matched to projects and each readable file goes to Claude', async () => {
    assert.equal((await run(wf, 'Settings', [], ictx))[0].json.EVENT, 'inbox');
    const project = Object.assign({ id: 3 }, ctx['Welcome email'][0].json.row);
    const project2 = { id: 4, quote_number: 'Q-24090', site_address: '3 Mill Rd, Footscray VIC 3011', client_name: 'Tom Becker', client_email: 'tom@becker-builds.example',
      client_phone: '0400 555 111', job_type: 'asbestos_removal', required: JSON.stringify(['signed_contract', 'site_access', 'asbestos_register', 'deposit_remittance']),
      received: JSON.stringify({ signed_contract: { file: 'a.pdf', on: '2026-12-20' }, site_access: { file: 'b.pdf', on: '2026-12-20' }, asbestos_register: { file: 'c.pdf', on: '2026-12-22' } }),
      issues: '[]', folder_id: 'F02', folder_url: 'https://tenant.sharepoint.com/sites/projects/Shared%20Documents/Projects/Q-24090', status: 'awaiting_documents', chases_sent: '1', last_contact_on: '2026-12-22' };
    const b64 = (t) => Buffer.from(t).toString('base64');
    const att = (name, type, size, extra = {}) => Object.assign({ '@odata.type': '#microsoft.graph.fileAttachment', name, contentType: type, size, isInline: false, contentBytes: b64('file ' + name) }, extra);
    ictx['Outlook: new attachments'] = [J({ value: [
      { id: 'm1', subject: 'RE: Q-24117: welcome pack and the documents we need', from: { emailAddress: { address: 'priya.n@example.com' } },
        attachments: [att('Contract signed.pdf', 'application/pdf', 480000), att('rates notice.jpg', 'image/jpeg', 950000), att('image001.png', 'image/png', 4200, { isInline: true }),
          att('logo.png', 'image/png', 9000), att('site plan.docx', 'application/octet-stream', 120000)] },
      { id: 'm2', subject: 'deposit', from: { emailAddress: { address: 'Tom@becker-builds.example' } }, attachments: [att('Remittance 24090.pdf', 'application/pdf', 60000)] },
      { id: 'm3', subject: 'Invoice from your supplier', from: { emailAddress: { address: 'accounts@supplier.example' } }, attachments: [att('INV-77.pdf', 'application/pdf', 40000)] },
      { id: 'm4', subject: 'Thanks!', from: { emailAddress: { address: 'tom@becker-builds.example' } }, attachments: [att('sig.png', 'image/png', 3000)] },
    ] })];
    ictx['Open projects'] = [J(project), J(project2)];
    const items = await run(wf, 'Match attachments', [], ictx);
    assert.deepEqual(items.map((i) => i.json.f.file_name), ['Contract signed.pdf', 'rates notice.jpg', 'site plan.docx', 'Remittance 24090.pdf']);
    assert.equal(items[0].json.f.quote_number, 'Q-24117');
    assert.equal(items[3].json.f.quote_number, 'Q-24090');
    assert.equal(items[0].json.request.messages[0].content[0].type, 'document');
    assert.equal(items[1].json.request.messages[0].content[0].type, 'image');
    assert.match(items[0].json.request.messages[0].content[1].text, /quote Q-24117, site 14 Albert St/);
    assert.equal(items[2].json.request, null);
    assert.equal(items[0].binary.data.fileName, 'Contract signed.pdf');
    assert.ok(!('base64' in items[0].json.f), 'file bytes travel as binary, not in the JSON');
    const un = await run(wf, 'Unmatched emails', ictx['Open projects'], ictx);
    assert.deepEqual(un.map((u) => u.json.message_id), ['m3', 'm4']);
    assert.equal(un[0].json.patch.flag.flagStatus, 'flagged');
    assert.match(un[0].json.teams.body.content, /did not match an open project: <b>Invoice from your supplier<\/b>/);
    assert.equal(un[1].json.teams, null);
  });
  await test('onboarding: signed documents are filed, problems are explained, and finished projects go to Teams', async () => {
    const items = ictx['Match attachments'];
    const good = { doc_type: 'signed_contract', signed: true, readable: true, matches_site: true, issues: [], summary: 'Demolition contract for 14 Albert St, signed and dated on all 6 pages' };
    const rates = { doc_type: 'owner_consent', signed: null, readable: true, matches_site: false, issues: [], summary: 'Council rates notice for 16 Albert St' };
    const remit = { doc_type: 'deposit_remittance', signed: null, readable: true, matches_site: true, issues: [], summary: 'Bank transfer receipt, reference Q-24090' };
    const checked = await run(wf, 'Check document', [answer(good), answer(rates), answer(remit)], ictx, { 'Match attachments': [items[0], items[1], items[3]] });
    assert.equal(checked[0].json.accepted, true);
    assert.equal(checked[0].json.upload_name, 'Signed contract - Contract signed.pdf');
    assert.equal(checked[0].binary.data.fileName, 'Contract signed.pdf');
    assert.equal(checked[1].json.accepted, false);
    assert.match(checked[1].json.issues[0], /does not match this project/);
    assert.equal(checked[1].json.upload_name, 'CHECK - Owner consent or proof of ownership - rates notice.jpg');
    const unsigned = await run(wf, 'Check document', [answer({ ...good, signed: false, issues: ['page 4 is missing the client initials'] })], { ...ictx }, { 'Match attachments': [items[0]] });
    assert.match(unsigned[0].json.issues[0], /not signed and dated/);
    assert.equal(unsigned[0].json.accepted, false);
    const other = await run(wf, 'Other file', [items[2]], ictx);
    assert.equal(other[0].json.upload_name, 'CHECK - site plan.docx');
    const all = [...checked, ...other];
    ictx['All attachments'] = all;
    assert.equal(expr(wf, 'SharePoint: upload', 'url', all[0], ictx),
      'https://graph.microsoft.com/v1.0/sites/add-sharepoint-site-id/drive/items/F01:/Signed%20contract%20-%20Contract%20signed.pdf:/content');
    const uploads = all.map((a, i) => J({ id: 'up' + i, name: a.json.upload_name }));
    const ups = await run(wf, 'Project updates', uploads, ictx);
    const u1 = ups.find((u) => u.json.quote_number === 'Q-24117').json;
    assert.deepEqual(Object.keys(JSON.parse(u1.row.received)), ['signed_contract']);
    assert.equal(u1.row.status, 'awaiting_documents');
    assert.equal(u1.complete, false);
    assert.match(u1.ack.comment, /we have received and filed: Signed contract\./);
    assert.match(u1.ack.comment, /We could not accept rates notice\.jpg: the address or quote number does not match this project\./);
    assert.match(u1.ack.comment, /We could not accept site plan\.docx: we cannot open this file type/);
    assert.match(u1.ack.comment, /Still needed:\n- Site access and induction form/);
    assert.deepEqual(u1.message_ids, ['m1']);
    assert.equal(u1.teams, null);
    const u2 = ups.find((u) => u.json.quote_number === 'Q-24090').json;
    assert.equal(u2.complete, true);
    assert.equal(u2.row.status, 'complete');
    assert.equal(u2.row.completed_on, '2026-12-28');
    assert.match(u2.teams.body.content, /Q-24090, 3 Mill Rd, Footscray VIC 3011<\/b>: all documents are in\. Ready to schedule\./);
    assert.match(u2.ack.comment, /^Hi Tom,[\s\S]*That is everything we need/);
    const ups2 = await run(wf, 'Project updates', uploads.map((u, i) => (i === 2 ? J({ error: { message: 'timeout' } }) : u)), { ...ictx });
    assert.ok(!ups2.some((u) => u.json.quote_number === 'Q-24090'), 'a failed upload leaves the email unread for the next run');
    assert.match(ups2[ups2.length - 1].json.teams.body.content, /upload failed for 1 client email/);
    const down = await run(wf, 'Check document', [apiError], { ...ictx }, { 'Match attachments': [items[0]] });
    assert.equal(down[0].json.review, true);
    const ups3 = await run(wf, 'Project updates', [J({ id: 'x' })], { ...ictx, 'All attachments': down });
    assert.match(ups3[0].json.ack.comment, /We have received Contract signed\.pdf and our team will check it shortly\./);
    assert.ok(!/could not accept/.test(ups3[0].json.ack.comment), 'the client is not told a file was rejected when the check did not run');
    assert.match(ups3[0].json.teams.body.content, /please check by hand: CHECK - Contract signed\.pdf/);
    const read = await run(wf, 'Emails done', ups, ictx);
    assert.deepEqual(read.map((r) => r.json.message_id).sort(), ['m1', 'm2']);
    assert.equal(expr(wf, 'Outlook: reply to client', 'url', J(u1.ack), ictx), 'https://graph.microsoft.com/v1.0/me/messages/m1/reply');
    const teams = await run(wf, 'Teams messages', ups, ictx);
    assert.equal(teams.length, 1);
    assert.equal(expr(wf, 'Teams: post', 'url', teams[0], ictx), 'https://graph.microsoft.com/v1.0/teams/add-team-id/channels/add-channel-id/messages');
  });
  await test('onboarding: reminders every 2 days name every missing document; after 3 the team is asked to call', async () => {
    const cctx = { 'Every weekday at 9': [J({})] };
    assert.equal((await run(wf, 'Settings', [], cctx))[0].json.EVENT, 'chase');
    const s = cctx.Settings[0].json;
    const base = ictx['Open projects'][0].json;
    const rows = [
      J({ ...base, last_contact_on: '2026-12-24', chases_sent: '0' }),
      J({ ...base, quote_number: 'Q-24101', last_contact_on: '2026-12-27', chases_sent: '0' }),
      J({ ...base, quote_number: 'Q-23988', client_phone: '0400 555 777', last_contact_on: '2026-12-21', chases_sent: '3' }),
      J({ ...base, quote_number: 'Q-23901', status: 'complete', last_contact_on: '2026-12-01' }),
    ];
    cctx['Projects to chase'] = rows;
    const ch = await run(wf, 'Chases', rows, cctx);
    assert.equal(ch.length, 1);
    assert.equal(ch[0].json.c.chase_no, 1);
    assert.match(ch[0].json.request.messages[0].content[0].text, /Reminder number: 1\nQuote: Q-24117[\s\S]*Still missing:\n- Signed contract/);
    const esc = await run(wf, 'Escalations', rows, cctx);
    assert.equal(esc.length, 1);
    assert.equal(esc[0].json.row.status, 'needs_call');
    assert.match(esc[0].json.teams.body.content, /Call needed: Q-23988[\s\S]*0400 555 777/);
    const missing = ch[0].json.c.missing.map((k) => s.DOCS[k].label);
    const good = { subject: 'Q-24117: a few documents still to come', body: 'Hi Priya,\n\nThanks again for choosing us. Before we can lock in your start date we still need:\n' +
      missing.map((l) => '- ' + l).join('\n') + '\n\nJust reply to this email with them attached.\n\n' + s.SIGNATURE };
    const wrong = { ...good, body: good.body.replace('- Site plan or survey\n', '') + '\nLate documents may incur a cancellation fee.' };
    const checked = await run(wf, 'Check chase', [answer(good), answer(wrong)], cctx, { Chases: [ch[0], ch[0]] });
    assert.equal(checked[0].json.ok, true);
    assert.equal(checked[0].json.email.message.toRecipients[0].emailAddress.address, 'priya.n@example.com');
    assert.equal(checked[1].json.ok, false);
    assert.ok(checked[1].json.problems.some((p) => /Site plan or survey is not listed/.test(p)));
    assert.ok(checked[1].json.problems.some((p) => /cancellation/.test(p)));
    const sent = await run(wf, 'Reminder sent', [J({ statusCode: 202 })], cctx, { 'Check chase': [checked[0]] });
    assert.deepEqual(sent[0].json.row, { quote_number: 'Q-24117', chases_sent: '1', last_contact_on: '2026-12-28' });
    const held = await run(wf, 'Chase held', [checked[1]], cctx);
    assert.match(held[0].json.teams.body.content, /held back by the checker/);
    const chaseRows = await run(wf, 'Chase rows', [...sent, ...esc], cctx);
    assert.equal(chaseRows.length, 2);
  });

  await test('the workflow file is wired correctly, switched off and holds no saved credential', () => {
    const wf = require('./workflow.json');
    const names = new Set(wf.nodes.map((n) => n.name));
    assert.equal(names.size, wf.nodes.length, 'step names are unique');
    assert.equal(wf.active, false);
    for (const [from, outputs] of Object.entries(wf.connections)) {
      assert.ok(names.has(from), 'unknown step ' + from);
      for (const target of outputs.main.flat()) assert.ok(names.has(target.node), 'unknown step ' + target.node);
    }
    for (const n of wf.nodes) for (const c of Object.values(n.credentials || {})) assert.equal(c.id, null, n.name + ' carries a saved credential');
  });

  console.log('\n' + passed + ' tests passed');
})().catch((e) => { console.error(e); process.exit(1); });
