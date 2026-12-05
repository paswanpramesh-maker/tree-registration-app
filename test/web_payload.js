// Feeds a payload captured from the web field app through the backend (mocked Google services).
const { ctx, sheets, mails, props } = require('./harness');
const assert = require('assert');
const body = require('fs').readFileSync(process.argv[2], 'utf8');
ctx.setup();
assert(ctx.doPost({ parameter: { key: props.WEBFORM_KEY }, postData: { contents: body } }).s.includes('"ok":true'));
ctx.processQueue();
console.log(sheets.Log.rows.slice(1).map(r => r[1] + ' ' + r[3]).join('\n'));
const ids = sheets.Trees.rows.slice(1).map(r => r[0] + ' ' + r[8] + ' ' + r[18] + ' inside=' + r[22]);
console.log(ids.join('\n'));
assert(ids.length > 0);
assert.strictEqual(mails.length, 1);
console.log('mail to', mails[0].to, '|', mails[0].opt.attachments.map(a => a.name).join(', '));
console.log('WEB PAYLOAD TEST PASSED');
