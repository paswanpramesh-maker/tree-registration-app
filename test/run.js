// Backend test: submissions in the field app's format, processed with mocked Google services.
const { ctx, sheets, mails, props } = require('./harness');
const assert = require('assert');
ctx.setup();
const img = Buffer.from('fake image').toString('base64');
function sub(uuid, muni, n, district = 'Morang', email = 'owner@example.com') {
  return JSON.stringify({
    _uuid: uuid, _submission_time: '2026-12-05T10:00:00Z', _source: 'web',
    user_phone: '9812345678', user_name: 'Ram', user_role: 'owner', user_email: email, pref_lang: 'ne',
    owner_name: 'Sita Devi', citizenship_no: '12-34-567', province: 'Koshi', district, municipality: muni, ward: '3', kitta_no: '145',
    area_value: '2', area_unit: 'kattha', area_ha: 0.0677,
    doc_citizenship: 'doc_citizenship_cz.jpg', doc_lalpurja: 'doc_lalpurja_lp.jpg',
    boundary: [[26.66, 87.43], [26.66, 87.4306], [26.6605, 87.4306], [26.6605, 87.43]].map(p => ({ bp_point: p[0] + ' ' + p[1] + ' 80 4', bp_src: 'gps' })),
    trees: Array.from({ length: n }, (_, i) => ({ tree_point: (26.6602 + i * 1e-5) + ' 87.4303 80 3', tree_src: i ? 'gps' : 'map',
      species: i % 2 ? 'shorea_robusta' : 'other', species_other: 'Kimbu', size_type: 'girth', size_value: '94.2', size_unit: 'cm',
      dbh_cm: '29.98', height_value: '15', height_unit: 'm', height_m: '15' })),
    consent: 'agree', final_email: email,
    _attachments: [{ filename: 'doc_citizenship_cz.jpg', mimetype: 'image/jpeg', data_base64: img }, { filename: 'doc_lalpurja_lp.jpg', mimetype: 'image/jpeg', data_base64: img }],
  });
}
const key = props.WEBFORM_KEY;
assert(key, 'WEBFORM_KEY created');
assert(ctx.doPost({ parameter: { key: 'bad' }, postData: { contents: '{}' } }).s.includes('unauthorised'));
ctx.doPost({ parameter: { key }, postData: { contents: sub('u1', 'belbari', 3) } });
ctx.doPost({ parameter: { key }, postData: { contents: sub('u2', 'Belbari', 2) } });
ctx.doPost({ parameter: { key }, postData: { contents: sub('u3', 'Biratnagar', 2) } });   // same initials MB
ctx.doPost({ parameter: { key }, postData: { contents: sub('u1', 'belbari', 3) } });       // duplicate
ctx.doPost({ parameter: { key }, postData: { contents: sub('u4', 'Damak', 1, 'Jhapa') } });
ctx.processQueue();
console.log(sheets.Log.rows.slice(1).map(r => r[1] + ' ' + r[3]).join('\n'));
const H = sheets.Trees.rows[0], col = n => H.indexOf(n);
const ids = sheets.Trees.rows.slice(1).map(r => r[0]);
console.log('IDs', ids.join(' '));
assert.deepStrictEqual(ids, ['MB-0001', 'MB-0002', 'MB-0003', 'MB-0004', 'MB-0005', 'MBi-0001', 'MBi-0002', 'JD-0001']);
assert.strictEqual(sheets.Submissions.rows.length, 5);
const t = sheets.Trees.rows[1];
console.log('tree row', H.map((h, i) => h + '=' + t[i]).slice(7, 28).join(' | '));
assert.strictEqual(t[col('Inside boundary')], 'Yes');
assert.strictEqual(t[col('UTM zone')], '45N');
assert(Math.abs(t[col('UTM easting')] - require('../web/geo.js').toUTM(26.6602, 87.4303).easting) < 0.1 && Math.abs(t[col('UTM northing')] - require('../web/geo.js').toUTM(26.6602, 87.4303).northing) < 0.1, 'UTM ' + t[col('UTM easting')] + ' ' + t[col('UTM northing')]);
assert.strictEqual(t[col('Location source')], 'map');
assert.strictEqual(t[col('Boundary points (lon lat)')], H.length && t[H.length - 1]);
const s = sheets.Submissions.rows[1]; console.log('GPS area ha', s[22], 'declared', s[21], 'vol', s[26], 'email', s[30]);
console.log('mails', mails.length, mails[0].subj, mails[0].opt.attachments.map(a => a.name).join(', '));
assert.strictEqual(mails.length, 4);
const d = ctx.getDashboardData(props.DASHBOARD_KEY);
assert(!JSON.stringify(d).includes('Sita') && !JSON.stringify(d).includes('12-34-567'));
console.log('dashboard trees', d.trees.length, 'parcels', d.parcels.length, '| geojson features', ctx.buildMasterGeoJSON_().features.length);
console.log('ALL TESTS PASSED');
