const { ctx, sheets, mails, props } = require('./harness');
const assert = require('assert');
ctx.setup();
function sub(uuid, muni, n, district = 'Morang', email = 'owner@example.com') {
  const s = { _id: 1, _uuid: uuid, _submission_time: '2026-12-04T10:00:00', 'login/user_phone': '9812345678', 'login/user_name': 'Ram',
    'login/user_role': 'owner', 'login/user_email': email, 'login/pref_lang': 'ne', 'owner/owner_name': 'Sita Devi', 'owner/citizenship_no': '12-34-567',
    'owner/province': 'Koshi', 'owner/district': district, 'owner/municipality': muni, 'owner/ward': '3', 'owner/kitta_no': '145',
    'owner/area_value': '2', 'owner/area_unit': 'kattha', 'owner/area_ha': '0.0677',
    'documents/doc_citizenship': 'cz.jpg', 'documents/doc_lalpurja': 'lp.jpg',
    'boundary_grp/boundary': [[26.66, 87.43], [26.66, 87.4306], [26.6605, 87.4306], [26.6605, 87.43]].map(p => ({ 'boundary_grp/boundary/bp_point': p[0] + ' ' + p[1] + ' 80 4' })),
    'trees_grp/trees': Array.from({ length: n }, (_, i) => ({ 'trees_grp/trees/tree_point': (26.6602 + i * 1e-5) + ' 87.4303 80 3', 'trees_grp/trees/species': i % 2 ? 'shorea_robusta' : 'other',
      'trees_grp/trees/species_other': 'Kimbu', 'trees_grp/trees/size_type': 'girth', 'trees_grp/trees/size_value': '94.2', 'trees_grp/trees/size_unit': 'cm',
      'trees_grp/trees/dbh_cm': '29.98', 'trees_grp/trees/height_value': '15', 'trees_grp/trees/height_unit': 'm', 'trees_grp/trees/height_m': '15' })),
    'consent_grp/consent': 'agree', 'consent_grp/final_email': email,
    _attachments: [{ filename: 'u/attachments/x/cz.jpg', download_url: 'https://kf/att/cz.jpg' }, { filename: 'u/attachments/x/lp.jpg', download_url: 'https://kf/att/lp.jpg' }] };
  return JSON.stringify(s);
}
const key = props.WEBHOOK_KEY;
// unauthorised
assert(ctx.doPost({ parameter: { key: 'bad' }, postData: { contents: '{}' } }).s.includes('unauthorised'));
ctx.doPost({ parameter: { key }, postData: { contents: sub('u1', 'belbari', 3) } });
ctx.doPost({ parameter: { key }, postData: { contents: sub('u2', 'Belbari', 2) } });
ctx.doPost({ parameter: { key }, postData: { contents: sub('u3', 'Biratnagar', 2) } });   // same initials MB
ctx.doPost({ parameter: { key }, postData: { contents: sub('u1', 'belbari', 3) } });       // duplicate
ctx.doPost({ parameter: { key }, postData: { contents: sub('u4', 'Damak', 1, 'Jhapa') } });
ctx.processQueue();
const log = sheets.Log.rows.slice(1).map(r => r[1] + ' ' + r[3]); console.log(log.join('\n'));
const ids = sheets.Trees.rows.slice(1).map(r => r[0]);
console.log('IDs', ids.join(' '));
assert.deepStrictEqual(ids, ['MB-0001', 'MB-0002', 'MB-0003', 'MB-0004', 'MB-0005', 'MBi-0001', 'MBi-0002', 'JD-0001']);
assert.strictEqual(sheets.Submissions.rows.length, 5);
const t = sheets.Trees.rows[1]; console.log('tree row', t.slice(7, 23).join(' | '));
assert.strictEqual(t[22], 'Yes');
const s = sheets.Submissions.rows[1]; console.log('GPS area ha', s[22], 'declared', s[21], 'vol', s[26], 'email', s[30]);
console.log('mails', mails.length, mails[0].subj, mails[0].opt.attachments.map(a => a.name).join(', '));
assert.strictEqual(mails.length, 4);
const d = ctx.getDashboardData(props.DASHBOARD_KEY);
console.log('dashboard trees', d.trees.length, 'parcels', d.parcels.length, JSON.stringify(d.trees[0]));
assert(!JSON.stringify(d).includes('Sita') && !JSON.stringify(d).includes('12-34-567'));
const g = ctx.buildMasterGeoJSON_(); console.log('geojson features', g.features.length);
console.log('ALL TESTS PASSED');
