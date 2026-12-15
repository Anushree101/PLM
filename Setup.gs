/* Run setup() ONCE from the editor. It wipes and rebuilds all tabs (re-running resets the demo data). */
const USERS = [
  ['designer@berrylush.test', 'Aarohi (Designer)', 'Designer', ''],
  ['hod@berrylush.test', 'Meera (Head of Design)', 'Head of Design', ''],
  ['production@berrylush.test', 'Rohan (Production lead)', 'Production', ''],
  ['finance@berrylush.test', 'Kavya (Finance)', 'Finance', ''],
  ['founder@berrylush.test', 'Founder', 'Founder', ''],
  ['growth@berrylush.test', 'Isha (Growth)', 'Growth', '']
];
// id|name|category|fabric|priority|stage|in-stage-since|target launch|target cost|COGS|vendor|status|trend source|30-day sell-through %
const SEED = [
  'SS27-001|Rosa midi dress|Dress|Viscose georgette|Hero|Sample approval|2026-12-02|2027-02-15|650|690|Vendor X|Active|Pinterest|',
  'SS27-002|Ivy jumpsuit|Jumpsuit|Rayon crepe|Core|In production|2026-11-20|2027-02-15|520|515|Vendor Y|Active|Google Trends|',
  'SS27-003|Luna co-ord set|Co-ord|Cotton poplin|Test|Costing approval|2026-12-08|2027-03-15|580|720|Vendor X|Active|Competitor|',
  'SS27-004|Peony A-line skirt|Skirt|Linen blend|Core|Design brief|2026-12-10||750|||Active|Pinterest|',
  'SS27-005|Camille wrap dress|Dress|Satin|Hero|Idea|2026-12-11|2027-03-01||||Active|Google Trends|',
  'SS27-006|Sienna tiered skirt|Skirt|Cotton voile|Core|Idea|2026-12-09|2027-03-15||||Active|Competitor|',
  'SS27-007|Aria off-shoulder top|Top|Crepe|Test|Design brief|2026-12-05|2027-02-28|450|||Active|Pinterest|',
  'SS27-008|Willow smocked dress|Dress|Cotton|Core|Brief approval|2026-12-09|2027-03-01|600|||Active|Pinterest|',
  'SS27-009|Daisy puff-sleeve top|Top|Poplin|Core|Sampling|2026-11-24|2027-02-20|420||Vendor Z|Active|Google Trends|',
  'SS27-010|Margot shirt dress|Dress|Linen blend|Hero|Sampling|2026-12-04|2027-02-25|780||Vendor X|Active|Competitor|',
  'SS27-011|Nova culottes|Bottomwear|Tencel|Test|Sample approval|2026-12-07|2027-03-10|540||Vendor Y|Active|Google Trends|',
  'SS27-012|Iris pleated trousers|Bottomwear|Crepe|Core|Costing|2026-12-06|2027-03-05|620|605|Vendor Z|Active|Pinterest|',
  'SS27-013|Poppy knit bodycon|Dress|Knit|Core|Costing|2026-12-10|2027-02-18|560||Vendor Y|Active|Competitor|',
  'SS27-014|Lila halter jumpsuit|Jumpsuit|Rayon|Hero|Costing approval|2026-12-09|2027-02-12|820|845|Vendor X|Active|Pinterest|',
  'SS27-015|Jade wide-leg pants|Bottomwear|Linen|Core|PO|2026-12-07|2027-02-10|600|585|Vendor Z|Active|Google Trends|',
  'SS27-016|Hazel tie-front top|Top|Cotton|Core|In production|2026-11-10|2026-12-28|380|395|Vendor Y|Active|Competitor|',
  'SS27-017|Ruby knit skirt|Skirt|Knit|Test|QC|2026-12-08|2027-01-25|480|470|Vendor Z|Active|Pinterest|',
  'SS27-018|Tulip maxi dress|Dress|Georgette|Hero|Ready to launch|2026-12-10|2026-12-20|690|675|Vendor X|Active|Google Trends|',
  'SS27-019|Sage linen set|Co-ord|Linen|Core|Sampling|2026-11-28|2027-03-01|700||Vendor Y|On hold|Competitor|',
  'SS27-020|Fern midi skirt|Skirt|Rayon|Test|Sampling|2026-12-01|2027-02-20|500||Vendor Z|Rejected|Pinterest|',
  'SS27-021|Opal slip dress|Dress|Satin|Hero|Costing approval|2026-12-03|2027-02-14|720|700|Vendor X|Active|Competitor|',
  'SS27-022|Blossom crop top|Top|Cotton|Test|Idea|2026-11-30|2027-03-20||||On hold|Google Trends|',
  'AW26-001|Cleo corset dress|Dress|Satin|Hero|Live|2026-10-05|2026-10-05|700|690|Vendor X|Live|Pinterest|78',
  'AW26-002|Maya wrap top|Top|Crepe|Core|Live|2026-10-12|2026-10-12|400|385|Vendor Y|Live|Google Trends|64',
  'AW26-003|Zoe cargo pants|Bottomwear|Twill|Core|Live|2026-10-20|2026-10-20|640|660|Vendor Z|Live|Competitor|71',
  'AW26-004|Nina knit dress|Dress|Knit|Test|Live|2026-11-02|2026-11-02|560|590|Vendor Y|Live|Google Trends|38',
  'AW26-005|Tara pleated skirt|Skirt|Georgette|Core|Live|2026-11-09|2026-11-09|520|505|Vendor X|Live|Pinterest|66',
  'AW26-006|Veda satin jumpsuit|Jumpsuit|Satin|Hero|Live|2026-11-16|2026-11-16|860|870|Vendor X|Live|Competitor|45'
];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), P = PropertiesService.getScriptProperties();
  ss.setSpreadsheetTimeZone(TZ); P.setProperty('DB', ss.getId()); _ss = ss;
  Object.keys(SHEETS).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n); s.clear();
    s.getRange(1, 1, 1, SHEETS[n].length).setValues([SHEETS[n]]).setFontWeight('bold').setBackground('#8E2A5B').setFontColor('#ffffff'); s.setFrozenRows(1);
  });
  const d = ss.getSheetByName('Sheet1'); if (d) ss.deleteSheet(d);

  const cred = {}, byRole = {};
  USERS.forEach(u => { const salt = Utilities.getUuid().slice(0, 8); cred[u[0]] = {s: salt, h: hash(salt, u[3])}; byRole[u[2]] = u[0]; add('Users', {email: u[0], name: u[1], role: u[2], active: true}); });
  P.setProperty('CRED', JSON.stringify(cred));

  const cats = {Dress: 'dress', Jumpsuit: 'jumpsuit', Skirt: 'skirt', Top: 'top', Bottomwear: 'trousers', 'Co-ord': 'co-ord set'};
  const dirs = ['Rising', 'Rising', 'Flat', 'Rising', 'Falling'], brands = ['Zara', 'H&M', 'Urbanic', 'Vero Moda'], bUrl = {Zara: 'https://www.zara.com/in/', 'H&M': 'https://www2.hm.com/en_in/', Urbanic: 'https://in.urbanic.com/', 'Vero Moda': 'https://www.veromoda.in/'};
  SEED.forEach((line, n) => {
    const [id, name, cat, fabric, prio, stage, since, launch, tc, cogs, vendor, status, src, st30] = line.split('|');
    const i = STAGES.findIndex(x => x.n === stage), sd = D(since), num = n + 1;
    const mood = 'https://www.pinterest.com/search/pins/?q=' + encodeURIComponent(cats[cat] + ' ' + fabric.toLowerCase());
    const s = {style_id: id, style_name: name, category: cat, drop_month: launch ? Utilities.formatDate(D(launch), TZ, 'MMM-yy') : 'TBD', fabric, priority: prio, stage, stage_since: since, target_launch: launch,
      target_cost: tc, cogs, vendor, status, mood_url: mood, brief: i >= 2 ? 'Brief: ' + cats[cat] + ' in ' + fabric.toLowerCase() + ' for the ' + (launch ? Utilities.formatDate(D(launch), TZ, 'MMM') : 'upcoming') + ' drop.' : '',
      po_number: i >= 7 ? 'PO-' + id.slice(-3) + '-27' : '', po_qty: i >= 7 ? 300 + (num * 53) % 500 : '', qc_result: i >= 10 ? 'Pass' : '', live_date: i === 11 ? since : '', sell_through_30d: st30, trend_source: src,
      created_by: byRole.Designer, created_at: new Date(sd.getTime() - 40 * DAY)};
    if (status === 'On hold') { s.hold_reason = n === 18 ? 'Fabric lead time too long' : 'Trend fading'; s.hold_review = '2026-12-22'; }
    if (status === 'Rejected') s.reject_reason = 'Fit failed after 3 sample rounds';
    add('Styles', s);
    // stage history: walk backwards using each stage's SLA so dates are consistent with "in stage since"
    const ch = []; let e = new Date(sd.getTime());
    for (let j = i; j >= 0; j--) { ch.unshift({st: STAGES[j].n, at: new Date(e)}); e = new Date(e.getTime() - STAGES[Math.max(j - 1, 0)].sla * DAY); }
    ch.forEach((c, k) => {
      add('Stage_History', {style_id: id, from_stage: k ? ch[k - 1].st : '', to_stage: c.st, entered_at: c.at, exited_at: ch[k + 1] ? ch[k + 1].at : '', moved_by: byRole[STAGES[k].o] || byRole.Designer, comment: k ? '' : 'Style created'});
      if (STAGES[k].ap && k < i) add('Approvals', {approval_id: 'A' + num + k, style_id: id, stage: STAGES[k].n, approver_role: approverFor(STAGES[k].n, s), status: 'Approved', requested_by: byRole.Designer, requested_at: c.at, decided_by: byRole[approverFor(STAGES[k].n, s)], decided_at: ch[k + 1].at, comment: 'Looks good'});
      if (STAGES[k].ap && k === i && status === 'Active') add('Approvals', {approval_id: 'A' + num + k, style_id: id, stage: stage, approver_role: approverFor(stage, s), status: 'Pending', requested_by: byRole.Production, requested_at: c.at});
    });
    const t = 'Trend demo';
    add('Trend_Inputs', {style_id: id, source_type: src, keyword: cats[cat] + ' ' + fabric.toLowerCase(), trend_direction: dirs[n % 5], interest_score: 40 + (num * 7) % 55,
      competitor_brand: src === 'Competitor' ? brands[n % 4] : '', reference_url: src === 'Pinterest' ? mood : src === 'Google Trends' ? 'https://trends.google.com/trends/explore?geo=IN&q=' + encodeURIComponent(cats[cat]) : bUrl[brands[n % 4]], added_by: byRole.Designer, added_at: new Date(sd.getTime() - 35 * DAY)});
  });
  add('Audit_Log', {timestamp: new Date(), user: 'system', role: 'system', style_id: '', action: 'Seed', note: 'Demo data loaded (28 styles)'});
  STAGES.forEach(s => add('Config', {key: 'stage:' + s.n, value: 'owner=' + s.o + '; SLA=' + s.sla + 'd; approval=' + (s.ap ? 'yes' : 'no') + (s.back ? '; reject returns to ' + s.back : '')}));
  add('Config', {key: 'cogs_amber', value: 'COGS above target up to 10%'}); add('Config', {key: 'cogs_red', value: 'COGS more than 10% above target (Founder approves costing)'});
  add('Config', {key: 'win_threshold', value: '30-day sell-through >= ' + WIN + '%'});
  styleViewSheet(ss);
  Logger.log('SETUP DONE. Test logins:\n' + USERS.map(u => u[2] + ': ' + u[0] + ' / ' + u[3]).join('\n'));
}

/* Formula-driven tab so reviewers can reconcile the app's numbers in the sheet itself */
function styleViewSheet(ss) {
  const s = ss.getSheetByName('Styles_View') || ss.insertSheet('Styles_View'); s.clear();
  s.getRange('A1:J1').setValues([['style_id', 'style_name', 'stage', 'status', 'days_in_stage', 'target_cost', 'cogs', 'cogs_variance_%', 'target_launch', 'cogs_flag']]).setFontWeight('bold').setBackground('#8E2A5B').setFontColor('#fff');
  s.getRange('A2').setFormula('=ARRAYFORMULA(Styles!A2:A)'); s.getRange('B2').setFormula('=ARRAYFORMULA(Styles!B2:B)');
  s.getRange('C2').setFormula('=ARRAYFORMULA(Styles!G2:G)'); s.getRange('D2').setFormula('=ARRAYFORMULA(Styles!M2:M)');
  s.getRange('E2').setFormula('=ARRAYFORMULA(IF(Styles!A2:A="","",INT(TODAY()-INT(Styles!H2:H))))');
  s.getRange('F2').setFormula('=ARRAYFORMULA(Styles!J2:J)'); s.getRange('G2').setFormula('=ARRAYFORMULA(Styles!K2:K)');
  s.getRange('H2').setFormula('=ARRAYFORMULA(IF((Styles!J2:J="")+(Styles!K2:K="")>0,"",ROUND((Styles!K2:K-Styles!J2:J)/Styles!J2:J*100,1)))');
  s.getRange('I2').setFormula('=ARRAYFORMULA(Styles!I2:I)');
  s.getRange('J2').setFormula('=ARRAYFORMULA(IF(H2:H="","",IF(H2:H>10,"red",IF(H2:H>0,"amber","green"))))');
  s.setFrozenRows(1); ss.getSheetByName('Styles').getRange('H:I').setNumberFormat('dd-mmm-yy');
}
