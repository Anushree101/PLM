/* Automations. Event-triggered: approval request, cost overrun, decision. Scheduled: daily founder digest, weekly growth pipeline. */
function notify(roles, subject, body, trigger, automation) {
  const P = PropertiesService.getScriptProperties();
  const to = P.getProperty('MAIL_TO') || Session.getEffectiveUser().getEmail(); // demo: every mail goes to your own inbox
  const real = rows('Users').filter(u => roles.includes(u.role)).map(u => u.email).join(', ');
  let status = 'Sent';
  try {
    MailApp.sendEmail({to, name: 'Berrylush PLM', subject: '[Berrylush PLM] ' + subject,
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:640px"><div style="background:#8E2A5B;color:#fff;padding:12px 16px;font-size:16px"><b>Berrylush PLM</b></div><div style="padding:16px;border:1px solid #F7D9E3">' + body +
        '<p style="color:#888;font-size:12px">Intended for: ' + roles.join(', ') + ' (' + real + ')<br><a href="' + (P.getProperty('APP_URL') || ScriptApp.getService().getUrl()) + '">Open the tool</a></p></div></div>'});
    const tg = P.getProperty('TG_TOKEN'), chat = P.getProperty('TG_CHAT'); // optional Telegram bot
    if (tg && chat) UrlFetchApp.fetch('https://api.telegram.org/bot' + tg + '/sendMessage', {method: 'post', payload: {chat_id: chat, text: subject + '\n' + body.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').slice(0, 900)}, muteHttpExceptions: true});
  } catch (e) { status = 'Failed: ' + e.message; }
  add('Automation_Runs', {run_id: Utilities.getUuid().slice(0, 8), automation, trigger, started_at: new Date(), status, recipients: roles.join(', ') + ' → ' + to, summary: subject});
}
const li = a => '<li>' + a + '</li>';
const nm = s => '<b>' + s.style_id + ' ' + s.style_name + '</b>';

function notifyApproval(s, stage, role) {
  notify([role], 'Approval needed: ' + s.style_id + ' at ' + stage, '<p>' + nm(s) + ' (' + s.priority + ') is waiting for your decision at <b>' + stage + '</b>.</p>' + (stage === 'Costing approval' ? '<p>Target ₹' + s.target_cost + ', COGS ₹' + s.cogs + '.</p>' : ''), 'event', 'Approval request');
}
function notifyOverrun(s) {
  notify(['Finance', 'Production', 'Founder'], 'Cost overrun: ' + s.style_id + ' is ' + s.variance_pct + '% over target', '<p>' + nm(s) + ': COGS ₹' + s.cogs + ' vs target ₹' + s.target_cost + ' (<b>+' + s.variance_pct + '%</b>). Over 10% needs Founder approval at costing.</p>', 'event', 'Cost overrun alert');
}
function notifyDecision(s, stage, decision, comment, u) {
  const role = STAGES.find(x => x.n === stage).back ? STAGES[sIdx(s)].o : 'Designer';
  notify([role, 'Head of Design'], decision + ': ' + s.style_id + ' at ' + stage, '<p>' + nm(s) + ' was <b>' + decision.toLowerCase() + '</b> at ' + stage + ' by ' + u.name + '.</p>' + (comment ? '<p>Comment: ' + comment + '</p>' : '') + '<p>It is now at <b>' + s.stage + '</b>.</p>', 'event', 'Approval decision');
}

function dailyDigest(trigger) { // scheduled 9:00 IST for the Founder
  const pend = rows('Approvals').filter(a => a.status === 'Pending'), all = rows('Styles').map(s => enrich(s, pend));
  const need = pend.filter(a => a.approver_role === 'Founder').map(a => all.find(s => s.style_id === a.style_id));
  const risk = all.filter(s => s.launch_flag === 'At risk'), stuck = all.filter(s => s.stuck), over = all.filter(s => s.variance_pct > 10 && s.status === 'Active');
  const sec = (t, arr, f) => '<h3 style="color:#8E2A5B;margin:14px 0 4px">' + t + ' (' + arr.length + ')</h3>' + (arr.length ? '<ul>' + arr.map(f).join('') + '</ul>' : '<p style="color:#888">None</p>');
  notify(['Founder'], 'Daily digest: ' + need.length + ' decisions, ' + risk.length + ' launches at risk',
    sec('Needs your decision', need, s => li(nm(s) + ' at ' + s.stage + ', waiting ' + s.days_in_stage + 'd')) +
    sec('Launches at risk', risk, s => li(nm(s) + ': target ' + s.target_launch + ', projected ' + s.projected_launch + ' (at ' + s.stage + ')')) +
    sec('Stuck beyond stage SLA', stuck, s => li(nm(s) + ': ' + s.days_in_stage + 'd in ' + s.stage + ' (SLA ' + s.sla + 'd), waiting on ' + s.waiting_on)) +
    sec('Cost overruns above 10%', over, s => li(nm(s) + ': +' + s.variance_pct + '% (COGS ₹' + s.cogs + ' vs ₹' + s.target_cost + ')')),
    trigger === 'manual' ? 'manual' : 'schedule', 'Daily founder digest');
}
function weeklyPipeline(trigger) { // scheduled Monday 9:00 IST for Growth
  const pend = rows('Approvals').filter(a => a.status === 'Pending');
  const act = rows('Styles').map(s => enrich(s, pend)).filter(s => s.status === 'Active' && s.target_launch).sort((a, b) => (a.target_launch > b.target_launch ? 1 : -1));
  notify(['Growth'], 'Launch pipeline: ' + act.length + ' upcoming styles',
    '<table cellpadding="6" style="border-collapse:collapse;font-size:13px"><tr style="background:#F7D9E3"><th align="left">Style</th><th>Stage</th><th>Target</th><th>Projected</th><th>Status</th></tr>' +
    act.map(s => '<tr style="border-bottom:1px solid #eee"><td>' + s.style_id + ' ' + s.style_name + '</td><td>' + s.stage + '</td><td>' + s.target_launch + '</td><td>' + s.projected_launch + '</td><td>' + s.launch_flag + '</td></tr>').join('') + '</table>',
    trigger === 'manual' ? 'manual' : 'schedule', 'Weekly growth pipeline');
}
function runAutomation(tok, name) { // "Run now" buttons in the UI
  return W(tok, ['Founder', 'Growth'], () => { if (name === 'daily') dailyDigest('manual'); else weeklyPipeline('manual'); });
}
function installTriggers() { // run ONCE from the editor
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyDigest').timeBased().everyDays(1).atHour(9).inTimezone(TZ).create();
  ScriptApp.newTrigger('weeklyPipeline').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).inTimezone(TZ).create();
}
