/**
 * TSH Ambassador Hub: backend (Google Apps Script)
 * ================================================
 * Lives in the Google Sheet "TSH Ambassador Hub – Applications & Withdrawals"
 * (Drive > TSH RESOURCES). Every application, account confirmation and withdrawal
 * request is stored there.
 *
 * THE FLOW
 *  1. An ambassador applies on the hub site            -> row in "Applications" (Status: New)
 *     - Email to Lusa and Isaac, copying Cathy and Revelation: "review this application"
 *     - The applicant is told we've received it and will review it
 *  2. The team approves it                            -> Status: Approved
 *     - The applicant gets the Study Hub sign-up link and a "Done" button
 *  3. They create a normal student account and tap "Done" -> Status: Account created
 *     - Lusa and Isaac (cc Cathy, Revelation) get: "upgrade this account"
 *  4. The team upgrades the account on the Hub, enters the ambassador code and sets
 *     Status to "Upgraded"
 *     - The ambassador gets a welcome email, and is added to the "Ambassadors" sheet
 *       (which is what lets them request withdrawals)
 *     - The team gets an "Account ready" confirmation
 *  5. Withdrawals: request on the hub site -> "Withdrawals" sheet
 *     - Email to Cathy (cc Revelation); the ambassador is told when to expect payment
 *     - Cathy pays, sets Status to Paid (or Rejected) -> ambassador and team are emailed
 *  Every email sent is recorded in the "Email log" sheet.
 *
 * ADMIN DASHBOARD (admin.html on the hub site)
 *  Admins sign in with their email and a password, then see applications, withdrawals and
 *  ambassadors, and can approve, decline, mark paid or reject without opening the sheet.
 *  Set each admin's password once: in the editor run, for example,
 *    setAdminPassword('cathymud22@gmail.com', 'a-strong-password')
 *  Only emails listed in CONFIG.ADMINS can sign in.
 *  The Content tab edits the training videos, resources and approved lines shown on the
 *  public site (stored in the "Site content" sheet; uploads go to Drive > TSH RESOURCES >
 *  "Ambassador Hub uploads", viewable by anyone with the link).
 *
 * SETUP (about 10 minutes, once)
 *  1. Open the sheet > Extensions > Apps Script. Paste this file into Code.gs. Save.
 *  2. Check SITE_URL below matches where the hub site is hosted.
 *  3. Choose setup() in the function dropdown and click Run. Allow the permissions.
 *  4. Deploy > New deployment > type: Web app. Execute as: Me. Who has access: Anyone.
 *     Copy the Web app URL into assets/config.js on the site (endpoint).
 *     After any later edit to this code: Deploy > Manage deployments > Edit > Version: New version.
 *  5. Optional: run sendTestEmails() to see every email in your inbox.
 */

const CONFIG = {
  PEOPLE: {
    revelation: { name: 'Revelation', email: 'revelationbishonga1018@gmail.com' },
    cathy:      { name: 'Cathy',      email: 'cathymud22@gmail.com' },
    lusa:       { name: 'Lusa',       email: 'lusamalungisha@gmail.com' },
    isaac:      { name: 'Isaac',      email: 'nkhomaisaac317@gmail.com' }
  },
  // Who each kind of team email is addressed to, and who is copied
  ROUTES: {
    applications: { to: ['lusa', 'isaac'], cc: ['cathy', 'revelation'] },  // applications, upgrades, approvals
    withdrawals:  { to: ['cathy'],         cc: ['revelation'] }            // withdrawals, payouts, month end
  },
  // Who can sign in to the admin dashboard (keys from PEOPLE)
  ADMINS: ['revelation', 'cathy', 'lusa', 'isaac'],
  SITE_URL: 'https://ambassadors.transcendedstudyhub.com', // the hub site (no trailing slash)
  HUB_URL: 'https://transcendedstudyhub.com/',
  HUB_ADMIN_URL: 'https://admin.transcendedstudyhub.com/', // where payouts and upgrades are recorded on the Hub
  LOGO_FILE_ID: '1tfOEANP3PKeaNgcB6q3HuUqwxB-SedFD',        // tsh-email-logo.png in TSH RESOURCES
  RESOURCES_PARENT_ID: '1jGUkw7pZ6RVgXByyTU-GOMG4QuV5EAIm', // TSH RESOURCES folder (uploads go in a subfolder)
  CONTACT_WHATSAPP: '+260 97 958 0034',
  CONTACT_EMAIL: 'support@transcendedstudyhub.com',
  ORG: 'Transcended Study Hub',
  MIN_WITHDRAWAL: 100,
  AUTO_SETTLE: 500,
  TZ: 'Africa/Lusaka'
};

const SHEETS = {
  apps: { name: 'Applications', headers: ['Ref','Submitted','Status','Full name','Email','Phone','Institution','Town','Province','Channels','Why','Network','Mobile money no.','Name on mobile money','Hub account email','Name on Hub account','Account confirmed on','Ambassador code','Upgraded on','Notes from ambassador','Admin notes'] },
  amb:  { name: 'Ambassadors',  headers: ['Code','Full name','Phone','Email','Hub account email','Network','Mobile money no.','Name on mobile money','Active','Joined','Application ref'] },
  wd:   { name: 'Withdrawals',  headers: ['Ref','Requested','Type','Status','Code','Name','Phone','Email','Amount (K)','Network','Mobile money no.','Name on mobile money','Due by','Paid on','Payment ref','Reason (if rejected)','Handled by','Marked paid on Hub'] },
  log:  { name: 'Email log',    headers: ['Sent','To','Cc','Subject','Result'] },
  content: { name: 'Site content', headers: ['Kind','Title','Description','Link','Type','Visible'] }
};
const STATUS = { NEW: 'New', APPROVED: 'Approved', ACCOUNT: 'Account created', UPGRADED: 'Upgraded', DECLINED: 'Declined' };
// Applications column numbers (1-based)
const A = { REF:1, DATE:2, STATUS:3, NAME:4, EMAIL:5, PHONE:6, INST:7, TOWN:8, PROV:9, CHAN:10, WHY:11, NET:12, MM:13, MMNAME:14, HUBEMAIL:15, HUBNAME:16, CONFIRMED:17, CODE:18, UPGRADED:19, AMBNOTE:20 };
const W = { STATUS:4, PAIDON:14, PAYREF:15, REASON:16, BY:17, HUB:18 };

/* =================== setup =================== */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(CONFIG.TZ);
  Object.values(SHEETS).forEach(def => {
    const sh = ss.getSheetByName(def.name) || ss.insertSheet(def.name);
    const fresh = sh.getLastRow() === 0;
    sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers])
      .setFontWeight('bold').setBackground('#6d28d9').setFontColor('#ffffff');
    if (fresh) { sh.setFrozenRows(1); sh.setColumnWidths(1, def.headers.length, 150); }
  });
  const s1 = ss.getSheetByName('Sheet1'); if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);

  const dv = list => SpreadsheetApp.newDataValidation().requireValueInList(list, true).build();
  const apps = sheet('apps'), amb = sheet('amb'), wd = sheet('wd');
  apps.getRange('C2:C').setDataValidation(dv(Object.values(STATUS)));
  wd.getRange('D2:D').setDataValidation(dv(['Pending', 'Paid', 'Rejected']));
  amb.getRange('I2:I').setDataValidation(dv(['Yes', 'No']));
  apps.getRange('F2:F').setNumberFormat('@'); apps.getRange('M2:M').setNumberFormat('@');
  amb.getRange('C2:C').setNumberFormat('@'); amb.getRange('G2:G').setNumberFormat('@');
  wd.getRange('G2:G').setNumberFormat('@'); wd.getRange('K2:K').setNumberFormat('@');

  // status colours
  const lg = sheet('log'); if (lg) lg.setColumnWidth(4, 360);
  const rule = (range, text, bg, fg) => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text).setBackground(bg).setFontColor(fg).setRanges([range]).build();
  apps.setConditionalFormatRules([
    rule(apps.getRange('C2:C'), 'New', '#fff4ec', '#c2410c'),
    rule(apps.getRange('C2:C'), 'Approved', '#eef6ff', '#1d4ed8'),
    rule(apps.getRange('C2:C'), 'Account created', '#f3efff', '#5b21b6'),
    rule(apps.getRange('C2:C'), 'Upgraded', '#ecfdf3', '#15803d'),
    rule(apps.getRange('C2:C'), 'Declined', '#f2f2f5', '#62677f')]);
  wd.setConditionalFormatRules([
    rule(wd.getRange('D2:D'), 'Pending', '#fff4ec', '#c2410c'),
    rule(wd.getRange('D2:D'), 'Paid', '#ecfdf3', '#15803d'),
    rule(wd.getRange('D2:D'), 'Rejected', '#f2f2f5', '#62677f')]);

  const ct = sheet('content');
  if (ct.getLastRow() < 2) DEFAULT_CONTENT.forEach(r => ct.appendRow(r));

  // secret for "Done" links
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('LINK_SECRET')) props.setProperty('LINK_SECRET', Utilities.getUuid() + Utilities.getUuid());

  // triggers (safe to re-run)
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(8).create();
  Logger.log('Setup complete.');
}

/* =================== web endpoint =================== */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return json({ ok: true, ref: '' }); // honeypot
    if (d.type === 'application') return json(handleApplication(d));
    if (d.type === 'account') return json(handleAccountDone(d));
    if (d.type === 'withdrawal') return json(handleWithdrawal(d));
    if (d.type === 'admin') return json(handleAdmin(d));
    return json({ ok: false, error: 'Unknown request.' });
  } catch (err) {
    console.error(err);
    return json({ ok: false, error: 'Server error. Please try again in a few minutes.' });
  } finally {
    lock.releaseLock();
  }
}
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'content') return json({ ok: true, ...publicContent() });
  return json({ ok: true, service: 'TSH Ambassador Hub' });
}

/* =================== 1. application =================== */
function handleApplication(d) {
  const req = ['fullName','email','phone','institution','town','province','why','network','mmNumber','accountName'];
  if (req.some(k => !clean(d[k]))) return { ok: false, error: 'Please fill in all required fields.' };
  const phone = normPhone(d.phone), mm = normPhone(d.mmNumber);
  if (!phone || !mm) return { ok: false, error: 'Please enter valid Zambian phone numbers.' };
  const email = clean(d.email).toLowerCase();
  if (!/^\S+@\S+\.\S+$/.test(email)) return { ok: false, error: 'Please enter a valid email address.' };

  const sh = sheet('apps');
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, A.PHONE).getValues() : [];
  const dup = rows.find(r => String(r[A.PHONE - 1]) === phone || String(r[A.EMAIL - 1]).toLowerCase() === email);
  if (dup && dup[A.STATUS - 1] !== 'Declined')
    return { ok: false, error: `You've already applied (ref ${dup[0]}). Check your email for next steps, or contact the TSH team.` };

  const ref = makeRef('APP');
  const row = new Array(SHEETS.apps.headers.length).fill('');
  row[A.REF-1]=ref; row[A.DATE-1]=new Date(); row[A.STATUS-1]='New'; row[A.NAME-1]=clean(d.fullName); row[A.EMAIL-1]=email;
  row[A.PHONE-1]=phone; row[A.INST-1]=clean(d.institution); row[A.TOWN-1]=clean(d.town); row[A.PROV-1]=clean(d.province);
  row[A.CHAN-1]=clean(d.channels); row[A.WHY-1]=clean(d.why); row[A.NET-1]=clean(d.network); row[A.MM-1]=mm; row[A.MMNAME-1]=clean(d.accountName);
  sh.appendRow(row);

  const name = clean(d.fullName), first = firstName(name);
  // applicant: received, under review
  send(email, `We've received your application, ${firstRaw(name)}`, layout({
    preheader: "We'll review it and email you with the next step.",
    title: `Thanks for applying, ${first}!`,
    body: `
      <p>We've received your application to become a TSH Ambassador. Your reference is <b>${ref}</b>.</p>
      ${stepBox(1, 'We review your application', 'The TSH team reads every application, usually within a few days.')}
      ${stepBox(2, "If you're approved", "We'll email you a link to create your free Study Hub account. You'll sign up as a normal student, then tell us it's done.")}
      ${stepBox(3, 'We upgrade your account', "We'll turn it into an Ambassador account and send you your code.")}
      ${infoBox('While you wait', `Read the <a href="${CONFIG.SITE_URL}/terms.html" style="color:#6d28d9">Ambassador Terms</a> so you're ready to start.`)}`
  }));
  // team
  notify('applications', `New ambassador application: ${name}`, ({
    preheader: `${name} from ${clean(d.institution)} has applied.`,
    title: 'New ambassador application',
    body: `
      <p><b>${esc(name)}</b> has applied. Please review the application and approve or decline it.</p>
      ${table([['Reference', ref], ['Email', email], ['Phone', phone], ['Institution', clean(d.institution)], ['Location', `${clean(d.town)}, ${clean(d.province)}`],
               ['Channels', clean(d.channels) || '-'], ['Mobile money', `${clean(d.network)} ${mm} (${clean(d.accountName)})`], ['Why', clean(d.why)]])}
      <p>Once approved, they're sent the Study Hub sign-up link automatically.</p>
      ${button('Review in the admin dashboard', CONFIG.SITE_URL + '/admin.html')}`
  }));
  return { ok: true, ref };
}

/* =================== 2. "Done": account created =================== */
function handleAccountDone(d) {
  const ref = clean(d.ref).toUpperCase();
  if (!ref || clean(d.t) !== sign(ref)) return { ok: false, error: 'This link is not valid. Please use the Done button in your email.' };
  const hubEmail = clean(d.hubEmail).toLowerCase(), hubName = clean(d.hubName);
  if (!/^\S+@\S+\.\S+$/.test(hubEmail) || !hubName) return { ok: false, error: 'Please enter the email and name on your Study Hub account.' };

  const sh = sheet('apps'), r = findRow(sh, ref);
  if (!r) return { ok: false, error: "We couldn't find your application. Please contact the TSH team." };
  const status = sh.getRange(r, A.STATUS).getValue();
  if (status === STATUS.UPGRADED) return { ok: true, ref, already: true };
  if (status === STATUS.DECLINED) return { ok: false, error: 'This application is closed. Please contact the TSH team.' };
  if (status === STATUS.NEW) return { ok: false, error: "Your application is still being reviewed. We'll email you once it's approved." };

  sh.getRange(r, A.HUBEMAIL, 1, 3).setValues([[hubEmail, hubName, new Date()]]);
  sh.getRange(r, A.AMBNOTE).setValue(clean(d.note));
  sh.getRange(r, A.STATUS).setValue('Account created');
  const v = sh.getRange(r, 1, 1, SHEETS.apps.headers.length).getValues()[0];
  const name = v[A.NAME - 1], email = v[A.EMAIL - 1];

  notify('applications', `Upgrade needed: ${name}'s Hub account`, ({
    preheader: `${name} has created their Study Hub account. Upgrade it to Ambassador.`,
    title: 'Account ready to upgrade',
    body: `
      <p><b>${esc(name)}</b> has created their Study Hub account.</p>
      ${table([['Reference', ref], ['Hub account email', hubEmail], ['Name on Hub', hubName], ['Phone', v[A.PHONE - 1]], ['Institution', v[A.INST - 1]], ['Note', clean(d.note) || '-']])}
      <p><b>To do:</b></p>
      <ol style="padding-left:20px;margin:0 0 8px">
        <li>Upgrade <b>${esc(hubEmail)}</b> to an Ambassador account on the <a href="${CONFIG.HUB_ADMIN_URL}" style="color:#6d28d9">Hub admin</a>.</li>
        <li>On the admin dashboard, tap <b>Upgrade</b> and enter their ambassador code. They'll get the welcome email automatically.</li>
      </ol>
      ${button('Open the admin dashboard', CONFIG.SITE_URL + '/admin.html')}`
  }));
  send(email, `Got it, we're upgrading your account`, layout({
    preheader: "We'll email you as soon as your Ambassador account is ready.",
    title: `Thanks, ${firstName(name)}. We're on it.`,
    body: `
      <p>We've received your Study Hub account details (<b>${esc(hubEmail)}</b>).</p>
      <p>The TSH team will now upgrade it to an <b>Ambassador account</b>. We'll email you as soon as it's done, with your next steps.</p>
      ${infoBox('While you wait', `Have a read through the <a href="${CONFIG.SITE_URL}/terms.html" style="color:#6d28d9">Ambassador Terms</a> and the <a href="${CONFIG.SITE_URL}/#resources" style="color:#6d28d9">resources</a> on the Ambassador Hub.`)}`
  }));
  return { ok: true, ref };
}

/* =================== 4. withdrawals =================== */
function handleWithdrawal(d) {
  const code = clean(d.code).toUpperCase(), phone = normPhone(d.phone), amount = Math.floor(Number(d.amount));
  if (!code || !phone) return { ok: false, error: 'Please enter your ambassador code and registered phone number.' };
  if (!(amount >= CONFIG.MIN_WITHDRAWAL)) return { ok: false, error: `The minimum withdrawal is K${CONFIG.MIN_WITHDRAWAL}.` };

  const amb = findAmbassador(code);
  if (!amb || amb.phone !== phone) return { ok: false, error: "Those details don't match our records. Use your ambassador code and the phone number you applied with." };
  if (amb.active !== 'YES') return { ok: false, error: 'Your ambassador account is not active. Please contact the TSH team.' };

  const sh = sheet('wd');
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];
  if (rows.some(r => String(r[4]).toUpperCase() === code && r[3] === 'Pending'))
    return { ok: false, error: 'You already have a withdrawal being processed. You can request another once it has been paid.' };

  const ref = makeRef('WD'), now = new Date(), due = dueDate(now);
  sh.appendRow([ref, now, 'On request', 'Pending', code, amb.name, phone, amb.email, amount, amb.network, amb.mm, amb.mmName, due, '', '', '', '']);

  notify('withdrawals', `Withdrawal request: K${amount} for ${amb.name}`, ({
    preheader: `Pay by ${fmt(due)}.`,
    title: `Withdrawal request: K${amount}`,
    body: `
      ${table([['Reference', ref], ['Ambassador', `${amb.name} (${code})`], ['Amount', `K${amount}`], ['Pay to', `${amb.network} ${amb.mm}`], ['Name on number', amb.mmName], ['Pay by', fmt(due)]])}
      <p><b>To do:</b></p>
      <ol style="padding-left:20px;margin:0 0 8px">
        <li>Check the validated balance on the <a href="${CONFIG.HUB_ADMIN_URL}" style="color:#6d28d9">Hub admin</a>.</li>
        <li>Send the money to the number above.</li>
        <li><b>Mark the payout as paid on the Hub admin</b>, so their balance updates.</li>
        <li>Mark it paid on the admin dashboard, with the payment reference. The ambassador is emailed automatically.</li>
      </ol>
      ${button('Open the admin dashboard', CONFIG.SITE_URL + '/admin.html')}`
  }));
  if (amb.email) send(amb.email, `Withdrawal request received: K${amount}`, layout({
    preheader: `We'll pay you by ${fmt(due)}.`,
    title: 'Withdrawal request received',
    body: `
      ${bigAmount(amount, 'requested')}
      <p>Thanks, ${firstName(amb.name)}. You'll hear back from us within <b>1 business day</b>, by <b>${fmt(due)}</b> at the latest.</p>
      ${table([['Reference', ref], ['Paid to', `${amb.network} ${mask(amb.mm)}`], ['Expected by', fmt(due)]])}
      ${stepBox(1, 'We check your request', 'We confirm the amount against your validated balance on the Study Hub.')}
      ${stepBox(2, 'We pay you', `The money is sent to your ${esc(amb.network)} number. TSH covers the standard fees.`)}
      ${stepBox(3, 'You get a confirmation', "We'll email you the moment it's paid, with the payment reference. Often well before the date above.")}
      <p style="margin-top:18px">Requests made on a weekend are handled on Monday.</p>
      <p style="color:#62677f;font-size:14px">Didn't make this request? Contact the TSH team right away.</p>`
  }));
  return { ok: true, ref };
}

/* =================== 3 & 4. status changes (sheet or admin dashboard) =================== */
function onStatusEdit(e) {
  const sh = e.range.getSheet(), row = e.range.getRow(), col = e.range.getColumn();
  if (row < 2 || e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;
  const val = String(e.value || ''), user = Session.getActiveUser().getEmail();

  if (sh.getName() === SHEETS.apps.name && col === A.STATUS) {
    if (val === STATUS.APPROVED) {
      const email = approveApplication(row, user);
      SpreadsheetApp.getActive().toast(`Study Hub sign-up link sent to ${email}`, 'Approved', 5);
    }
    if (val === 'Upgraded') {
      const code = String(sh.getRange(row, A.CODE).getValue()).trim();
      if (!code) {
        e.range.setValue(e.oldValue || 'Account created');
        SpreadsheetApp.getActive().toast('Type their ambassador code in the "Ambassador code" column first, then set Status to Upgraded.', 'Code missing', 8);
        return;
      }
      const email = upgradeApplication(row, code, user);
      SpreadsheetApp.getActive().toast(`Welcome email sent to ${email}`, 'Upgraded', 5);
    }
    if (val === 'Declined') declineApplication(row, user);
  }
  if (sh.getName() === SHEETS.wd.name && col === W.STATUS) {
    if (val === 'Paid') markWithdrawalPaid(row, '', user);
    if (val === 'Rejected') rejectWithdrawal(row, '', user);
  }
}

/** Approve: send the Study Hub sign-up link and Done button. Returns the applicant's email. */
function approveApplication(row, user) {
  const sh = sheet('apps');
  sh.getRange(row, A.STATUS).setValue(STATUS.APPROVED);
  const v = sh.getRange(row, 1, 1, SHEETS.apps.headers.length).getValues()[0];
  const name = v[A.NAME - 1], email = v[A.EMAIL - 1], ref = v[A.REF - 1];
  sendHubLink(email, name, ref);
  notify('applications', `Approved: ${name} has been sent the Study Hub link`, {
    title: 'Application approved',
    body: `<p><b>${esc(name)}</b>'s application (${esc(ref)}) was approved${user ? ` by ${esc(user)}` : ''}. They've been sent the Study Hub sign-up link and the Done button.</p>
      <p>You'll get an "Upgrade needed" email as soon as they've created their account.</p>`
  });
  return email;
}

/** The approval email: create a free Study Hub account, then tap Done. */
function sendHubLink(email, name, ref) {
  send(email, `You're approved, ${firstRaw(name)}! One quick step`, layout({
    preheader: 'Create your free Study Hub account, then tap Done.',
    title: `Great news, ${firstName(name)}: you're approved!`,
    body: `
      <p>Your application to become a TSH Ambassador (<b>${esc(ref)}</b>) has been approved. Two quick steps and we'll set up your Ambassador account:</p>
      ${stepBox(1, 'Create your free Study Hub account', `Open the Study Hub, tap <b>Start Learning</b>, then <b>Sign up for free</b>. Sign up as a normal student, then enter the verification code we email you.`)}
      ${button('Open the Study Hub', CONFIG.HUB_URL)}
      ${stepBox(2, 'Tap Done and confirm your account', `Once your account is ready, tap the button below and tell us the email you signed up with. We'll then upgrade it to an Ambassador account.`)}
      ${button("Done, I've created my account", doneLink(ref), true)}
      <p style="margin-top:24px;color:#62677f;font-size:14px">Already have a Study Hub account? No need to create another one. Just tap Done and confirm it.</p>`
  }));
}

/** Upgrade: record the code, add to Ambassadors, welcome email, tell the team. Returns the ambassador's email. */
function upgradeApplication(row, code, user) {
  const sh = sheet('apps');
  code = String(code).trim().toUpperCase();
  sh.getRange(row, A.CODE).setValue(code);
  sh.getRange(row, A.STATUS).setValue('Upgraded');
  sh.getRange(row, A.UPGRADED).setValue(new Date());
  const v = sh.getRange(row, 1, 1, SHEETS.apps.headers.length).getValues()[0];
  const name = v[A.NAME - 1], email = v[A.EMAIL - 1];
  if (!findAmbassador(code)) sheet('amb').appendRow([code, name, v[A.PHONE - 1], email, v[A.HUBEMAIL - 1] || email, v[A.NET - 1], v[A.MM - 1], v[A.MMNAME - 1], 'Yes', new Date(), v[A.REF - 1]]);
  send(email, `Welcome to the TSH Ambassador Program, ${firstRaw(name)}!`, layout({
    preheader: 'Your Ambassador account is ready. Here is how to get started.',
    title: `You're officially a TSH Ambassador`,
    body: `
      <p>Your Study Hub account has been upgraded to an <b>Ambassador account</b>.</p>
      ${codeBox(code)}
      ${stepBox(1, 'Watch the two lessons', 'Sign in, open <b>Ambassadors</b> on your dashboard and tap <b>Preview</b>: <i>TSH Student Experience</i> and <i>Ambassador Account Setup</i>.')}
      ${stepBox(2, 'Set up your code', 'Customise your code on your ambassador dashboard and get familiar with referral tracking.')}
      ${stepBox(3, 'Share and earn', 'Share your code honestly. Always say you\'re a TSH Ambassador when you post it publicly.')}
      ${button('Open my ambassador account', CONFIG.SITE_URL + '/account.html')}
      ${infoBox('Tip', 'Add <b>TSH Ambassadors</b> to your home screen from that page, so your account, withdrawals and resources are one tap away.')}
      ${infoBox('Getting paid', `Commissions can be withdrawn 14 days after a student's first payment, from K100, to your mobile money number. Request withdrawals on the <a href="${CONFIG.SITE_URL}/#withdraw" style="color:#6d28d9">Ambassador Hub</a>.`)}`
  }));
  notify('applications', `Account ready: ${name} is now a TSH Ambassador (${code})`, {
    preheader: `${name}'s account is ready and they've been sent their welcome email.`,
    title: 'Ambassador account ready',
    body: `
      <p><b>${esc(name)}</b>'s Study Hub account has been upgraded and the welcome email has been sent.</p>
      ${table([['Reference', v[A.REF - 1]], ['Ambassador code', code], ['Hub account', v[A.HUBEMAIL - 1] || email], ['Phone', v[A.PHONE - 1]], ['Institution', v[A.INST - 1]], ['Payout number', `${v[A.NET - 1]} ${v[A.MM - 1]}`], ['Upgraded by', user || '-']])}
      <p>They're now on the Ambassadors list and can request withdrawals.</p>
      ${button('Open the admin dashboard', CONFIG.SITE_URL + '/admin.html')}`
  });
  return email;
}

function declineApplication(row, user) {
  const sh = sheet('apps');
  sh.getRange(row, A.STATUS).setValue('Declined');
  const v = sh.getRange(row, 1, 1, SHEETS.apps.headers.length).getValues()[0];
  const name = v[A.NAME - 1], email = v[A.EMAIL - 1];
  send(email, 'About your TSH Ambassador application', layout({
    title: `Thank you, ${firstName(name)}`,
    body: `<p>Thank you for your interest in the TSH Ambassador Program. We're not able to take your application forward right now.</p><p>You're welcome to apply again in future, and you can keep using your Study Hub account as a student.</p>`
  }));
  notify('applications', `Declined: ${name}'s application`, {
    title: 'Application declined',
    body: `<p><b>${esc(name)}</b>'s application (${esc(v[A.REF - 1])}) was marked Declined${user ? ` by ${esc(user)}` : ''}, and they've been told.</p>`
  });
}

function markWithdrawalPaid(row, payRef, user, hubMarked) {
  const sh = sheet('wd');
  sh.getRange(row, W.STATUS).setValue('Paid');
  if (payRef) sh.getRange(row, W.PAYREF).setValue(clean(payRef));
  if (!sh.getRange(row, W.PAIDON).getValue()) sh.getRange(row, W.PAIDON).setValue(new Date());
  sh.getRange(row, W.BY).setValue(user || '');
  if (hubMarked) sh.getRange(row, W.HUB).setValue('Yes');
  const r = sh.getRange(row, 1, 1, SHEETS.wd.headers.length).getValues()[0];
  const ref = r[0], name = r[5], email = r[7], amount = r[8], pr = r[W.PAYREF - 1];
  if (email) send(email, `Paid: K${amount} is on its way`, layout({
    preheader: `K${amount} has been sent to your mobile money.`,
    title: 'Your withdrawal has been paid',
    body: `${bigAmount(amount, 'paid')}${table([['Reference', ref], ['Paid to', `${r[9]} ${mask(r[10])}`], ['Payment reference', pr || '-']])}<p>Thank you for helping students study with direction, ${firstName(name)}.</p>`
  }));
  notify('withdrawals', `Paid: K${amount} to ${name}`, {
    title: 'Withdrawal paid',
    body: `${table([['Reference', ref], ['Ambassador', `${name} (${r[4]})`], ['Amount', `K${amount}`], ['Paid to', `${r[9]} ${r[10]}`], ['Payment reference', pr || '-'], ['Marked paid on Hub', hubMarked ? 'Yes' : 'Not confirmed'], ['Marked paid by', user || '-']])}
      ${hubMarked ? '' : `<p><b>Reminder:</b> mark this payout as paid on the <a href="${CONFIG.HUB_ADMIN_URL}" style="color:#6d28d9">Hub admin</a> too, so the ambassador's balance updates.</p>`}
      <p>The ambassador has been sent their confirmation.</p>`
  });
}

function rejectWithdrawal(row, reason, user) {
  const sh = sheet('wd');
  sh.getRange(row, W.STATUS).setValue('Rejected');
  if (reason) sh.getRange(row, W.REASON).setValue(clean(reason));
  sh.getRange(row, W.BY).setValue(user || '');
  const r = sh.getRange(row, 1, 1, SHEETS.wd.headers.length).getValues()[0];
  const ref = r[0], name = r[5], email = r[7], amount = r[8], why = r[W.REASON - 1];
  if (email) send(email, 'About your withdrawal request', layout({
    title: "We couldn't process your request",
    body: `<p>We couldn't process your request for <b>K${amount}</b> (ref ${ref}).</p>${why ? infoBox('Reason', esc(why)) : ''}<p>Please check your validated balance on your ambassador dashboard, or email ${CONFIG.CONTACT_EMAIL} if you have questions.</p>`
  }));
  notify('withdrawals', `Rejected: K${amount} withdrawal for ${name}`, {
    title: 'Withdrawal rejected',
    body: `${table([['Reference', ref], ['Ambassador', `${name} (${r[4]})`], ['Amount', `K${amount}`], ['Reason', why || '-'], ['Marked by', user || '-']])}<p>The ambassador has been told.</p>`
  });
}

/* =================== daily reminders + month end =================== */
function dailyCheck() {
  remindPendingWithdrawals();
  monthEndCheck();
}

/** Every weekday morning: remind the withdrawals team about requests still waiting. */
function remindPendingWithdrawals() {
  const day = new Date().getDay();
  if (day === 0 || day === 6) return;
  const rows = sheet('wd').getDataRange().getValues().slice(1).filter(r => r[W.STATUS - 1] === 'Pending');
  if (!rows.length) return;
  const now = new Date(), overdue = rows.filter(r => r[12] && new Date(r[12]) < now).length;
  const total = rows.reduce((t, r) => t + Number(r[8] || 0), 0);
  notify('withdrawals', `${rows.length} withdrawal${rows.length > 1 ? 's' : ''} waiting (K${total})${overdue ? `, ${overdue} overdue` : ''}`, {
    title: 'Withdrawals waiting to be paid',
    body: `${table(rows.map(r => [`${r[5]} (${r[4]})`, `K${r[8]} to ${r[9]} ${r[10]}, due ${r[12] ? fmt(new Date(r[12])) : '-'}`]))}
      <p>After paying, remember to <b>mark each payout as paid on the <a href="${CONFIG.HUB_ADMIN_URL}" style="color:#6d28d9">Hub admin</a></b> as well as on the admin dashboard.</p>
      ${button('Open the admin dashboard', CONFIG.SITE_URL + '/admin.html')}`
  });
}

function monthEndCheck() {
  const today = new Date(), tomorrow = new Date(today.getTime() + 86400000);
  if (tomorrow.getDate() !== 1) return;
  const pending = sheet('wd').getDataRange().getValues().slice(1).filter(r => r[3] === 'Pending').length;
  notify('withdrawals', `Month-end ambassador payouts (${Utilities.formatDate(today, CONFIG.TZ, 'MMMM yyyy')})`, ({
    title: 'Month-end payouts are due today',
    body: `
      <ol style="padding-left:20px">
        <li>On the Hub admin view, list every ambassador with a validated balance of <b>K${CONFIG.AUTO_SETTLE} or more</b>.</li>
        <li>Pay each one to the details in the Ambassadors sheet.</li>
        <li>Log each payout: run <code>logMonthEndPayout('CODE', amount, 'payment ref')</code>, or add a Withdrawals row with Type "Month-end auto".</li>
      </ol>
      <p>Balances from K${CONFIG.MIN_WITHDRAWAL} to K${CONFIG.AUTO_SETTLE - 1} carry over unless requested. Open requests still pending: <b>${pending}</b>.</p>
      ${button('Open the sheet', sheetUrl())}`
  }));
}

/** Log an automatic month-end payout, e.g. logMonthEndPayout('TSH-MWAPE', 640, 'MP241130.1234') */
function logMonthEndPayout(code, amount, paymentRef) {
  const amb = findAmbassador(String(code).toUpperCase());
  if (!amb) throw new Error('No ambassador with code ' + code);
  const now = new Date();
  sheet('wd').appendRow([makeRef('WD'), now, 'Month-end auto', 'Paid', amb.code, amb.name, amb.phone, amb.email, amount, amb.network, amb.mm, amb.mmName, now, now, paymentRef || '', '', Session.getActiveUser().getEmail()]);
  if (amb.email) send(amb.email, `Month-end payout: K${amount}`, layout({
    title: 'Your month-end payout has been paid',
    body: `${bigAmount(amount, 'paid automatically')}${table([['Paid to', `${amb.network} ${mask(amb.mm)}`], ['Payment reference', paymentRef || '-']])}`
  }));
}

/** Sends one of each email to the first team address, so you can see how they look. */
function sendTestEmails() {
  const to = CONFIG.PEOPLE.revelation.email, ref = 'APP-TEST-0000';
  send(to, '[Test] Application received', layout({ title: 'Thanks for applying, Mwape!', preheader: 'Test', body:
    `<p>Your reference is <b>${ref}</b>.</p>${stepBox(1, 'Create your free Study Hub account', 'Sign up as a normal student.')}${button('Open the Study Hub', CONFIG.HUB_URL)}${stepBox(2, 'Tap Done', 'Confirm your account.')}${button("Done, I've created my account", doneLink(ref), true)}` }));
  send(to, '[Test] Welcome', layout({ title: "You're officially a TSH Ambassador", body: `${codeBox('TSH-MWAPE')}${button('Sign in to the Study Hub', CONFIG.HUB_URL)}` }));
  send(to, '[Test] Paid', layout({ title: 'Your withdrawal has been paid', body: `${bigAmount(250, 'paid')}${table([['Reference', 'WD-TEST'], ['Paid to', 'Airtel Money ••••4567']])}` }));
}

/* =================== admin dashboard API =================== */
function handleAdmin(d) {
  if (d.action === 'login') return adminLogin(d.email, d.password);
  const me = verifyToken(d.token);
  if (!me) return { ok: false, auth: true, error: 'Your session has ended. Please sign in again.' };
  const who = me.email;
  if (d.action === 'data') return adminData(me);
  if (d.action === 'approve') {
    const row = findRow(sheet('apps'), clean(d.ref)); if (!row) return { ok: false, error: 'Application not found.' };
    if (sheet('apps').getRange(row, A.STATUS).getValue() !== STATUS.NEW) return { ok: false, error: 'This application has already been reviewed.' };
    approveApplication(row, who); return { ok: true };
  }
  if (d.action === 'resend') {
    const sh = sheet('apps'), row = findRow(sh, clean(d.ref)); if (!row) return { ok: false, error: 'Application not found.' };
    const v = sh.getRange(row, 1, 1, SHEETS.apps.headers.length).getValues()[0];
    sendHubLink(v[A.EMAIL - 1], v[A.NAME - 1], v[A.REF - 1]); return { ok: true };
  }
  if (d.action === 'upgrade') {
    const row = findRow(sheet('apps'), clean(d.ref)); if (!row) return { ok: false, error: 'Application not found.' };
    const code = clean(d.code).toUpperCase();
    if (!/^[A-Z0-9][A-Z0-9_-]{1,29}$/.test(code)) return { ok: false, error: 'Enter a valid ambassador code (letters, numbers, - or _).' };
    const taken = findAmbassador(code);
    if (taken && taken.email !== String(sheet('apps').getRange(row, A.EMAIL).getValue())) return { ok: false, error: `The code ${code} already belongs to ${taken.name}.` };
    upgradeApplication(row, code, who); return { ok: true };
  }
  if (d.action === 'decline') {
    const row = findRow(sheet('apps'), clean(d.ref)); if (!row) return { ok: false, error: 'Application not found.' };
    declineApplication(row, who); return { ok: true };
  }
  if (d.action === 'paid' || d.action === 'reject') {
    const sh = sheet('wd'), row = findRow(sh, clean(d.ref)); if (!row) return { ok: false, error: 'Withdrawal not found.' };
    if (sh.getRange(row, W.STATUS).getValue() !== 'Pending') return { ok: false, error: 'This request has already been handled.' };
    if (d.action === 'paid') { if (!clean(d.payRef)) return { ok: false, error: 'Add the payment reference.' }; markWithdrawalPaid(row, d.payRef, who, !!d.hubMarked); }
    else { if (!clean(d.reason)) return { ok: false, error: 'Add a reason for the ambassador.' }; rejectWithdrawal(row, d.reason, who); }
    return { ok: true };
  }
  if (d.action === 'saveContent') { saveContent(d.content || {}); return { ok: true, content: publicContent(true) }; }
  if (d.action === 'upload') return uploadResource(d);
  return { ok: false, error: 'Unknown action.' };
}

/* =================== site content (videos, resources, lines) =================== */
const DEFAULT_CONTENT = [
  ['video', 'TSH Student Experience', "The Study Hub, what students see, and what you're promoting.", '', '', 'Yes'],
  ['video', 'Ambassador Account Setup', 'Your dashboard, customising your code and tracking referrals.', '', '', 'Yes'],
  ['resource', 'Terms and Conditions', 'Printable ambassador agreement', '', 'PDF', 'Yes'],
  ['resource', 'What TSH offers', 'Videos, practice, quizzes, solutions', '', 'PDF', 'Yes'],
  ['line', 'I am a TSH Ambassador and may earn when students use my code.', '', '', '', 'Yes'],
  ['line', 'Use my TSH Ambassador code [CODE] to get a discount.', '', '', '', 'Yes'],
  ['line', 'Study with direction. Practise with purpose. Prepare with confidence.', '', '', '', 'Yes'],
  ['line', 'Creating a TSH account is free, and selected topics are free to try.', '', '', '', 'Yes']
];
/** Content for the public site. withHidden: include hidden items (for the admin editor). */
function publicContent(withHidden) {
  const cache = CacheService.getScriptCache();
  if (!withHidden) { const hit = cache.get('content'); if (hit) return JSON.parse(hit); }
  const sh = sheet('content');
  const rows = sh && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues() : [];
  const out = { videos: [], resources: [], lines: [] };
  rows.forEach(([kind, title, text, link, type, visible]) => {
    if (!title) return;
    const show = String(visible).toLowerCase() !== 'no';
    if (!withHidden && !show) return;
    const item = { title: String(title).replace(/^'/, ''), text: String(text).replace(/^'/, ''), link: String(link), type: String(type), visible: show };
    if (kind === 'video') out.videos.push(item);
    if (kind === 'resource') out.resources.push(item);
    if (kind === 'line') out.lines.push(item);
  });
  if (!withHidden) cache.put('content', JSON.stringify(out), 300);
  return out;
}
function saveContent(c) {
  const sh = sheet('content');
  const safeUrl = u => { u = String(u || '').trim(); return /^https:\/\/[^\s"'<>]+$/i.test(u) ? u : ''; };
  const vis = v => (v.visible === false ? 'No' : 'Yes');
  const rows = [];
  (c.videos || []).forEach(v => rows.push(['video', clean(v.title), clean(v.text), safeUrl(v.link), '', vis(v)]));
  (c.resources || []).forEach(v => rows.push(['resource', clean(v.title), clean(v.text), safeUrl(v.link), clean(v.type).toUpperCase().slice(0, 5), vis(v)]));
  (c.lines || []).forEach(v => rows.push(['line', clean(v.title), '', '', '', vis(v)]));
  const keep = rows.filter(r => r[1]);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 6).clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, 6).setValues(keep);
  CacheService.getScriptCache().remove('content');
}
/** Save an uploaded file to Drive (TSH RESOURCES > Ambassador Hub uploads), viewable by anyone with the link. */
function uploadResource(d) {
  const name = String(d.name || 'file').replace(/[\\/:*?"<>|]/g, '-').slice(0, 120);
  const bytes = Utilities.base64Decode(String(d.data || ''));
  if (!bytes.length) return { ok: false, error: 'The file was empty.' };
  if (bytes.length > 15 * 1024 * 1024) return { ok: false, error: 'Files must be under 15 MB.' };
  const parent = DriveApp.getFolderById(CONFIG.RESOURCES_PARENT_ID);
  const it = parent.getFoldersByName('Ambassador Hub uploads');
  const folder = it.hasNext() ? it.next() : parent.createFolder('Ambassador Hub uploads');
  const file = folder.createFile(Utilities.newBlob(bytes, String(d.mime || 'application/octet-stream'), name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const ext = (name.includes('.') ? name.split('.').pop() : '').toUpperCase().slice(0, 4);
  return { ok: true, link: `https://drive.google.com/file/d/${file.getId()}/view`, type: ext };
}

function adminData(me) {
  const rows = key => { const sh = sheet(key); return sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, SHEETS[key].headers.length).getValues(); };
  const iso = v => v instanceof Date ? v.toISOString() : (v ? String(v) : '');
  const obj = (key, r) => Object.fromEntries(SHEETS[key].headers.map((h, i) => [h, iso(r[i])]));
  const apps = rows('apps').filter(r => r[0]).map(r => obj('apps', r)).reverse();
  const wds = rows('wd').filter(r => r[0]).map(r => obj('wd', r)).reverse();
  const ambs = rows('amb').filter(r => r[0]).map(r => obj('amb', r));
  return { ok: true, me: me.name, apps, wds, ambs, content: publicContent(true), hubAdminUrl: CONFIG.HUB_ADMIN_URL, sheetUrl: sheetUrl() };
}

/** Run once per admin from the editor: setAdminPassword('name@example.com', 'a-strong-password') */
function setAdminPassword(email, password) {
  email = String(email).trim().toLowerCase();
  if (!adminByEmail(email)) throw new Error(email + ' is not in CONFIG.ADMINS / PEOPLE.');
  if (String(password).length < 8) throw new Error('Use at least 8 characters.');
  const salt = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('PW_' + email, salt + ':' + hashPw(salt, password));
  Logger.log('Password set for ' + email);
}
function adminByEmail(email) {
  const k = CONFIG.ADMINS.find(k => CONFIG.PEOPLE[k] && CONFIG.PEOPLE[k].email.toLowerCase() === email);
  return k ? CONFIG.PEOPLE[k] : null;
}
function hashPw(salt, pw) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8)); }
function adminLogin(email, password) {
  email = String(email || '').trim().toLowerCase();
  const cache = CacheService.getScriptCache(), key = 'fail_' + email, fails = Number(cache.get(key) || 0);
  if (fails >= 5) return { ok: false, error: 'Too many attempts. Try again in 15 minutes.' };
  const person = adminByEmail(email), stored = PropertiesService.getScriptProperties().getProperty('PW_' + email);
  const good = person && stored && (() => { const [salt, h] = stored.split(':'); return hashPw(salt, String(password || '')) === h; })();
  if (!good) { cache.put(key, String(fails + 1), 900); return { ok: false, error: 'Email or password is incorrect.' }; }
  cache.remove(key);
  const exp = Date.now() + 12 * 3600 * 1000, payload = Utilities.base64EncodeWebSafe(email + '|' + exp);
  return { ok: true, token: payload + '.' + sign('admin|' + payload), name: person.name };
}
function verifyToken(t) {
  const [payload, sig] = String(t || '').split('.');
  if (!payload || sig !== sign('admin|' + payload)) return null;
  const [email, exp] = Utilities.newBlob(Utilities.base64DecodeWebSafe(payload)).getDataAsString().split('|');
  if (Date.now() > Number(exp)) return null;
  const person = adminByEmail(email);
  return person ? { email, name: person.name } : null;
}

/* =================== branded email building blocks =================== */
const BRAND = { violet: '#6d28d9', ink: '#0c1024', mute: '#62677f', line: '#e7e7ef', soft: '#f3efff', bg: '#f4f2fa', money: '#ea580c' };
const FONT = "font-family:'Plus Jakarta Sans','Segoe UI',Roboto,Helvetica,Arial,sans-serif";

function layout({ title, body, preheader }) {
  return `<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="color-scheme" content="light"></head>
<body style="margin:0;padding:0;background:${BRAND.bg}">
<span style="display:none!important;opacity:0;color:transparent;height:0;width:0;overflow:hidden">${esc(preheader || '')}</span>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:${BRAND.bg};padding:24px 12px"><tr><td align="center">
  <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:560px">
    <tr><td style="padding:4px 8px 18px">
      <table role="presentation" cellpadding="0" cellspacing="0"><tr>
        <td style="vertical-align:middle;padding-right:10px"><img src="cid:tshlogo" width="34" height="39" alt="TSH" style="display:block;border:0"></td>
        <td style="vertical-align:middle;${FONT};font-size:16px;font-weight:800;color:${BRAND.ink};line-height:1.2">TSH Ambassadors<br><span style="font-size:12px;font-weight:500;color:${BRAND.mute}">Transcended Study Hub</span></td>
      </tr></table>
    </td></tr>
    <tr><td style="background:#ffffff;border:1px solid ${BRAND.line};border-radius:18px;overflow:hidden">
      <div style="height:5px;background:linear-gradient(90deg,#ff3d6e,#ff6a2b,#ffa21f,#8b5cf6,#6d28d9);background-color:${BRAND.violet}"></div>
      <div style="padding:32px 28px 28px;${FONT};font-size:16px;line-height:1.6;color:#2d3250">
        <h1 style="margin:0 0 16px;font-size:24px;line-height:1.25;font-weight:800;color:${BRAND.ink};letter-spacing:-.02em">${title}</h1>
        ${body}
      </div>
    </td></tr>
    <tr><td style="padding:22px 12px;text-align:center;${FONT};font-size:12px;line-height:1.6;color:${BRAND.mute}">
      <b style="color:${BRAND.ink}">Turn daily study into exam preparation.</b><br>
      <a href="${CONFIG.SITE_URL}" style="color:${BRAND.violet};text-decoration:none">Ambassador Hub</a> &nbsp;·&nbsp;
      <a href="${CONFIG.HUB_URL}" style="color:${BRAND.violet};text-decoration:none">Study Hub</a> &nbsp;·&nbsp;
      <a href="${CONFIG.SITE_URL}/terms.html" style="color:${BRAND.violet};text-decoration:none">Terms</a><br>
      Questions? Email <a href="mailto:${CONFIG.CONTACT_EMAIL}" style="color:${BRAND.violet};text-decoration:none">${CONFIG.CONTACT_EMAIL}</a> or WhatsApp ${esc(CONFIG.CONTACT_WHATSAPP)}<br>© ${new Date().getFullYear()} ${CONFIG.ORG}, Zambia
    </td></tr>
  </table>
</td></tr></table></body></html>`;
}
function button(label, url, secondary) {
  const bg = secondary ? '#0c1024' : BRAND.violet;
  return `<table role="presentation" cellpadding="0" cellspacing="0" style="margin:8px 0 22px"><tr><td style="border-radius:12px;background:${bg}">
    <a href="${url}" style="display:inline-block;padding:14px 24px;${FONT};font-size:15px;font-weight:700;color:#ffffff;text-decoration:none;border-radius:12px">${esc(label)}</a></td></tr></table>`;
}
function stepBox(n, title, text) {
  return `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:18px 0 6px"><tr>
    <td width="40" style="vertical-align:top"><div style="width:30px;height:30px;border-radius:9px;background:${BRAND.soft};color:${BRAND.violet};${FONT};font-weight:800;font-size:14px;line-height:30px;text-align:center">${n}</div></td>
    <td style="vertical-align:top;${FONT}"><div style="font-weight:700;color:${BRAND.ink};font-size:16px;margin-bottom:2px">${esc(title)}</div><div style="color:#2d3250;font-size:15px">${text}</div></td></tr></table>`;
}
function table(rows) {
  return `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:16px 0 20px;border:1px solid ${BRAND.line};border-radius:12px;border-collapse:separate;overflow:hidden">${rows.map(([k, v], i) =>
    `<tr><td style="padding:10px 14px;${FONT};font-size:13px;color:${BRAND.mute};width:38%;vertical-align:top;${i ? `border-top:1px solid ${BRAND.line};` : ''}">${esc(k)}</td><td style="padding:10px 14px;${FONT};font-size:14px;color:${BRAND.ink};font-weight:600;vertical-align:top;${i ? `border-top:1px solid ${BRAND.line};` : ''}">${esc(v)}</td></tr>`).join('')}</table>`;
}
function infoBox(title, html) {
  return `<div style="margin:18px 0;padding:14px 16px;background:${BRAND.soft};border-radius:12px;${FONT};font-size:14px;color:#2d3250"><b style="color:${BRAND.ink}">${esc(title)}.</b> ${html}</div>`;
}
function codeBox(code) {
  return `<div style="margin:18px 0 8px;padding:18px;border-radius:14px;background:#0c1024;text-align:center;${FONT}"><div style="font-size:12px;color:#b9b6d6">Your ambassador code</div><div style="font-size:26px;font-weight:800;color:#ffffff;letter-spacing:.04em">${esc(code)}</div></div>`;
}
function bigAmount(amount, label) {
  return `<div style="margin:8px 0 4px;${FONT}"><span style="font-size:36px;font-weight:800;color:${BRAND.money};letter-spacing:-.02em">K${esc(amount)}</span> <span style="color:${BRAND.mute};font-size:14px">${esc(label)}</span></div>`;
}

function send(to, subject, html, cc) {
  if (!to) return;
  let result = 'Sent';
  try {
    const msg = { to, subject, htmlBody: html, body: htmlToText(html), name: 'TSH Ambassadors', inlineImages: { tshlogo: logoBlob() } };
    if (cc) msg.cc = cc; else msg.replyTo = CONFIG.CONTACT_EMAIL; // ambassadors' replies go to support
    MailApp.sendEmail(msg);
  } catch (err) { result = 'Failed: ' + err; console.error('Mail failed to ' + to + ': ' + err); }
  try { const lg = sheet('log'); if (lg) lg.appendRow([new Date(), to, cc || '', subject, result]); } catch (e) {}
}
/** One email to a route's people: addressed to "to" by name, copying "cc". */
function notify(route, subject, { title, preheader, body }) {
  const r = CONFIG.ROUTES[route], P = CONFIG.PEOPLE;
  const to = r.to.map(k => P[k]), cc = r.cc.map(k => P[k]);
  const names = to.map(p => p.name), hello = names.length > 1 ? names.slice(0, -1).join(', ') + ' and ' + names.slice(-1) : names[0];
  const html = layout({ title, preheader, body: `<p style="margin-top:0">Hi ${esc(hello)},</p>${body}<p style="color:#62677f;font-size:13px;margin-top:22px">Copied: ${esc(cc.map(p => p.name).join(', '))}</p>` });
  send(to.map(p => p.email).join(','), subject, html, cc.map(p => p.email).join(','));
}
let _logo;
function logoBlob() { return _logo || (_logo = DriveApp.getFileById(CONFIG.LOGO_FILE_ID).getBlob().setName('tsh.png')); }
function htmlToText(h) {
  return h.replace(/<style[\s\S]*?<\/style>/g, '').replace(/<a [^>]*href="([^"]+)"[^>]*>([\s\S]*?)<\/a>/g, '$2 ($1)')
    .replace(/<(br|\/p|\/tr|\/h1|\/div|\/li)>/g, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&middot;|·/g, '·')
    .replace(/\n\s*\n\s*\n+/g, '\n\n').trim();
}

/* =================== helpers =================== */
function sheet(key) { return SpreadsheetApp.getActive().getSheetByName(SHEETS[key].name); }
function sheetUrl() { return SpreadsheetApp.getActive().getUrl(); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function clean(v) { return String(v == null ? '' : v).trim().slice(0, 1000).replace(/^[=+\-@]/, "'$&"); } // blocks formula injection
function esc(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function normPhone(v) {
  let d = String(v == null ? '' : v).replace(/\D/g, '');
  if (d.startsWith('260')) d = d.slice(3);
  if (d.startsWith('0')) d = d.slice(1);
  return /^[79]\d{8}$/.test(d) ? '260' + d : null;
}
function makeRef(p) { return `${p}-${Utilities.formatDate(new Date(), CONFIG.TZ, 'yyMMdd')}-${Math.random().toString(36).slice(2, 6).toUpperCase()}`; }
function sign(ref) {
  const sig = Utilities.computeHmacSha256Signature(ref, PropertiesService.getScriptProperties().getProperty('LINK_SECRET'));
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 22);
}
function doneLink(ref) { return `${CONFIG.SITE_URL}/done.html?ref=${encodeURIComponent(ref)}&t=${sign(ref)}`; }
function findRow(sh, ref) {
  if (sh.getLastRow() < 2) return 0;
  const i = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().map(String).indexOf(ref);
  return i < 0 ? 0 : i + 2;
}
function findAmbassador(code) {
  const sh = sheet('amb');
  if (sh.getLastRow() < 2) return null;
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, SHEETS.amb.headers.length).getValues().find(x => String(x[0]).trim().toUpperCase() === code);
  if (!r) return null;
  return { code, name: String(r[1]), phone: normPhone(r[2]), email: String(r[3]).trim(), network: String(r[5]), mm: String(r[6]), mmName: String(r[7]), active: String(r[8]).trim().toUpperCase() };
}
function dueDate(from) {
  const d = new Date(from);
  if (d.getDay() === 0 || d.getDay() === 6) { while (d.getDay() !== 1) d.setDate(d.getDate() + 1); d.setHours(17, 0, 0, 0); return d; }
  do { d.setDate(d.getDate() + 1); } while (d.getDay() === 0 || d.getDay() === 6);
  return d;
}
function fmt(d) { return Utilities.formatDate(d, CONFIG.TZ, 'EEE d MMM, HH:mm'); }
function firstRaw(n) { return String(n).replace(/^'/, '').trim().split(/\s+/)[0] || 'there'; }
function firstName(n) { return esc(String(n).replace(/^'/, '').trim().split(/\s+/)[0] || 'there'); }
function mask(n) { const s = String(n).replace(/\s/g, ''); return s.length > 4 ? '••••' + s.slice(-4) : s; }
