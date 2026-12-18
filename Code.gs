/** @OnlyCurrentDoc */
// Successor Matching Agent - paste into Extensions > Apps Script
const MODEL = 'gemini-3.5-flash-lite'; // free-tier model; change only if AI Studio no longer lists it
const FALLBACK_MODEL = 'gemini-3.1-flash-lite'; // free-tier backup if the main model is busy
const W = {skills: 50, experience: 20, performance: 15, potential: 15};
const STALE_DAYS = 365;
const TOP_N = 5; // candidates listed per role
const ORDER = ['Ready Now', 'Ready 1-2 years', 'Ready 3-5 years', 'Data unavailable'];

const SYSTEM_PROMPT = `You support succession planning at a Canadian tech company.
Scores and readiness are final: never change them.
For each candidate, using only the data given, return JSON:
{"candidates":[{"employee_id":"","rationale":"","development_actions":""}]}
rationale: 1-2 plain sentences on why this readiness level, citing the gaps. match_score is points out of 100,
not a percentage: never add a % sign.
development_actions: exactly one concrete action per gap in the candidate's gaps list, in the same order
(most important first), numbered, each with a time frame, as one string. If there are no gaps, give
1-2 actions to prepare for the role.
Never mention or infer age, gender, race, religion, disability, family status or any
other protected ground under the Ontario Human Rights Code. No praise words.`;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Succession Agent')
    .addItem('Run matching for all roles', 'runMatching')
    .addToUi();
}

function rows_(name) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sheet) throw new Error('Missing tab: ' + name);
  const v = sheet.getDataRange().getValues();
  const h = v.shift().map(k => String(k).trim());
  return v.filter(r => r[0] !== '').map(r =>
    Object.fromEntries(h.map((k, i) => [k, typeof r[i] === 'string' ? r[i].trim() : r[i]])));
}

function runMatching() {
  const roles = rows_('Roles'), roleSkills = rows_('Role_Skills');
  const emps = rows_('Employees'), empSkills = rows_('Employee_Skills');
  const out = SpreadsheetApp.getActive().getSheetByName('Results');
  const today = new Date();
  const incumbentOf = Object.fromEntries(roles.map(r => [r.incumbent_employee_id, r.role_id]));
  roles.forEach(role => {
    const req = roleSkills.filter(s => s.role_id === role.role_id);
    const top = emps
      .filter(e => e.employee_id !== role.incumbent_employee_id && e.aspiration !== 'Not interested')
      .filter(e => !(Number(e.job_level) > Number(role.role_level))) // skip people already more senior than the role
      .map(e => score_(role, req, e, empSkills.filter(s => s.employee_id === e.employee_id), today))
      .filter(c => c.readiness !== 'Not a current successor')
      .sort((a, b) => ORDER.indexOf(a.readiness) - ORDER.indexOf(b.readiness) || (b.match_score || 0) - (a.match_score || 0))
      .slice(0, TOP_N);
    if (!top.length) {
      out.appendRow([today, role.role_id, '', '', 'No successor identified', '', '', '', 'Coverage risk', '', '']);
      return;
    }
    let notes = {}, aiError = '';
    try {
      notes = callGemini_(role, req, top.filter(c => c.readiness !== 'Data unavailable'));
    } catch (err) {
      aiError = 'AI notes unavailable (' + String(err.message).slice(0, 60) + '); scores are still valid, rerun later';
    }
    top.forEach(c => {
      const n = notes[String(c.employee_id).trim().toUpperCase()] || {};
      if (incumbentOf[c.employee_id]) c.flags.unshift('Incumbent of critical role ' + incumbentOf[c.employee_id] + ': moving them creates a second vacancy');
      if (aiError) c.flags.push(aiError);
      else if (c.readiness !== 'Data unavailable' && !n.rationale) c.flags.push('AI notes missing for this candidate; rerun later');
      out.appendRow([today, role.role_id, c.employee_id, c.match_score, c.readiness,
        c.gaps.map(g => `${g.skill} (${g.current}/${g.required})`).join('; '),
        text_(n.development_actions), text_(n.rationale), c.flags.join('; '), '', '']);
    });
  });
}

function score_(role, req, e, have, today) {
  let wSum = 0, wFit = 0, maxCritGap = 0;
  const gaps = [], flags = [];
  let stale = 0;
  req.forEach(r => {
    const h = have.find(s => s.skill_name === r.skill_name);
    const cur = h ? Number(h.current_level) : 0;
    const need = Number(r.required_level), w = Number(r.weight);
    wSum += w;
    wFit += w * Math.min(need ? cur / need : 1, 1);
    if (cur < need) gaps.push({skill: r.skill_name, current: cur, required: need, weight: w});
    if (w === 3) maxCritGap = Math.max(maxCritGap, need - cur);
    if (h && isStale_(h.assessed_date, today)) stale++;
  });
  if (stale) flags.push(stale + ' skill rating(s) older than 12 months');
  if (isStale_(e.last_updated, today)) flags.push('Stale employee record');
  if (e.aspiration === 'Unknown' || e.aspiration === '') flags.push('Aspiration unknown: hold career conversation');
  const skills = wSum ? wFit / wSum : 0;
  const yrs = Math.min(Number(e.years_total_experience) / (Number(role.min_years_experience) || 1), 1);
  const minLead = Number(role.min_leadership_years) || 0;
  const lead = minLead > 0 ? Math.min(Number(e.people_leadership_years) / minLead, 1) : 1;
  const exp = 0.5 * yrs + 0.5 * lead;
  const pc = Number(e.perf_rating_current), pp = Number(e.perf_rating_prior);
  const pot = Number(e.potential_rating);
  const s = Math.round((W.skills * skills + W.experience * exp +
    W.performance * (pc + pp) / 6 + W.potential * pot / 3) * 10) / 10;
  gaps.sort((a, b) => b.weight * (b.required - b.current) - a.weight * (a.required - a.current));
  const base = {employee_id: e.employee_id, gaps: gaps.slice(0, 3), flags};
  if (isNaN(s) || [e.years_total_experience, e.people_leadership_years, e.perf_rating_current,
      e.perf_rating_prior, e.potential_rating].some(x => x === '')) {
    flags.push('Missing numeric data: fill experience, leadership, performance and potential');
    return Object.assign(base, {match_score: '', readiness: 'Data unavailable'});
  }
  const bands = ['Ready Now', 'Ready 1-2 years', 'Ready 3-5 years', 'Not a current successor'];
  let b;
  if (s >= 80 && pc >= 2 && pp >= 2) b = 0;
  else if (s >= 65) b = 1;
  else if (s >= 50 && pot >= 2) b = 2;
  else b = 3;
  if (maxCritGap >= 2) b = Math.max(b, 1); // critical skill 2 levels short: not Ready Now
  if (maxCritGap >= 3) b = Math.max(b, 2); // critical skill 3+ levels short: 3-5 years at best
  if (skills < 0.5) b = 3;                 // under half the required skills: not a successor
  const readiness = bands[b];
  return Object.assign(base, {match_score: s, readiness});
}

function isStale_(d, today) {
  if (!(d instanceof Date)) return false;
  return (today - d) / 86400000 > STALE_DAYS;
}

function text_(x) {
  if (x === undefined || x === null) return '';
  return Array.isArray(x) ? x.join('; ') : String(x);
}

const NOTES_SCHEMA = {
  type: 'OBJECT',
  properties: {candidates: {type: 'ARRAY', items: {type: 'OBJECT',
    properties: {employee_id: {type: 'STRING'}, rationale: {type: 'STRING'}, development_actions: {type: 'STRING'}},
    required: ['employee_id', 'rationale', 'development_actions']}}},
  required: ['candidates']
};

function parseNotes_(text) {
  let data = JSON.parse(String(text).trim().replace(/^```(json)?/i, '').replace(/```$/, ''));
  if (!Array.isArray(data)) data = data.candidates || Object.values(data).find(Array.isArray) || [];
  const out = {};
  data.forEach(c => {
    const id = c && (c.employee_id || c.employeeId || c.id);
    if (!id) return;
    out[String(id).trim().toUpperCase()] = {
      rationale: c.rationale || c.reason || '',
      development_actions: c.development_actions || c.developmentActions || c.actions || ''
    };
  });
  return out;
}

function callGemini_(role, req, cands) {
  if (!cands.length) return {};
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) throw new Error('Add GEMINI_API_KEY in Project Settings > Script Properties');
  const prompt = SYSTEM_PROMPT + '\n\nROLE:\n' + JSON.stringify({role, required_skills: req}) +
    '\n\nCANDIDATES:\n' + JSON.stringify(cands);
  let lastError = '', useSchema = true;
  for (const model of [MODEL, FALLBACK_MODEL]) {
    for (let attempt = 1; attempt <= 3; attempt++) {
      const config = {responseMimeType: 'application/json', temperature: 0.2};
      if (useSchema) config.responseSchema = NOTES_SCHEMA;
      const res = UrlFetchApp.fetch(
        'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          headers: {'x-goog-api-key': key},
          payload: JSON.stringify({contents: [{parts: [{text: prompt}]}], generationConfig: config})
        });
      const code = res.getResponseCode();
      if (code === 200) {
        const parts = JSON.parse(res.getContentText()).candidates[0].content.parts;
        return parseNotes_(parts.map(p => p.text || '').join(''));
      }
      lastError = 'Gemini error ' + code;
      if (code === 400 && useSchema) { useSchema = false; attempt--; continue; } // retry once without the schema
      if (code === 400 || code === 401 || code === 403) throw new Error(lastError + ': ' + res.getContentText());
      if (code === 404) break;              // model not available: try the backup model
      if (attempt < 3) Utilities.sleep(4000 * attempt); // busy (429/500/503): wait 4s, then 8s, and retry
    }
  }
  throw new Error(lastError);
}
