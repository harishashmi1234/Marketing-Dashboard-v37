// api/leads.js
// Vercel Serverless Function — best-effort proxy to Meta Lead Ads "individual lead records".
//
// This is a NEW, self-contained endpoint for the Leads tab. The Leads tab's METRICS (counts, CPL,
// trends, by campaign/program) come live from /api/meta and need no extra permission. THIS endpoint
// adds the actual lead-form submissions (name / email / phone per lead), which Meta gates behind the
// `leads_retrieval` permission + a Page access token where you're an admin. It degrades gracefully:
// if that isn't available, it returns { available:false, reason } and the tab still shows all metrics.
//
// Env vars (reuses the existing Meta/Facebook ones — nothing new required):
//   META_ACCESS_TOKEN   the system-user token (also used by /api/meta, /api/facebook)
//   FB_PAGE_ID          optional — the Page whose lead forms to read (else first Page on the token)
//   FB_PAGE_TOKEN       optional — a long-lived Page token (else fetched from /me/accounts)
//
// Endpoint:
//   GET /api/leads   -> { configured, available, count, leads:[{ name,email,phone,campaign,form,createdTime,fields }], forms, reason }

const GRAPH_VERSION = 'v21.0';
const GRAPH = 'https://graph.facebook.com/' + GRAPH_VERSION;

function norm(s) { return (s == null ? '' : String(s)).trim(); }
async function fetchJSON(url) { const r = await fetch(url); return r.json().catch(() => ({})); }

// Resolve a Page id + Page access token from FB_PAGE_TOKEN/FB_PAGE_ID or /me/accounts.
async function resolvePage(userToken, wantId, presetToken) {
  if (presetToken && wantId) return { id: wantId, token: presetToken, name: '' };
  const data = await fetchJSON(GRAPH + '/me/accounts?fields=id,name,access_token&limit=100&access_token=' + encodeURIComponent(userToken));
  if (data.error) throw new Error(data.error.message);
  const pages = data.data || [];
  if (!pages.length) return null;
  const chosen = (wantId && pages.find((p) => String(p.id) === String(wantId))) || pages[0];
  return { id: chosen.id, token: presetToken || chosen.access_token, name: chosen.name || '' };
}

// Prettify a raw field key into a readable label when the form doesn't give one.
function prettyKey(k) {
  return String(k || '').replace(/[_?]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/^\w/, (c) => c.toUpperCase());
}

// Flatten Lead Ads field_data into an ORDERED [{key,label,value}] list (every custom question is kept),
// plus friendly name/email/phone for the summary columns. labelMap maps a form's field key -> question label.
function normalizeLead(l, formName, labelMap) {
  const o = {};
  const fields = [];
  (l.field_data || []).forEach((f) => {
    const key = f.name || '';
    const value = (f.values && f.values.join(', ')) || '';
    o[key.toLowerCase()] = value;
    const label = (labelMap && (labelMap[key] || labelMap[key.toLowerCase()])) || prettyKey(key);
    fields.push({ key, label, value });
  });
  const name = o['full_name'] || [o['first_name'], o['last_name']].filter(Boolean).join(' ') || o['name'] || '';
  return {
    id: l.id || '',
    name: name,
    email: o['email'] || '',
    phone: o['phone_number'] || o['phone'] || o['work_phone_number'] || '',
    city: o['city'] || o['town'] || '',
    campaign: l.campaign_name || '',
    adName: l.ad_name || '',
    form: formName || '',
    createdTime: l.created_time || '',
    fields: fields
  };
}

module.exports = async function handler(req, res) {
  res.setHeader('Cache-Control', 's-maxage=120, stale-while-revalidate=300');

  const token = process.env.META_ACCESS_TOKEN;
  const pageId = process.env.FB_PAGE_ID;
  const pageToken = process.env.FB_PAGE_TOKEN;

  if (!token) {
    res.status(200).json({ configured: false, available: false, error: 'META_ACCESS_TOKEN not set.', leads: [], forms: [] });
    return;
  }

  try {
    const page = await resolvePage(token, pageId, pageToken);
    if (!page) {
      res.status(200).json({ configured: true, available: false, reason: 'No Facebook Page found on this token (lead forms live on a Page). Set FB_PAGE_ID / FB_PAGE_TOKEN.', leads: [], forms: [] });
      return;
    }

    // List the Page's lead-gen forms (including their questions so we can show real field labels).
    const formsData = await fetchJSON(GRAPH + '/' + encodeURIComponent(page.id) + '/leadgen_forms?fields=id,name,status,leads_count,questions&limit=100&access_token=' + encodeURIComponent(page.token));
    if (formsData.error) {
      const m = formsData.error.message || 'Could not list lead forms';
      const perm = /permission|leads_retrieval|\(#10\)|\(#200\)/i.test(m);
      res.status(200).json({ configured: true, available: false, reason: perm ? 'The token needs the leads_retrieval permission (and Page admin role) to read individual leads. Metrics above are still live.' : m, leads: [], forms: [] });
      return;
    }
    const forms = (formsData.data || []);
    if (!forms.length) {
      res.status(200).json({ configured: true, available: true, count: 0, leads: [], forms: [], reason: 'No Lead Ad forms found on this Page yet.' });
      return;
    }

    // Pull recent leads from the most relevant forms (cap the number of forms to stay within time).
    const pickForms = forms.slice(0, 12);
    const all = [];
    let firstErr = null;
    for (const f of pickForms) {
      // Map this form's field keys -> human question labels (e.g. "Which city is your school based in?").
      const labelMap = {};
      (f.questions || []).forEach((qn) => { if (qn && qn.key) labelMap[qn.key] = qn.label || qn.name || qn.key; });
      const ld = await fetchJSON(GRAPH + '/' + encodeURIComponent(f.id) + '/leads?fields=' +
        encodeURIComponent('created_time,campaign_name,ad_name,field_data') + '&limit=200&access_token=' + encodeURIComponent(page.token));
      if (ld.error) { if (!firstErr) firstErr = ld.error.message; continue; }
      for (const l of (ld.data || [])) all.push(normalizeLead(l, f.name, labelMap));
    }

    if (!all.length && firstErr) {
      const perm = /permission|leads_retrieval|\(#10\)|\(#200\)/i.test(firstErr);
      res.status(200).json({ configured: true, available: false, reason: perm ? 'The token needs the leads_retrieval permission (and Page admin role) to read individual leads. Metrics above are still live.' : firstErr, leads: [], forms: forms.map((f) => ({ name: f.name, count: f.leads_count || 0 })) });
      return;
    }

    all.sort((a, b) => new Date(b.createdTime) - new Date(a.createdTime));
    res.status(200).json({
      configured: true, available: true, fetchedAt: new Date().toISOString(),
      count: all.length, leads: all.slice(0, 200),
      forms: forms.map((f) => ({ name: f.name, status: f.status || '', count: f.leads_count || 0 }))
    });
  } catch (e) {
    res.status(200).json({ configured: true, available: false, reason: String(e && e.message ? e.message : e), leads: [], forms: [] });
  }
};

module.exports._test = { norm, normalizeLead };
