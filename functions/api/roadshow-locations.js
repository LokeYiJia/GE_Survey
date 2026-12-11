// Only public location options are exposed. No account token is used here.
const SURVEY = "GE General Form";
export async function onRequest({ request, env }) {
  const json = (body, status = 200) => new Response(JSON.stringify(body), { status, headers: { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' } });
  if (request.method !== 'GET') return json({ ok: false }, 405);
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(env.LEADLANE_APPS_SCRIPT_URL || '')) return json({ ok: false, error: 'Location service is not configured.' }, 503);
  try {
    const url = new URL(env.LEADLANE_APPS_SCRIPT_URL); url.searchParams.set('action', 'roadshowLocations'); url.searchParams.set('survey', SURVEY);
    const response = await fetch(url, { redirect: 'follow', signal: AbortSignal.timeout(15000), cache: 'no-store' });
    const body = await response.json();
    if (!response.ok || body.ok !== true || !Array.isArray(body.locations) || body.locations.some(v => typeof v !== 'string' || !v.trim() || v.length > 150)) throw Error();
    return json({ ok: true, locations: body.locations });
  } catch { return json({ ok: false, error: 'Locations could not be loaded. Please retry.' }, 503); }
}
