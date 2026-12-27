const cors = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "Content-Type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};
export default async (request) => {
  if (request.method === "OPTIONS") return new Response(null, { status: 204, headers: cors });
  if (request.method !== "POST") return Response.json({ success: false, error: "Method not allowed" }, { status: 405, headers: cors });
  const scriptUrl = process.env.APPS_SCRIPT_URL;
  if (!scriptUrl) return Response.json({ success: false, error: "Environment variable APPS_SCRIPT_URL belum diatur." }, { status: 500, headers: cors });
  try {
    const body = await request.text();
    const upstream = await fetch(scriptUrl, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body, redirect: "follow" });
    const text = await upstream.text();
    return new Response(text, { status: upstream.ok ? 200 : upstream.status, headers: { ...cors, "Content-Type": "application/json; charset=utf-8" } });
  } catch (error) {
    return Response.json({ success: false, error: error.message || "Apps Script tidak dapat dihubungi." }, { status: 502, headers: cors });
  }
};
