// 全ページにBasic認証をかける。BASIC_USER / BASIC_PASS が未設定のときは誰も入れない（公開事故の防止）。
export async function onRequest({ request, env, next }) {
  const deny = (msg, code = 401) => new Response(msg, { status: code, headers: { 'WWW-Authenticate': 'Basic realm="shinryoken", charset="UTF-8"', 'Cache-Control': 'no-store' } });
  if (!env.BASIC_USER || !env.BASIC_PASS) return new Response('パスワードが未設定のため閲覧できません。', { status: 503, headers: { 'content-type': 'text/plain; charset=utf-8' } });
  const h = request.headers.get('Authorization') || '';
  if (!h.startsWith('Basic ')) return deny('認証が必要です');
  let dec = ''; try { dec = new TextDecoder().decode(Uint8Array.from(atob(h.slice(6)), c => c.charCodeAt(0))); } catch (e) { return deny('認証が必要です'); }
  const i = dec.indexOf(':'); const u = dec.slice(0, i), p = dec.slice(i + 1);
  const eq = async (a, b) => { const e = new TextEncoder(); const [x, y] = await Promise.all([crypto.subtle.digest('SHA-256', e.encode(a)), crypto.subtle.digest('SHA-256', e.encode(b))]); const A = new Uint8Array(x), B = new Uint8Array(y); let d = 0; for (let k = 0; k < A.length; k++) d |= A[k] ^ B[k]; return d === 0; };
  if (i < 0 || !(await eq(u, env.BASIC_USER)) || !(await eq(p, env.BASIC_PASS))) return deny('認証が必要です');
  const r = await next(); const o = new Response(r.body, r); o.headers.set('X-Robots-Tag', 'noindex, nofollow'); return o;
}
