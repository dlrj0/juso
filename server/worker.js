// 카카오·TMAP 키를 Cloudflare 비밀값에 두고 대신 호출하는 Worker.
// 키 값은 이 파일에 적지 않는다. 등록: npx wrangler secret put KAKAO_REST_KEY

// 웹 사이트를 배포하는 주소. 다른 주소에 올리면 여기에 추가한다.
// (다른 웹사이트가 브라우저에서 부르는 것만 막는다. 스크립트 직접 호출은 아래 호출량 제한이 막는다)
const ALLOWED_ORIGINS = ['https://ju-so.vercel.app'];

// [IP 하나의 하루 상한, 전체 하루 상한]
const LIMITS = {
  kakao: [3000, 40000],
  tmap: [100, 1000],
  mapkey: [200, 5000],
};

const isCoord = (v) => typeof v === 'string' && /^-?\d{1,3}(\.\d{1,15})?$/.test(v);

function json(data, status = 200) {
  return new Response(JSON.stringify(data), { status, headers: { 'Content-Type': 'application/json; charset=utf-8' } });
}

async function allow(request, env, kind) {
  const ip = request.headers.get('CF-Connecting-IP') || 'unknown';
  const [perIp, total] = LIMITS[kind];
  const stub = env.LIMITER.get(env.LIMITER.idFromName('global'));
  const res = await stub.fetch('https://limiter/', { method: 'POST', body: JSON.stringify({ kind, ip, perIp, total }) });
  return (await res.json()).ok;
}

async function relay(url, options) {
  const upstream = await fetch(url, { ...options, signal: AbortSignal.timeout(20000) });
  // 키 인증 실패는 사용자가 고칠 수 없으므로 서버 오류로 바꿔 알린다
  const status = upstream.status === 401 || upstream.status === 403 ? 502 : upstream.status;
  return new Response(await upstream.text(), { status, headers: { 'Content-Type': 'application/json; charset=utf-8' } });
}

async function route(request, env) {
  const url = new URL(request.url);
  const name = `${request.method} ${url.pathname}`;
  const q = url.searchParams;
  const limited = () => json({ code: -10, msg: 'limit has been exceeded' }, 429);
  const kakao = () => ({ headers: { Authorization: `KakaoAK ${env.KAKAO_REST_KEY.trim()}` } });

  if (name === 'GET /coord2address') {
    const x = q.get('x'), y = q.get('y');
    if (!isCoord(x) || !isCoord(y)) return json({ msg: 'bad request' }, 400);
    if (!(await allow(request, env, 'kakao'))) return limited();
    return relay(`https://dapi.kakao.com/v2/local/geo/coord2address.json?x=${x}&y=${y}&input_coord=WGS84`, kakao());
  }

  if (name === 'GET /address') {
    const query = q.get('query');
    if (!query || !query.trim() || query.length > 100) return json({ msg: 'bad request' }, 400);
    if (!(await allow(request, env, 'kakao'))) return limited();
    return relay(`https://dapi.kakao.com/v2/local/search/address.json?size=5&query=${encodeURIComponent(query)}`, kakao());
  }

  if (name === 'GET /mapkey') {
    if (!(await allow(request, env, 'mapkey'))) return limited();
    return json({ jsKey: env.KAKAO_MAP_JS_KEY.trim() });
  }

  if (name === 'POST /tmapRoute') {
    let b;
    try { b = await request.json(); } catch { return json({ msg: 'bad request' }, 400); }
    if (!b || ![b.startX, b.startY, b.endX, b.endY].every(isCoord)) return json({ msg: 'bad request' }, 400);
    const body = {
      startX: b.startX, startY: b.startY, endX: b.endX, endY: b.endY,
      reqCoordType: 'WGS84GEO', resCoordType: 'WGS84GEO', searchOption: '0',
      startName: '출발지', endName: '도착지',
    };
    if (b.passList !== undefined) {
      if (typeof b.passList !== 'string' || b.passList.length > 1000 || !/^[\d.,_-]+$/.test(b.passList)) {
        return json({ msg: 'bad request' }, 400);
      }
      body.passList = b.passList;
    }
    if (!(await allow(request, env, 'tmap'))) return limited();
    return relay('https://apis.openapi.sk.com/tmap/routes?version=1&format=json', {
      method: 'POST',
      headers: { appKey: env.TMAP_APP_KEY.trim(), 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify(body),
    });
  }

  return json({ msg: 'not found' }, 404);
}

export default {
  async fetch(request, env) {
    const origin = request.headers.get('Origin');
    if (origin && !ALLOWED_ORIGINS.includes(origin)) return json({ msg: 'forbidden' }, 403);
    let response;
    if (request.method === 'OPTIONS') {
      response = new Response(null, { status: 204, headers: { 'Access-Control-Allow-Methods': 'GET, POST', 'Access-Control-Allow-Headers': 'Content-Type', 'Access-Control-Max-Age': '86400' } });
    } else {
      try {
        response = await route(request, env);
      } catch (e) {
        console.error(new URL(request.url).pathname, e.name, e.message);
        response = json({ msg: 'server error' }, 500);
      }
    }
    if (origin) {
      response.headers.set('Access-Control-Allow-Origin', origin);
      response.headers.set('Vary', 'Origin');
    }
    return response;
  },
};

// 하루 호출 수를 세는 Durable Object (무료 요금제의 SQLite 저장소)
export class Limiter {
  constructor(ctx) {
    this.sql = ctx.storage.sql;
    this.sql.exec('CREATE TABLE IF NOT EXISTS counts (day TEXT, k TEXT, n INTEGER, PRIMARY KEY (day, k))');
  }

  async fetch(request) {
    const { kind, ip, perIp, total } = await request.json();
    const day = new Date(Date.now() + 9 * 3600 * 1000).toISOString().slice(0, 10); // KST
    const ipKey = `${kind}:${ip}`;
    const totalKey = `${kind}:*`;
    const count = (k) => this.sql.exec('SELECT n FROM counts WHERE day = ? AND k = ?', day, k).toArray()[0]?.n ?? 0;
    const used = count(totalKey);
    if (count(ipKey) >= perIp || used >= total) return Response.json({ ok: false });
    if (used === 0) this.sql.exec('DELETE FROM counts WHERE day < ?', day);
    for (const k of [ipKey, totalKey]) {
      this.sql.exec('INSERT INTO counts (day, k, n) VALUES (?, ?, 1) ON CONFLICT (day, k) DO UPDATE SET n = n + 1', day, k);
    }
    return Response.json({ ok: true });
  }
}
