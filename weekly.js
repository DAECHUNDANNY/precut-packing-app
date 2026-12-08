// 주간 프리컷 리스트(.xlsx) 읽기 - forms.html / app.html 공용. 외부 라이브러리 없음.
(function (g) {
  // 순수 자바스크립트 deflate 해제
  function inflate(src) {
    let pos = 0, bit = 0, cnt = 0, out = new Uint8Array(src.length * 4 + 1024), n = 0;
    const bits = need => { while (cnt < need) { if (pos >= src.length) throw new Error('파일이 잘렸습니다'); bit |= src[pos++] << cnt; cnt += 8; }
      const v = bit & ((1 << need) - 1); bit >>>= need; cnt -= need; return v; };
    const put = b => { if (n === out.length) { const g = new Uint8Array(out.length * 2); g.set(out); out = g; } out[n++] = b; };
    const table = lens => { const count = new Array(16).fill(0), offs = new Array(16).fill(0), sym = [];
      lens.forEach(l => count[l]++); count[0] = 0; for (let i = 1; i < 16; i++) offs[i] = offs[i-1] + count[i-1];
      lens.forEach((l, i) => { if (l) sym[offs[l]++] = i; }); return {count, sym}; };
    const decode = t => { let code = 0, first = 0, index = 0;
      for (let len = 1; len < 16; len++) { code |= bits(1); const c = t.count[len]; if (code - first < c) return t.sym[index + code - first];
        index += c; first = (first + c) << 1; code <<= 1; } throw new Error('압축을 풀 수 없습니다'); };
    const LB = [3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258];
    const LE = [0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0];
    const DB = [1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577];
    const DE = [0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13];
    let last = 0;
    while (!last) {
      last = bits(1); const type = bits(2);
      if (type === 0) { bit = 0; cnt = 0; const len = src[pos] | src[pos+1] << 8; pos += 4; for (let i = 0; i < len; i++) put(src[pos++]); continue; }
      let lit, dist;
      if (type === 1) { lit = table(Array.from({length:288}, (_, i) => i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8)); dist = table(new Array(30).fill(5)); }
      else {
        const nl = bits(5) + 257, nd = bits(5) + 1, nc = bits(4) + 4, order = [16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15], cl = new Array(19).fill(0);
        for (let i = 0; i < nc; i++) cl[order[i]] = bits(3);
        const ct = table(cl), lens = [];
        while (lens.length < nl + nd) { const s = decode(ct);
          if (s < 16) lens.push(s); else { const v = s === 16 ? lens[lens.length-1] : 0; let r = s === 16 ? 3 + bits(2) : s === 17 ? 3 + bits(3) : 11 + bits(7); while (r--) lens.push(v); } }
        lit = table(lens.slice(0, nl)); dist = table(lens.slice(nl));
      }
      for (;;) { const s = decode(lit);
        if (s < 256) put(s); else if (s === 256) break;
        else { let len = LB[s-257] + bits(LE[s-257]); const d = decode(dist), back = DB[d] + bits(DE[d]); while (len--) put(out[n - back]); } }
    }
    return out.subarray(0, n);
  }

  async function unzip(buf) {
    const dv = new DataView(buf), u8 = new Uint8Array(buf), td = new TextDecoder();
    let e = buf.byteLength - 22;
    while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('xlsx 파일이 아닙니다');
    const files = {};
    let p = dv.getUint32(e + 16, true);
    for (let i = 0, n = dv.getUint16(e + 10, true); i < n; i++) {
      const method = dv.getUint16(p + 10, true), size = dv.getUint32(p + 20, true);
      const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
      const lo = dv.getUint32(p + 42, true);
      files[td.decode(u8.subarray(p + 46, p + 46 + nl))] = { method, size, lo };
      p += 46 + nl + xl + cl;
    }
    return async function text(name) {
      const f = files[name];
      if (!f) return null;
      const start = f.lo + 30 + dv.getUint16(f.lo + 26, true) + dv.getUint16(f.lo + 28, true);
      const raw = u8.subarray(start, start + f.size);
      if (f.method === 0) return td.decode(raw);
      try {
        const s = new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
        return await new Response(s).text();
      } catch (_) { return td.decode(inflate(raw)); }
    };
  }
  const xml = s => new DOMParser().parseFromString(s, 'application/xml');
  const tags = (n, t) => Array.from(n.getElementsByTagName(t));

  async function open(buf) {
    const text = await unzip(buf);
    const wb = xml(await text('xl/workbook.xml'));
    const rels = {};
    tags(xml(await text('xl/_rels/workbook.xml.rels')), 'Relationship')
      .forEach(r => rels[r.getAttribute('Id')] = r.getAttribute('Target').replace(/^\/?(xl\/)?/, 'xl/'));
    const ssXml = await text('xl/sharedStrings.xml');
    const shared = ssXml ? tags(xml(ssXml), 'si').map(si =>
      tags(si, 't').filter(t => t.parentNode.nodeName !== 'rPh').map(t => t.textContent).join('')) : [];
    const sheets = tags(wb, 'sheet').map(s => ({ name: s.getAttribute('name'), path: rels[s.getAttribute('r:id')] }));
    // 시트 이름의 날짜(26.12.04)로 최신순
    const key = n => { const d = (n.match(/\d+/g) || []).slice(0, 3); if (d[0] && d[0].length === 4) d[0] = d[0].slice(2); return d.map(x => x.padStart(2, '0')).join(''); };
    sheets.sort((a, b) => key(b.name).localeCompare(key(a.name)));

    async function rows(sheet) {
      const doc = xml(await text(sheet.path));
      return tags(doc, 'row').map(row => {
        const out = [];
        tags(row, 'c').forEach(c => {
          let col = 0;
          for (const ch of c.getAttribute('r').replace(/\d+/g, '')) col = col * 26 + ch.charCodeAt(0) - 64;
          const t = c.getAttribute('t'), v = tags(c, 'v')[0];
          let val = '';
          if (t === 's' && v) val = shared[+v.textContent];
          else if (t === 'inlineStr') val = tags(c, 't').map(x => x.textContent).join('');
          else if (v) val = v.textContent;
          out[col - 1] = String(val).trim();
        });
        return out;
      });
    }
    return { sheets: sheets.map(s => s.name), rows: name => rows(sheets.find(s => s.name === name)), groups: async name => parseGroups(await rows(sheets.find(s => s.name === name))),
      info: async name => parseInfo(await rows(sheets.find(s => s.name === name))) };
  }

  // 엑셀 날짜 숫자 -> '2026-12-10'
  function isoDay(v) {
    const n = Number(v);
    return n > 40000 && n < 60000 ? new Date(Math.round((n - 25569) * 864e5)).toISOString().slice(0, 10) : '';
  }
  // 화면에 보여 줄 출고 정보: {date:'12/10(목)', left:'D-6', soon, how:'BOAT'}. 날짜가 없으면 date:''
  function ship(g) {
    const dates = [...(g.dates || [])].sort(), how = (g.how || []).join('·');
    if (!dates.length) return {date:'', left:'', soon:false, how};
    const day = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
    const short = s => { const d = day(s); return `${d.getMonth() + 1}/${d.getDate()}(${'일월화수목금토'[d.getDay()]})`; };
    const now = new Date(), diff = Math.round((day(dates[0]) - new Date(now.getFullYear(), now.getMonth(), now.getDate())) / 864e5);
    return {date: dates.map(short).join(', '), how,
      past: diff < 0, left: diff > 0 ? `D-${diff}` : diff === 0 ? '오늘' : '출고일 지남', soon: diff >= 0 && diff <= 3};
  }

  // A=바이어(묶음 첫 줄만) C=오더 D=종류 F=수량 H=도착 K=단위
  function parseGroups(rows) {
    const groups = [];
    let cur = null;
    for (const r of rows) {
      const a = r[0] || '';
      if (/주차|TOTAL/i.test(a)) { cur = null; continue; }
      if (!r[2] || !r[3] || r[2] === '오더번호') continue;
      if (a || !cur) {
        const label = a.replace(/\s+/g, ' ');
        cur = {
          label: label || '(이름 없음)', dest: r[7] || '', rows: [],
          buyer: /ANDOVER|앤도버/i.test(label) ? 'andover' : /RILEY|라일리/i.test(label) ? 'riley'
            : /TREND/i.test(label) ? 'trendfulla' : /MAKOWER|마코워/i.test(label) ? 'makower' : 'etc',
          drop: /드롭|2GZ|ZEBRA|HARPER|NUTEX|퀼트|QUILT|CONCORD/i.test(label),
          how: [], dates: [],                       // B=선적수단(BOAT·FEDEX…), G=출고일
        };
        groups.push(cur);
      }
      const how = (r[1] || '').toUpperCase(), day = isoDay(r[6]);
      if (/^(BOAT|AIR|FEDEX|UPS|DHL|TRUCK)/.test(how) && !cur.how.includes(how)) cur.how.push(how);
      if (day && !cur.dates.includes(day)) cur.dates.push(day);
      cur.rows.push({ order: r[2], kind: r[3].replace(/\s+/g, ' '), qty: Math.round(+r[5] || +r[4] || 0), unit: r[10] || '', spec: r[9] || '' });
    }
    return groups.sort((x, y) => shipKey(x).localeCompare(shipKey(y)));
  }
  // 줄 세우는 값: 다가오는 출고일 순 -> 날짜 없는 건 -> 지난 건(최근 것부터)
  function shipKey(g) {
    const first = [...(g.dates || [])].sort()[0], d = new Date(), p = n => String(n).padStart(2, '0');
    if (!first) return '1';
    const today = `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
    return first >= today ? '0' + first : '2' + String(1e8 - +first.replace(/-/g, ''));
  }

  // 3번 프로그램이 한참 오른쪽 칸에 숨겨 둔 오더정보 (DCINFO:[[바이어,오더,도착지,PO,GROUP],…])
  function parseInfo(rows) {
    const out = [];
    for (const r of rows) for (const v of r) {          // 열이 밀려도 찾도록 줄 전체를 본다
      if (!v || !v.startsWith('DCINFO:')) continue;
      try { for (const [buyer, order, to, po, group] of JSON.parse(v.slice(7))) out.push({buyer, order, to, po, group}); } catch (_) {}
    }
    return out;
  }
  // 리스트 안의 정보가 우선, 없는 건만 따로 첨부한 오더정보 파일에서
  function mergeInfo(inList, inFile) {
    const key = x => [x.buyer, x.order, x.to].join('|'), join = (a, b) => [...new Set([...a.split(', '), ...b.split(', ')].filter(Boolean))].join(', ');
    const map = new Map();
    for (const x of inList) { const had = map.get(key(x)); map.set(key(x), had ? {...had, po:join(had.po, x.po), group:join(had.group, x.group)} : {...x}); }
    for (const x of inFile) { const had = map.get(key(x)); if (!had) map.set(key(x), x); else { had.po = had.po || x.po; had.group = had.group || x.group; } }
    return [...map.values()];
  }

  // 앤도버 종류 코드 'FQ-NAME-36' -> {size:'FQ', code:'NAME', count:36, bpu:4}
  function andoverKind(kind) {
    const m = kind.toUpperCase().match(/^(FQ|F8|2S|1S|3S|10|5)-(.+?)(?:-(\d+))?$/);
    if (!m) return null;
    return { size: m[1], code: m[2], count: m[3] ? +m[3] : null, bpu: (m[1] === '5' || m[1] === '1S') ? 12 : 4 };
  }

  // 가득 찬 박스 1개 수량 (앤도버는 UNIT, 라일리는 EA. 40FT 실제 패킹리스트 최빈값)
  const FULL = {
    andover: {'5':13, '10':10, '2S':10, 'FQ':{21:5,24:5,25:5,26:5,27:5,28:4,30:4,33:3,36:3}, 'F8':{30:8,36:6}},
    riley: {'5':200, '10':50, 'RP':40, 'FQ':{12:40,18:28,21:26,24:21,32:14,36:12}},
  };
  // 주간 리스트 수량으로 어림한 박스 수
  function estimate(buyer, rows) {
    const table = FULL[buyer === 'riley' ? 'riley' : 'andover'];
    return rows.reduce((sum, r) => {
      const m = String(r.kind).toUpperCase().match(/^(5|10|2S|RP|FQ|F8)-/);
      if (!m) return sum;                      // 헤더·1YD 등 부피가 작은 것
      let full = table[m[1]];
      if (typeof full === 'object') full = full[+(String(r.kind).match(/-(\d+)$/) || [])[1]] || (buyer === 'riley' ? 21 : 5);
      return sum + (full ? r.qty / full : 0);
    }, 0);
  }
  // 드롭십이라도 양이 많으면 40FT 양식. SR 완성본: 드롭십 90% 가 4박스 이하(최대 13), 40FT 는 하위 25% 가 12박스 이상
  const LARGE_BOXES = 10;
  const isLarge = (buyer, rows) => buyer !== 'trendfulla' && estimate(buyer, rows) > LARGE_BOXES;

  // PC 서버로 열었으면 NAS 최신 파일을 바로 받는다. 안 되면 null.
  async function fromServer() {
    try {
      const res = await fetch('weekly.xlsx', { cache: 'no-store' });
      if (!res.ok) return null;
      const name = decodeURIComponent(res.headers.get('X-File-Name') || '주간 프리컷 리스트');
      return { name, book: await open(await res.arrayBuffer()) };
    } catch (_) { return null; }
  }

  g.Weekly = { estimate, isLarge, ship, shipKey, open, fromServer, parseGroups, parseInfo, mergeInfo, andoverKind };
})(window);
