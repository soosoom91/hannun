/* 이용내역 대조: 캡처 사진(글자 인식) 또는 엑셀 → 거래 목록 → 가계부와 맞춰보기 */
(function (root) {
  const SKIP_LINE = /잔액|누적|합계|총\s*액|총\s*금액|한도|청구|결제\s*예정|포인트|적립|할인|캐시백\s*예정|이용가능/;

  function num(v) {
    if (typeof v === 'number') return v;
    const s = String(v ?? '').replace(/[,\s원]/g, '');
    return /^[-+]?\d+(\.\d+)?$/.test(s) ? Number(s) : NaN;
  }

  // 여러 모양의 날짜 → Date (시각이 없으면 낮 12시)
  function parseDate(v, year) {
    if (v instanceof Date && !isNaN(v)) return v;
    if (typeof v === 'number' && v > 30000 && v < 80000) return new Date(Math.round((v - 25569) * 864e5) + new Date().getTimezoneOffset() * 6e4);
    const s = String(v ?? '');
    const t = s.match(/(\d{1,2}):(\d{2})/);
    const hh = t ? +t[1] : 12, mm = t ? +t[2] : 0;
    let m = s.match(/(20\d{2})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3], hh, mm);
    m = s.match(/(?:^|\D)(\d{2})[.\-\/](\d{1,2})[.\-\/](\d{1,2})(?!\d)/);
    if (m) return new Date(2000 + +m[1], +m[2] - 1, +m[3], hh, mm);
    m = s.match(/(?:^|[^\d,])(\d{1,2})\s*(?:월\s*|[.\/])\s*(\d{1,2})\s*일?(?![\d,])/);
    if (m && +m[1] >= 1 && +m[1] <= 12 && +m[2] >= 1 && +m[2] <= 31) return new Date(year || new Date().getFullYear(), +m[1] - 1, +m[2], hh, mm);
    return null;
  }

  /* ── 엑셀(표) → 거래 ── */
  const H = {
    date: /이용일|거래일|승인일|사용일|일자|날짜|일시/,
    merchant: /가맹점|이용처|사용처|이용하신\s*곳|거래처|상호|받는\s*분|보낸\s*분|내용|적요|거래\s*내용/,
    amount: /이용\s*금액|승인\s*금액|거래\s*금액|결제\s*금액|사용\s*금액|^금액$|금액\(원\)/,
    out: /출금/,
    in: /입금/,
    kind: /구분|상태|유형|취소/,
    balance: /잔액/
  };
  function fromTable(aoa, year) {
    let hi = -1, col = {};
    for (let i = 0; i < Math.min(aoa.length, 40); i++) {
      const row = (aoa[i] || []).map(c => String(c ?? '').replace(/\s+/g, ' ').trim());
      const c = {};
      row.forEach((h, j) => {
        if (!h || h.length > 20) return;
        for (const k of Object.keys(H)) {
          if (c[k] == null && H[k].test(h)) {
            if (k === 'merchant' && c.merchant != null) continue;
            if ((k === 'out' || k === 'in') && !/금액|액$/.test(h) && !/^(출금|입금)$/.test(h)) continue;
            c[k] = j;
          }
        }
      });
      // 가맹점 열은 '가맹점/이용처' 를 '내용/적요' 보다 먼저
      row.forEach((h, j) => { if (/가맹점|이용처|사용처|이용하신\s*곳|상호/.test(h)) c.merchant = j; });
      if (c.date != null && (c.amount != null || c.out != null || c.in != null)) { hi = i; col = c; break; }
    }
    if (hi < 0) return { rows: [], error: '표에서 날짜·금액 칸을 찾지 못했어요' };
    const bank = col.balance != null || col.out != null || col.in != null;
    const rows = [];
    for (let i = hi + 1; i < aoa.length; i++) {
      const r = aoa[i] || [];
      const date = parseDate(r[col.date], year);
      if (!date) continue;
      const kind = col.kind != null ? String(r[col.kind] ?? '') : '';
      let amount, type;
      const o = col.out != null ? num(r[col.out]) : NaN, n = col.in != null ? num(r[col.in]) : NaN;
      if (o > 0) { amount = o; type = '지출'; }
      else if (n > 0) { amount = n; type = '입금'; }
      else {
        const a = num(r[col.amount]);
        if (!a) continue;
        amount = Math.abs(a);
        if (bank) type = a < 0 ? '지출' : '입금';
        else type = a < 0 ? '취소' : '지출';
      }
      if (/취소/.test(kind)) type = '취소';
      else if (bank && /입금/.test(kind)) type = '입금';
      else if (bank && /출금|결제|이체/.test(kind)) type = '지출';
      if (!amount) continue;
      const merchant = col.merchant != null ? String(r[col.merchant] ?? '').trim() : '';
      if (/합계|소계|총계/.test(merchant)) continue;
      rows.push({ date, amount, merchant, type });
    }
    return { rows };
  }

  /* ── 캡처 글자 → 거래 ── */
  function fromText(text, year) {
    const lines = String(text || '').split(/\n+/).map(s => s.replace(/\s+/g, ' ').trim()).filter(Boolean);
    const AMT = /([+\-−])?\s?(\d{1,3}(?:,\d{3})+|\d{3,})\s*원/g;
    const hasMinus = lines.some(l => /[\-−]\s?\d{1,3}(,\d{3})+\s*원/.test(l));
    const isDateOnly = l => !!parseDate(l, year) && l.replace(/\d{2,4}|[.\-\/년월일()\s]|[월화수목금토일]요일|[월화수목금토일]|오늘|어제/g, '').length === 0;
    const used = new Set(), rows = [];
    let cur = null;
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      if (isDateOnly(l)) { cur = parseDate(l, year); continue; }
      if (SKIP_LINE.test(l)) continue;
      AMT.lastIndex = 0;
      let m;
      while ((m = AMT.exec(l))) {
        const amount = Number(m[2].replace(/,/g, ''));
        if (!amount) continue;
        let type = '지출';
        if (/취소/.test(l) || /^(승인\s*)?취소/.test(lines[i + 1] || '')) type = '취소';
        else if (m[1] === '+' || /입금/.test(l)) type = '입금';
        else if (hasMinus && !m[1]) type = '입금';
        // 가게 이름: 같은 줄의 나머지 글자, 없으면 바로 위 줄
        const strip = s => s.replace(AMT, ' ').replace(/\d{1,2}:\d{2}(:\d{2})?/g, ' ')
          .replace(/(20\d{2}[.\-\/])?\d{1,2}[.\-\/]\d{1,2}/g, ' ').replace(/[|·•>]/g, ' ')
          .replace(/(^|\s)(일시불|할부|\d+개월|승인|결제|체크|신용|출금|입금|이체|승인취소|취소)(?=\s|$)/g, ' ')
          .replace(/\s+/g, ' ').trim();
        let merchant = strip(l), from = i;
        for (let j = i - 1; !merchant && j >= Math.max(0, i - 2); j--) {
          if (used.has(j) || isDateOnly(lines[j]) || SKIP_LINE.test(lines[j])) break;
          AMT.lastIndex = 0;
          if (AMT.test(lines[j])) break;
          merchant = strip(lines[j]); from = j;
        }
        AMT.lastIndex = m.index + m[0].length;
        used.add(from);
        const near = [l, lines[i - 1], lines[i + 1]].map(x => x && !isDateOnly(x) ? parseDate(x, year) : null).find(Boolean);
        rows.push({ date: near || cur, amount, merchant: merchant.slice(0, 40), type });
      }
    }
    return { rows };
  }

  /* ── 영수증·결제 화면 한 장 → 거래 하나 ── */
  const RC_AMT = [/(승인\s*금액|결제\s*금액|카드\s*승인|신용\s*승인|이용\s*금액)/, /(받을\s*금액|청구\s*금액|총\s*결제)/, /(합\s*계|총\s*액|총\s*금액|판매\s*금액)/];
  const RC_HINT = /영수증|매출\s*전표|사업자|승인\s*번호|합\s*계|결제\s*금액|승인\s*금액|받을\s*금액|가맹점|상호/;
  function fromReceipt(text, year) {
    const lines = String(text || '').split(/\n+/).map(s => s.replace(/\s+/g, ' ').trim()).filter(Boolean);
    if (!lines.some(l => RC_HINT.test(l))) return null;
    const amtIn = l => { const m = l.match(/(\d{1,3}(?:,\d{3})+|\d{3,})(?!\d)\s*원?\s*$/) || l.match(/(\d{1,3}(?:,\d{3})+)/); return m ? Number(m[1].replace(/,/g, '')) : 0; };
    let amount = 0;
    for (const re of RC_AMT) {
      for (let i = 0; i < lines.length && !amount; i++) if (re.test(lines[i])) amount = amtIn(lines[i]) || (lines[i + 1] ? amtIn(lines[i + 1]) : 0);
      if (amount) break;
    }
    if (!amount) return null;
    let merchant = '';
    for (const l of lines) {
      const m = l.match(/(?:상호|가맹점\s*명?|매장\s*명?)\s*[:：]?\s*(.+)/);
      if (m && m[1].trim() && !/번호|주소/.test(l)) { merchant = m[1].trim(); break; }
    }
    if (!merchant && /로켓배송|로켓프레시|쿠팡|coupang|쿠페이/i.test(text)) merchant = '쿠팡';
    if (!merchant) merchant = lines.find(l => !/영수증|매출\s*전표|주문\s*상세|주문\s*내역|결제\s*정보|고객용|카드사|신용|체크|승인|사업자|주소|전화|tel|대표|^\[|^\d|[:：]/i.test(l) && !parseDate(l, year) && !amtIn(l) && /[가-힣A-Za-z]{2,}/.test(l)) || '';
    const withYear = lines.find(l => /20\d{2}\s*[.\-\/년]/.test(l) && parseDate(l, year));
    const dl = withYear || lines.find(l => /\d{1,2}:\d{2}/.test(l) && parseDate(l, year)) || lines.find(l => parseDate(l, year));
    const date = dl ? parseDate(dl, year) : null;
    const type = lines.some(l => /취소/.test(l) && !/취소\s*시|취소\s*가능|교환|환불\s*규정/.test(l)) ? '취소' : '지출';
    const card = (lines.find(l => /카카오뱅크|카뱅|하나|국민|KB|신한|삼성|현대|롯데|우리|농협|BC|비씨/.test(l) && /카드|체크|신용|\*/.test(l)) || '');
    const mask = (String(text).match(/\d\*\d\*|\d{4}[-*]{1,2}\*{2,}|\*{4}[-\s]?\d{4}/) || [''])[0];
    return { date, amount, merchant: merchant.replace(/\s*(본점|\(주\)|주식회사)\s*/g, ' ').trim().slice(0, 40), type, card, mask };
  }

  /* ── 영수증·주문상세 속 물건 목록 ── */
  const IT_END = /^(합\s*계|총\s*(결제|상품|구매|금액|액)|결제\s*(금액|정보|수단)|받을\s*금액|과세|면세|부가세|부\s*가\s*세|공급\s*가|판매\s*총액|청구\s*금액)/;
  const IT_START = /상품명|품\s*명|주문\s*상세|주문\s*내역|구매\s*내역/;
  const IT_SKIP = /단가|수량|사업자|전화|주소|대표|승인|카드|POS|계산원|배송|도착|교환|반품|리뷰|장바구니|구매\s*확정|주문\s*번호|영수증|고객|^\d{4}[.\-\/]\s*\d|^\[|포인트|적립|잔액|거스름|면세물품|과세물품/i;
  const PRICE = /^[-−]?\d{1,3}(,\d{3})+원?$|^[-−]?\d{3,}원$/;
  function fromItems(text) {
    const lines = String(text || '').split(/\n+/).map(s => s.replace(/\s+/g, ' ').trim()).filter(Boolean);
    let start = lines.findIndex(l => IT_START.test(l)); start = start < 0 ? 0 : start + 1;
    const items = []; let discount = 0, pend = '';
    const clean = l => l.replace(/^\d{1,4}\s+/, '').replace(/^[*#•·\-]+\s*/, '')
      .replace(/[,\s]+\d+\s*개\s*$/, '').replace(/\s+/g, ' ').trim().slice(0, 30);
    for (let i = start; i < lines.length; i++) {
      const l = lines[i];
      if (IT_END.test(l)) break;
      const toks = l.split(' '), prices = toks.filter(t => PRICE.test(t));
      if (/할인|쿠폰|에누리|즉시\s*할인/.test(l)) { if (prices.length) discount += Math.abs(Number(prices[prices.length - 1].replace(/[^\d]/g, ''))); continue; }
      if (IT_SKIP.test(l)) { pend = ''; continue; }
      if (!prices.length) { if ((l.match(/[가-힣A-Za-z]/g) || []).length >= 2) pend = clean(l); continue; }
      const amount = Number(prices[prices.length - 1].replace(/[^\d]/g, ''));
      const rest = clean(toks.filter(t => !PRICE.test(t) && !/^\d+(개|EA|ea)?$/.test(t)).join(' '));
      const name = (rest.match(/[가-힣A-Za-z]/g) || []).length >= 2 ? rest : pend;
      pend = '';
      if (!name || !amount) continue;
      items.push({ name, amount });
    }
    return { items, discount };
  }

  /* ── 맞춰보기 ── */
  const day = d => Math.floor((d - new Date(d).getTimezoneOffset() * 6e4) / 864e5);
  const cls = t => (t === '출금' ? '지출' : t);
  function sim(a, b) {
    a = String(a || '').replace(/\s|[()_\-]/g, ''); b = String(b || '').replace(/\s|[()_\-]/g, '');
    if (!a || !b) return 0;
    if (a.includes(b) || b.includes(a)) return 1;
    let hit = 0; for (const ch of new Set(a)) if (b.includes(ch)) hit++;
    return hit / Math.max(new Set(a).size, 1);
  }
  function reconcile(stmt, ledger) {
    const used = new Set();
    const out = stmt.map(s => {
      let best = null, score = -1;
      for (const it of ledger) {
        if (used.has(it.id) || cls(it.type) !== s.type || Number(it.amount) !== s.amount) continue;
        const dd = s.date ? Math.abs(day(new Date(it.time)) - day(s.date)) : 0;
        if (dd > 1) continue;
        const sc = sim(s.merchant, it.merchant) * 2 - dd;
        if (sc > score) { score = sc; best = it; }
      }
      if (best) used.add(best.id);
      return { ...s, match: best };
    });
    const ds = stmt.filter(s => s.date).map(s => day(s.date));
    const lo = ds.length ? Math.min(...ds) : -Infinity, hi = ds.length ? Math.max(...ds) : Infinity;
    const extra = ledger.filter(it => !used.has(it.id) && day(new Date(it.time)) >= lo && day(new Date(it.time)) <= hi);
    return { rows: out, extra };
  }

  const api = { parseDate, fromTable, fromText, fromReceipt, fromItems, reconcile };
  if (typeof module !== 'undefined') module.exports = api; else root.Check = api;
})(this);
