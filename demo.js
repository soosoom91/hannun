/* 체험 모드: 구글 서비스를 흉내 내고, 진짜 서버 코드(apps-script/Code.js)를 브라우저에서 돌려요.
   데이터는 이 브라우저에만 잠깐 저장돼요. */
(function () {
  const KEY = 'gb.demo.sheets';
  let sheets = {};
  try { sheets = JSON.parse(localStorage.getItem(KEY) || '{}'); } catch (e) {}
  for (const n in sheets) sheets[n] = sheets[n].map(r => r.map(v => (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}T.*Z$/.test(v) ? new Date(v) : v)));
  const persist = () => { try { localStorage.setItem(KEY, JSON.stringify(sheets)); } catch (e) {} };

  function sheet(name) {
    const rows = sheets[name];
    return {
      getLastRow: () => rows.length,
      getDataRange: () => ({ getValues: () => rows.map(r => r.slice()) }),
      getRange(r, c, nr = 1, nc = 1) {
        return {
          getValues: () => rows.slice(r - 1, r - 1 + nr).map(x => { const o = []; for (let j = 0; j < nc; j++) o.push(x[c - 1 + j] ?? ''); return o; }),
          setValues(v) { v.forEach((row, i) => { rows[r - 1 + i] = rows[r - 1 + i] || []; row.forEach((x, j) => (rows[r - 1 + i][c - 1 + j] = x)); }); persist(); },
          getValue: () => (rows[r - 1] || [])[c - 1] ?? '',
          setValue(x) { rows[r - 1][c - 1] = x; persist(); },
          clearContent() { for (let i = 0; i < nr; i++) if (rows[r - 1 + i]) for (let j = 0; j < nc; j++) rows[r - 1 + i][c - 1 + j] = ''; persist(); }
        };
      },
      appendRow(x) { rows.push(x); persist(); },
      deleteRow(r) { rows.splice(r - 1, 1); persist(); },
      setFrozenRows() {}
    };
  }
  const ss = {
    getSheetByName: n => (sheets[n] ? sheet(n) : null),
    insertSheet: n => { sheets[n] = []; return sheet(n); },
    getSheets: () => Object.keys(sheets), deleteSheet() {}
  };
  const pad = n => String(n).padStart(2, '0');
  Object.assign(window, {
    SpreadsheetApp: { getActive: () => ss },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => 'demo', setProperty() {} }) },
    DriveApp: { getRootFolder() {} },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: t => ({ setMimeType() { return t; } }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Logger: { log() {} },
    Session: { getScriptTimeZone: () => 'Asia/Seoul' },
    Utilities: {
      getUuid: () => crypto.getRandomValues(new Uint32Array(2)).join('-').replace(/\D/g, '').padEnd(12, '0'),
      formatDate: (d, tz, f) => f.replace('yyyy', d.getFullYear()).replace('MM', pad(d.getMonth() + 1)).replace('dd', pad(d.getDate())).replace(/'/g, '')
    }
  });

  // 알림 보내보기 목록: 실제 알림과 같은 모양의 예시
  const NOTICES = [
    ['하나카드', '(결제) 27,000원', '파스타집 / 체크(일시불,1*2*) / 12.11 13:00', '알림 예시 · 하나 1*2* (내 용돈카드)'],
    ['하나카드', '(결제) 156,000원', '동네미용실 / 체크(일시불,1*2*) / 12.11 17:48', '알림 예시 · 하나 1*2* (내 용돈카드)'],
    ['카카오뱅크', '출금 11,500원', '입출금통장(0000) → 쿠팡', '알림 예시 · 카뱅'],
    ['카카오뱅크', '입금 586원', '프렌즈 체크카드 캐시백 → 입출금통장(0000)', '알림 예시 · 카뱅 입금'],
    ['카카오뱅크', '(광고) 주말 치킨 당첨 기회', '매주 토,일 참여만 해도 100% 혜택!', '알림 예시 · 광고 (무시돼야 함)'],
    ['하나카드', '(결제) 9,500원', '김밥나라 / 신용(일시불,4*1*) / {d} 12:10', '(예시) 남편 생활비카드 4*1*'],
    ['하나카드', '(취소) 9,500원', '김밥나라 / 신용(일시불,4*1*) / {d} 12:30', '(예시) 남편 카드 결제 취소']
  ];

  function seed() {
    sheets = {};
    setup();
    replace_(CARDS, ['포함', '이름', '장부'], [['하나 1*2*', '내 용돈카드', '용돈'], ['하나 4*1*', '남편 카드', '생활비'], ['카뱅', '카뱅', '생활비']]);
    replace_(RULES, ['포함', '분류'], [['캐시백', '캐시백·환급'], ['적금', '적금'], ['쿠팡', '생필품'], ['택시', '교통']]);
    replace_(PREFS, ['항목', '값'], [['예산:생활비', 1500000], ['예산:용돈', 500000]]);
    replace_(FAMILY, FAMILY_HEAD, [['남편', 'fdemo-family', '생활비', '편집', new Date(2026, 10, 2)]]);
    const add = (d, type, amt, name, card, cat, book, raw) =>
      sheet(SHEET).appendRow([Utilities.getUuid().slice(0, 8), d, type, amt, name, card, cat || '', '', raw || '', '자동', book || '생활비']);
    // 실제 알림 모양을 본뜬 예시 내역
    const R = [
      [new Date(2026, 11, 11, 17, 48), '지출', 156000, '동네미용실', '내 용돈카드', '', '용돈', '(결제) 156,000원 / 동네미용실 / 체크(일시불,1*2*) / 12.11 17:48'],
      [new Date(2026, 11, 11, 13, 41), '지출', 8200, '택시', '내 용돈카드', '교통', '용돈', '(결제) 8,200원 / 택시 / 체크(일시불,1*2*) / 12.11 13:41'],
      [new Date(2026, 11, 11, 13, 4), '지출', 11300, '베이커리', '내 용돈카드', '', '용돈', '(결제) 11,300원 / 베이커리 / 체크(일시불,1*2*) / 12.11 13:04'],
      [new Date(2026, 11, 11, 13, 0), '지출', 27000, '파스타집', '내 용돈카드', '', '용돈', '(결제) 27,000원 / 파스타집 / 체크(일시불,1*2*) / 12.11 13:00'],
      [new Date(2026, 11, 11, 12, 0), '지출', 11500, '쿠팡', '카뱅', '생필품', '생활비', '출금 11,500원 / 입출금통장(0000) → 쿠팡'],
      [new Date(2026, 11, 10, 18, 0), '지출', 18650, '식자재마트', '카뱅', '', '생활비', '출금 18,650원 / 입출금통장(0000) → 식자재마트'],
      [new Date(2026, 11, 10, 11, 0), '입금', 586, '프렌즈 체크카드 캐시백', '카뱅', '캐시백·환급', '생활비', '입금 586원 / 프렌즈 체크카드 캐시백 → 입출금통장(0000)']
    ];
    R.forEach(r => add(...r));
    // 지어낸 예시 (이번 달 · 지난달)
    const now = new Date(), y = now.getFullYear(), m = now.getMonth(), today = now.getDate();
    const at = (mo, d, h) => new Date(y, mo, Math.min(d, new Date(y, mo + 1, 0).getDate()), h);
    const F = [
      [1, 9, '입금', 3500000, '남편 급여 이체', '카뱅', '남편 월급'], [1, 10, '입금', 3200000, '내 급여 이체', '카뱅', '내 월급'],
      [2, 9, '지출', 500000, '정기적금', '카뱅', '적금'], [2, 9, '지출', 100000, '주택청약', '카뱅', '청약저축'],
      [3, 19, '지출', 87400, '동네마트', '카뱅', '식재료'], [4, 12, '지출', 9000, '김밥나라', '남편 카드', '남편 점심'],
      [5, 20, '지출', 26000, '배달앱', '카뱅', '배달음식'], [6, 12, '지출', 10500, '도시락집', '남편 카드', '남편 점심'],
      [8, 10, '지출', 142000, '아파트 관리비', '카뱅', '공과금'], [8, 18, '지출', 61000, '주유소', '남편 카드', '주유비'],
      [9, 11, '지출', 13500, 'OTT 구독', '카뱅', '구독']
    ];
    const P = [
      [1, 9, '입금', 3500000, '남편 급여 이체', '카뱅', '남편 월급'], [1, 10, '입금', 3200000, '내 급여 이체', '카뱅', '내 월급'],
      [2, 9, '지출', 500000, '정기적금', '카뱅', '적금'], [2, 9, '지출', 100000, '주택청약', '카뱅', '청약저축'],
      [3, 19, '지출', 92000, '동네마트', '카뱅', '식재료'], [5, 12, '지출', 9500, '김밥나라', '남편 카드', '남편 점심'],
      [7, 20, '지출', 31000, '배달앱', '카뱅', '배달음식'], [8, 10, '지출', 139000, '아파트 관리비', '카뱅', '공과금'],
      [9, 11, '지출', 13500, 'OTT 구독', '카뱅', '구독'], [12, 19, '지출', 68000, '동네 식당', '카뱅', '외식'],
      [16, 18, '지출', 58000, '주유소', '남편 카드', '주유비'], [18, 12, '지출', 11000, '도시락집', '남편 카드', '남편 점심'],
      [21, 18, '지출', 104000, '동네마트', '카뱅', '식재료'], [24, 14, '지출', 34900, '생활용품점', '카뱅', '생필품'],
      [27, 19, '지출', 120000, '가족 외식', '카뱅', '외식'], [15, 15, '지출', 45000, '화장품', '내 용돈카드', '쇼핑', '용돈']
    ];
    F.forEach(r => { if (r[0] <= today) add(at(m, r[0], r[1]), r[2], r[3], r[4], r[5], r[6], r[7]); });
    P.forEach(r => add(at(m - 1, r[0], r[1]), r[2], r[3], r[4], r[5], r[6], r[7]));
    for (let k = 2; k <= 5; k++) P.forEach(r => add(at(m - k, r[0], r[1]), r[2], r[2] === '입금' || /적금|청약/.test(r[6]) ? r[3] : Math.round(r[3] * (0.85 + ((k * 7 + r[0]) % 5) * 0.07) / 100) * 100, r[4], r[5], r[6], r[7]));
    persist();
  }
  if (!sheets[SHEET] || !sheets[PREFS] || !sheets[FAMILY]) seed();

  // 카뱅 앱 거래내역 캡처를 읽은 것처럼: 가계부에 있는 최근 카뱅 내역 몇 개 + 가계부에 없는 GS25 하나
  function OCR_SAMPLE(now) {
    const ym = now.getFullYear() + '-' + pad(now.getMonth() + 1);
    const g = {}, its = [];   // 물건별로 나눈 줄은 은행 화면에선 원래 한 건
    list_(ym).items.filter(i => i.card === '카뱅').forEach(i => { if (!i.group) return its.push(i); if (g[i.group]) g[i.group].amount += i.amount; else its.push(g[i.group] = { ...i }); });
    its.sort((a, b) => b.time.localeCompare(a.time)).splice(4);
    const lines = ['거래내역', `${now.getMonth() + 1}월 ${now.getDate()}일`, 'GS25', '-4,000원', '잔액 1,203,000원'];
    let last = '';
    for (const it of its) {
      const d = new Date(it.time), k = `${d.getMonth() + 1}월 ${d.getDate()}일`;
      if (k !== last) { lines.push(k); last = k; }
      lines.push(it.merchant, (it.type === '입금' ? '' : '-') + it.amount.toLocaleString('ko-KR') + '원');
    }
    return lines.join('\n');
  }

  // 사진으로 입력: 찍을 때마다 차례로 ① 이미 기록된 영수증 ② 새 영수증 ③ 거래내역 화면
  let shot = 0;
  function PHOTO_SAMPLE(now, pick) {
    const k = pick != null ? +pick : shot++ % 3, p2 = n => pad(n), ds = `${now.getFullYear()}/${p2(now.getMonth() + 1)}/${p2(now.getDate())}`;
    if (k === 0) return ['식자재마트', '서울시 OO구 OO동', '사업자 000-00-00000', '2026-12-10 18:00', '상품명 수량 금액',
      '양파 1 3,200', '돼지고기 1 12,450', '두부 2 3,000', '합계 18,650', '카드승인 18,650', '카카오뱅크 체크', '승인번호 00000000'].join('\n');
    if (k === 1) return ['[매출전표]', '가맹점명: 동네빵집', `${ds} 09:41`, '소금빵 2 6,000', '아메리카노 1 2,500', '받을금액 8,500원', '신용 하나카드 4*1*'].join('\n');
    // ③④ 쿠팡 주문상세를 두 장으로 나눠 찍은 것 (알림으로 들어온 쿠팡 11,500원과 같은 결제)
    if (k === 3) return ['주문상세', '2026. 12. 11 주문', '로켓프레시', '곰곰 대추방울토마토, 500g, 1개', '4,980원 1개', '국산콩 두부, 300g, 1개', '2,400원 1개'].join('\n');
    if (k === 4) return ['탐사 주방세제, 1L, 1개', '4,620원 1개', '결제정보', '총 상품가격 12,000원', '쿠폰할인 -500원', '배송비 0원', '총 결제금액 11,500원', '카카오뱅크 체크카드'].join('\n');
    return OCR_SAMPLE(now);
  }

  window.Demo = {
    notices: NOTICES,
    reset() { seed(); },
    ownerKey: 'demo',
    // 진짜 서버의 요청 처리(handle_)를 그대로 거쳐요. 가족 열쇠로 부르면 가족 화면 그대로.
    async api(action, body) {
      await new Promise(r => setTimeout(r, action === 'ocr' ? 700 : 150));
      const req = { token: 'demo', ...body, action };
      if (action === 'ocr') {
        if (!auth_(req.token)) return { ok: false, error: '열쇠가 맞지 않아요' };
        return { ok: true, text: body.mode === 'photo' ? PHOTO_SAMPLE(new Date(), body.sample) : OCR_SAMPLE(new Date()) };
      }
      return JSON.parse(handle_({ postData: { contents: JSON.stringify(req) }, parameter: {} }));
    }
  };
})();
