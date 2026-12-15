/*
 * MOTIF CRM · 오늘 답드릴 분 (순수 로직 + 화면 조각)
 * - 기존 데이터(consultations · customers)만 읽어서 계산한다. 입력을 새로 강제하지 않는다.
 * - 알림톡 · 문자를 보내는 코드는 이 파일에 없다. (자동 발송 금지)
 * - 브라우저: window.ReplyToday / Node 테스트: require('./reply-today.js')
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ReplyToday = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var DAY = 86400000;
  var CFG = {
    lookbackDays: 21,     // 최근 며칠 상담까지 볼지
    entrySoonDays: 3,     // 입고 며칠 전부터 '입고 임박'
    waitNudgeDays: 3,     // 고객이 연락 주기로 한 건, 며칠 지나면 다시 위로
    snoozeHour: 9,        // '내일로' 누르면 다음 날 몇 시에 다시 보일지
    staleArrivalDays: 10  // 이보다 오래된 '도착·입고되면 연락' 요청은 뺀다
  };

  // ───────── 기본 도구 ─────────
  function normPhone(p) {
    var d = String(p || '').replace(/\D/g, '');
    if (d.indexOf('82') === 0 && d.length >= 11) d = '0' + d.slice(2);
    return (d.length === 10 || d.length === 11) && d.charAt(0) === '0' ? d : '';
  }
  function phoneTail(p) { var n = normPhone(p); return n ? n.slice(-4) : ''; }
  function fmtPhone(p) {
    var n = normPhone(p);
    if (!n) return '';
    return n.length === 11 ? n.slice(0, 3) + '-' + n.slice(3, 7) + '-' + n.slice(7) : n.slice(0, 3) + '-' + n.slice(3, 6) + '-' + n.slice(6);
  }
  function normCar(c) {
    return String(c || '').toLowerCase().replace(/[\s\-_.·,()]/g, '').replace(/^(현대|기아|제네시스|테슬라|벤츠|bmw|비엠더블유)(?=.)/, '');
  }
  function toMs(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return v;
    if (v instanceof Date) return v.getTime();
    if (typeof v.toMillis === 'function') return v.toMillis();
    if (typeof v.seconds === 'number') return v.seconds * 1000;
    var s = String(v).trim();
    var m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T_](\d{2})[:_]?(\d{2})(?:[:_]?(\d{2}))?)?/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)).getTime();
    var t = Date.parse(s);
    return isNaN(t) ? null : t;
  }
  function sod(ms) { var d = new Date(ms); return new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime(); }
  function ymd(ms) {
    var d = new Date(ms);
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function md(ms) { var d = new Date(ms); return (d.getMonth() + 1) + '/' + d.getDate(); }
  function hm(ms) { var d = new Date(ms); return md(ms) + ' ' + String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); }
  function textOf(c) {
    var svc = Array.isArray(c.services) ? c.services.join(', ') : (c.services || '');
    return [c.note, c.inquiry, svc, c.summary, c.shortSummary].filter(Boolean).join(' / ');
  }
  function clip(s, n) { s = String(s || '').replace(/\s+/g, ' ').trim(); return s.length > n ? s.slice(0, n - 1) + '…' : s; }

  // ───────── 날짜 문장 해석 ─────────
  var WEEK = { '일': 0, '월': 1, '화': 2, '수': 3, '목': 4, '금': 5, '토': 6 };
  var VAGUE = /미정|미확인|추후|나중에|조율|언제|다음\s*주|담주|이번\s*주|다음\s*달|월말|월초|중순|주말|확인\s*후|연락\s*주면|정해지면|결정되면/;

  // baseMs 기준으로 문장 속 날짜를 찾는다. { ms, vague, found }
  function parseDateText(text, baseMs) {
    var s = String(text || '');
    var base = sod(baseMs);
    var r = { ms: null, vague: false, found: false };
    if (!s.trim()) return r;
    var m = s.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) { r.ms = new Date(+m[1], +m[2] - 1, +m[3]).getTime(); r.found = true; return r; }
    m = s.match(/(\d{1,2})\s*(?:\/|월)\s*(\d{1,2})\s*일?/);
    if (m && +m[1] >= 1 && +m[1] <= 12 && +m[2] >= 1 && +m[2] <= 31) {
      var y = new Date(base).getFullYear();
      var cand = new Date(y, +m[1] - 1, +m[2]).getTime();
      if (cand < base - 60 * DAY) cand = new Date(y + 1, +m[1] - 1, +m[2]).getTime(); // 연말→연초
      r.ms = cand; r.found = true; return r;
    }
    m = s.match(/(\d{1,2})\s*일\s*(?:\(|에|까지|오전|오후|\s|$)/);
    if (m && !/\d\s*일\s*(후|뒤|간|정도)/.test(s) && !/박\s*\d+\s*일/.test(s)) {
      var b = new Date(base), dd = +m[1];
      if (dd >= 1 && dd <= 31) {
        var c2 = new Date(b.getFullYear(), b.getMonth(), dd).getTime();
        if (c2 < base - 3 * DAY) c2 = new Date(b.getFullYear(), b.getMonth() + 1, dd).getTime();
        r.ms = c2; r.found = true; return r;
      }
    }
    if (/오늘|당일|금일/.test(s)) { r.ms = base; r.found = true; return r; }
    if (/내일/.test(s)) { r.ms = base + DAY; r.found = true; return r; }
    if (/모레/.test(s)) { r.ms = base + 2 * DAY; r.found = true; return r; }
    m = s.match(/(\d+)\s*일\s*(후|뒤)/);
    if (m) { r.ms = base + (+m[1]) * DAY; r.found = true; return r; }
    m = s.match(/(이번\s*주|다음\s*주|담주)?\s*([일월화수목금토])요일/);
    if (m) {
      var target = WEEK[m[2]], today = new Date(base).getDay();
      var monIdx = function (d) { return (d + 6) % 7; };          // 월=0 … 일=6
      var diff;
      if (m[1] && /다음|담/.test(m[1])) diff = (7 - monIdx(today)) + monIdx(target);   // 다음 주(월~일)의 그 요일
      else if (m[1]) diff = monIdx(target) - monIdx(today);                          // 이번 주 그 요일(지났으면 음수)
      else diff = (target - today + 7) % 7;                                          // 가장 가까운 그 요일
      r.ms = base + diff * DAY; r.found = true; return r;
    }
    if (VAGUE.test(s)) { r.vague = true; r.found = true; }
    return r;
  }

  // ───────── 문장 분류 ─────────
  var RX = {
    receipt: /영수증|세금\s*계산서|현금\s*영수증|간이\s*영수증|카드\s*전표/,
    as: /(^|[^a-z])a\/?s([^a-z]|$)|에이에스|하자|재시공|들뜸|기포.{0,4}(생|올라|재)|물기둥|찢어|손상.{0,4}(보수|수리)/i,
    customerWill: /(고객|차주|본인|와이프|아내|남편|가족|친구|지인|그쪽|상대).{0,10}(연락|전화|문자|카톡).{0,4}(준|주겠|줄|주기로|드리겠|하겠|하기로|한다)|(상의|의논|고민|생각|확인|비교|결정).{0,6}(후|하고|해\s*보고|해보고).{0,8}(연락|전화|문자|카톡).{0,4}(준|주|드리|하)(겠|기로|다고|ㄹ|는)|다시\s*(연락|전화)\s*(준|주겠|주기로|드리겠|하겠|한다)|생각해\s*보(고|겠)|고민해\s*보(고|겠)/,
    weFollow: /(전화|연락|회신|답장|문자|카톡).{0,4}(요청|부탁|달라|주세요|바람|원함|필요)|회신\s*(드리기로|예정|필요)|(안내|설명|답변).{0,4}(하기로|드리기로|예정|요청|필요)|(보내|발송|전달|공유).{0,4}(드리기로|주기로|하기로|달라|요청|예정|필요)|확인.{0,4}(되면|후|하고).{0,6}(안내|연락드|전화드|알려|연락\s*요청|전화\s*요청)|알려\s*(주기로|드리기로|달라|줘)|재연락|다시\s*연락\s*(드리|하기로)/,
    material: /견적서|견적\s*(표|사진|이미지)|사진|샘플|컬러\s*칩|칩|재고|자료|영상|링크|카탈로그|브로셔|보증서|스펙|사양|도면|입고\s*되면|들어오면|도착/,
    materialAct: /요청|보내|발송|전달|공유|도착|입고\s*되면|들어오면|확인\s*(되면|후)|알려|안내/,
    referral: /소개(로|받|해\s*줘|해줘|시켜)|지인\s*(소개|추천)|추천(으로|받)|친구\s*(소개|추천)/,
    hold: /(보류|미루|나중에|다음에|고민|가격\s*부담|비싸|예산|와이프|아내|남편|가족).{0,10}/,
    waitStrong: /(고객|차주|본인).{0,24}(연락|전화|알려|회신|문자).{0,6}(하기로|주기로|예정|하겠|주겠|한다고)|(?:고민|비교|상의|결정).{0,10}재연락\s*예정/,
    custSubject: /(고객|차주|본인|와이프|아내|남편|가족|친구|지인|그쪽|상대)(이|가|께서|은|는|측)?\s/,
    askUs: /요청|달라|부탁|주세요|원함|원하심|해\s*줘/,
    mark: /드리기로|하기로|보내기로|주기로|드릴게|드리겠|해\s*드리|예정|요청|부탁|필요|달라|주세요|원함|하겠다고/,
    sendVerb: /보내|발송|전송|전달|송부|공유|택배/,
    replyVerb: /회신|연락|전화|답변|답장|안내|알려|재연락|(문자|카톡)\s*(드리|드릴|주)/,
    arrivalWord: /도착|입고|들어오|재고/,
    sentDone: /(발송|전송|전달|송부)\s*(완료|함|했|됨)|보냄|보내\s*(드림|드렸|줌|줬)|보냈|송장|이미\s*(전달|발송|보내)/,
    informDone: /(안내|설명|회신|답변|알려)\s*(함|했|드림|드렸|완료|줌|줬)|연락\s*(드림|드렸|함|했|완료)|이미\s*(안내|설명)/,
    salesClose: /예약\s*(확정|완료|잡음|잡았|함|했|됨)(?!\s*(되면|하면|시|후|여부))|예약\s*확정됨|입고\s*확정(?!\s*(되면|하면|시|후))|취소|환불|시공\s*(완료|중|함|했|진행)|출고\s*(완료|함|했)|일정\s*(합의|확정|잡음|잡았|정함|정했)(?!\s*(되면|하면|시|후))|(날짜|시간)\s*(확정|정함|정했|합의)(?!\s*(되면|하면|시|후))|이미\s*안내|안내\s*(완료|함|했|드림|드렸)|계약\s*(완료|함|했)/
  };

  // 사안(같은 약속인지 가르는 주제어). 앞에 있을수록 우선
  var TOPICS = [
    ['하이패스', /하이패스/], ['컬러PPF', /컬러\s*(ppf|피피에프)/i], ['광택', /광택/], ['블랙박스', /블랙\s*박스|블박/],
    ['보조배터리', /보조\s*배터리/], ['컬러칩', /컬러\s*칩/], ['PPF', /ppf|피피에프/i], ['보증서', /보증서/],
    ['사진', /사진|영상/], ['견적', /견적/], ['재고', /재고/], ['필름', /필름|썬팅|틴팅/]
  ];
  var SLUG = { '하이패스': 'hipass', '컬러PPF': 'colorppf', '광택': 'polish', '블랙박스': 'dashcam', '보조배터리': 'battery', '컬러칩': 'colorchip', 'PPF': 'ppf', '보증서': 'warranty', '사진': 'photo', '견적': 'quote', '재고': 'stock', '필름': 'film', reply: 'reply', send: 'send', arrival: 'arrival', quote: 'quote' };
  function slug(m) {
    if (SLUG[m]) return SLUG[m];
    var h = 0; String(m).split('').forEach(function (ch) { h = (h * 31 + ch.charCodeAt(0)) >>> 0; });
    return 'm' + h.toString(36);
  }
  function matterOf(s) { for (var i = 0; i < TOPICS.length; i++) if (TOPICS[i][1].test(s)) return TOPICS[i][0]; return ''; }
  function topicsOf(t) { return TOPICS.filter(function (x) { return x[1].test(t); }).map(function (x) { return x[0]; }); }
  function splitSentences(t) {
    return String(t || '').split(/[.!?\n;]+|\s\/\s/).map(function (x) { return x.trim(); }).filter(function (x) { return x.length > 1; });
  }

  // 고객이 주어이고 고객이 보내거나 연락하는 문장
  function custWillSent(s) {
    return RX.custSubject.test(s) && !RX.askUs.test(s) && (RX.replyVerb.test(s) || RX.sendVerb.test(s));
  }

  // 한 문장에서 '매장이 할 약속' 찾기 → { type: send|reply|arrival|quote } 또는 null
  function promiseOf(s) {
    // 방문 예정과 이미 끝낸 길 안내는 별도 회신 약속이 아니다.
    if (/방문\s*예정|출발해|출발하여/.test(s) && !/(연락|전화|답변|안내|회신|보내|발송).{0,6}(요청|하기로|드리기로|주기로|예정|달라|부탁)/.test(s)) return null;
    // 한 문장 안에서 고객의 문의 뒤 매장으로 주어가 바뀔 수 있다.
    if (/(?:업체|매장|센터)\s*연락처.{0,12}(?:문자|카톡).{0,6}보내\s*(?:주기로|드리기로|기로)/.test(s) && !RX.sentDone.test(s) && !/고객이.{0,10}업체\s*연락처/.test(s)) return { type:'send' };
    if (!RX.mark.test(s) && !/재연락/.test(s)) return null;
    if (RX.waitStrong.test(s)) return null;                                   // 고객이 연락할 건
    if (RX.customerWill.test(s) && !/드리|드릴|요청|달라|부탁|주세요/.test(s)) return null;   // '상의 후 연락 주기로' 등
    if (custWillSent(s)) return null;                                          // '고객이 사진 보내주기로'
    if ((RX.sentDone.test(s) || RX.informDone.test(s)) && !/드리기로|하기로|예정|요청|달라|주세요/.test(s)) return null;
    if (RX.arrivalWord.test(s) && RX.replyVerb.test(s) && /되면|하면|오면|후|확인|정해지면|재고|여부|도착/.test(s)) return { type: 'arrival' };
    if (/견적/.test(s) && /(보내|회신|정리|드리|안내|연락|알려|뽑|산출|필요|요청)/.test(s)) return { type: 'quote' };
    if (RX.sendVerb.test(s)) return { type: 'send' };
    if (/확인\s*(되면|후|하고)/.test(s) && RX.replyVerb.test(s) && !/가격|금액|비용|할인|예산|견적|가능/.test(s)) return { type: 'arrival' };
    if (RX.replyVerb.test(s)) return { type: 'reply' };
    return null;
  }

  function quoteReady(c, t) {
    var svc = Array.isArray(c.services) ? c.services.length : (c.services ? 1 : 0);
    return !!normCar(c.carType) && (svc > 0 || /썬팅|틴팅|필름|ppf|피피에프|lx|제니스|버텍스|퀀텀|유리막|코팅|블랙박스|랩핑|전면|측후면|전체\s*시공/i.test(t));
  }

  function objectLabel(s, matter) {
    var m = s.match(/(문자로|카톡으로|카카오톡으로|택배로|메일로)?\s*(보내|발송|전송|전달|송부|공유)/);
    var pre = m ? s.slice(0, m.index) : s;
    pre = pre.replace(/(고객|차주)(에게|께|한테)?/g, ' ').replace(/(문자로|카톡으로|카카오톡으로|택배로|메일로)/g, ' ');
    var toks = pre.trim().split(/\s+/).filter(Boolean).map(function (w) { return w.replace(/(은|는|을|를|도|이|가|와|과)$/, ''); }).filter(Boolean);
    var label = toks.slice(-2).join(' ');
    return label || matter || '요청 자료';
  }
  function channelOf(s) { return /택배/.test(s) ? '택배' : /카톡|카카오/.test(s) ? '카톡' : /문자/.test(s) ? '문자' : /메일/.test(s) ? '메일' : ''; }

  function actionFor(p, matter, check, failed) {
    var s = p.sentence, base;
    var nice = /^(reply|send|arrival|quote)$/.test(matter) ? '' : matter;
    if (p.type === 'send') {
      var lab = objectLabel(s, nice), ch = channelOf(s);
      base = failed ? lab + ' 다시 보내기(전송 실패)' : lab + (ch ? ' ' + ch : '') + (check === '발송 확인' ? ' 발송 확인' : ' 보내드리기');
    } else if (p.type === 'arrival') {
      var what = nice;
      if (nice === '재고') what = topicsOf(s).filter(function (x) { return x !== '재고'; })[0] || '';
      var suf = /도착/.test(s) ? ' 도착' : /재고/.test(s) && !/입고/.test(s) ? ' 재고' : /입고|들어오/.test(s) ? ' 입고' : '';
      base = ((what || (suf ? '' : '요청한 것')) + suf).trim() + ' 확인 후 회신';
    } else if (p.type === 'quote') {
      base = check === '견적 조건 미충족' ? '견적 조건 확인(차종·시공 항목)' : '견적 회신';
    } else {
      base = nice ? nice + ' 회신' : '약속한 연락 드리기';
    }
    if (check === '번호 없음') return '번호 확인 · ' + base;
    if (check && check !== '발송 확인' && check !== '견적 조건 미충족') return check + ' · ' + base;
    return base;
  }

  function excludeReason(c) {
    var cat = String(c.category || '');
    if (/거래처|무시/.test(cat)) return '거래처';
    var t = textOf(c);
    if (RX.receipt.test(t)) return '영수증';
    return '';
  }
  function isAS(c) { return RX.as.test(textOf(c)); }

  // 고객(customers) 상태 → 예약 여부
  function reservedState(cust) {
    var st = String(cust && cust.status || '');
    if ((cust && cust.doneDate) || st === '완료') return '완료';
    if (st === '예약확정' || st === '예약' || st === '예약안내') return '예약';
    return '';
  }

  // ───────── 오늘 답드릴 분 만들기 ─────────
  /*
   * input: {
   *   consultations: [{ id, category, phoneNumber, customerName, carType, services, estPrice,
   *                     preferredDate, note, inquiry, recordedAt, status, reviewedAt, inflowChannel, inflowNote }],
   *   customers:     [{ timestamp, name, phone, carType, status, entryDate, estPrice, deposit, doneDate, summary, note, source }],
   *   followups:     { [key]: { state:'done'|'snoozed'|'open', snoozeUntil, doneAt, updatedAt } },
   *   now: ms
   * }
   * output: { items:[...], counts:{ todo, later, wait, check, hidden } }
   *   todo  = 매장이 회신할 미해결 약속 중 기한이 된 것만
   *   later = 매장 약속이지만 기한 전 / wait = 고객이 연락할 건 / check = 확인 필요
   */
  // 실제 연락과 먼저 장부에서 살펴야 하는 약속을 나눈다.
  function reviewQueue(items, calls, today) {
    const notes = new Map(calls.filter(Boolean).map(c=>[c.id,textOf(c)]));
    for (const it of items) {
      if (it.view === 'later' || it.view === 'hidden' || it.view === 'wait') continue;
      const t = notes.get(it.consultId) || it.evidence || '';
      const age = (today - sod(it.evidenceAt))/DAY;
      const verify = (action, priority=4) => {
        it.view='check'; it.action=action; it.priority=priority; it.overdue=false;
        if(it.due<today+DAY)it.dueLabel='확인';
      };
      if (it.kind==='entry') { it.view='check'; it.overdue=false; continue; }
      if (!it.phone) continue;
      if (/담당자.{0,20}통화 후/.test(t)) verify('담당자 처리 여부 먼저 확인');
      else if (/도착/.test(t) && age>0 && /차량|탁송|오늘.{0,10}입고/.test(t) && !/필름|재고|샘플|컬러칩|택배/.test(t)) verify('지난 도착 요청 · 입고 기록 확인');
      else if (it.view==='todo' && /컬러칩|색상칩/.test(t) && /확인되면|도착/.test(t)) verify('컬러칩 도착 확인 후 회신');
      else if (it.view==='todo' && calls.some(c=>c && c.status!=='discarded' && normPhone(c.phoneNumber)===it.phone && normCar(c.carType)===normCar(it.car) && toMs(c.recordedAt)>it.evidenceAt && /고객이.{0,12}(전화|연락).{0,4}(주기로|하기로)/.test(textOf(c)))) verify('후속 통화에서 고객 재연락 예정 · 확인');
      else if (/예약\s*문자|예약\s*링크/.test(t)&&it.view==='todo') verify('예약 여부와 발송 내역 확인');
      else if (/택배|송장/.test(t) && /하이패스|단말기/.test(t)) verify('하이패스 택배 발송 확인',2);
      else if (/연락처.{0,12}문자|문자.{0,10}연락처/.test(t) && /업체|소개/.test(t)) verify(/광택/.test(t)?'광택업체 연락처 문자 발송 확인':'업체 연락처 문자 발송 확인',1);
      else if (/필름.{0,12}입고/.test(t) && /미확정|미정|확정되면|입고되면|입고 시|확인되면/.test(t)) verify(/필름/.test(t)?'재고·입고일 확인 후 고객에게 회신':'재고 확인해서 안내',1);
      else if (/계좌번호/.test(t)) verify('결제와 문자 내역 먼저 확인');
      else if (/차량\s*번호.{0,10}문자/.test(t)&&/견적/.test(t)) verify('차량번호 수신과 견적서 발송 확인');
      else if (/예약금\s*안내/.test(t)&&it.view==='todo') verify('예약·취소 및 발송 내역 확인');
      else if (it.view==='todo' && (it.kind==='entry'||it.due>=today+DAY)) verify(it.action);
      else if (it.view==='todo' && age>=4 && it.due<today-2*DAY && !/실패/.test(t)) verify('후속 처리 확인 · '+it.action);
    }
    items.sort((a,b)=> (a.view==='check'?a.priority||5:0)-(b.view==='check'?b.priority||5:0));
    const counts={todo:0,later:0,wait:0,check:0,hidden:0};
    items.forEach(it=>counts[it.view]++);
    return counts;
  }

  function evidenceFor(c) {
    try {
      const e=JSON.parse(c.motifEvidenceV1 || '{}'), t=toMs(c.recordedAt);
      const ok=v=>Number.isSafeInteger(v)&&v>t&&v<=t+72*3600000;
      return {sms:ok(e.sms)?e.sms:0, contact:ok(e.contact)?e.contact:0, link:ok(e.link)?e.link:0,
        slot:Number.isSafeInteger(e.cancel)&&e.cancel>t&&Number.isSafeInteger(e.slot)&&e.slot>=e.cancel&&e.slot<e.cancel+366*DAY?e.slot:0};
    } catch (_) { return {}; }
  }
  function build(input) {
    var now = input.now || Date.now();
    var today = sod(now);
    var since = today - CFG.lookbackDays * DAY;
    var custs = (input.customers || []).filter(Boolean);
    var fups = input.followups || {};

    // 번호+차종 → 고객 기록들
    var custByLead = {}, custByPhone = {};
    custs.forEach(function (u) {
      var ph = normPhone(u.phone);
      if (!ph) return;
      (custByPhone[ph] = custByPhone[ph] || []).push(u);
      var k = ph + '|' + normCar(u.carType);
      (custByLead[k] = custByLead[k] || []).push(u);
    });
    function custFor(ph, car) {
      var list = custByLead[ph + '|' + normCar(car)];
      if (list && list.length) return list;
      // 차종이 비어 있으면 같은 번호의 기록을 후보로만 본다
      if (!normCar(car)) return custByPhone[ph] || [];
      return [];
    }
    function latestCust(list) {
      return list.slice().sort(function (a, b) { return (toMs(b.timestamp) || 0) - (toMs(a.timestamp) || 0); })[0] || null;
    }

    var failedIds = new Set();
    var items = [];

    // ── 1) 통화 상담을 문장 단위로 읽어 '약속'과 '종결'을 뽑는다 ──
    var recs = [];
    (input.consultations || []).forEach(function (c) {
      if (!c || !c.id || !/^[a-zA-Z0-9_.가-힣:-]+$/.test(c.id)) return;
      if (c.status === 'discarded') return;
      var at = toMs(c.recordedAt) || toMs(c.createdAt);
      if (!at || at < since) return;
      if (excludeReason(c)) return;                       // 거래처 · 영수증
      if (c.status === 'failed' || c.sendStatus === 'failed') failedIds.add(c.id);
      var t = textOf(c);
      var ph = normPhone(c.phoneNumber);
      recs.push({ c: c, at: at, ph: ph, car: normCar(c.carType), t: t, sents: splitSentences(t), topics: topicsOf(t) });
    });
    recs.sort(function (a, b) { return a.at - b.at; });
    var leadOf = function (r) { return (r.ph || ('id:' + r.c.id)) + '|' + r.car; };

    var groups = {};        // 번호+차량+사안 → 약속 묶음
    var dateChecks = [];    // 날짜 확인 필요(상담 단위)
    var waits = {};         // 번호+차량 → 고객이 연락할 건
    recs.forEach(function (r) {
      var promises = [];
      r.sents.forEach(function (s) {
        var p = promiseOf(s);
        if (!p) return;
        p.matter = matterOf(s) || (p.type === 'quote' ? '견적' : r.topics[0]) || p.type;
        p.sentence = s;
        promises.push(p);
      });
      var custWill = RX.customerWill.test(r.t) || RX.waitStrong.test(r.t) || r.sents.some(function (s) { return custWillSent(s) && RX.mark.test(s); });
      if (!promises.length && custWill) {
        var wk = leadOf(r);
        if (!waits[wk] || waits[wk].at < r.at) waits[wk] = r;
      }
      promises.forEach(function (p) {
        var k = leadOf(r) + '|' + p.matter;
        var g = groups[k] = groups[k] || { lead: leadOf(r), matter: p.matter, list: [] };
        g.list.push({ r: r, p: p });
      });
      // 날짜 확인
      var pd = parseDateText(r.c.preferredDate, r.at);
      if (r.c.preferredDate && pd.vague) dateChecks.push({ r: r, why: '일정 미정' });
      else if (pd.ms !== null && pd.ms < sod(r.at)) dateChecks.push({ r: r, why: '날짜 모순(통화 날짜보다 이전)' });
      else if (pd.ms !== null) {
        r.preferredMs = pd.ms;
        var cu = r.ph ? latestCust(custFor(r.ph, r.c.carType)) : null;
        var em = cu && reservedState(cu) === '예약' ? toMs(cu.entryDate) : null;
        if (em && sod(em) !== sod(pd.ms)) dateChecks.push({ r: r, why: '날짜 모순(통화 ' + md(pd.ms) + ' ↔ 예약 ' + md(em) + ')' });
      }
    });

    // 같은 번호+차량의 이후 통화가 이 약속을 닫았는지
    function closedLater(g, last) {
      var p = last.p, at = last.r.at;
      return recs.some(function (r) {
        if (leadOf(r) !== g.lead || r.at <= at) return false;
        return r.sents.some(function (s) {
          var m = matterOf(s);
          var same = m ? m === g.matter || (g.matter === '컬러PPF' && m === 'PPF') : r.topics.indexOf(g.matter) >= 0 || !r.topics.length;
          if (!same) return false;
          if (p.type === 'send') return RX.sentDone.test(s);
          if (p.type === 'arrival') return RX.sentDone.test(s) || RX.informDone.test(s);
          return RX.sentDone.test(s) || RX.informDone.test(s) || RX.salesClose.test(s);
        });
      });
    }
    function salesClosed(lead, at) {
      return recs.some(function (r) { return leadOf(r) === lead && r.at >= at && RX.salesClose.test(r.t); });
    }

    var related = function (ph, car) { return ph ? custFor(ph, car) : []; };

    Object.keys(groups).forEach(function (k) {
      var g = groups[k];
      var first = g.list[0], last = g.list[g.list.length - 1];
      var r = last.r, c = r.c, p = last.p;
      var cur = latestCust(related(r.ph, c.carType));
      var resv = reservedState(cur);
      var failed = failedIds.has(c.id);
      // 영업 약속 = 견적 · 가격 회신. 자료(하이패스 · 보증서 · 사진 등) 약속은 예약 뒤에도 남긴다
      var sales = p.type === 'quote' || (p.type === 'reply' && /^(reply|견적|필름|PPF|컬러PPF)$/.test(g.matter));

      if (resv && /예약.{0,6}(링크|문자)/.test(p.sentence) && !/변경|취소|재발송|다시/.test(p.sentence)) return;
      if (!failed && closedLater(g, last)) return;                                     // 최신 후속 통화에서 해결
      if (sales && (resv || (cur && /취소|환불/.test(cur.status||'') && toMs(cur.timestamp)>=r.at) || salesClosed(g.lead, first.r.at))) return;                    // 예약확정 · 취소 · 환불 · 시공 · 일정합의 · 이미 안내 → 영업 제외
      if (p.type === 'arrival' && r.at < today - CFG.staleArrivalDays * DAY) return;     // 오래된 도착 요청
      // 같은 상담 안에서 이미 보냈다고 적힌 발송 약속
      if (p.type === 'send' && !failed && r.sents.some(function (s) { return s !== p.sentence && RX.sentDone.test(s) && (matterOf(s) === g.matter || !matterOf(s)); })) return;

      var due = parseDateText(p.sentence, r.at).ms;
      if (due === null && p.type === 'arrival') {
        r.sents.forEach(function (s) { if (due === null && RX.arrivalWord.test(s)) due = parseDateText(s, r.at).ms; });
      }
      if (due === null || due < sod(r.at)) due = sod(r.at) + (p.type === 'arrival' ? DAY : 0);

      var check = '';
      var dc = dateChecks.filter(function (d) { return d.r === r; })[0];
      if (!r.ph) check = '번호 없음';
      else if (dc) check = dc.why;
      else if (p.type === 'send' && !failed) check = '발송 확인';
      else if (p.type === 'quote' && !quoteReady(c, r.t)) check = '견적 조건 미충족';

      items.push(mkItem({
        key: 'c_' + first.r.c.id + '-' + slug(g.matter),
        c: c, r: r, cur: cur, resv: resv,
        kind: p.type === 'send' ? 'material' : 'reply',
        promiseType: p.type,
        matter: g.matter,
        action: actionFor(p, g.matter, check, failed),
        evidence: clip(g.list.length > 1 ? '[후속 ' + g.list.length + '회] ' + p.sentence : p.sentence, 80),
        due: due,
        check: check,
        merged: g.list.map(function (x) { return x.r.c.id; })
      }));
    });

    // 고객이 연락하기로 한 건 → 계속 대기 (같은 번호+차량에 약속이 남아 있으면 생략)
    Object.keys(waits).forEach(function (wk) {
      var r = waits[wk];
      if (items.some(function (it) { return it.lead === wk; })) return;
      var cur = latestCust(related(r.ph, r.c.carType));
      if (reservedState(cur) || salesClosed(wk, r.at + 1)) return;
      items.push(mkItem({ key: 'c_' + r.c.id, c: r.c, r: r, cur: cur, resv: '', kind: 'wait', action: '고객이 연락 주실 예정', evidence: clip(r.t, 80), due: sod(r.at) + CFG.waitNudgeDays * DAY, check: '' }));
    });

    // 약속은 없지만 날짜가 이상한 상담 → 확인 필요
    dateChecks.forEach(function (d) {
      var lead = leadOf(d.r);
      if (items.some(function (it) { return it.lead === lead && it.consultId === d.r.c.id; })) return;
      var cur = latestCust(related(d.r.ph, d.r.c.carType));
      if (reservedState(cur) && /미정/.test(d.why)) return;
      items.push(mkItem({ key: 'c_' + d.r.c.id + '-date', c: d.r.c, r: d.r, cur: cur, resv: reservedState(cur), kind: 'check', action: d.why + ' · 날짜 확인', evidence: clip(d.r.t, 80), due: today, check: d.why }));
    });

    // 통화에서 말한 입고일이 임박했는데 예약이 없음 → 확인 필요(단순 입고 임박)
    recs.forEach(function (r) {
      if (r.preferredMs === undefined) return;
      var d0 = sod(r.preferredMs);
      if (d0 < today || d0 > today + CFG.entrySoonDays * DAY) return;
      var cur = latestCust(related(r.ph, r.c.carType));
      if (reservedState(cur)) return;
      if (salesClosed(leadOf(r), r.at)) return;
      if (items.some(function (it) { return it.consultId === r.c.id && it.kind === 'entry'; })) return;
      items.push(mkItem({ key: 'c_' + r.c.id + '-entry', c: r.c, r: r, cur: cur, resv: '', kind: 'entry', action: md(d0) + ' 입고 얘기 · 예약 여부 확인', evidence: clip(r.t, 80), due: today, check: '입고 임박' }));
    });

    // ── 2) 예약된 고객의 입고 임박 → 확인 필요 ──
    custs.forEach(function (u) {
      if (reservedState(u) !== '예약') return;
      var em = toMs(u.entryDate);
      if (!em) return;
      var d = sod(em);
      if (d < today || d > today + CFG.entrySoonDays * DAY) return;
      var ph = normPhone(u.phone);
      items.push({
        key: 'u_' + String(u.timestamp || '').replace(/[^0-9a-zA-Z]/g, '_'),
        consultId: null, customerTs: u.timestamp || '', lead: (ph || '') + '|' + normCar(u.carType),
        kind: 'entry', kinds: ['entry'],
        name: u.name && u.name !== 'VIP' ? u.name : '', phone: ph, car: u.carType || '',
        action: (d === today ? '오늘 입고' : d === today + DAY ? '내일 입고' : md(d) + ' 입고') + ' · 시간·준비물 확인',
        evidence: clip([u.summary, u.note].filter(Boolean).join(' / '), 80),
        evidenceAt: toMs(u.timestamp), evidenceSrc: '예약',
        due: today, check: ph ? '입고 임박' : '번호 없음',
        lastSent: toMs(u.alimtalkSentAt) ? { at: toMs(u.alimtalkSentAt), label: (u.status === '예약' ? '예약금' : '예약확정') + ' 알림톡' } : null,
        reservation: { state: '예약', entryMs: em }, as: false, otherRecords: 0
      });
    });

    // ── 3) 완료 · 미루기 상태와 탭 ──
    var counts = { todo: 0, later: 0, wait: 0, check: 0, hidden: 0 };
    items.forEach(function (it) {
      var f = fups[it.key] || (it.consultId && fups['c_'+it.consultId]);
      it.state = 'open';
      var failedNow = it.consultId && failedIds.has(it.consultId);
      if (!failedNow && f && f.state === 'done' && (toMs(f.doneAt) || toMs(f.updatedAt) || 0) >= (it.evidenceAt || 0)) it.state = 'done';
      else if (!failedNow && f && f.state === 'snoozed' && toMs(f.snoozeUntil) > now) it.state = 'snoozed';
      it.snoozeUntil = f && f.snoozeUntil ? toMs(f.snoozeUntil) : null;
      if (it.state !== 'open') it.view = 'hidden';
      else if (it.kind === 'wait') it.view = 'wait';
      else if (it.check || it.kind === 'entry' || it.kind === 'check') it.view = 'check';
      else it.view = sod(it.due) <= today ? 'todo' : 'later';                         // 기본 탭: 기한 도래한 매장 약속만
      it.dueLabel = it.kind === 'wait' ? '대기' : dueLabel(it.due, today);
      it.overdue = it.view === 'todo' && it.due < today;
      counts[it.view]++;
    });

    items.sort(function (a, b) {
      if (a.due !== b.due) return a.due - b.due;
      var order = { material: 0, reply: 1, entry: 2, check: 3, wait: 4 };
      return (order[a.kind] - order[b.kind]) || ((a.evidenceAt || 0) - (b.evidenceAt || 0));
    });
    counts = reviewQueue(items,input.consultations||[],today);
    const rows=(input.consultations||[]).filter(c=>c&&c.status!=='discarded'&&c.motifEvidenceV1);
    const receipts=new Map(rows.map(c=>[c.id,evidenceFor(c)]));
    const slots=new Set();
    receipts.forEach(e=>{if(e.slot)slots.add(e.slot);});
    for(const it of items) {
      const e=receipts.get(it.consultId);
      if(!e||!it.phone||it.view==='hidden')continue;
      if(e.sms) {
        it.receipt='같은 번호 문자 발신함 '+hm(e.sms)+' · 수신 미확인';
        if(e.contact&&/연락처/.test(it.action)){
          it.receipt='전화번호 포함 문자 발신함 '+hm(e.contact)+' · 수신 미확인';
          if(it.view==='check'&&it.priority===1&&!it.otherRecords&&e.contact>=it.evidenceAt&&e.contact-it.evidenceAt<600000&&!/실패|재발송|다시/.test(it.evidence)){
            it.priority=3;it.action='연락처 문자 발신 기록 있음 · 내용 확인';
          }
        } else if(e.link&&/예약/.test(it.action))it.receipt='네이버 예약 링크 발신함 '+hm(e.link)+' · 예약 여부 별도 확인';
      }
    }
    return { items: items, counts: counts, builtAt: now, slots:Array.from(slots).sort(), hasSms:[...receipts.values()].some(e=>e.sms) };

    function mkItem(o) {
      var c = o.c, r = o.r, cur = o.cur;
      var lastSent = null;
      if (c.status === 'sent' && toMs(c.reviewedAt)) lastSent = { at: toMs(c.reviewedAt), label: '알림톡 요청 · 성공 미확인' };
      if (cur && cur.alimtalkSentAt && toMs(cur.alimtalkSentAt)) {
        var ct = toMs(cur.alimtalkSentAt);
        if (!lastSent || ct > lastSent.at) lastSent = { at: ct, label: (cur.status === '상담' ? '상담' : cur.status === '예약' ? '예약금' : '예약확정') + ' 알림톡' };
      }
      var rel = related(r.ph, c.carType);
      var entryMs = cur && o.resv === '예약' ? toMs(cur.entryDate) : null;
      return {
        key: o.key, consultId: c.id, lead: leadOf(r), kind: o.kind, kinds: [o.kind],
        promiseType: o.promiseType || '', matter: o.matter || '', merged: o.merged || [c.id],
        name: (c.customerName && !/^[\d\-\s+]+$/.test(c.customerName)) ? c.customerName : '',
        phone: r.ph, car: c.carType || '',
        action: o.action, evidence: o.evidence, evidenceAt: r.at, evidenceSrc: '통화',
        due: o.due, check: o.check, lastSent: lastSent,
        reservation: cur ? { state: o.resv || (cur.status || ''), entryMs: entryMs } : null,
        as: isAS(c),
        otherRecords: r.ph ? Math.max(0, (custByPhone[r.ph] || []).length - rel.length) : 0
      };
    }
  }

  function actionText(kind, t, check) {
    if (kind === 'material') {
      var m = t.match(/견적서|컬러\s*칩|샘플|재고|사진|영상|자료|카탈로그|보증서|링크|스펙/);
      var what = m ? m[0].replace(/\s+/g, '') : '요청 자료';
      if (/도착|입고\s*되면|들어오면/.test(t)) return what + ' 도착하면 연락';
      if (what === '재고') return '재고 확인해서 안내';
      return what + ' 보내드리기';
    }
    if (kind === 'entry') return '입고 예정일 임박 · 예약 확정 여부 확인';
    if (kind === 'reply') return /견적/.test(t) ? '견적 회신' : /가능\s*(여부|한지)|되는지/.test(t) ? '가능 여부 회신' : '약속한 연락 드리기';
    if (kind === 'wait') return '고객이 연락 주실 예정';
    if (kind === 'check') return check + ' · 날짜 확인';
    return '확인';
  }
  function dueLabel(due, today) {
    var d = Math.round((sod(due) - today) / DAY);
    if (d < 0) return (-d) + '일 지남';
    if (d === 0) return '오늘';
    if (d === 1) return '내일';
    return md(due);
  }

  // ───────── 같은 번호 · 차량별 · 견적 중복 (후보만, 병합 안 함) ─────────
  function groupLeads(input) {
    var byPhone = {};
    function slot(ph) { return (byPhone[ph] = byPhone[ph] || { phone: ph, cars: {} }); }
    function carSlot(p, car) {
      var k = normCar(car) || '(차종 미상)';
      return (p.cars[k] = p.cars[k] || { car: car || '', key: k, consults: [], customers: [], estimates: [], excluded: '', as: false, referral: false, hold: '', doneDate: '', inflow: [] });
    }
    (input.consultations || []).forEach(function (c) {
      var ph = normPhone(c.phoneNumber);
      if (!ph || c.status === 'discarded') return;
      var s = carSlot(slot(ph), c.carType);
      var t = textOf(c);
      s.consults.push(c.id);
      var ex = excludeReason(c);
      if (ex) s.excluded = ex;
      if (isAS(c)) s.as = true;
      if (RX.referral.test(t + ' ' + (c.inflowNote || ''))) s.referral = true;
      var h = t.match(RX.hold);
      if (h && !s.hold) s.hold = clip(h[0], 16);
      if (c.estPrice) s.estimates.push({ src: 'consult:' + c.id, at: toMs(c.recordedAt) || 0, amount: Number(c.estPrice) || 0 });
      if (c.inflowChannel && c.inflowChannel !== '미확인') s.inflow.push({ at: toMs(c.recordedAt) || 0, channel: c.inflowChannel, stage: '문의', ref: contentRef(c.inflowNote) });
    });
    (input.customers || []).forEach(function (u) {
      var ph = normPhone(u.phone);
      if (!ph) return;
      var s = carSlot(slot(ph), u.carType);
      s.customers.push(u.timestamp || '');
      var t = [u.summary, u.note, u.category].join(' ');
      if (RX.receipt.test(t)) s.excluded = '영수증';
      if (RX.as.test(t)) s.as = true;
      if (RX.referral.test(t + ' ' + (u.source || ''))) s.referral = true;
      if (u.doneDate) s.doneDate = u.doneDate;
      var est = Number(String(u.estPrice || '').replace(/[^\d.]/g, ''));
      if (est) s.estimates.push({ src: 'customer:' + (u.timestamp || ''), at: toMs(u.timestamp) || 0, amount: est < 10000 ? est * 10000 : est });
      if (u.source) s.inflow.push({ at: toMs(u.timestamp) || 0, channel: u.source, stage: reservedState(u) ? '예약' : '문의', ref: contentRef(u.note) });
    });

    return Object.keys(byPhone).map(function (ph) {
      var p = byPhone[ph];
      var cars = Object.keys(p.cars).map(function (k) {
        var s = p.cars[k];
        s.estimates.sort(function (a, b) { return b.at - a.at; });
        s.latestEstimate = s.estimates.length ? s.estimates[0].amount : null;  // 여러 번 견적해도 최신 1건만
        s.estimateCount = s.estimates.length;
        s.inflow.sort(function (a, b) { return a.at - b.at; });
        s.firstInflow = s.inflow[0] || null;
        s.countable = !s.excluded && !s.as;   // 매출·지표에서 뺄 것: 거래처 · 영수증 · AS
        return s;
      });
      var hasDone = cars.some(function (s) { return !!s.doneDate; });
      cars.forEach(function (s) { s.otherCarOfExisting = hasDone && !s.doneDate && cars.length > 1; });
      return {
        phone: ph,
        candidate: cars.length > 1 || cars.some(function (s) { return s.consults.length + s.customers.length > 1; }),
        cars: cars,
        pipeline: cars.filter(function (s) { return s.countable; }).reduce(function (a, s) { return a + (s.latestEstimate || 0); }, 0)
      };
    });
  }

  // 유입 콘텐츠 ID: 티스토리 글번호 · 네이버 글번호 · 링크 · 인스타/유튜브 코드
  function contentRef(text) {
    var s = String(text || '');
    var m = s.match(/https?:\/\/\S+/);
    if (m) return m[0];
    m = s.match(/(?:blog\.naver\.com\/\w+\/)(\d{9,})/);
    if (m) return 'naver:' + m[1];
    m = s.match(/(?:tistory\D{0,12})\/?(\d{2,4})(?!\d)/i);
    if (m) return 'tistory:' + m[1];
    m = s.match(/(?:instagram\.com\/(?:reel|p)\/|youtu\.be\/|shorts\/)([\w-]{6,})/);
    if (m) return m[1];
    return null;
  }

  // ───────── 주간 회신 이행 · 예약 지표 ─────────
  function weeklyStats(built, followups, weekStartMs, customers) {
    var start = sod(weekStartMs), end = start + 7 * DAY;
    var promised = 0, done = 0, onTime = 0;
    (built.items || []).forEach(function (it) {
      if (it.kind !== 'reply' && it.kind !== 'material') return;
      if (!(it.evidenceAt >= start && it.evidenceAt < end)) return;
      promised++;
      var f = followups && followups[it.key];
      if (f && f.state === 'done') {
        done++;
        var dAt = toMs(f.doneAt) || toMs(f.updatedAt);
        if (dAt && dAt < sod(it.due) + DAY) onTime++;
      }
    });
    var booked = (customers || []).filter(function (u) {
      var t = toMs(u.timestamp);
      return reservedState(u) && t >= start && t < end;
    }).length;
    return { weekStart: ymd(start), promised: promised, done: done, onTime: onTime, rate: promised ? Math.round(done / promised * 100) : null, booked: booked };
  }

  // ───────── 화면 조각 (한 손 · 큰 버튼) ─────────
  var KIND_LABEL = { material: '자료', reply: '회신', entry: '입고', check: '확인', wait: '대기' };
  var KIND_COLOR = { material: '#6a1b9a', reply: '#1565c0', entry: '#2e7d32', check: '#e65100', wait: '#757575' };

  function renderSection(built, view, esc, opts) {
    opts = opts || {};
    esc = esc || function (s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (ch) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]; }); };
    var c = built.counts;
    var hidden = built.items.filter(function (it) { return it.view === 'hidden'; });
    var list = built.items.filter(function (it) { return it.view === view; });
    var tab = function (v, label, n) {
      var on = v === view;
      return '<button type="button" onclick="rtSetView(\'' + v + '\')" style="flex:1;min-height:44px;border:none;border-radius:10px;font-family:inherit;font-size:13px;font-weight:700;cursor:pointer;' +
        (on ? 'background:#1a1a2e;color:#fff' : 'background:#f2f2f5;color:#555') + '">' + label + ' ' + n + '</button>';
    };
    var urgent = built.items.filter(it=>it.view==='check' && it.priority<=2);
    var html = '<div class="card" style="padding:14px">' +
      '<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:10px">' +
        '<div class="card-title" style="margin:0">오늘 답드릴 분</div>' +
        '<button type="button" onclick="loadReplyToday(true)" aria-label="새로고침" style="min-width:44px;min-height:36px;border:none;background:none;font-size:18px;cursor:pointer">↻</button>' +
      '</div>' +
      (opts.banner ? '<div style="background:#fff8e1;border:1px solid #ffe082;color:#8d6e00;border-radius:10px;padding:8px 10px;font-size:12px;margin-bottom:10px">' + esc(opts.banner) + '</div>' : '') +
      '<div style="display:flex;gap:6px;margin-bottom:10px">' + tab('todo', '답드릴 분', c.todo) + tab('wait', '대기', c.wait) + tab('check', '확인 필요', c.check) + '</div>';
    if(view==='todo' && (built.hasSms || built.slots?.length)) {
      html+='<div style="font-size:12px;color:#536277;margin:5px 0 10px;line-height:1.6">갤럭시 문자 발신함 대조 · 개인 카톡 발신 제외</div>';
      if(built.slots?.length)html+='<details style="margin-bottom:10px;font-size:13px;color:#674702;background:#fff7e8;padding:12px;border-radius:10px"><summary style="cursor:pointer">네이버 취소 알림과 상담 날짜가 겹치는 시간대 '+built.slots.length+'건</summary><p>'+built.slots.map(hm).join(' · ')+'</p>예약자와 재예약 여부는 별도 확인해 주세요. 기존 예약은 유지됩니다.<br><a href="https://partner.booking.naver.com/bizes/748201/booking-list-view?bookingBusinessId=748201" target="_blank" rel="noopener noreferrer">네이버 예약 내역 보기</a></details>';
    }
    if(view==='todo' && urgent.length){
      html+='<button type="button" onclick="rtSetView(\'check\')" style="width:100%;min-height:44px;text-align:left;background:#fff5e5;color:#783d09;border:0;border-radius:10px;padding:10px 12px;font-weight:700;cursor:pointer">연락 전 먼저 확인 '+urgent.length+'건  ›</button>';
    }
    if (!list.length) {
      html += '<div style="text-align:center;color:#999;font-size:13px;padding:16px 0">' + (view === 'todo' ? '지금 답드릴 분이 없어요' : view === 'wait' ? '기다리는 건이 없어요' : '확인할 건이 없어요') + '</div>';
    } else {
      if(view==='check' && urgent.length && list.length>urgent.length) {
        html+=urgent.map(it=>renderCard(it,esc)).join('');
        html+='<details><summary style="padding:14px 0;cursor:pointer">그 밖의 확인 기록 '+(list.length-urgent.length)+'건</summary>'+
          list.filter(it=>!urgent.includes(it)).map(it=>renderCard(it,esc)).join('')+'</details>';
      } else html += list.map(function (it) { return renderCard(it, esc); }).join('');
    }
    var later = built.items.filter(function (it) { return it.view === 'later'; });
    if (view === 'todo' && later.length) {
      html += '<details style="margin-top:4px"><summary style="font-size:12px;color:#888;cursor:pointer;padding:8px 0">기한 전 약속 ' + later.length + '</summary>' +
        later.map(function (it) { return renderCard(it, esc); }).join('') + '</details>';
    }
    if (hidden.length) {
      html += '<details style="margin-top:8px"><summary style="font-size:12px;color:#888;cursor:pointer;padding:8px 0">완료 · 미룬 건 ' + hidden.length + '</summary>' +
        hidden.map(function (it) {
          return '<div style="display:flex;align-items:center;justify-content:space-between;padding:8px 0;border-top:1px solid #f0f0f0;font-size:13px;color:#888">' +
            '<span>' + (it.state === 'done' ? '✓ ' : '⏰ ') + esc(who(it)) + ' · ' + esc(it.action.replace('문자 문자','문자').replace('택배 택배','택배')) + (it.state === 'snoozed' && it.snoozeUntil ? ' (' + md(it.snoozeUntil) + ')' : '') + '</span>' +
            '<button type="button" onclick="rtUndo(\'' + esc(it.key) + '\')" style="min-height:36px;padding:0 12px;border:1px solid #ddd;background:#fff;border-radius:8px;font-family:inherit;font-size:12px;cursor:pointer">되돌리기</button></div>';
        }).join('') + '</details>';
    }
    return html + '</div>';
  }

  function who(it) {
    return [it.name, it.car, it.phone ? '…' + it.phone.slice(-4) : ''].filter(Boolean).join(' · ') || '이름 미상';
  }

  function renderCard(it, esc) {
    var color = KIND_COLOR[it.kind] || '#555';
    var meta = [];
    if (it.evidenceAt) meta.push('근거 ' + hm(it.evidenceAt) + ' ' + it.evidenceSrc);
    if (it.lastSent || !it.receipt) meta.push(it.lastSent ? '최근 기록 ' + hm(it.lastSent.at) + ' ' + it.lastSent.label : '발송 여부 미확인');
    if (it.receipt) meta.push(it.receipt);
    if (it.reservation && it.reservation.state) meta.push(it.reservation.state + (it.reservation.entryMs ? ' ' + md(it.reservation.entryMs) : ''));
    if (it.as) meta.push('AS');
    if (it.otherRecords) meta.push('같은 번호 다른 기록 ' + it.otherRecords + '건(후보)');
    var tel = it.phone && it.view === 'todo' ? '<a href="tel:' + esc(it.phone) + '" style="flex:1;min-height:44px;display:flex;align-items:center;justify-content:center;border-radius:10px;background:#e8f5e9;color:#2e7d32;font-weight:700;font-size:14px;text-decoration:none">전화</a>' : '';
    var open = it.consultId ? '<button type="button" onclick="rtOpen(\'' + esc(it.key) + '\')" style="flex:1;min-height:44px;border:none;border-radius:10px;background:#e3f2fd;color:#1565c0;font-weight:700;font-size:14px;font-family:inherit;cursor:pointer">열기</button>' : '';
    return '<div class="rt-card" data-key="' + esc(it.key) + '" style="border:1px solid #eee;border-left:4px solid ' + color + ';border-radius:12px;padding:12px;margin-bottom:10px;background:#fff">' +
      '<div style="display:flex;align-items:center;gap:6px;margin-bottom:4px">' +
        '<span style="font-size:11px;font-weight:800;color:#fff;background:' + color + ';border-radius:6px;padding:2px 6px">' + KIND_LABEL[it.kind] + '</span>' +
        '<span style="font-size:12px;font-weight:700;color:' + (it.overdue ? '#c62828' : '#333') + '">' + esc(it.dueLabel) + '</span>' +
        '<span style="font-size:14px;font-weight:700;color:#1a1a2e;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + esc(who(it)) + '</span>' +
      '</div>' +
      '<div style="font-size:15px;font-weight:700;margin:2px 0 4px">' + esc(it.action.replace('문자 문자','문자').replace('택배 택배','택배')) + '</div>' +
      (it.evidence ? '<div style="font-size:12px;color:#666;line-height:1.5;margin-bottom:4px">' + esc(it.evidence) + '</div>' : '') +
      '<div style="font-size:11px;color:#999;line-height:1.5;margin-bottom:8px">' + esc(meta.join(' · ')) + '</div>' +
      '<div style="display:flex;gap:6px">' +
        '<button type="button" onclick="rtDone(\'' + esc(it.key) + '\')" style="flex:1.3;min-height:44px;border:none;border-radius:10px;background:#1a1a2e;color:#fff;font-weight:700;font-size:14px;font-family:inherit;cursor:pointer">완료</button>' +
        '<button type="button" onclick="rtSnooze(\'' + esc(it.key) + '\')" style="flex:1;min-height:44px;border:none;border-radius:10px;background:#f2f2f5;color:#555;font-weight:700;font-size:14px;font-family:inherit;cursor:pointer">내일로</button>' +
        tel + open +
      '</div></div>';
  }

  function snoozeUntil(now) {
    var d = new Date(sod(now) + DAY);
    d.setHours(CFG.snoozeHour, 0, 0, 0);
    return d.getTime();
  }

  return {
    CFG: CFG, normPhone: normPhone, phoneTail: phoneTail, fmtPhone: fmtPhone, normCar: normCar, toMs: toMs,
    parseDateText: parseDateText, build: build, groupLeads: groupLeads, contentRef: contentRef,
    weeklyStats: weeklyStats, renderSection: renderSection, renderCard: renderCard, snoozeUntil: snoozeUntil,
    _rx: RX
  };
});
