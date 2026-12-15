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
    snoozeHour: 9         // '내일로' 누르면 다음 날 몇 시에 다시 보일지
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
    hold: /(보류|미루|나중에|다음에|고민|가격\s*부담|비싸|예산|와이프|아내|남편|가족).{0,10}/
  };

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
    if (/취소|환불/.test(st)) return '';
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
   * output: { items:[...], counts:{ todo, wait, check, hidden } }
   */
  function strictReview(items, calls, today) {
    const history = new Map(), records = new Map();
    const topic = t => /하이패스.{0,40}(택배|수령|발송)/.test(t)?'택배':
      /컬러\s*칩|색상\s*샘플|필름.{0,10}입고|재고/.test(t)?'재고':
      /견적서|보험/.test(t)?'견적서':/사진|브로슈어|자료/.test(t)?'사진':
      /예약|일정|탁송|입고/.test(t)?'예약':/계좌/.test(t)?'결제':'연락';
    for(const c of calls){
      if(!c || c.status==='discarded'||excludeReason(c))continue;
      const ph=normPhone(c.phoneNumber),car=normCar(c.carType),t=textOf(c);
      const key=ph&&car?ph+'|'+car:c.id;
      const r={t,key,topic:topic(t),at:toMs(c.recordedAt)||toMs(c.createdAt)};
      records.set(c.id,r);
      if(!history.has(key))history.set(key,[]);
      history.get(key).push(r);
    }
    const seen=new Set();
    return items.filter(it=>{
      if(!it.consultId)return true;
      const r=records.get(it.consultId);
      if(!r)return false;
      const {t,key}=r, id=key+'|'+r.topic;
      const later=history.get(key).filter(x=>x.at>r.at);
      const done=/발송\s*완료|전송\s*완료|전달\s*완료|이미\s*전달|보내드렸|안내\s*완료|회신\s*완료|택배\s*수령\s*완료/;
      const close=/예약\s*(취소|확정)|환불\s*완료|입고.{0,6}합의|일정.{0,6}(합의|확정함)|고객이.{0,15}(재연락|전화|연락).{0,5}(하기로|예정)/;
      if(it.view!=='hidden' && it.view!=='wait' && /실패/.test(t)===false && (done.test(t)&&!/(완료|렸).{1,20}(다시|추가|별도).{0,20}(요청|예정|하기로)/.test(t)||later.some(x=>x.topic===r.topic&&done.test(x.t))))return false;
      if((r.topic==='예약'||r.topic==='연락')&& (close.test(t)||later.some(x=>close.test(x.t))) && !/취소.{0,10}연락 요청/.test(t)&&it.view!=='wait')return false;
      if(it.view==='todo'){
        const client=/(고객|차주|본인|지인).{0,20}(사진|문자|연락|전화|재연락).{0,10}(보내기로|하기로|주기로|예정)|재연락\s*예정|출고.{0,8}확정.{0,7}연락/.test(t);
        const promise=/(연락|회신|답변|전화|문자|안내|전송|발송|보내|알려|전달|송부|공유).{0,6}(요청|필요|드리기로|해드리기|예정|주기로|하기로|부탁|달라|주세요|드리겠|하기로)|확인.{0,5}(후|되면).{0,5}(연락드|전화드|안내|회신)|사진.{0,6}보내기로|견적서\s*요청/.test(t);
        const own=/(매장|사장|업체|당사).{0,14}(답변|회신|연락드|보내드|전화드)|연락처.{0,10}문자.{0,5}보내/.test(t);
        if(client&&!own){it.view='wait';it.kind='wait';it.action='고객 연락 대기';it.dueLabel='대기';}
        else if(!promise||it.kind==='entry'||later.length&&r.topic==='연락'){it.view='check';it.kind='check';it.action='상담 처리 여부 확인';}
        if(/차량.{0,8}도착|도착 시/.test(t)&&today>sod(r.at)&&!/(필름|샘플|컬러칩|택배|재고)/.test(t))return false;
      }
      if(it.view!=='wait'){
        if(r.topic==='연락'||r.topic==='사진'){
          const detail=id+'|'+it.action+'|'+t.trim();
          if(seen.has(detail))return false;
          seen.add(detail);return true;
        }
        if(seen.has(id))return false;
        seen.add(id);
      }
      return true;
    });
  }

  // 실제 연락과 먼저 장부에서 살펴야 하는 약속을 나눈다.
  function reviewQueue(items, calls, today) {
    const notes = new Map(calls.filter(Boolean).map(c=>[c.id,textOf(c)]));
    for (const it of items) {
      if (it.view === 'hidden' || it.view === 'wait') continue;
      const t = notes.get(it.consultId) || it.evidence || '';
      const age = (today - sod(it.evidenceAt))/DAY;
      const verify = (action, priority=4) => {
        it.view='check'; it.action=action; it.priority=priority; it.overdue=false;
        if(it.due<today+DAY)it.dueLabel='확인';
      };
      if (it.kind==='entry') { it.view='check'; it.overdue=false; continue; }
      if (!it.phone) verify('연락처와 상담 내용 확인');
      else if (/택배|송장/.test(t) && /하이패스|단말기/.test(t)) verify('하이패스 송장·수령 확인 후 미처리 시 안내',2);
      else if (/연락처.{0,12}문자|문자.{0,10}연락처/.test(t) && /업체|소개/.test(t)) verify('업체 연락처 문자 확인 후 안 보냈을 때만 안내',1);
      else if (/필름.{0,12}입고|재고/.test(t) && /미확정|미정|확정되면|입고되면|입고 시|확인되면/.test(t)) verify(/필름/.test(t)?'재고·입고일 확인 후 고객에게 회신':'재고 확인해서 안내',1);
      else if (/계좌번호/.test(t)) verify('결제와 문자 내역 먼저 확인');
      else if (/차량\s*번호.{0,10}문자/.test(t)&&/견적/.test(t)) verify('차량번호 수신과 견적서 발송 확인');
      else if (/담당자.{0,20}통화 후|인도일.{0,12}확정.{0,8}연락|예약\s*문자|예약\s*링크|예약금\s*안내/.test(t)) verify('예약·취소 및 발송 내역 확인');
      else if (it.view==='todo' && (it.kind==='entry'||it.due>=today+DAY)) verify(it.action);
      else if (it.view==='todo' && /문자|카톡|톡톡|사진|브로슈어/.test(t) && /보내|발송|전달/.test(t) && !/실패/.test(t)) verify('발송 내역 확인 · '+it.action);
      else if (it.view==='todo' && age>=4 && it.due<today-2*DAY && !/실패/.test(t)) verify('후속 처리 확인 · '+it.action);
    }
    items.sort((a,b)=> (a.view==='check'?a.priority||5:0)-(b.view==='check'?b.priority||5:0));
    const counts={todo:0,wait:0,check:0,hidden:0};
    items.forEach(it=>counts[it.view]++);
    return counts;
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

    var failedIds=new Set(); var items = [];

    // 1) 통화 상담에서 약속 · 자료 · 일정 확인 · 대기
    (input.consultations || []).forEach(function (c) {
      if (!c || !c.id || !/^[a-zA-Z0-9_.가-힣:-]+$/.test(c.id)) return;
      if (c.status === 'discarded') return;
      var at = toMs(c.recordedAt) || toMs(c.createdAt);
      if (!at || at < since) return;
      var ex = excludeReason(c);
      if (ex) return;
      var ph = normPhone(c.phoneNumber);
      var t = textOf(c);
      var kinds = []; if(c.status==='failed'||c.sendStatus==='failed') failedIds.add(c.id);
      var willCustomer = RX.customerWill.test(t);
      var weFollow = RX.weFollow.test(t) || /(연락|전화|회신|보내).{0,5}(드리기로|주기로|보내기로)/.test(t);
      var mat = RX.material.test(t) && RX.materialAct.test(t);
      var waiting=/(?:상의|고민|비교) 후 연락 주기로|(고객|차주|본인).{0,24}(연락|전화|알려|회신|문자).{0,6}(하기로|주기로|예정|하겠|주겠|한다고)|(?:고민|비교|상의|결정).{0,10}재연락\s*예정/.test(t);
      var promised=/(?:보내|발송|전송|전달|송부).{0,5}(요청|예정|드리기로|하기로)|(?:회신|연락|전화).{0,3}(요청|드리기로|주세요|부탁)|재고.{0,8}확인.{0,5}안내/.test(t);
      if (/발송 완료|전송 완료|이미 전달/.test(t) && !promised) {mat=false;weFollow=false;}
      if(waiting&&!promised){weFollow=false;mat=false;willCustomer=true;}
      if(/필름.{0,12}입고.{0,10}연락 요청|재고.{0,10}연락 요청/.test(t))mat=true;
      if(failedIds.has(c.id))mat=true;
      if (/하이패스.{0,80}(택배|송장)|연락처.{0,12}문자.{0,8}보내|필름.{0,12}입고.{0,60}연락 요청/.test(t)) mat=true;
      if (mat) kinds.push('material');
      if (weFollow && !mat) kinds.push('reply');
      if (willCustomer && !weFollow && !mat) kinds.push('wait');

      var related = ph ? custFor(ph, c.carType) : [];
      var cur = latestCust(related);
      var resv = reservedState(cur);

      // 일정 확인 필요 / 입고 임박
      var pd = parseDateText(c.preferredDate, at);
      var entryMs = cur && reservedState(cur) === '예약' ? toMs(cur.entryDate) : null;
      var check = '';
      if (c.preferredDate && pd.vague && !entryMs) check = '일정 미정';
      else if (pd.ms && pd.ms < sod(at)) check = '날짜 모순(통화 날짜보다 이전)';
      else if (pd.ms && entryMs && sod(pd.ms) !== sod(entryMs)) check = '날짜 모순(통화 ' + md(pd.ms) + ' ↔ 예약 ' + md(entryMs) + ')';
      if (check) kinds.push('check');
      // 통화에서 말한 입고일이 임박했는데 예약이 안 잡힌 경우
      if (!resv && pd.ms !== null && sod(pd.ms) >= today && sod(pd.ms) <= today + CFG.entrySoonDays * DAY && !check) kinds.push('entry');

      // 예약·완료되면 영업 회신은 닫고, 약속한 자료·재고 안내는 유지
      if (cur && /취소|환불/.test(cur.status||'') && (!toMs(cur.timestamp) || toMs(cur.timestamp)>=at) && !/택배|사후|보증|환불.{0,12}(안내|회신|연락)/.test(t)) return;
      if (resv) kinds = kinds.filter(function (k) { return k !== 'reply' && k !== 'wait' && !(k === 'check' && /미정/.test(check)); });
      if (!kinds.length) return;

      var kind = check ? 'check' : kinds[0];
      var dueInfo = parseDateText(t, at);
      var due;
      if (kind === 'wait') due = sod(at) + CFG.waitNudgeDays * DAY;
      else if (kind === 'check') due = today;
      else if (kind === 'entry') due = Math.max(today, sod(pd.ms) - DAY);
      else due = dueInfo.ms !== null && dueInfo.ms >= sod(at) ? dueInfo.ms : sod(at);

      var lastSent = null;
      if (c.status === 'sent' && toMs(c.reviewedAt)) lastSent = { at: toMs(c.reviewedAt), label: '알림톡 발송' };
      if (cur && cur.alimtalkSentAt && toMs(cur.alimtalkSentAt)) {
        var ct = toMs(cur.alimtalkSentAt);
        if (!lastSent || ct > lastSent.at) lastSent = { at: ct, label: (cur.status === '상담' ? '상담' : cur.status === '예약' ? '예약금' : '예약확정') + ' 알림톡' };
      }

      items.push({
        key: 'c_' + c.id,
        consultId: c.id,
        kind: kind,
        kinds: kinds,
        name: (c.customerName && !/^[\d\-\s+]+$/.test(c.customerName)) ? c.customerName : '',
        phone: ph,
        car: c.carType || '',
        action: actionText(kind, t, check),
        evidence: clip(t, 80),
        evidenceAt: at,
        evidenceSrc: '통화',
        due: due,
        check: check,
        lastSent: lastSent,
        reservation: cur ? { state: resv || (cur.status || ''), entryMs: entryMs } : null,
        as: isAS(c),
        otherRecords: ph ? Math.max(0, (custByPhone[ph] || []).length - related.length) : 0
      });
    });

    // 2) 예약된 고객의 입고 임박 (customers 기록)
    custs.forEach(function (u) {
      if (reservedState(u) !== '예약') return;
      var em = toMs(u.entryDate);
      if (!em) return;
      var d = sod(em);
      if (d < today || d > today + CFG.entrySoonDays * DAY) return;
      var ph = normPhone(u.phone);
      items.push({
        key: 'u_' + String(u.timestamp || '').replace(/[^0-9a-zA-Z]/g, '_'),
        consultId: null,
        customerTs: u.timestamp || '',
        kind: 'entry',
        kinds: ['entry'],
        name: u.name && u.name !== 'VIP' ? u.name : '',
        phone: ph,
        car: u.carType || '',
        action: (d === today ? '오늘 입고' : d === today + DAY ? '내일 입고' : md(d) + ' 입고') + ' · 시간·준비물 확인',
        evidence: clip([u.summary, u.note].filter(Boolean).join(' / '), 80),
        evidenceAt: toMs(u.timestamp),
        evidenceSrc: '예약',
        due: d === today ? today : d - DAY,
        check: '',
        lastSent: toMs(u.alimtalkSentAt) ? { at: toMs(u.alimtalkSentAt), label: (u.status === '예약' ? '예약금' : '예약확정') + ' 알림톡' } : null,
        reservation: { state: '예약', entryMs: em },
        as: false,
        otherRecords: 0
      });
    });

    // 같은 상담이 여러 줄로 생기지 않게: 같은 번호+차종+종류는 가장 최근 근거 하나만
    var seen = {};
    items.sort(function (a, b) { return (b.evidenceAt || 0) - (a.evidenceAt || 0); });
    items = items.filter(function (it) {
      var k = (it.phone || it.key) + '|' + normCar(it.car) + '|' + it.kind + '|' + it.action + '|' + it.evidence;
      if (seen[k]) return false;
      seen[k] = 1;
      return true;
    });

    // 완료 · 미루기 상태 반영
    var counts = { todo: 0, wait: 0, check: 0, hidden: 0 };
    items.forEach(function (it) {
      var f = fups[it.key];
      it.state = 'open';
      if (it.consultId && failedIds.has(it.consultId)) it.state='open'; else if (f && f.state === 'done') it.state = 'done';
      else if (f && f.state === 'snoozed' && toMs(f.snoozeUntil) > now) it.state = 'snoozed';
      it.snoozeUntil = f && f.snoozeUntil ? toMs(f.snoozeUntil) : null;
      it.view = it.state !== 'open' ? 'hidden'
        : it.kind === 'wait' ? 'wait'
        : it.kind === 'check' ? 'check' : 'todo';
      it.dueLabel = it.kind === 'wait' ? '대기' : dueLabel(it.due, today);
      it.overdue = it.view === 'todo' && it.due < today;
      counts[it.view]++;
    });

    items = strictReview(items,input.consultations||[],today);
    items.sort(function (a, b) {
      if (a.due !== b.due) return a.due - b.due;
      var order = { material: 0, reply: 1, entry: 2, check: 3, wait: 4 };
      return (order[a.kind] - order[b.kind]) || ((a.evidenceAt || 0) - (b.evidenceAt || 0));
    });
    counts = reviewQueue(items,input.consultations||[],today);
    return { items: items, counts: counts, builtAt: now };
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
    if(view==='todo' && urgent.length){
      html+='<button type="button" onclick="rtSetView(\'check\')" style="width:100%;min-height:44px;text-align:left;background:#fff5e5;color:#783d09;border:0;border-radius:10px;padding:10px 12px;font-weight:700;cursor:pointer">연락 전 먼저 확인 '+urgent.length+'건  ›</button>';
    }
    if (!list.length) {
      html += '<div style="text-align:center;color:#999;font-size:13px;padding:16px 0">' + (view === 'todo' ? '현재 기록상 바로 연락할 분이 없어요' : view === 'wait' ? '기다리는 건이 없어요' : '확인할 건이 없어요') + '</div>';
    } else {
      html += list.map(function (it) { return renderCard(it, esc); }).join('');
    }
    if (hidden.length) {
      html += '<details style="margin-top:8px"><summary style="font-size:12px;color:#888;cursor:pointer;padding:8px 0">완료 · 미룬 건 ' + hidden.length + '</summary>' +
        hidden.map(function (it) {
          return '<div style="display:flex;align-items:center;justify-content:space-between;padding:8px 0;border-top:1px solid #f0f0f0;font-size:13px;color:#888">' +
            '<span>' + (it.state === 'done' ? '✓ ' : '⏰ ') + esc(who(it)) + ' · ' + esc(it.action) + (it.state === 'snoozed' && it.snoozeUntil ? ' (' + md(it.snoozeUntil) + ')' : '') + '</span>' +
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
    meta.push(it.lastSent ? '최근 전송 ' + md(it.lastSent.at) + ' ' + it.lastSent.label : '발송 여부 미확인');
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
      '<div style="font-size:15px;font-weight:700;margin:2px 0 4px">' + esc(it.action) + '</div>' +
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
