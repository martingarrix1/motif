// MOTIF 신차검수 리포트 저장·열람용 앱스 스크립트
var FOLDER_NAME = 'MOTIF 신차검수 리포트';
// 문자에 들어가는 모티프 짧은 주소 (넷리파이가 이 서버로 넘겨 줌)
var SHORT_BASE = 'https://motif-report.netlify.app/';

// 8자리 짧은 번호를 만든다 (겹치면 다시 뽑는다)
function newToken_() {
  var chars = 'abcdefghijkmnpqrstuvwxyz23456789';
  for (var n = 0; n < 10; n++) {
    var t = '';
    for (var i = 0; i < 8; i++) t += chars.charAt(Math.floor(Math.random() * chars.length));
    if (!getFolder_().getFilesByName(t + '.html').hasNext()) return t;
  }
  return Utilities.getUuid().replace(/-/g, '');
}

function getFolder_() {
  var it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

// 앱에서 리포트를 올리면 알아맞히기 어려운 주소를 만들어 돌려준다
function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    var token = newToken_();
    getFolder_().createFile(token + '.html', d.html, MimeType.HTML);
    var url = SHORT_BASE + token;
    var out = { url: url };
    if (d.sms && d.sms.to) {
      try { sendMessage_(d.sms, url); out.sms = 'sent'; }
      catch (e2) { out.sms = 'fail'; out.smsError = String(e2); }
      // 고객에게 나간 것과 똑같은 내용을 대표 번호로도 보낸다 (실패해도 고객 발송 결과에는 영향 없음)
      if (out.sms === 'sent') {
        try {
          var me = PropertiesService.getScriptProperties().getProperty('COPY_TO') || '01048144506';
          if (String(d.sms.to).replace(/[^0-9]/g, '') !== me) {
            var copy = {}; for (var k in d.sms) copy[k] = d.sms[k];
            copy.to = me; sendMessage_(copy, url); out.copy = 'sent';
          }
        } catch (e3) { out.copy = 'fail'; out.copyError = String(e3); }
      }
    }
    return ContentService.createTextOutput(JSON.stringify(out))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// 고객이 문자 링크를 열면 저장된 리포트를 보여준다
function doGet(e) {
  // 모티프 주소의 뷰어 페이지가 리포트 원본을 가져갈 때 쓴다
  if (e.parameter.raw) {
    var t2 = String(e.parameter.raw).replace(/[^a-z0-9]/g, '');
    var it2 = t2 ? getFolder_().getFilesByName(t2 + '.html') : null;
    var html2 = (it2 && it2.hasNext()) ? it2.next().getBlob().getDataAsString() : '';
    return ContentService.createTextOutput(JSON.stringify({ html: html2 })).setMimeType(ContentService.MimeType.JSON);
  }
  var t = (e.parameter.r || '').replace(/[^a-z0-9]/g, '');
  var it = t ? getFolder_().getFilesByName(t + '.html') : null;
  if (!it || !it.hasNext()) {
    return HtmlService.createHtmlOutput('<p style="font:16px sans-serif;padding:24px">리포트를 찾을 수 없습니다.</p>');
  }
  return HtmlService.createHtmlOutput(it.next().getBlob().getDataAsString())
    .setTitle('모티프 신차검수 리포트')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 솔라피 문자 발송. 키는 코드에 적지 않고 [프로젝트 설정 > 스크립트 속성]에 넣는다
// SOLAPI_KEY / SOLAPI_SECRET / SOLAPI_FROM(솔라피에 등록된 발신번호, 숫자만)
function sendSms_(to, text) {
  var p = PropertiesService.getScriptProperties();
  var key = p.getProperty('SOLAPI_KEY'), secret = p.getProperty('SOLAPI_SECRET'), from = p.getProperty('SOLAPI_FROM');
  if (!key || !secret || !from) throw new Error('솔라피 스크립트 속성이 비어 있습니다');
  var date = new Date().toISOString();
  var salt = Utilities.getUuid().replace(/-/g, '');
  var sig = Utilities.computeHmacSha256Signature(date + salt, secret)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  var res = UrlFetchApp.fetch('https://api.solapi.com/messages/v4/send', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'HMAC-SHA256 apiKey=' + key + ', date=' + date + ', salt=' + salt + ', signature=' + sig },
    payload: JSON.stringify({ message: { to: to, from: from, type: 'LMS', subject: '[모티프] 신차검수 리포트', text: text } }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) throw new Error(res.getContentText());
}

// 알림톡 템플릿 번호(KAKAO_TEMPLATE_ID)가 속성에 있으면 카카오 알림톡으로, 없으면 문자로 보낸다
// 추가 속성: SOLAPI_PFID(카카오 채널 pfId)
function sendMessage_(sms, url) {
  var p = PropertiesService.getScriptProperties();
  var tpl = p.getProperty('KAKAO_TEMPLATE_ID');
  if (!tpl) { sendSms_(sms.to, String(sms.text || '').replace('{url}', url)); return; }
  var key = p.getProperty('SOLAPI_KEY'), secret = p.getProperty('SOLAPI_SECRET'), pf = p.getProperty('SOLAPI_PFID');
  if (!key || !secret || !pf) throw new Error('솔라피 스크립트 속성이 비어 있습니다');
  var date = new Date().toISOString();
  var salt = Utilities.getUuid().replace(/-/g, '');
  var sig = Utilities.computeHmacSha256Signature(date + salt, secret)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
  var res = UrlFetchApp.fetch('https://api.solapi.com/messages/v4/send', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'HMAC-SHA256 apiKey=' + key + ', date=' + date + ', salt=' + salt + ', signature=' + sig },
    payload: JSON.stringify({ message: {
      to: sms.to,
      from: p.getProperty('SOLAPI_FROM'),
      type: 'ATA',
      kakaoOptions: {
        pfId: pf,
        templateId: tpl,
        variables: { '#{고객명}': sms.owner || '고객', '#{차종}': sms.model || '차량' },
        buttons: [{ buttonType: 'WL', buttonName: '검수 리포트 보기', linkMo: url, linkPc: url }]
      }
    } }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) throw new Error(res.getContentText());
}
