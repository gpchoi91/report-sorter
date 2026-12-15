/** 키 만들기 화면과 피클에게 줄 사용 안내 */
import { OPS, TEACHER_KEY_OPS } from './ops';

export function guideText(base: string): string {
  const lines = OPS.map((o) => {
    const ps = Object.keys(o.params || {})
      .map((k) => {
        const p = (o.params || {})[k];
        return `${k}${p.required ? '' : '?'}: ${p.type === 'array' ? (p.items === 'file' ? '{name, base64}[]' : `${p.items || 'string'}[]`) : p.type} (${p.desc})`;
      })
      .join(', ');
    // 실제 권한과 같게: 선생님용 키 허용 목록에 없는 작업은 관리자용 키 전용
    const who = o.level === 'teacher' && TEACHER_KEY_OPS.indexOf(o.name) >= 0 ? '' : ' [관리자용 키]';
    return `- ${o.name}${who}${o.write ? ' (바꾸기·보내기)' : ''}: ${o.summary}${ps ? `\n    받는 값: ${ps}` : ''}`;
  });
  return [
    '대진고 편의 기능 API 사용 안내',
    '',
    `주소: ${base}`,
    '인증: 모든 요청에 헤더 Authorization: Bearer <접속 키> (금고에 저장한 키). 키는 rsa_(관리자용) 또는 rst_(선생님용)로 시작합니다.',
    '키는 그 키를 만든 선생님 본인으로 움직입니다. 채팅·예약·투표·회람 확인은 그 선생님 이름으로 남습니다.',
    '',
    '부르는 법:',
    `- GET ${base}/v1/ops : 이 키로 쓸 수 있는 작업 목록`,
    `- POST ${base}/v1/ops/<작업 이름> , 본문은 JSON 객체(받는 값). 읽기 작업은 GET ?이름=값 도 됩니다.`,
    '- 답: { "ok": true, "result": ... } 또는 { "ok": false, "error": "한국어 설명" }',
    '- 날짜는 YYYY-MM-DD(한국 시각). 요일 번호는 0=월 … 4=금.',
    '- 401에 "로그인이 만료"라고 나오면 키를 다시 만들어야 합니다(선생님께 알려 주세요). 403에 "선생님 명단에 없습니다"는 그 계정이 앱 선생님 명단에서 빠졌다는 뜻입니다.',
    '- 504 "처리 시간이 길어 먼저 답합니다"는 작업이 서버에서 계속되는 중이라는 뜻입니다. 1분쯤 뒤 **같은 요청을 그대로** 다시 보내면 두 번 하지 않고 결과를 받습니다(답을 받기 전에 연결이 끊긴 쓰기도 같음). 작업이 끝나고 2분이 지난 뒤 보내면 새 요청으로 다시 합니다. 읽기 작업의 504("처리 시간이 너무 깁니다")는 멈춘 것이니 잠시 뒤 다시 부르면 됩니다. 쓰기 작업에 Idempotency-Key 헤더(아무 글자, 100자까지)를 붙이면 같은 값으로 다시 보낼 때 24시간 동안 같은 결과를 받습니다.',
    '- 409는 이름이 겹친다는 뜻이고 error에 후보가 있습니다. 선생님께 누구인지 여쭤보고 이메일로 다시 부르세요.',
    '- send-chat, room-book처럼 보내거나 바꾸는 작업은 선생님이 원하신 내용인지 확인한 뒤 부르세요.',
    '',
    '작업:',
    ...lines,
    '',
    `자세한 형식: ${base}/openapi.json`
  ].join('\n');
}

const STYLE = `<style>
body{font-family:system-ui,-apple-system,"Malgun Gothic",sans-serif;max-width:560px;margin:32px auto;padding:0 16px;color:#222;line-height:1.6}
h1{font-size:22px}.box{border:1px solid #ddd;border-radius:10px;padding:16px;margin:16px 0}
label{display:block;margin:8px 0}button{font-size:16px;padding:8px 16px;border-radius:8px;border:1px solid #5b5fc7;background:#5b5fc7;color:#fff;cursor:pointer}
button.alt{background:#fff;color:#5b5fc7}.code{font-size:28px;font-weight:700;letter-spacing:3px}
.key{font-family:ui-monospace,Consolas,monospace;word-break:break-all;background:#f4f4f8;padding:10px;border-radius:6px}
.warn{color:#a4262c}.ok{color:#107c10}.muted{color:#666;font-size:14px}.hide{display:none}a.small{font-size:14px;color:#5b5fc7}
</style>`;

/** 관리자만 보는 키 종류 고르기(서버가 관리자일 때만 pendingId를 준다) */
const CHOOSE_BOX = `<div class="box hide" id="choose">
  <p>앱 관리자 계정이라 키 종류를 고를 수 있습니다.</p>
  <p><button id="pickT">선생님용 키</button> 선생님이 앱에서 쓰는 기능(관리 기능 빼고)</p>
  <p><button id="pickA" class="alt">관리자용 키</button> 관리 기능까지. 꼭 필요할 때만</p>
</div>`;
const CHOOSE_JS = `function showChoose(id){
  $('choose').classList.remove('hide');
  var go=function(kind){$('pickT').disabled=true;$('pickA').disabled=true;
    post('/setup/choose',{pendingId:id,kind:kind}).then(function(r){
      if(!r.ok){$('err').textContent=r.error;return}
      $('choose').classList.add('hide');$('step3').classList.remove('hide');$('key').textContent=r.key;
    }).catch(function(e){$('err').textContent=NET})};
  $('pickT').onclick=function(){go('teacher')};$('pickA').onclick=function(){go('admin')};
}`;
const KEY_BOX = `<div class="box hide" id="step3">
  <p><b>접속 키</b> (지금 한 번만 보입니다. 이 화면을 새로 고치면 사라집니다)</p>
  <p class="key" id="key"></p>
  <button id="copy">복사</button>
  <p class="warn">이 키는 피클 금고에만 넣어 두세요. 채팅·메일·문서에 붙여 넣지 마세요. 잃어버리거나 새어 나간 것 같으면 새로 만들고, 키 만들기 화면의 '내 키 보기·지우기'에서 옛 키를 지우면 됩니다.</p>
</div>`;

function esc(t: string): string {
  return t.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c] as string);
}

export function setupHtml(test: boolean): string {
  return `<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>편의 기능 API 키 만들기</title>
${STYLE}</head><body>
<h1>편의 기능 API 키 만들기${test ? ' (테스트)' : ''}</h1>
<p class="muted">피클 같은 AI 비서가 편의 기능 앱을 선생님 이름으로 쓰게 하는 접속 키를 만듭니다. 학교 Microsoft 계정으로 로그인한 그 선생님으로 움직입니다.</p>
<div class="box" id="step1">
  <p class="muted">로그인하면 선생님용 키가 나옵니다. 앱 관리자 계정이면 로그인한 뒤 관리자용 키도 고를 수 있습니다.</p>
  <label>이름표(어디에 쓸 키인지, 예: 피클) <input id="label" maxlength="40" value="피클"></label>
  <button id="go">학교 계정으로 로그인</button>
  <p class="small muted">다른 사람이 보내 준 코드를 'microsoft.com/devicelogin' 같은 곳에 넣어 달라고 하면 넣지 마세요(이 화면은 그런 코드를 쓰지 않습니다). 로그인할 때 휴대폰 인증 앱이나 문자로 하는 확인은 평소대로 하면 됩니다.</p>
</div>
<div class="box">
  <p class="muted">내가 만든 키(피클·Claude 커넥터 포함)를 보고, 잃어버렸거나 안 쓰는 키를 지웁니다(학교 계정으로 한 번 더 로그인합니다).</p>
  <button id="mine" class="alt">내 키 보기·지우기</button>
</div>
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};var NET='서버에 연결하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 해 주세요.';
function post(u,b){return fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)}).then(function(r){return r.json()})}
function pick(){return {label:$('label').value}}
function start(body,btn){
  $('err').textContent='';btn.disabled=true;
  post('/setup/start',body).then(function(r){
    if(!r.ok){$('err').textContent=r.error;btn.disabled=false;return}
    location.href=r.authorizeUrl;
  }).catch(function(e){$('err').textContent=NET;btn.disabled=false});
}
$('go').onclick=function(){start(pick(),$('go'))};
$('mine').onclick=function(){start({purpose:'manage'},$('mine'))};
</script>
</body></html>`;
}

/** 브라우저 로그인에서 돌아온 뒤: 키를 한 번만 보여 주거나 무엇이 막혔는지 */
/** 내 키 목록(로그인한 본인 키만, 10분 동안) */
const MINE_BOX = `<div class="box hide" id="minebox">
  <p><b>내 키</b> <span class="muted" id="who"></span></p>
  <div id="rows"></div>
  <p class="muted">지운 키는 그 즉시 더는 쓸 수 없습니다. 피클·Claude에서 쓰던 키를 지우면 그쪽에서 다시 연결해야 합니다.</p>
  <p class="ok" id="done"></p>
</div>`;
/**
 * 지울 키를 부르는 말(R3U-23): 이름표가 있으면 "'이름표' 키", 없으면 "이름표 없는 키", 만든 날이 있을 때만 "(만든 날 …)".
 * 화면 스크립트에도 같은 함수를 넣는다(KEY_NAME_JS)
 */
export function keyName(label: string | undefined, day: string | undefined): string {
  return (label ? "'" + label + "' 키" : '이름표 없는 키') + (day ? '(만든 날 ' + day + ')' : '');
}
const KEY_NAME_JS = `function keyName(label,day){return (label?"'"+label+"' 키":'이름표 없는 키')+(day?'(만든 날 '+day+')':'')}`;
const MINE_JS = `${KEY_NAME_JS}
function showMine(sid){
  $('minebox').classList.remove('hide');
  var load=function(){post('/setup/mykeys',{session:sid}).then(function(r){
    if(!r.ok){$('err').textContent=r.error;return}
    $('who').textContent='('+r.email+')';var box=$('rows');box.textContent='';
    if(!r.keys.length){var p=document.createElement('p');p.textContent='만든 키가 없습니다.';box.appendChild(p);return}
    r.keys.forEach(function(k){
      var p=document.createElement('p');
      var day=String(k.createdAt||'').slice(0,10);
      p.textContent=(k.label||'(이름표 없음)')+' · '+(k.role==='admin'?'관리자용':'선생님용')+(k.connector?' · Claude 커넥터':'')+(day?' · 만든 날 '+day:'')+' · 마지막 사용 '+(k.lastUsedAt?String(k.lastUsedAt).slice(0,10):'기록 없음')+(k.legacy?' · 예전 키(메일 주소로 찾음)':'')+' ';
      var b=document.createElement('button');b.className='alt';b.textContent='지우기';
      var name=keyName(k.label,day);
      b.onclick=function(){if(!confirm(name+'를 지울까요? 이 키로 연결한 피클·Claude는 다시 연결해야 합니다.'))return;b.disabled=true;$('done').textContent='';$('err').textContent='';
        post('/setup/mykeys/revoke',{session:sid,id:k.id}).then(function(x){if(!x.ok){$('err').textContent=x.error;b.disabled=false;return}$('done').textContent=name+'를 지웠습니다.';load()})
          .catch(function(e){$('err').textContent=NET;b.disabled=false})};
      p.appendChild(b);box.appendChild(p);
    });
  }).catch(function(e){$('err').textContent=NET})};
  load();
}`;

export function setupDoneHtml(test: boolean, r: { key?: string; choose?: string; manage?: string; error?: string }): string {
  const body = r.error
    ? `<div class="box"><p class="warn">${esc(r.error)}</p><p><a href="/setup">처음으로</a></p></div>`
    : `${CHOOSE_BOX}
${KEY_BOX}
${MINE_BOX}
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};var NET='서버에 연결하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 해 주세요.';
function post(u,b){return fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)}).then(function(r){return r.json()})}
history.replaceState(null,'',location.pathname);
${CHOOSE_JS}
${MINE_JS}
var K=${JSON.stringify(r.key || '').replace(/</g, '\\u003c')},C=${JSON.stringify(r.choose || '').replace(/</g, '\\u003c')},M=${JSON.stringify(r.manage || '').replace(/</g, '\\u003c')};
if(K){$('step3').classList.remove('hide');$('key').textContent=K}else if(C){showChoose(C)}else if(M){showMine(M)}
function selectKey(){var s=window.getSelection(),g=document.createRange();g.selectNodeContents($('key'));s.removeAllRanges();s.addRange(g)}
$('copy').onclick=function(){
  var no=function(){selectKey();$('copy').textContent='직접 선택해 복사해 주세요'};
  try{navigator.clipboard.writeText($('key').textContent).then(function(){$('copy').textContent='복사됨'},no)}catch(e){no()}
};
</script>`;
  return `<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>편의 기능 API 키</title>
${STYLE}</head><body>
<h1>편의 기능 API 키${test ? ' (테스트)' : ''}</h1>
${body}
</body></html>`;
}

/** Claude 커넥터 연결: 학교 계정으로 로그인한 뒤 연결을 허락하는 화면(관리자는 권한 종류를 고름) */
export function connectHtml(
  test: boolean,
  r: { pendingId?: string; name?: string; email?: string; admin?: boolean; client?: string; error?: string; back?: string }
): string {
  const body = r.error
    ? `<div class="box"><p class="warn">${esc(r.error)}</p>${
        r.back
          ? `<p><a href="${esc(r.back)}">Claude로 돌아가기</a></p><p class="muted">돌아가면 Claude에 연결이 안 됐다고 나옵니다. 까닭을 고친 뒤 Claude에서 다시 연결해 주세요.</p>`
          : '<p class="muted">Claude 설정에서 커넥터 연결을 처음부터 다시 해 주세요.</p>'
      }</div>`
    : `<div class="box">
  <p><b>${esc(r.client || 'Claude')}</b>이(가) 편의 기능 앱을 <b>${esc(r.name || '')}</b>(${esc(r.email || '')}) 선생님으로 쓰게 됩니다.</p>
  <p class="muted">채팅 보내기·예약·투표처럼 바꾸거나 보내는 일은 선생님 이름으로 남습니다. 연결하면 서버에 이 연결용 키가 하나 생깁니다. 완전히 끊으려면 Claude에서 커넥터를 지운 뒤 <a href="/setup" target="_blank" rel="noopener">키 만들기 화면</a>의 '내 키 보기·지우기'에서 'Claude 커넥터' 키도 지워 주세요. 같은 Claude에서 다시 연결하면 예전 연결 키는 저절로 지워집니다.</p>
  ${
    r.admin
      ? `<p><button id="pickT">선생님용으로 연결</button> 선생님이 앱에서 쓰는 기능(관리 기능 빼고)</p>
  <p><button id="pickA" class="alt">관리자용으로 연결</button> 관리 기능까지. 꼭 필요할 때만</p>`
      : `<p><button id="pickT">연결하기</button></p>`
  }
  <p><a href="#" class="small" id="deny">연결하지 않기</a></p>
</div>
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};var NET='서버에 연결하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 해 주세요.';
history.replaceState(null,'',location.pathname);
var P=${JSON.stringify(r.pendingId || '').replace(/</g, '\\u003c')};
function go(kind){
  ['pickT','pickA'].forEach(function(i){if($(i))$(i).disabled=true});
  fetch('/oauth/approve',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({pendingId:P,kind:kind})})
    .then(function(r){return r.json()}).then(function(r){if(!r.ok){$('err').textContent=r.error;return}location.href=r.redirect})
    .catch(function(e){$('err').textContent=NET});
}
$('pickT').onclick=function(){go('teacher')};
if($('pickA'))$('pickA').onclick=function(){go('admin')};
$('deny').onclick=function(ev){ev.preventDefault();go('deny')};
</script>`;
  return `<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>편의 기능 연결</title>
${STYLE}</head><body>
<h1>편의 기능 연결${test ? ' (테스트)' : ''}</h1>
${body}
</body></html>`;
}
