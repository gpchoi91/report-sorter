/** 키 만들기 화면과 피클에게 줄 사용 안내 */
import { publicOps } from './ops';
import { keyClock, keyLastDay } from './keys';

export function guideText(base: string): string {
  // 키 없이 보이는 안내라 선생님용 키로 열리는 읽기 작업만 적는다(관리자용 키 작업은 그 키로 GET /v1/ops, 2026-12-17)
  const lines = publicOps().map((o) => {
    const ps = Object.keys(o.params || {})
      .map((k) => {
        const p = (o.params || {})[k];
        return `${k}${p.required ? '' : '?'}: ${p.type === 'array' ? (p.items === 'file' ? '{name, base64}[]' : `${p.items || 'string'}[]`) : p.type} (${p.desc})`;
      })
      .join(', ');
    return `- ${o.name}: ${o.summary}${ps ? `\n    받는 값: ${ps}` : ''}`;
  });
  return [
    '대진고 편의 기능 API 사용 안내',
    '',
    `주소: ${base}`,
    '인증: 모든 요청에 헤더 Authorization: Bearer <접속 키> (금고에 저장한 키). 키는 rsa_(관리자용) 또는 rst_(선생님용)로 시작합니다.',
    '키는 그 키를 만든 선생님 본인으로 움직이고, 읽기만 합니다. 채팅 보내기·예약·투표·회람 확인·올리기 같은 쓰기 작업은 지금 API로 열지 않습니다(앱 화면에서).',
    '학생 정보는 학년·반·번호(학번)만 넘깁니다. 학생 이름·MS 계정·센스쿨 계정, 선생님 채팅 내용은 API로 넘기지 않습니다.',
    '키는 만든 학년도가 끝날 때까지(2월 마지막 날) 쓸 수 있고, 새 학년도에 키 만들기 화면에서 다시 만들어야 합니다. 키를 채팅 창에 붙여 넣지 마세요.',
    '',
    '부르는 법:',
    `- GET ${base}/v1/ops : 이 키로 쓸 수 있는 작업 목록`,
    `- POST ${base}/v1/ops/<작업 이름> , 본문은 JSON 객체(받는 값). 읽기 작업은 GET ?이름=값 도 됩니다.`,
    '- 답: { "ok": true, "result": ... } 또는 { "ok": false, "error": "한국어 설명" }',
    '- 날짜는 YYYY-MM-DD(한국 시각). 요일 번호는 0=월 … 4=금.',
    '- 401에 "로그인이 만료"라고 나오면 키를 다시 만들어야 합니다(선생님께 알려 주세요). 403에 "선생님 명단에 없습니다"는 그 계정이 앱 선생님 명단에서 빠졌다는 뜻입니다.',
    '- 504 "처리 시간이 길어 먼저 답합니다"는 작업이 서버에서 계속되는 중이라는 뜻입니다. 1분쯤 뒤 **같은 요청을 그대로** 다시 보내면 두 번 하지 않고 결과를 받습니다(답을 받기 전에 연결이 끊긴 쓰기도 같음). 작업이 끝나고 2분이 지난 뒤 보내면 새 요청으로 다시 합니다. 읽기 작업의 504("처리 시간이 너무 깁니다")는 멈춘 것이니 잠시 뒤 다시 부르면 됩니다. 쓰기 작업에 Idempotency-Key 헤더(아무 글자, 100자까지)를 붙이면 같은 값으로 다시 보낼 때 24시간 동안 같은 결과를 받습니다.',
    '- 409는 이름이 겹친다는 뜻이고 error에 후보가 있습니다. 선생님께 누구인지 여쭤보고 이메일로 다시 부르세요.',
    '',
    '작업(선생님용 키, 관리자용 키 작업은 그 키로 GET /v1/ops):',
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
/** 새 키 상자. 지금 만든 키를 쓸 수 있는 마지막 날을 함께 보인다(38회차 R38U-3, keys.ts keyLastDay) */
const keyBox = (): string => `<div class="box hide" id="step3">
  <p><b>접속 키</b> (지금 한 번만 보입니다. 이 화면을 새로 고치면 사라집니다)</p>
  <p class="key" id="key"></p>
  <button id="copy">복사</button>
  <p class="muted">이 키는 만든 학년도 끝(${esc(keyLastDay(new Date(keyClock.now()).toISOString()) || '2월 마지막 날')})까지 쓸 수 있습니다. 3월 1일부터는 새 학년도 키를 다시 만듭니다(쓸 수 있는 날은 '내 키 보기·지우기'에도 보임).</p>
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
  <label>이름표(어디에 쓸 키인지와 성함, 예: 피클 홍길동) <input id="label" maxlength="40" placeholder="피클 홍길동"></label>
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
function pick(){return {label:$('label').value.trim()||'피클'}}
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
  <p class="muted">마지막 사용은 하루에 한 번만 적어, 오늘 쓴 키도 어제 날짜로 보일 수 있습니다.</p>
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
/**
 * 앱 2.3.6 때 만든 Claude 커넥터 키(isOldConnectorKey)를 부르는 이름 하나(10회차 R10U-8). 어느 Claude 연결의 키인지 알 수 없어
 * 다시 연결해도 지우지 않고(R10C-3) 내 키·/keys에 표시만 한다. 이름표만 보고 판단하므로 '…로 보임'으로 쓴다
 */
export const OLD_CONNECTOR_NAME = '앱 2.3.6 때 만든 Claude 커넥터 키';
/** 내 키 화면 줄 끝 */
export const OLD_CONNECTOR_MINE = `${OLD_CONNECTOR_NAME}로 보임(다시 연결해도 저절로 지워지지 않습니다. 지금 이 키로 Claude를 쓰고 있을 수 있으니, 쓰지 않는 것이 확실할 때만 지우세요)`;
/** /keys 종류 칸 */
export const OLD_CONNECTOR_KEYS = `${OLD_CONNECTOR_NAME}로 보임(다시 연결해도 저절로 지워지지 않음. 그 선생님이 지금 이 키로 Claude를 쓰고 있을 수 있으니, 쓰지 않는 것이 확실할 때만 지우기)`;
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
      p.textContent=(k.label||'(이름표 없음)')+' · '+(k.role==='admin'?'관리자용':'선생님용')+(k.connector?' · Claude 커넥터':'')+(day?' · 만든 날 '+day:'')+(k.lastDay?(k.expired?' · 끝남('+k.lastDay+'까지, 새 학년도에 다시 만들기)':' · '+k.lastDay+'까지 쓸 수 있음'):'')+' · 마지막 사용 '+(k.lastUsedAt?String(k.lastUsedAt).slice(0,10):'기록 없음')+(k.legacy?' · 메일 주소로 찾은 옛 키':'')+(k.oldConnector?' · ${OLD_CONNECTOR_MINE}':'')+' ';
      var b=document.createElement('button');b.className='alt';b.textContent='지우기';
      var name=keyName(k.label,day);b.setAttribute('aria-label',name+' 지우기');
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
${keyBox()}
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
  <p class="muted">지금은 읽기만 합니다(채팅 보내기·예약·투표 같은 쓰기는 앱 화면에서). 학생 정보는 학년·반·번호만 넘깁니다. 이 연결은 이번 학년도 끝(2월 마지막 날)까지 쓰고, 새 학년도에 다시 연결합니다. 연결하면 서버에 이 연결용 키가 하나 생깁니다. 완전히 끊으려면 Claude에서 커넥터를 지운 뒤 <a href="/setup" target="_blank" rel="noopener">키 만들기 화면</a>의 '내 키 보기·지우기'에서 'Claude 커넥터' 키도 지워 주세요. 같은 Claude에서 다시 연결하면 예전 연결 키는 저절로 지워집니다(${OLD_CONNECTOR_NAME}는 지워지지 않음).</p>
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

/**
 * 키 목록 화면(앱 관리자만). 학교 계정으로 로그인하면 키 목록을 보고 지울 수 있다.
 * 로그인 표(session)는 이 화면의 메모리에만 두고, 새로 고치면 다시 로그인한다.
 * 목록은 DOM에 글자로만 넣는다(innerHTML 안 씀).
 */
export function keysHtml(test: boolean, r: { session?: string; name?: string; email?: string; error?: string } = {}): string {
  const head = `<!doctype html>
<html lang="ko"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>편의 기능 API 키 목록</title>
${STYLE}
<style>
body{max-width:980px}table{border-collapse:collapse;width:100%;font-size:14px}
th,td{border-bottom:1px solid #eee;padding:8px 6px;text-align:left;vertical-align:top}th{background:#f7f7fb;font-weight:600}
.tag{display:inline-block;font-size:12px;padding:1px 8px;border-radius:10px;background:#eef;color:#3b3f9c}.tag.adm{background:#fde7e9;color:#a4262c}
.mine{font-size:12px;color:#5b5fc7}button.del{font-size:13px;padding:4px 10px;background:#fff;color:#a4262c;border-color:#a4262c}
.bar{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.bar input{font-size:15px;padding:6px 8px;flex:1;min-width:180px}
</style></head><body>
<h1>편의 기능 API 키 목록${test ? ' (테스트)' : ''}</h1>`;
  if (r.error) return `${head}<div class="box"><p class="warn">${esc(r.error)}</p><p><a href="/keys">처음으로</a></p></div></body></html>`;
  if (!r.session)
    return `${head}
<p class="muted">선생님들이 피클·Claude 커넥터용으로 만든 접속 키를 보고 지웁니다. 앱 관리자 계정만 들어올 수 있습니다.</p>
<div class="box"><button id="go">학교 계정으로 로그인</button></div>
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};var NET='서버에 연결하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 해 주세요.';
$('go').onclick=function(){
  $('err').textContent='';$('go').disabled=true;
  fetch('/keys/start',{method:'POST',headers:{'Content-Type':'application/json'},body:'{}'}).then(function(r){return r.json()}).then(function(r){
    if(!r.ok){$('err').textContent=r.error;$('go').disabled=false;return}
    location.href=r.authorizeUrl;
  }).catch(function(e){$('err').textContent=NET;$('go').disabled=false});
};
</script></body></html>`;
  return `${head}
<p class="muted">${esc(r.name || '')}(${esc(r.email || '')})로 로그인했습니다. 30분이 지나거나 이 화면을 새로 고치면 다시 로그인해야 합니다. 볼 때·지울 때마다 서버가 지금도 앱 관리자인지 다시 확인합니다.</p>
<div class="bar"><input id="q" placeholder="이름·이메일·이름표로 찾기" aria-label="키 찾기"><button id="reload" class="alt">새로 보기</button><button id="out" class="alt">로그아웃</button></div>
<p class="muted" id="count"></p>
<table><thead><tr><th>선생님</th><th>종류</th><th>이름표</th><th>만든 때</th><th>쓸 수 있는 날</th><th>마지막 사용</th><th></th></tr></thead><tbody id="rows"></tbody></table>
<p class="muted">키는 모두 목록에 나옵니다. 마지막 사용은 하루에 한 번만 적어, 오늘 쓴 키도 어제 날짜로 보일 수 있습니다. 이 기록이 생기기 전에 만든 키는 그 뒤로 한 번이라도 써야 '마지막 사용'이 채워집니다(그전에는 '기록 없음'). 선생님 본인은 키 만들기 화면의 '내 키 보기·지우기'에서 자기 키만 볼 수 있습니다.</p>
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};var NET='서버에 연결하지 못했습니다. 인터넷 연결을 확인한 뒤 다시 해 주세요.';
${KEY_NAME_JS}
history.replaceState(null,'',location.pathname);
var S=${JSON.stringify(r.session).replace(/</g, '\\u003c')},ME=${JSON.stringify((r.email || '').toLowerCase()).replace(/</g, '\\u003c')},ALL=[];
function post(u,b){b.session=S;return fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)}).then(function(r){return r.json().then(function(j){j.status=r.status;return j})})}
function fail(r){var e=$('err');e.textContent=r.error||'';if(r.status===401){e.appendChild(document.createTextNode(' '));var a=el('a','다시 로그인');a.href='/keys';e.appendChild(a)}}
function when(t){if(!t)return '';try{return new Date(t).toLocaleString('ko-KR',{timeZone:'Asia/Seoul',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit'})}catch(e){return t}}
function el(tag,text,cls){var e=document.createElement(tag);if(text)e.textContent=text;if(cls)e.className=cls;return e}
function draw(){
  var q=$('q').value.trim().toLowerCase(),body=$('rows');body.textContent='';
  var list=ALL.filter(function(k){return !q||[k.name,k.email,k.label||''].join(' ').toLowerCase().indexOf(q)>=0});
  $('count').textContent='키 '+ALL.length+'개'+(q?' 중 '+list.length+'개':'');
  list.forEach(function(k){
    var tr=document.createElement('tr');
    var who=el('td');who.appendChild(el('div',k.name));who.appendChild(el('div',k.email,'muted'));
    if((k.email||'').toLowerCase()===ME)who.appendChild(el('span','내 키','mine'));
    tr.appendChild(who);
    var kind=el('td');kind.appendChild(el('span',k.role==='admin'?'관리자용':'선생님용',k.role==='admin'?'tag adm':'tag'));if(k.via==='connector')kind.appendChild(el('div','Claude 커넥터','muted'));if(k.oldConnector)kind.appendChild(el('div','${OLD_CONNECTOR_KEYS}','muted'));tr.appendChild(kind);
    tr.appendChild(el('td',k.label||''));tr.appendChild(el('td',when(k.createdAt)));tr.appendChild(el('td',k.lastDay?(k.expired?'끝남('+k.lastDay+')':k.lastDay+'까지'):''));tr.appendChild(el('td',k.lastUsedAt?when(k.lastUsedAt):'기록 없음'));
    var act=el('td'),b=el('button','지우기','del');
    b.setAttribute('aria-label',k.name+' 선생님의 '+keyName(k.label,String(k.createdAt||'').slice(0,10))+' 지우기');
    b.onclick=function(){
      var msg=k.name+' 선생님의 '+(k.role==='admin'?'관리자용':'선생님용')+' '+keyName(k.label,String(k.createdAt||'').slice(0,10))+'를 지울까요?\\n\\n지우면 되돌릴 수 없고, 이 키를 쓰던 피클·Claude 커넥터는 바로 멈춥니다. '+(k.via==='connector'||k.oldConnector?'다시 쓰려면 그 선생님이 Claude에서 커넥터를 다시 연결해야 합니다.':'다시 쓰려면 그 선생님이 키를 새로 만들어야 합니다.')+(k.oldConnector?'\\n\\n${OLD_CONNECTOR_NAME}로 보입니다. 그 선생님이 지금 이 키로 Claude를 쓰고 있을 수 있으니, 쓰지 않는 것이 확실할 때만 지우세요.':'');
      if(!confirm(msg))return;
      b.disabled=true;$('err').textContent='';
      post('/keys/revoke',{id:k.id}).then(function(r){
        if(!r.ok){fail(r);b.disabled=false;return}
        ALL=ALL.filter(function(x){return x.id!==k.id});draw();
      }).catch(function(e){$('err').textContent=NET;b.disabled=false});
    };
    act.appendChild(b);tr.appendChild(act);body.appendChild(tr);
  });
}
function load(){
  $('err').textContent='';$('reload').disabled=true;$('count').textContent='불러오는 중…';
  post('/keys/list',{}).then(function(r){
    $('reload').disabled=false;
    if(!r.ok){fail(r);$('count').textContent='';return}
    ALL=r.result;draw();
  }).catch(function(e){$('reload').disabled=false;$('count').textContent='';$('err').textContent=NET});
}
$('q').oninput=draw;$('reload').onclick=load;
$('out').onclick=function(){post('/keys/logout',{}).catch(function(){}).then(function(){location.href='/keys'})};
load();
</script></body></html>`;
}
