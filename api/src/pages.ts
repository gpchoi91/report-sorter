/** 키 만들기 화면과 피클에게 줄 사용 안내 */
import { OPS } from './ops';

export function guideText(base: string): string {
  const lines = OPS.map((o) => {
    const ps = Object.keys(o.params || {})
      .map((k) => {
        const p = (o.params || {})[k];
        return `${k}${p.required ? '' : '?'}: ${p.type === 'array' ? (p.items === 'file' ? '{name, base64}[]' : `${p.items || 'string'}[]`) : p.type} (${p.desc})`;
      })
      .join(', ');
    const who = o.level === 'teacher' ? '' : ' [관리자용 키]';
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
    '- 401에 "로그인이 만료"라고 나오면 키를 다시 만들어야 합니다(선생님께 알려 주세요).',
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
.warn{color:#a4262c}.muted{color:#666;font-size:14px}.hide{display:none}a.small{font-size:14px;color:#5b5fc7}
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
    }).catch(function(e){$('err').textContent='연결하지 못했습니다: '+e})};
  $('pickT').onclick=function(){go('teacher')};$('pickA').onclick=function(){go('admin')};
}`;
const KEY_BOX = `<div class="box hide" id="step3">
  <p><b>접속 키</b> (지금 한 번만 보입니다. 이 화면을 새로 고치면 사라집니다)</p>
  <p class="key" id="key"></p>
  <button id="copy">복사</button>
  <p class="warn">이 키는 피클 금고에만 넣어 두세요. 채팅·메일·문서에 붙여 넣지 마세요. 잃어버리거나 새어 나간 것 같으면 새로 만들고 옛 키를 지우면 됩니다.</p>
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
  <p><a href="#" class="small" id="dev">다른 기기에서 코드로 로그인하기</a></p>
</div>
<div class="box hide" id="step2">
  <p>1. <a id="link" target="_blank" rel="noopener noreferrer">Microsoft 로그인 페이지</a>를 열고</p>
  <p>2. 이 코드를 넣은 뒤 학교 계정으로 로그인하세요.</p>
  <p class="code" id="ucode"></p>
  <p class="muted" id="wait">로그인을 기다리는 중…</p>
</div>
<div class="box hide" id="step3">
  <p><b>접속 키</b> (지금 한 번만 보입니다)</p>
  <p class="key" id="key"></p>
  <button id="copy">복사</button>
  <p class="warn">이 키는 피클 금고에만 넣어 두세요. 채팅·메일·문서에 붙여 넣지 마세요. 잃어버리거나 새어 나간 것 같으면 새로 만들고 옛 키를 지우면 됩니다.</p>
</div>
${CHOOSE_BOX}
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};
function post(u,b){return fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)}).then(function(r){return r.json()})}
function pick(){return {label:$('label').value.trim()||'피클'}}
${CHOOSE_JS}
$('go').onclick=function(){
  $('err').textContent='';$('go').disabled=true;
  post('/setup/start',pick()).then(function(r){
    if(!r.ok){$('err').textContent=r.error;$('go').disabled=false;return}
    location.href=r.authorizeUrl;
  }).catch(function(e){$('err').textContent='연결하지 못했습니다: '+e;$('go').disabled=false});
};
$('dev').onclick=function(ev){
  ev.preventDefault();$('err').textContent='';$('go').disabled=true;
  var b=pick();b.mode='device';
  post('/setup/start',b).then(function(r){
    if(!r.ok){$('err').textContent=r.error;$('go').disabled=false;return}
    $('step1').classList.add('hide');$('step2').classList.remove('hide');
    $('link').href=r.verificationUri;$('ucode').textContent=r.userCode;
    var iv=Math.max(5,r.interval||5)*1000;
    var tick=function(){post('/setup/poll',{flowId:r.flowId}).then(function(p){
      if(!p.ok){$('err').textContent=p.error;$('wait').textContent='';return}
      if(p.pending){setTimeout(tick,iv);return}
      $('step2').classList.add('hide');
      if(p.choose){showChoose(p.choose);return}
      $('step3').classList.remove('hide');$('key').textContent=p.key;
    }).catch(function(){setTimeout(tick,iv)})};
    setTimeout(tick,iv);
  }).catch(function(e){$('err').textContent='연결하지 못했습니다: '+e;$('go').disabled=false});
};
$('copy').onclick=function(){navigator.clipboard.writeText($('key').textContent).then(function(){$('copy').textContent='복사됨'})};
</script>
</body></html>`;
}

/** 브라우저 로그인에서 돌아온 뒤: 키를 한 번만 보여 주거나 무엇이 막혔는지 */
export function setupDoneHtml(test: boolean, r: { key?: string; choose?: string; error?: string }): string {
  const body = r.error
    ? `<div class="box"><p class="warn">${esc(r.error)}</p><p><a href="/setup">처음으로</a></p></div>`
    : `${CHOOSE_BOX}
${KEY_BOX}
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};
function post(u,b){return fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)}).then(function(r){return r.json()})}
history.replaceState(null,'',location.pathname);
${CHOOSE_JS}
var K=${JSON.stringify(r.key || '').replace(/</g, '\\u003c')},C=${JSON.stringify(r.choose || '').replace(/</g, '\\u003c')};
if(K){$('step3').classList.remove('hide');$('key').textContent=K}else if(C){showChoose(C)}
$('copy').onclick=function(){navigator.clipboard.writeText($('key').textContent).then(function(){$('copy').textContent='복사됨'})};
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
export function connectHtml(test: boolean, r: { pendingId?: string; name?: string; email?: string; admin?: boolean; client?: string; error?: string }): string {
  const body = r.error
    ? `<div class="box"><p class="warn">${esc(r.error)}</p><p class="muted">Claude 설정에서 커넥터 연결을 처음부터 다시 해 주세요.</p></div>`
    : `<div class="box">
  <p><b>${esc(r.client || 'Claude')}</b>이(가) 편의 기능 앱을 <b>${esc(r.name || '')}</b>(${esc(r.email || '')}) 선생님으로 쓰게 됩니다.</p>
  <p class="muted">채팅 보내기·예약·투표처럼 바꾸거나 보내는 일은 선생님 이름으로 남습니다. 연결을 끊으려면 Claude 설정에서 커넥터를 지우세요.</p>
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
var $=function(i){return document.getElementById(i)};
history.replaceState(null,'',location.pathname);
var P=${JSON.stringify(r.pendingId || '').replace(/</g, '\\u003c')};
function go(kind){
  ['pickT','pickA'].forEach(function(i){if($(i))$(i).disabled=true});
  fetch('/oauth/approve',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({pendingId:P,kind:kind})})
    .then(function(r){return r.json()}).then(function(r){if(!r.ok){$('err').textContent=r.error;return}location.href=r.redirect})
    .catch(function(e){$('err').textContent='연결하지 못했습니다: '+e});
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
var $=function(i){return document.getElementById(i)};
$('go').onclick=function(){
  $('err').textContent='';$('go').disabled=true;
  fetch('/keys/start',{method:'POST',headers:{'Content-Type':'application/json'},body:'{}'}).then(function(r){return r.json()}).then(function(r){
    if(!r.ok){$('err').textContent=r.error;$('go').disabled=false;return}
    location.href=r.authorizeUrl;
  }).catch(function(e){$('err').textContent='연결하지 못했습니다: '+e;$('go').disabled=false});
};
</script></body></html>`;
  return `${head}
<p class="muted">${esc(r.name || '')}(${esc(r.email || '')})로 로그인했습니다. 30분이 지나거나 이 화면을 새로 고치면 다시 로그인해야 합니다. 볼 때·지울 때마다 서버가 지금도 앱 관리자인지 다시 확인합니다.</p>
<div class="bar"><input id="q" placeholder="이름·이메일·이름표로 찾기"><button id="reload" class="alt">새로 보기</button><button id="out" class="alt">로그아웃</button></div>
<p class="muted" id="count"></p>
<table><thead><tr><th>선생님</th><th>종류</th><th>이름표</th><th>만든 때</th><th>마지막 사용</th><th></th></tr></thead><tbody id="rows"></tbody></table>
<p class="muted">마지막 사용은 한 시간 단위로 적습니다. 이 기능이 생기기 전에 만든 키는 그 뒤로 한 번이라도 써야 나옵니다.</p>
<p class="warn" id="err"></p>
<script>
var $=function(i){return document.getElementById(i)};
history.replaceState(null,'',location.pathname);
var S=${JSON.stringify(r.session).replace(/</g, '\\u003c')},ME=${JSON.stringify((r.email || '').toLowerCase()).replace(/</g, '\\u003c')},ALL=[];
function post(u,b){b.session=S;return fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)}).then(function(r){return r.json()})}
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
    var kind=el('td');kind.appendChild(el('span',k.role==='admin'?'관리자용':'선생님용',k.role==='admin'?'tag adm':'tag'));tr.appendChild(kind);
    tr.appendChild(el('td',k.label||''));tr.appendChild(el('td',when(k.createdAt)));tr.appendChild(el('td',k.usedAt?when(k.usedAt):'기록 없음'));
    var act=el('td'),b=el('button','지우기','del');
    b.onclick=function(){
      var msg=k.name+' 선생님의 '+(k.role==='admin'?'관리자용':'선생님용')+' 키'+(k.label?" '"+k.label+"'":'')+'를 지울까요?\\n\\n지우면 되돌릴 수 없고, 이 키를 쓰던 피클·Claude 커넥터는 바로 멈춥니다. 다시 쓰려면 그 선생님이 키를 새로 만들어야 합니다.';
      if(!confirm(msg))return;
      b.disabled=true;$('err').textContent='';
      post('/keys/revoke',{id:k.id}).then(function(r){
        if(!r.ok){$('err').textContent=r.error;b.disabled=false;return}
        ALL=ALL.filter(function(x){return x.id!==k.id});draw();
      }).catch(function(e){$('err').textContent='연결하지 못했습니다: '+e;b.disabled=false});
    };
    act.appendChild(b);tr.appendChild(act);body.appendChild(tr);
  });
}
function load(){
  $('err').textContent='';$('reload').disabled=true;$('count').textContent='불러오는 중…';
  post('/keys/list',{}).then(function(r){
    $('reload').disabled=false;
    if(!r.ok){$('err').textContent=r.error;$('count').textContent='';return}
    ALL=r.result;draw();
  }).catch(function(e){$('reload').disabled=false;$('err').textContent='연결하지 못했습니다: '+e});
}
$('q').oninput=draw;$('reload').onclick=load;
$('out').onclick=function(){post('/keys/logout',{}).catch(function(){}).then(function(){location.href='/keys'})};
load();
</script></body></html>`;
}
