/**
 * 채팅을 보내는 모든 자리는 '응답만 끊겨 이미 갔을 수 있는' 실패(limits.ts mayHaveArrived)를 가려야 한다(R3G-1).
 * 그냥 '못 보낸 분'으로 적으면 선생님이 다시 눌러 같은 채팅이 두 번 간다. 새 보내기 화면이 이것을 빼먹으면 이 시험이 실패한다.
 * 소스를 읽어, 보내기를 부르는 자리마다 그 오류를 받는 catch(또는 sendInTurn의 결과를 쓰는 함수)를 본다.
 */
import * as fs from 'fs';
import * as path from 'path';
import * as ts from 'typescript';

const SRC = path.join(__dirname, '../../../../src/webparts/reportSorter');
/** 보내는 함수(앞쪽은 graph.ts·enrollment.ts, 뒤쪽은 그것을 감싸 오류를 그대로 넘기는 함수) */
const SEND = ['sendOneOnOne', 'postChatMessage', 'postCardMessage', 'postToChannel', 'sendCancelNotice', 'askFix'];
/** 이름이 흔해 어느 물건의 것인지 함께 보는 보내기: DirectChat(dc)의 보내기, 당번 화면의 ctx.chat */
const SEND_OF: { [name: string]: RegExp } = { send: /^(dc|this\.dc|props\.dc)$/, replyQuote: /./, chat: /^ctx$/ };
/** 이 가운데 하나로 가려야 한다 */
const CARE = /mayHaveArrived|chatFailText|failName|failText|wpPostFail/;
/** 오류를 받지 않고 부른 쪽에 넘기는 자리: 부른 쪽을 따로 보는 까닭 */
const PASS: { [where: string]: string } = {
  'services/graph.ts#sendOneOnOne': 'SEND에 있음',
  'services/graph.ts#postCardMessage': 'SEND에 있음',
  'services/directChat.ts#replyQuote': 'SEND_OF에 있음',
  'services/directChat.ts#send': 'SEND_OF에 있음',
  'services/rooms.ts#sendCancelNotice': 'SEND에 있음',
  'services/volunteerStore.ts#askFix': 'SEND에 있음',
  'components/DutyView.tsx#chat': 'SEND_OF에 있음(ctx.chat)',
  'components/SendChatView.tsx#(sendEach)': 'sendEach의 run이 받아 maybe·retry로 돌려줌(chatSendR1 시험)',
  'components/DirectChatView.tsx#(sendOne)': 'sendOne의 run이 받아 maybe·retry로 돌려줌(chatSendR1 시험)',
  'components/ExamView.tsx#sendChat': 'runExamSend가 outcomeUnknown으로 가려 15분 동안 다시 보내지 않음(examSend 시험)',
  'services/examSend.ts#postNow': '위와 같음(채널 게시)'
};

const files = (dir: string): string[] =>
  ([] as string[]).concat(
    ...fs.readdirSync(path.join(SRC, dir)).map((f) => {
      const rel = `${dir}/${f}`;
      return /\.(test|testkit)\.tsx?$/.test(f) || !/\.tsx?$/.test(f) ? [] : [rel];
    })
  );

interface ISite {
  where: string;
  line: number;
  ok: boolean;
  pass: boolean;
}

/** 소스 하나에서 보내는 자리를 모두 찾아, 실패를 가리는지 본다 */
function sendSites(rel: string, code: string): ISite[] {
  const sf = ts.createSourceFile(rel, code, ts.ScriptTarget.Latest, true, /x$/.test(rel) ? ts.ScriptKind.TSX : ts.ScriptKind.TS);
  const out: ISite[] = [];
  const isFn = (n: ts.Node): boolean => ts.isFunctionLike(n);
  const nameOf = (n: ts.Node): string => {
    const named = n as { name?: ts.Node };
    if (named.name) return named.name.getText(sf);
    const p = n.parent;
    if (p && (ts.isVariableDeclaration(p) || ts.isPropertyAssignment(p))) return p.name.getText(sf);
    // 화면이 부르는 useCallback(…) 따위
    return p && ts.isCallExpression(p) ? `(${p.expression.getText(sf)})` : '';
  };
  const isSend = (c: ts.CallExpression): boolean => {
    const e = c.expression;
    // 첫 값이 graph(또는 Graph 안의 this)인 것만(이름이 같은 확인 창 askFix 따위는 아님)
    if (ts.isIdentifier(e)) return SEND.indexOf(e.text) >= 0 && !!c.arguments[0] && /graph$|^this$/.test(c.arguments[0].getText(sf));
    if (!ts.isPropertyAccessExpression(e)) return false;
    const n = e.name.text;
    return SEND.indexOf(n) >= 0 || (Object.prototype.hasOwnProperty.call(SEND_OF, n) && SEND_OF[n].test(e.expression.getText(sf)));
  };
  const check = (c: ts.CallExpression): void => {
    let fn = '';
    let ok: boolean | undefined;
    for (let n: ts.Node = c; n.parent; n = n.parent) {
      const p = n.parent;
      if (ok === undefined && ts.isTryStatement(p) && p.tryBlock === n && p.catchClause) ok = CARE.test(p.catchClause.getText(sf));
      if (isFn(p)) {
        // sendInTurn(목록, 보내기)은 실패를 결과(failed)로 돌려주니, 그 결과를 쓰는 바깥 함수를 본다
        const call = p.parent;
        if (ok === undefined && call && ts.isCallExpression(call) && call.expression.getText(sf) === 'sendInTurn') {
          let o: ts.Node = call;
          while (o.parent && !isFn(o)) o = o.parent;
          ok = CARE.test(o.getText(sf));
        }
        if (!fn) fn = nameOf(p);
      }
    }
    const where = `${rel}#${fn}`;
    out.push({ where, line: sf.getLineAndCharacterOfPosition(c.getStart(sf)).line + 1, ok: !!ok, pass: !ok && !!PASS[where] });
  };
  const walk = (n: ts.Node): void => {
    if (ts.isCallExpression(n) && isSend(n)) check(n);
    n.forEachChild(walk);
  };
  walk(sf);
  return out;
}

describe('채팅 보내기: 이미 갔을 수 있는 실패를 따로 다룬다(R3G-1)', () => {
  const all = ([] as ISite[]).concat(...files('components').concat(files('services')).map((f) => sendSites(f, fs.readFileSync(path.join(SRC, f), 'utf8'))));

  it('보내는 자리마다 mayHaveArrived·chatFailText·failName 가운데 하나로 가린다', () => {
    const bad = all.filter((x) => !x.ok && !x.pass).map((x) => `${x.where} (${x.line}줄): 이미 갔을 수 있는 실패를 가려 주세요(limits.ts의 mayHaveArrived·chatFailText·failName)`);
    expect(bad).toEqual([]);
    // 아는 화면이 모두 잡히는지(찾는 방법이 망가져 0곳을 보고 통과하지 않게)
    const seen = all.map((x) => x.where.split('#')[0]);
    [
      'AdminPwGrants', 'CircularView', 'ClassChangeView', 'DirectChatView', 'DutyView', 'EnrollmentView', 'Feedback', 'MyClassNotify', 'MyClassView', 'MyClassVolunteer', 'PollView', 'RoomsView',
      'SendChatView', 'SurveyView', 'TrainingEditor', 'TrainingManage', 'TrainingParts', 'WpPostSheet'
    ].forEach((v) => expect(seen).toContain(`components/${v}.tsx`));
    ['handover', 'processor', 'volunteerStore'].forEach((v) => expect(seen).toContain(`services/${v}.ts`));
  });

  it('부른 쪽에 넘긴다고 적어 둔 자리가 정말 있다(지운 함수가 목록에 남지 않게)', () => {
    const passed = all.filter((x) => x.pass).map((x) => x.where);
    expect(Object.keys(PASS).filter((k) => passed.indexOf(k) < 0)).toEqual([]);
  });

  it('채팅 주소로 바로 보내는 곳은 graph.ts·directChat.ts뿐이다(새 길은 위 목록에 넣어야 함)', () => {
    const direct = files('components').concat(files('services')).filter((f) => /['"]POST['"],\s*`\/(chats|teams)\/[^`]*\/messages/.test(fs.readFileSync(path.join(SRC, f), 'utf8')));
    expect(direct).toEqual(['services/directChat.ts', 'services/graph.ts']);
  });

  it('빼먹은 새 화면은 잡는다', () => {
    const site = (body: string): boolean => sendSites('components/New.tsx', `const send = async () => { for (const t of list) { ${body} } };`)[0].ok;
    expect(site('try { await graph.sendOneOnOne(me, t.id, html); } catch { failed.push(t.name); }')).toBe(false);
    expect(site('try { await graph.sendOneOnOne(me, t.id, html); } catch (e) { failed.push(`${t.name}(${friendlyError(e)})`); }')).toBe(false);
    expect(site('try { await graph.sendOneOnOne(me, t.id, html); } catch (e) { failed.push(failName(t.name, e)); }')).toBe(true);
    expect(sendSites('components/New.tsx', 'const f = async () => { const r = await sendInTurn(l, (x) => graph.sendOneOnOne(me, x.id, html)); show(r.failed.map((y) => y.item.name)); };')[0].ok).toBe(false);
    expect(sendSites('components/New.tsx', 'const f = async () => { await graph.sendOneOnOne(me, id, html); };')[0]).toMatchObject({ ok: false, pass: false });
  });
});
