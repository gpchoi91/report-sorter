/**
 * API로 여는 기능(작업) 목록. 앱 화면의 서비스 코드를 그대로 부른다.
 *
 * 권한(서버가 매번 직접 확인):
 *  - teacher   : 선생님용·관리자용 키 모두. 그 선생님에게 앱 처음 화면에서 열리는 기능만(featureOpen)
 *  - adminKey  : 관리자용 키만(비밀번호처럼 민감한 일). 앱 판정도 함께 본다
 *  - admin     : 관리자용 키 + 그 계정이 지금 앱 관리자일 때만
 */
import { ICtx, featureOpen, forgetAppData } from './context';
import { DEFAULT_CONFIG } from '../../src/webparts/reportSorter/services/config';
import { isoDate } from '../../src/webparts/reportSorter/services/dates';
import { loadMeals, loadSchoolEvents } from '../../src/webparts/reportSorter/services/neis';
import { ITeacher, loadTeacherList, messageHtml, searchTeachers, teacherSource } from '../../src/webparts/reportSorter/services/teachers';
import { loadSchedule } from '../../src/webparts/reportSorter/services/scheduleSource';
import { IScheduleGrid, dayNames, freeTeachers } from '../../src/webparts/reportSorter/services/schedule';
import { DutyStore, dutiesOf } from '../../src/webparts/reportSorter/services/duty';
import { CircularStore, hasConfirmed, isRecipient } from '../../src/webparts/reportSorter/services/circular';
import { PollStore, canSeeResults, cleanChoices, isOpen, isOwner, isVoter, myVote, tally } from '../../src/webparts/reportSorter/services/poll';
import { TrainingStore, isTarget, statusOf } from '../../src/webparts/reportSorter/services/training';
import { RoomStore, mondayOf, visibleRooms } from '../../src/webparts/reportSorter/services/rooms';
import { DirectChat } from '../../src/webparts/reportSorter/services/directChat';
import { readAuditMonth } from '../../src/webparts/reportSorter/services/audit';

export type OpLevel = 'teacher' | 'adminKey' | 'admin';

export interface IParam {
  type: 'string' | 'integer' | 'boolean' | 'array';
  desc: string;
  required?: boolean;
  items?: 'string' | 'integer';
}

export interface IOp {
  name: string;
  summary: string;
  /** 앱 기능 키(처음 화면 타일). 이 기능이 그 선생님에게 열려 있어야 한다 */
  feature?: string;
  level: OpLevel;
  /** 무언가를 바꾸거나 보내는 작업 */
  write?: boolean;
  params?: { [name: string]: IParam };
  run(ctx: ICtx, args: Args): Promise<unknown>;
}

export class ApiError extends Error {
  constructor(public status: number, message: string) {
    super(message);
  }
}

type Args = Record<string, unknown>;

const str = (a: Args, k: string, required = false): string => {
  const v = a[k];
  if (v === undefined || v === null || v === '') {
    if (required) throw new ApiError(400, `'${k}' 값이 필요합니다.`);
    return '';
  }
  return String(v).trim();
};
const int = (a: Args, k: string, def?: number): number => {
  const v = a[k];
  if (v === undefined || v === null || v === '') {
    if (def === undefined) throw new ApiError(400, `'${k}' 값이 필요합니다.`);
    return def;
  }
  const n = Number(v);
  if (!Number.isInteger(n)) throw new ApiError(400, `'${k}'은(는) 정수여야 합니다.`);
  return n;
};
const list = (a: Args, k: string): string[] => {
  const v = a[k];
  if (Array.isArray(v)) return v.map((x) => String(x).trim()).filter((x) => !!x);
  if (typeof v === 'string') return v.split(/[,\n]/).map((x) => x.trim()).filter((x) => !!x);
  return [];
};
const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
const date = (a: Args, k: string): string => {
  const v = str(a, k) || isoDate();
  if (!DATE_RE.test(v)) throw new ApiError(400, `'${k}'은(는) YYYY-MM-DD 모양이어야 합니다.`);
  return v;
};

async function teachers(ctx: ICtx): Promise<ITeacher[]> {
  return loadTeacherList(ctx.graph, teacherSource(ctx.cfg, ctx.data.settings, DEFAULT_CONFIG.teacherGroupMail), ctx.data.me.userPrincipalName);
}

/** 이메일 또는 이름으로 선생님 한 분. 여럿이면 후보를 알려 준다 */
async function resolveTeacher(ctx: ICtx, who: string): Promise<ITeacher> {
  const all = await teachers(ctx);
  const low = who.toLowerCase();
  const byMail = all.filter((t) => t.email.toLowerCase() === low || (t.upn || '').toLowerCase() === low);
  if (byMail.length === 1) return byMail[0];
  const byName = all.filter((t) => t.name === who || t.displayName === who);
  if (byName.length === 1) return byName[0];
  const hits = byName.length ? byName : searchTeachers(all, who);
  if (!hits.length) throw new ApiError(404, `'${who}' 선생님을 찾지 못했습니다.`);
  throw new ApiError(409, `'${who}'에 맞는 선생님이 여러 분입니다. 이메일로 정확히 적어 주세요: ${hits.slice(0, 8).map((t) => `${t.displayName}(${t.email})`).join(', ')}`);
}

function gridRows(g: IScheduleGrid | undefined, name: string): unknown[] {
  if (!g) return [];
  const days = dayNames(g);
  return g.rows
    .filter((r) => r.name === name || r.name.replace(/\s/g, '') === name.replace(/\s/g, ''))
    .map((r) => ({
      name: r.name,
      periods: g.periods,
      slots: r.slots.filter((s) => s.text).map((s) => ({ day: days[s.day] || s.day, period: s.period, text: s.text }))
    }));
}

function neis(ctx: ICtx): NonNullable<ICtx['data']['settings']['neis']> {
  return ctx.data.settings.neis || {};
}

function personOf(ctx: ICtx): { name: string; email: string } {
  return { name: ctx.myName, email: ctx.myEmail };
}

export const OPS: IOp[] = [
  {
    name: 'me',
    summary: '이 키로 로그인한 선생님 정보와 열려 있는 기능',
    level: 'teacher',
    run: async (ctx) => ({
      name: ctx.data.me.displayName,
      email: ctx.myEmail,
      keyRole: ctx.keyRole,
      appAdmin: ctx.access.admin,
      myClasses: ctx.access.myClasses,
      managers: { classChange: ctx.access.classChange, duty: ctx.access.duty, m365: ctx.access.m365, training: ctx.access.training },
      operations: allowedOps(ctx).map((o) => o.name)
    })
  },
  {
    name: 'meals',
    summary: '그날 급식(NEIS). date 없으면 오늘',
    level: 'teacher',
    params: { date: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => {
      const d = date(a, 'date');
      return { date: d, meals: await loadMeals(neis(ctx), d) };
    }
  },
  {
    name: 'school-events',
    summary: '학사일정(NEIS). from~to, 없으면 오늘부터 2주',
    level: 'teacher',
    params: { from: { type: 'string', desc: 'YYYY-MM-DD' }, to: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => {
      const from = date(a, 'from');
      const to = str(a, 'to') ? date(a, 'to') : isoDate(new Date(new Date(`${from}T00:00:00`).getTime() + 13 * 86400000));
      return { from, to, events: await loadSchoolEvents(neis(ctx), from, to) };
    }
  },
  {
    name: 'teachers',
    summary: '선생님 찾기(이름·부서·이메일 일부). q 없으면 전체',
    level: 'teacher',
    feature: 'chat',
    params: { q: { type: 'string', desc: '찾을 말' } },
    run: async (ctx, a) => {
      const all = await teachers(ctx);
      const q = str(a, 'q');
      return (q ? searchTeachers(all, q) : all).map((t) => ({ name: t.displayName, email: t.email, dept: t.dept, title: t.title }));
    }
  },
  {
    name: 'students',
    summary: '학생 찾기(이름 일부 또는 학년·반). 앱 명단 엑셀 기준',
    level: 'teacher',
    feature: 'lookup',
    params: {
      q: { type: 'string', desc: '이름 일부' },
      grade: { type: 'integer', desc: '학년' },
      cls: { type: 'integer', desc: '반' }
    },
    run: async (ctx, a) => {
      const q = str(a, 'q');
      const grade = a.grade !== undefined && a.grade !== '' ? int(a, 'grade') : undefined;
      const cls = a.cls !== undefined && a.cls !== '' ? int(a, 'cls') : undefined;
      if (!q && grade === undefined) throw new ApiError(400, "'q'(이름) 또는 'grade'(학년)를 적어 주세요.");
      return ctx.data.students
        .filter((s) => (!q || s.name.indexOf(q) >= 0) && (grade === undefined || s.grade === grade) && (cls === undefined || s.cls === cls))
        .slice(0, 200)
        .map((s) => ({ grade: s.grade, cls: s.cls, num: s.num, name: s.name, email: s.email }));
    }
  },
  {
    name: 'homerooms',
    summary: '담임 명단(학년·반·담임)',
    level: 'teacher',
    run: async (ctx) => ctx.data.homerooms.map((h) => ({ grade: h.grade, cls: h.cls, teacher: h.teacherName, email: h.teacherEmail }))
  },
  {
    name: 'timetable',
    summary: '시간표. name에 선생님 이름 또는 반(예: 1-3) — 없으면 내 시간표',
    level: 'teacher',
    feature: 'schedule',
    params: { name: { type: 'string', desc: '선생님 이름 또는 반 이름' } },
    run: async (ctx, a) => {
      const s = await loadSchedule(ctx.graph, ctx.cfg, ctx.data);
      const name = str(a, 'name') || ctx.myName;
      const rows = [...gridRows(s.teacher, name), ...gridRows(s.cls, name)];
      if (!rows.length) throw new ApiError(404, `시간표에서 '${name}'을(를) 찾지 못했습니다.`);
      return rows;
    }
  },
  {
    name: 'free-teachers',
    summary: '그 요일·교시에 수업 없는 선생님. day: 0=월…4=금, period: 1부터',
    level: 'teacher',
    feature: 'schedule',
    params: { day: { type: 'integer', desc: '0=월 … 4=금', required: true }, period: { type: 'integer', desc: '교시(1부터)', required: true } },
    run: async (ctx, a) => {
      const s = await loadSchedule(ctx.graph, ctx.cfg, ctx.data);
      if (!s.teacher) throw new ApiError(404, '교사 시간표가 없습니다.');
      return freeTeachers(s.teacher, int(a, 'day'), int(a, 'period'));
    }
  },
  {
    name: 'duties',
    summary: '지도 당번(내 당번 또는 name 선생님). from 없으면 오늘부터',
    level: 'teacher',
    feature: 'duty',
    params: { name: { type: 'string', desc: '선생님 이름(없으면 나)' }, from: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => {
      const store = new DutyStore(ctx.graph, ctx.data.settingsLoc, ctx.data.settings.files && ctx.data.settings.files.duty);
      const book = await store.load();
      if (!book) return [];
      return dutiesOf(book.days, str(a, 'name') || ctx.myName, date(a, 'from')).map((d) => ({ date: d.date, kind: d.kind.name, slot: d.slot, shared: !!d.shared }));
    }
  },
  {
    name: 'send-chat',
    summary: '선생님께 Teams 1:1 채팅 보내기(내 이름으로). to: 이메일 또는 이름 목록',
    level: 'teacher',
    feature: 'chat',
    write: true,
    params: {
      to: { type: 'array', items: 'string', desc: '받는 선생님(이메일 또는 정확한 이름)', required: true },
      text: { type: 'string', desc: '보낼 글(줄바꿈 가능)', required: true },
      important: { type: 'boolean', desc: '중요 표시' }
    },
    run: async (ctx, a) => {
      const to = list(a, 'to');
      const text = str(a, 'text', true);
      if (!to.length) throw new ApiError(400, "'to'에 받는 선생님을 적어 주세요.");
      if (to.length > 50) throw new ApiError(400, '한 번에 50명까지 보낼 수 있습니다.');
      const people = [];
      for (const w of to) people.push(await resolveTeacher(ctx, w));
      const sent: string[] = [];
      const failed: { to: string; error: string }[] = [];
      for (const t of people) {
        try {
          await ctx.graph.sendOneOnOne(ctx.data.me.id, t.id, messageHtml(text), [], a.important === true ? 'high' : 'normal');
          sent.push(`${t.displayName}(${t.email})`);
        } catch (e) {
          failed.push({ to: t.email, error: (e as Error).message });
        }
      }
      return { sent, failed };
    }
  },
  {
    name: 'chats-recent',
    summary: '최근 1:1 채팅 목록(미리 보기)',
    level: 'teacher',
    feature: 'chat',
    run: async (ctx) => {
      const recents = await new DirectChat(ctx.graph, ctx.data.me.id).recents();
      const all = await teachers(ctx);
      return recents.map((r) => {
        const t = all.find((x) => x.id === r.userId);
        return { with: t ? `${t.displayName}(${t.email})` : r.userId, at: r.at, preview: r.preview, fromMe: r.fromMe, unread: r.unread };
      });
    }
  },
  {
    name: 'chat-messages',
    summary: '한 선생님과의 1:1 채팅 최근 글',
    level: 'teacher',
    feature: 'chat',
    params: { with: { type: 'string', desc: '선생님 이메일 또는 이름', required: true } },
    run: async (ctx, a) => {
      const t = await resolveTeacher(ctx, str(a, 'with', true));
      const dc = new DirectChat(ctx.graph, ctx.data.me.id);
      const chatId = await dc.chatWith(t.id);
      return (await dc.messages(chatId)).items;
    }
  },
  {
    name: 'circulars',
    summary: '회람 목록(내가 받은·보낸 회람과 확인 현황)',
    level: 'teacher',
    feature: 'circular',
    params: { limit: { type: 'integer', desc: '몇 개(기본 20)' } },
    run: async (ctx, a) => {
      const r = await new CircularStore(ctx.graph, ctx.data.settingsLoc).list(int(a, 'limit', 20));
      const me = ctx.myEmail;
      return r.items
        .filter((s) => isRecipient(s.c, me) || s.c.byEmail.toLowerCase() === me)
        .map((s) => ({
          id: s.c.id,
          title: s.c.title,
          body: s.c.body,
          by: s.c.by,
          at: s.c.at,
          due: s.c.due,
          closed: !!s.c.closed,
          files: s.c.files.map((f) => f.name),
          sentByMe: s.c.byEmail.toLowerCase() === me,
          confirmedByMe: hasConfirmed(s, me),
          confirmed: s.receipts.length,
          recipients: s.c.to.length
        }));
    }
  },
  {
    name: 'circular-confirm',
    summary: '회람 확인 표시(내 이름으로)',
    level: 'teacher',
    feature: 'circular',
    write: true,
    params: { id: { type: 'string', desc: '회람 id', required: true } },
    run: async (ctx, a) => {
      const s = await new CircularStore(ctx.graph, ctx.data.settingsLoc).confirm(str(a, 'id', true), personOf(ctx));
      return { id: s.c.id, receipts: s.receipts.length };
    }
  },
  {
    name: 'polls',
    summary: '투표 목록(내가 받은 투표, 내 응답, 결과를 볼 수 있으면 결과)',
    level: 'teacher',
    feature: 'chat',
    params: { limit: { type: 'integer', desc: '몇 개(기본 20)' } },
    run: async (ctx, a) => {
      const r = await new PollStore(ctx.graph, ctx.data.settingsLoc).list(int(a, 'limit', 20));
      return r.items
        .filter((s) => isVoter(s.p, ctx.myEmail) || isOwner(s.p, ctx.myEmail))
        .map((s) => {
          const mine = myVote(s, ctx.myEmail);
          return {
            id: s.p.id,
            question: s.p.question,
            options: s.p.options.map((text, i) => ({ no: i, text })),
            multi: s.p.multi,
            by: s.p.by,
            due: s.p.due,
            open: isOpen(s.p),
            voted: !!mine,
            myChoices: mine && mine.choices,
            tally: s.full && canSeeResults(s, ctx.myEmail, ctx.access.admin) ? tally(s) : undefined
          };
        });
    }
  },
  {
    name: 'poll-vote',
    summary: '투표하기. choices: 고른 보기 번호(0부터)',
    level: 'teacher',
    feature: 'chat',
    write: true,
    params: { id: { type: 'string', desc: '투표 id', required: true }, choices: { type: 'array', items: 'integer', desc: '보기 번호(0부터)', required: true } },
    run: async (ctx, a) => {
      const store = new PollStore(ctx.graph, ctx.data.settingsLoc);
      const p = await store.meta(str(a, 'id', true));
      if (!p) throw new ApiError(404, '그 투표를 찾지 못했습니다.');
      if (!isVoter(p, ctx.myEmail)) throw new ApiError(403, '이 투표의 대상이 아닙니다.');
      if (!isOpen(p)) throw new ApiError(409, '마감된 투표입니다.');
      const choices = cleanChoices(p, list(a, 'choices').map(Number));
      if (!choices.length) throw new ApiError(400, '고른 보기가 없습니다.');
      await store.vote(p, personOf(ctx), choices);
      return { id: p.id, choices };
    }
  },
  {
    name: 'trainings',
    summary: '제출할 연수증(올해 열린 연수)과 내 제출 여부',
    level: 'teacher',
    params: { year: { type: 'integer', desc: '학년도(기본 올해)' } },
    run: async (ctx, a) => {
      const store = new TrainingStore(ctx.graph, ctx.data.settingsLoc, ctx.data.driveId);
      const r = await store.listOpen(int(a, 'year', new Date().getFullYear()));
      return r.items
        .filter((s) => isTarget(s.t, ctx.myEmail))
        .map((s) => ({
          id: s.t.id,
          title: s.t.title,
          dept: s.t.deptName,
          required: s.t.required,
          start: s.t.start,
          end: s.t.end,
          desc: s.t.desc,
          link: s.t.link,
          closed: !!s.t.closed,
          myStatus: statusOf(s, ctx.myEmail)
        }));
    }
  },
  {
    name: 'rooms',
    summary: '특별실 목록',
    level: 'teacher',
    feature: 'rooms',
    run: async (ctx) => visibleRooms(ctx.data.settings.rooms && ctx.data.settings.rooms.list).map((r) => ({ id: r.id, name: r.name, desc: r.desc }))
  },
  {
    name: 'room-week',
    summary: '특별실 한 주 예약 현황(date가 든 주)',
    level: 'teacher',
    feature: 'rooms',
    params: { room: { type: 'string', desc: '특별실 id(rooms 결과)', required: true }, date: { type: 'string', desc: 'YYYY-MM-DD' } },
    run: async (ctx, a) => new RoomStore(ctx.graph, ctx.data.settingsLoc).week(str(a, 'room', true), mondayOf(date(a, 'date')))
  },
  {
    name: 'room-book',
    summary: '특별실 예약(내 이름으로)',
    level: 'teacher',
    feature: 'rooms',
    write: true,
    params: {
      room: { type: 'string', desc: '특별실 id', required: true },
      date: { type: 'string', desc: 'YYYY-MM-DD', required: true },
      period: { type: 'integer', desc: '교시', required: true },
      what: { type: 'string', desc: '무엇(예: 2-3 과학 실험)', required: true }
    },
    run: async (ctx, a) => {
      const store = new RoomStore(ctx.graph, ctx.data.settingsLoc);
      store.settings = ctx.data.settings.rooms;
      return store.book(str(a, 'room', true), date(a, 'date'), int(a, 'period'), { by: ctx.myName, byEmail: ctx.myEmail, what: str(a, 'what', true), at: new Date().toISOString() });
    }
  },
  {
    name: 'room-cancel',
    summary: '특별실 예약 취소(내 예약만, 관리자는 모든 예약)',
    level: 'teacher',
    feature: 'rooms',
    write: true,
    params: {
      room: { type: 'string', desc: '특별실 id', required: true },
      date: { type: 'string', desc: 'YYYY-MM-DD', required: true },
      period: { type: 'integer', desc: '교시', required: true }
    },
    run: async (ctx, a) =>
      new RoomStore(ctx.graph, ctx.data.settingsLoc).cancel(str(a, 'room', true), date(a, 'date'), int(a, 'period'), ctx.access.admin ? undefined : { byEmail: ctx.myEmail })
  },
  {
    name: 'my-class',
    summary: '내 담임 반 학생 명단',
    level: 'teacher',
    run: async (ctx) => {
      if (!ctx.access.myClasses.length) throw new ApiError(404, '담임 반이 없습니다.');
      return ctx.data.students
        .filter((s) => ctx.access.myClasses.indexOf(`${s.grade}-${s.cls}`) >= 0)
        .map((s) => ({ grade: s.grade, cls: s.cls, num: s.num, name: s.name, email: s.email }));
    }
  },
  // ── 관리자 ──
  {
    name: 'admin-settings',
    summary: '앱 설정 전체(관리 탭에 저장된 값)',
    level: 'admin',
    run: async (ctx) => {
      const s = { ...ctx.data.settings } as Record<string, unknown>;
      if (s.neis && typeof s.neis === 'object') s.neis = { ...(s.neis as object), key: (s.neis as { key?: string }).key ? '(설정됨)' : undefined };
      return s;
    }
  },
  {
    name: 'admin-audit',
    summary: '앱 사용 기록(한 달). month: YYYY-MM, 없으면 이번 달',
    level: 'admin',
    params: { month: { type: 'string', desc: 'YYYY-MM' } },
    run: async (ctx, a) => {
      const month = str(a, 'month') || isoDate().slice(0, 7);
      if (!/^\d{4}-\d{2}$/.test(month)) throw new ApiError(400, "'month'는 YYYY-MM 모양이어야 합니다.");
      return readAuditMonth(ctx.graph, ctx.data.settingsLoc, month);
    }
  },
  {
    name: 'admin-keys',
    summary: '이 API의 접속 키 목록(키 원문은 없음, id·만든 사람·종류)',
    level: 'admin',
    run: async () => {
      throw new ApiError(500, '서버가 처리하는 작업입니다.');
    }
  },
  {
    name: 'admin-key-revoke',
    summary: '접속 키 지우기(admin-keys의 id). 지운 키는 바로 못 씀',
    level: 'admin',
    write: true,
    params: { id: { type: 'string', desc: '키 id', required: true } },
    run: async () => {
      throw new ApiError(500, '서버가 처리하는 작업입니다.');
    }
  },
  {
    name: 'admin-reload',
    summary: '서버가 들고 있는 앱 설정·명단을 다시 읽기',
    level: 'admin',
    run: async () => {
      forgetAppData();
      return { ok: true };
    }
  }
];

/**
 * 선생님용 키로 여는 작업(허용 목록). 여기 없는 작업은 관리자용 키로만 열린다.
 * 새 작업을 만들면 기본은 관리자용 키 전용이고, 선생님께 열어도 되는지 정한 뒤에만 여기에 이름을 넣는다(2026-12-13 선생님 결정).
 */
export const TEACHER_KEY_OPS = [
  'me',
  'meals',
  'school-events',
  'teachers',
  'students',
  'homerooms',
  'timetable',
  'free-teachers',
  'duties',
  'send-chat',
  'chats-recent',
  'chat-messages',
  'circulars',
  'circular-confirm',
  'polls',
  'poll-vote',
  'trainings',
  'rooms',
  'room-week',
  'room-book',
  'room-cancel',
  'my-class'
];

/**
 * 선생님용 키로는 아예 안 여는 앱 기능(앱에서 열려 있는 선생님이라도).
 * 학적 변경(enrollment, 2026-12-13 선생님 요청), M365 간편 관리센터, 관리 탭.
 */
export const TEACHER_KEY_BLOCKED_FEATURES = ['enrollment', 'm365', 'admin'];

/** 이 키·이 선생님에게 열린 작업 */
export function opAllowed(ctx: ICtx, op: IOp): { ok: true } | { ok: false; status: number; why: string } {
  if (ctx.keyRole !== 'admin' && (op.level !== 'teacher' || TEACHER_KEY_OPS.indexOf(op.name) < 0)) {
    return { ok: false, status: 403, why: '선생님용 키로는 쓸 수 없는 작업입니다(관리자용 키 필요).' };
  }
  if (op.feature && ctx.keyRole !== 'admin' && TEACHER_KEY_BLOCKED_FEATURES.indexOf(op.feature) >= 0) {
    return { ok: false, status: 403, why: '선생님용 키로는 쓸 수 없는 기능입니다(관리자용 키 필요).' };
  }
  if (op.level === 'admin' && !ctx.access.admin) return { ok: false, status: 403, why: '이 키를 만든 계정이 지금 앱 관리자가 아닙니다.' };
  if (op.feature && !featureOpen(ctx, op.feature)) return { ok: false, status: 403, why: `이 선생님에게는 앱에서 '${op.feature}' 기능이 열려 있지 않습니다.` };
  return { ok: true };
}

export function allowedOps(ctx: ICtx): IOp[] {
  return OPS.filter((o) => opAllowed(ctx, o).ok);
}

export function findOp(name: string): IOp | undefined {
  return OPS.find((o) => o.name === name);
}
