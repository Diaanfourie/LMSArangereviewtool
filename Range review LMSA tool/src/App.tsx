import React, { useState, useMemo, useRef, useCallback } from "react";
import { RAW as DATA_RAW } from "./rangeData.js";
import {
  Boxes, LayoutGrid, CalendarDays, Search, ChevronRight, ChevronDown, ChevronLeft,
  Check, AlertTriangle, Download, Upload, RotateCcw, Info, Database, ArrowLeft
} from "lucide-react";
import {
  ResponsiveContainer, LineChart, Line, XAxis, YAxis, Tooltip, CartesianGrid, ReferenceLine
} from "recharts";
import * as XLSX from "xlsx";

/* ============================================================
   DATA — real LMSA extract, compacted. pool = shared strings.
   ============================================================ */
const RAW = DATA_RAW;
const S = (i) => RAW.pool[i];

const QK = ["Q1", "Q2", "Q3", "Q4"];
const QTARGET = { Q1: 0.4, Q2: 0.3, Q3: 0.25, Q4: 0.05 };
const QMETA = {
  Q1: { name: "First Price", rule: "100% 1P · no-name / unknown brands", color: "#FFE500", ink: "#1A1A00" },
  Q2: { name: "Best Value", rule: "100% MDH private label, exclusively", color: "#A6E200", ink: "#16200A" },
  Q3: { name: "Innovative", rule: "MDH 2nd tier or leading national brand", color: "#00C2F0", ink: "#00202B" },
  Q4: { name: "Premium", rule: "100% leading national brands", color: "#0B0B0B", ink: "#FFFFFF" },
};
const TIER_COLOR = { "Core": "#0B7A4B", "1st Periphery": "#5AA07A", "2nd Periphery": "#9AB3A6", "Out of 1st Periphery": "#C2694A" };
const TIER_TONE = { "Core": "core", "1st Periphery": "p1", "2nd Periphery": "p2", "Out of 1st Periphery": "exit" };
const DEADLINE = new Date("2027-12-31");
const TODAY = new Date("2026-07-16");
const code = (r: any) => `${r.d}/${r.sd}/${r.t}/${r.st}`;
const daysLeft = () => Math.round((DEADLINE.getTime() - TODAY.getTime()) / 864e5);

/* Largest-remainder allocation so target counts always sum to n. */
function targetCounts(n: number) {
  if (!n) return { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
  const raw = QK.map((q) => n * QTARGET[q as keyof typeof QTARGET]);
  const base = raw.map(Math.floor);
  const left = n - base.reduce((a, b) => a + b, 0);
  const order = raw.map((v, i) => [v - base[i], i]).sort((a: any, b: any) => b[0] - a[0]);
  for (let i = 0; i < left; i++) base[order[i % 4][1]]++;
  return Object.fromEntries(QK.map((q, i) => [q, base[i]]));
}

function suggestQuartiles(refs: any[]) {
  const priced = refs.filter((r) => r.sp != null).sort((a, b) => a.sp - b.sp);
  const t: any = targetCounts(priced.length);
  const out: any = {};
  let i = 0;
  for (const q of QK) for (let k = 0; k < t[q]; k++) out[priced[i++].ean] = q;
  refs.filter((r) => r.sp == null).forEach((r) => (out[r.ean] = "Q1"));
  return out;
}

function buildState() {
  const subtypes = RAW.subtypes.map((a: any) => ({
    d: a[0], sd: a[1], t: a[2], st: a[3],
    sdLabel: S(a[4]), typeLabel: S(a[5]), label: S(a[6]), family: S(a[7]),
    tier: RAW.tiers[a[8]], position: RAW.positions[a[9]], wave: RAW.waves[a[10]],
    skus: a[11], rangeShare: a[12], leafIsType: a[13] === 1,
    refCount: a[14], shareSd: a[15],
  }));
  // Expand grouped products (all 13 departments) into flat reference objects.
  // EAN isn't stored — a stable synthetic id per product is enough for placing and confirming quartiles.
  const refs: any[] = [];
  (RAW.groups as any[]).forEach((g: any) => {
    const [d, sd, t, st, items] = g;
    (items as any[]).forEach((it: any, i: number) => {
      refs.push({ d, sd, t, st, ean: `${d}.${sd}.${t}.${st}.${i}`, name: it[0], supplier: RAW.pool[it[1]], sp: it[2], margin: null, rangeCode: "" });
    });
  });
  const bySub: any = {};
  refs.forEach((r) => (bySub[code(r)] ||= []).push(r));
  const sug: any = {};
  Object.values(bySub).forEach((l: any) => Object.assign(sug, suggestQuartiles(l)));
  return { subtypes, refs, suggested: sug, confirmed: {}, validated: {}, changedSince: {}, newEans: {}, fileLabel: "16 July 2026", loaded: Object.keys(RAW.depts).map(Number) };
}

/* ============================================================
   ENGINE — mix = confirmed where set, else the suggestion.
   No movements in this version.
   ============================================================ */
function useEngine(state: any) {
  return useMemo(() => {
    const bySub: any = {};
    state.refs.forEach((r: any) => (bySub[code(r)] ||= []).push(r));
    const subs = state.subtypes.map((s: any) => {
      const list = bySub[code(s)] || [];
      const cur: any = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
      let confN = 0;
      list.forEach((r: any) => {
        const q = state.confirmed[r.ean] || state.suggested[r.ean];
        if (state.confirmed[r.ean]) confN++;
        if (q) cur[q]++;
      });
      const n = list.length;
      const tgt: any = targetCounts(n);
      const gaps = Object.fromEntries(QK.map((q) => [q, tgt[q] - cur[q]]));
      const tol = n > 0 && n < 20 ? 1 : 0;
      const balanced = n > 0 && QK.every((q) => (q === "Q4" ? Math.abs(gaps[q]) <= tol : gaps[q] === 0));
      const pctConf = n ? confN / n : 0;
      const validated = !!state.validated[code(s)];
      const changed = !!state.changedSince[code(s)];
      // "done" now means the CM has validated the review, not that quartiles were hand-confirmed
      const status = n === 0 ? "No data" : validated ? "Validated" : changed ? "Review again" : "To review";
      const count = n > 0 ? n : s.refCount;
      return { ...s, key: code(s), refs: list, cur, tgt, gaps, n, count, confN, balanced, pctConf, validated, changed, status };
    });
    return { subs, byKey: Object.fromEntries(subs.map((s: any) => [s.key, s])) };
  }, [state]);
}

/* ============================================================
   SHARED UI
   ============================================================ */
const cx = (...a: any[]) => a.filter(Boolean).join(" ");

function QuartileBar({ counts, total, h = 8 }: any) {
  if (!total) return <div className="qbar-empty" style={{ height: h }} />;
  return (
    <div className="qbar" style={{ height: h }} role="img" aria-label="quartile mix">
      {QK.map((q) => {
        const w = ((counts[q] || 0) / total) * 100;
        return w > 0 ? <div key={q} className="qseg" style={{ width: `${w}%`, background: QMETA[q as keyof typeof QMETA].color }} /> : null;
      })}
    </div>
  );
}
function TargetRule({ total }: any) {
  if (!total) return null;
  const t: any = targetCounts(total);
  let acc = 0;
  return (
    <div className="trule">
      {QK.slice(0, 3).map((q) => { acc += t[q]; return <span key={q} className="tmark" style={{ left: `${(acc / total) * 100}%` }} />; })}
    </div>
  );
}
function Pill({ children, tone = "grey", title = "" }: any) { return <span className={cx("pill", `pill-${tone}`)} title={title}>{children}</span>; }
function Stat({ label, value, sub = null, tone = null }: any) {
  return (
    <div className="stat">
      <div className="stat-label">{label}</div>
      <div className={cx("stat-value", tone && `t-${tone}`)}>{value}</div>
      {sub && <div className="stat-sub">{sub}</div>}
    </div>
  );
}

/* ============================================================
   TREE — lighter rows. code · name · mix · one status word.
   ============================================================ */
function Tree({ subs, dept, query, onOpen, expanded, toggle }: any) {
  const tree: any = useMemo(() => {
    const out: any = {};
    subs.filter((s: any) => s.d === dept).forEach((s: any) => {
      const a = (out[s.sd] ||= { label: s.sdLabel, types: {} });
      const b = (a.types[s.t] ||= { label: s.typeLabel, tier: s.tier, position: s.position, subs: [] });
      b.subs.push(s);
    });
    return out;
  }, [subs, dept]);

  const q = query.trim().toLowerCase();
  const hit = (s: any) => !q || s.label.toLowerCase().includes(q) || s.typeLabel.toLowerCase().includes(q) ||
    s.sdLabel.toLowerCase().includes(q) || s.key.includes(q) || s.family.toLowerCase().includes(q);

  const entries: any[] = Object.entries(tree).map(([sd, v]: [string, any]) => {
    const types = Object.entries(v.types).map(([t, tv]: [string, any]) => ({ ...tv, t, subs: tv.subs.filter(hit) })).filter((tv: any) => tv.subs.length);
    return { sd, ...v, types };
  }).filter((e: any) => e.types.length).sort((a: any, b: any) => +a.sd - +b.sd);

  if (!entries.length)
    return <div className="empty">Nothing matches “{query}”. Try a product word like <code>ladder</code> or a code like <code>40/30</code>.</div>;

  return (
    <div className="tree">
      {entries.map((e: any) => {
        const all = e.types.flatMap((t: any) => t.subs);
        const done = all.filter((s: any) => s.status === "Validated").length;
        const sdRefs = all.reduce((a: number, s: any) => a + s.count, 0);
        const open = expanded[`sd${e.sd}`] ?? !!q;
        return (
          <div key={e.sd} className="node">
            <button className="row row-sd" onClick={() => toggle(`sd${e.sd}`)}>
              {open ? <ChevronDown size={15} /> : <ChevronRight size={15} />}
              <span className="name-sd">{e.label}</span>
              <span className="grow" />
              <span className="sdrefs">{sdRefs.toLocaleString()} refs</span>
              <span className="mini">{done}/{all.length} validated</span>
              <div className="minibar"><span style={{ width: `${(done / all.length) * 100}%` }} /></div>
            </button>
            {open && e.types.map((t: any) => {
              const tkey = `t${e.sd}-${t.t}`;
              const topen = expanded[tkey] ?? !!q;
              // When the type IS the leaf (a single child that is the type itself), make the type row open construction directly.
              const soleLeaf = t.subs.length === 1 && t.subs[0].leafIsType ? t.subs[0] : null;
              if (soleLeaf) {
                return (
                  <button key={t.t} className="row row-t rowclick" onClick={() => onOpen(soleLeaf.key)}>
                    <span className="name">{t.label}</span>
                    <Pill tone={TIER_TONE[t.tier as keyof typeof TIER_TONE]}>{t.tier}</Pill>
                    <span className="grow" />
                    {soleLeaf.count === 0 ? <span className="mini muted">no products yet</span> : (
                      <>
                        <RefCount n={soleLeaf.count} share={soleLeaf.shareSd} />
                        <div className="barwrap"><QuartileBar counts={soleLeaf.cur} total={soleLeaf.n} /><TargetRule total={soleLeaf.n} /></div>
                        <StatusDot status={soleLeaf.status} />
                      </>
                    )}
                    <ChevronRight size={14} className="chev" />
                  </button>
                );
              }
              return (
                <div key={t.t} className="node">
                  <button className="row row-t" onClick={() => toggle(tkey)}>
                    {topen ? <ChevronDown size={13} /> : <ChevronRight size={13} />}
                    <span className="name">{t.label}</span>
                    <Pill tone={TIER_TONE[t.tier as keyof typeof TIER_TONE]}>{t.tier}</Pill>
                    <span className="grow" />
                    <span className="trefs">{t.subs.reduce((a: number, s: any) => a + s.count, 0).toLocaleString()} refs</span>
                  </button>
                  {topen && t.subs.map((s: any) => (
                    <button key={s.key} className="row row-st" onClick={() => onOpen(s.key)}>
                      <span className="name">{s.label}</span>
                      <span className="grow" />
                      {s.count === 0 ? <span className="mini muted">no products yet</span> : (
                        <>
                          <RefCount n={s.count} share={s.shareSd} />
                          <div className="barwrap"><QuartileBar counts={s.cur} total={s.n} /><TargetRule total={s.n} /></div>
                          <StatusDot status={s.status} />
                        </>
                      )}
                      <ChevronRight size={14} className="chev" />
                    </button>
                  ))}
                </div>
              );
            })}
          </div>
        );
      })}
    </div>
  );
}

function StatusDot({ status }: any) {
  const map: any = { "Validated": "ok", "Review again": "warn2", "To review": "todo", "No data": "none" };
  return <span className={cx("sdot", map[status])}>{status}</span>;
}

function RefCount({ n, share }: any) {
  return (
    <span className="refcount" title={`${n} references · ${share}% of this sub-department`}>
      <b>{n.toLocaleString()}</b>
      <em>{share >= 0.1 ? `${share}%` : "<0.1%"}</em>
    </span>
  );
}

/* ============================================================
   REVIEW — read-only view of a subtype's shape, with a
   "validate the range review is done" sign-off. No dragging:
   the master file is a static bi-weekly snapshot the CM validates.
   ============================================================ */
function Construction({ sub, deptName, state, set, onBack }: any) {
  const [noteOpen, setNoteOpen] = useState(false);
  const [note, setNote] = useState("");
  if (!sub) return null;

  const v = state.validated[sub.key]; // { at, note } | undefined
  const changed = state.changedSince?.[sub.key]; // set true by a new upload

  const cols: any = Object.fromEntries(QK.map((q) => [q, []]));
  sub.refs.forEach((r: any) => {
    const q = state.confirmed[r.ean] || state.suggested[r.ean];
    cols[q].push(r);
  });

  const flag = (r: any, q: any) => {
    const sup = (r.supplier || "").toUpperCase();
    const own = /LEROY|MDH|DEXTER|STERWINS|SENSEA|ARTENS|DELINIA|EQUATION|STANDERS|GEOM|LEXMAN|SPACEO/.test(sup);
    if (q === "Q2" && !own) return "Q2 should be private label (MDH)";
    if (q === "Q4" && own) return "Q4 should be a national brand";
    return null;
  };

  const validate = () => { set((s: any) => ({ ...s, validated: { ...s.validated, [sub.key]: { at: TODAY.toISOString().slice(0, 10), note: note.trim() } }, changedSince: { ...s.changedSince, [sub.key]: false } })); setNoteOpen(false); setNote(""); };
  const unvalidate = () => set((s: any) => { const nv = { ...s.validated }; delete nv[sub.key]; return { ...s, validated: nv }; });

  return (
    <div className="construct">
      <button className="backbar" onClick={onBack}>
        <ArrowLeft size={18} /> <span>{deptName}</span>
      </button>

      <div className="chead">
        <div>
          <h1 className="ctitle">{sub.label}</h1>
          <div className="csub"><span className="mono">{sub.key}</span> · {sub.sdLabel}{sub.leafIsType ? "" : ` › ${sub.typeLabel}`}</div>
        </div>
        <div className="chips">
          <Pill tone={TIER_TONE[sub.tier]}>{sub.tier}</Pill>
          <Pill tone="grey">{sub.position}</Pill>
          {v ? <Pill tone="ok">Validated</Pill> : changed ? <Pill tone="warn">Review again</Pill> : <Pill tone="grey">Not validated</Pill>}
        </div>
      </div>

      {/* The sign-off bar — the one action on this page */}
      <div className={cx("valbar", v && "done", !v && changed && "flag")}>
        <div className="valtext">
          {v ? (
            <><Check size={16} /> <span>Range review validated on {v.at}{v.note ? ` — “${v.note}”` : ""}.</span></>
          ) : changed ? (
            <><AlertTriangle size={16} /> <span>Products changed since the last file. Re-check the shape and validate again.</span></>
          ) : (
            <><Info size={16} /> <span>Check the shape below, then confirm the range review for this subtype is complete.</span></>
          )}
        </div>
        <span className="grow" />
        {v ? (
          <button className="ghost" onClick={unvalidate}>Undo validation</button>
        ) : noteOpen ? (
          <div className="valnote">
            <input autoFocus value={note} onChange={(e) => setNote(e.target.value)} placeholder="Optional note (why / what changed)" onKeyDown={(e) => e.key === "Enter" && validate()} />
            <button className="primary" onClick={validate}>Validate</button>
            <button className="ghost" onClick={() => setNoteOpen(false)}>Cancel</button>
          </div>
        ) : (
          <button className="validate" onClick={() => setNoteOpen(true)}><Check size={15} /> Validate the range review is done</button>
        )}
      </div>

      <div className="cstrip">
        <Stat label="Products" value={sub.n} />
        <Stat label="Range share of dept" value={`${sub.rangeShare}%`} sub="not market share" />
        <Stat label="Reps in sub-dept" value={`${sub.shareSd >= 0.1 ? sub.shareSd : "<0.1"}%`} sub={`${sub.n} of ${Math.round(sub.n / (sub.shareSd / 100)) || sub.n}`} />
        <div className="mixnow">
          <div className="stat-label">Shape now vs target 40 / 30 / 25 / 5</div>
          <QuartileBar counts={sub.cur} total={sub.n} h={16} /><TargetRule total={sub.n} />
        </div>
      </div>

      <div className="board">
        {QK.map((q) => {
          const gap = sub.gaps[q];
          return (
            <div key={q} className="col">
              <div className="colhead" style={{ background: QMETA[q].color, color: QMETA[q].ink }}>
                <span className="qnum">{q}</span>
                <span className="qname">{QMETA[q].name}</span>
                <span className="qtarget">{Math.round(QTARGET[q] * 100)}% · {cols[q].length}/{sub.tgt[q]}</span>
              </div>
              <div className={cx("gapbadge", gap > 0 ? "short" : gap < 0 ? "overq" : "bal")}>
                {gap > 0 ? `${gap} below target` : gap < 0 ? `${-gap} above target` : "on target"}
              </div>
              <div className="cards">
                {cols[q].sort((a, b) => (a.sp ?? 0) - (b.sp ?? 0)).map((r) => {
                  const f = flag(r, q);
                  const isNew = state.newEans?.[r.ean];
                  return (
                    <div key={r.ean} className={cx("card", "readonly", isNew && "isnew")}>
                      <div className="cname">{r.name}{isNew && <span className="newtag">new</span>}</div>
                      <div className="cmeta">
                        <span className="csup">{r.supplier}</span><span className="grow" />
                        {r.sp != null && <span className="cprice">R{r.sp.toLocaleString()}</span>}
                      </div>
                      {f && <div className="cardflag"><AlertTriangle size={10} /> {f}</div>}
                    </div>
                  );
                })}
                {cols[q].length === 0 && <div className="colempty">none</div>}
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

/* ============================================================
   CALENDAR — a weekly wall planner for the selected department,
   2026 & 2027. Each subtype's wave (a quarter) is spread across
   that quarter's weeks in priority order, so a CM sees a real
   week-by-week workload rather than an abstract Gantt.
   ============================================================ */
const QUARTER_MONTHS = {
  "W1 · Q3 2026": { y: 2026, m: [6, 7, 8] },
  "W2 · Q4 2026": { y: 2026, m: [9, 10, 11] },
  "Exit sweep · Q4 2026 (parallel)": { y: 2026, m: [9, 10, 11], exit: true },
  "W3 · Q1 2027": { y: 2027, m: [0, 1, 2] },
  "W4 · Q2 2027": { y: 2027, m: [3, 4, 5] },
  "W5 · Q3 2027": { y: 2027, m: [6, 7, 8] },
  "W6 · Q4 2027": { y: 2027, m: [9, 10, 11] },
};
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const TIER_RANK = { "Core": 0, "1st Periphery": 1, "2nd Periphery": 2, "Out of 1st Periphery": 3 };
const POS_RANK = { "Absolute Leader": 0, "Co-Leader": 1, "Challenger": 2, "Outsider": 3 };

function mondaysIn(year: number, months: number[]) {
  const out: Date[] = [];
  const d = new Date(year, months[0], 1);
  while (d.getDay() !== 1) d.setDate(d.getDate() + 1); // first Monday
  while (months.includes(d.getMonth()) && d.getFullYear() === year) {
    out.push(new Date(d));
    d.setDate(d.getDate() + 7);
  }
  return out;
}
const wkKey = (d: Date) => d.toISOString().slice(0, 10);
const womIndex = (d: Date) => Math.floor((d.getDate() - 1) / 7); // 0..4

function schedule(subs: any[], dept: number) {
  const map: any = {}; // weekKey -> subtypes[]
  const byWave: any = {};
  subs.filter((s) => s.d === dept).forEach((s) => (byWave[s.wave] ||= []).push(s));
  Object.entries(byWave).forEach(([wave, list]: [string, any]) => {
    const q = QUARTER_MONTHS[wave as keyof typeof QUARTER_MONTHS];
    if (!q) return;
    const weeks = mondaysIn(q.y, q.m);
    if (!weeks.length) return;
    list.sort((a: any, b: any) => {
      const aTier = TIER_RANK[a.tier as keyof typeof TIER_RANK] ?? 99;
      const bTier = TIER_RANK[b.tier as keyof typeof TIER_RANK] ?? 99;
      const aPos = POS_RANK[a.position as keyof typeof POS_RANK] ?? 99;
      const bPos = POS_RANK[b.position as keyof typeof POS_RANK] ?? 99;
      return (aTier - bTier) || (aPos - bPos) || (b.n - a.n);
    });
    list.forEach((s: any, i: number) => {
      const wk = weeks[i % weeks.length];
      (map[wkKey(wk)] ||= []).push(s);
    });
  });
  return map;
}

function Calendar({ subs, dept, deptName, onOpen }: any) {
  const [pickWeek, setPickWeek] = useState<string | null>(null);
  const sched: any = useMemo(() => schedule(subs, dept), [subs, dept]);
  const totalSubs = subs.filter((s: any) => s.d === dept).length;
  const unscheduled = subs.filter((s: any) => s.d === dept && s.wave === "Unscheduled").length;
  const totalWeeks = Object.keys(sched).length;
  const thisMonday = (() => { const d = new Date(TODAY); while (d.getDay() !== 1) d.setDate(d.getDate() - 1); return wkKey(d); })();

  const years = [{ y: 2026, months: [6, 7, 8, 9, 10, 11] }, { y: 2027, months: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11] }];

  const dominantTier = (list: any[]) => { const c: any = {}; list.forEach((s) => (c[s.tier] = (c[s.tier] || 0) + 1)); return Object.entries(c).sort((a: any, b: any) => b[1] - a[1])[0][0]; };

  return (
    <div className="cal">
      <div className="dashhead">
        <h1>{deptName} — schedule</h1>
        <p className="lede">{totalSubs} subtypes to review, spread across {totalWeeks} working weeks. Core is scheduled first, then the peripheries. The last week of 2027 is the wall.{unscheduled > 0 && <> <strong>{unscheduled} not yet placed in a wave</strong> — they appear in the department tree but need a slot; set one as the roadmap firms up.</>}</p>
      </div>

      <div className="callegend">
        {["Core", "1st Periphery", "2nd Periphery", "Out of 1st Periphery"].map((t) => (
          <span key={t}><i style={{ background: TIER_COLOR[t as keyof typeof TIER_COLOR] }} />{t}</span>
        ))}
        <span className="grow" />
        <span className="legnow"><i className="nowdot" />this week</span>
      </div>

      {years.map(({ y, months }) => (
        <div key={y} className="calyear">
          <div className="calyearhead">{y}{y === 2027 && <span className="wall">31 Dec · deadline</span>}</div>
          <div className="calgrid">
            <div className="calcorner" />
            {[1, 2, 3, 4, 5].map((w) => <div key={w} className="calwk">Wk {w}</div>)}
            {months.map((mi) => {
              const weeks = mondaysIn(y, [mi]);
              return (
                <React.Fragment key={mi}>
                  <div className="calmonth">{MONTHS[mi]}</div>
                  {[0, 1, 2, 3, 4].map((wom) => {
                    const wk = weeks.find((d) => womIndex(d) === wom);
                    if (!wk) return <div key={wom} className="calcell calnil" />;
                    const list = sched[wkKey(wk)] || [];
                    const isNow = wkKey(wk) === thisMonday;
                    const isLast = y === 2027 && mi === 11 && !weeks.slice().reverse().find((d) => womIndex(d) > wom);
                    if (!list.length)
                      return <div key={wom} className={cx("calcell", "calempty", isNow && "calnow", isLast && "callast")} title={wk.toDateString()} />;
                    const tier = dominantTier(list);
                    return (
                      <button key={wom} className={cx("calcell", "calhas", isNow && "calnow", pickWeek === wkKey(wk) && "calsel")}
                        style={{ "--tc": TIER_COLOR[tier as keyof typeof TIER_COLOR] }} title={`${wk.toDateString()} · ${list.length} subtypes`}
                        onClick={() => setPickWeek(pickWeek === wkKey(wk) ? null : wkKey(wk))}>
                        <span className="caln">{list.length}</span>
                      </button>
                    );
                  })}
                </React.Fragment>
              );
            })}
          </div>
        </div>
      ))}

      {pickWeek && (
        <div className="panel weekpanel">
          <div className="ptitle">
            Week of {new Date(pickWeek).toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" })}
            <span className="phint">{sched[pickWeek].length} subtypes scheduled · click one to construct it</span>
          </div>
          <div className="wlist">
            {sched[pickWeek].map((s: any) => (
              <button key={s.key} className="wrow" onClick={() => onOpen(s.key)}>
                <span className="wname">{s.label}</span>
                <span className="wtype muted">{s.typeLabel}</span>
                <Pill tone={TIER_TONE[s.tier as keyof typeof TIER_TONE]}>{s.tier}</Pill>
                <span className="grow" />
                {s.n > 0 ? <div className="barwrap sm"><QuartileBar counts={s.cur} total={s.n} h={6} /></div> : <span className="mini muted">no products</span>}
                <ChevronRight size={13} className="chev" />
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/* ============================================================
   OVERVIEW — trimmed. attention, mix, progress, heatmap, burn-up.
   ============================================================ */
function Overview({ subs, state }: any) {
  const withRefs = subs.filter((s: any) => s.n > 0);
  const validatedN = subs.filter((s: any) => s.status === "Validated").length;
  const toReview = subs.filter((s: any) => s.status === "To review").length;
  const reviewAgain = subs.filter((s: any) => s.status === "Review again").length;
  const noData = subs.filter((s: any) => s.n === 0).length;

  const mix: any = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
  withRefs.forEach((s: any) => QK.forEach((q) => (mix[q] += s.cur[q])));
  const total = QK.reduce((a, q) => a + mix[q], 0);
  const tgt: any = targetCounts(total);

  const reviewAgainList = subs.filter((s: any) => s.status === "Review again");
  const exceptions = [
    { n: reviewAgainList.length, of: subs.length, text: "subtypes changed since the last file — need re-validation", tone: "warn" },
    { n: subs.filter((s: any) => s.tier === "Core" && s.status === "To review").length, text: "Core subtypes still to review", tone: "warn" },
    { n: subs.filter((s: any) => s.status === "To review").length, of: subs.length, text: "subtypes not yet validated", tone: "info" },
    { n: noData, of: subs.length, text: "subtypes with no products in this file", tone: "info" },
  ];

  const heat = useMemo(() => {
    const rows: any = {};
    subs.forEach((s: any) => {
      const r = (rows[s.d] ||= { d: s.d, name: RAW.depts[s.d as keyof typeof RAW.depts] });
      const w = s.wave.startsWith("Exit") ? "Exit" : s.wave.split(" · ")[0];
      r[w] ||= { n: 0, done: 0 }; r[w].n++; if (s.status === "Validated") r[w].done++;
    });
    return Object.values(rows).sort((a: any, b: any) => a.d - b.d);
  }, [subs]);
  const waveCols = ["W1", "W2", "Exit", "W3", "W4", "W5", "W6"];

  const burn = useMemo(() => {
    const arr = [];
    for (let i = 0; i <= 18; i++) {
      const d = new Date(2026, 6 + i, 1);
      arr.push({ m: d.toLocaleDateString("en", { month: "short", year: "2-digit" }), required: Math.round((subs.length * i) / 18), done: i === 0 ? validatedN : null });
    }
    return arr;
  }, [subs, validatedN]);

  return (
    <div className="dash">
      <div className="dashhead">
        <h1>Overview</h1>
        <p className="lede">Every subtype reviewed and validated against 40 / 30 / 25 / 5, across all departments, by 31 December 2027 — {daysLeft()} days away.</p>
      </div>

      <div className="excep">
        <div className="ptitle">Needs attention</div>
        {exceptions.map((e, i) => (
          <div key={i} className={cx("exrow", e.tone)}>
            <span className="exn">{e.n}</span>
            <span className="extext">{e.text}{e.of != null && <em> of {e.of}</em>}</span>
          </div>
        ))}
      </div>

      <div className="grid2">
        <div className="panel">
          <div className="ptitle">Whole-business shape<span className="phint">{total.toLocaleString()} products placed in a quartile</span></div>
          <div className="bigmix"><QuartileBar counts={mix} total={total} h={34} /><TargetRule total={total} /></div>
          <div className="mixtable">
            {QK.map((q) => {
              const gap = tgt[q] - mix[q];
              return (
                <div key={q} className="mixrow">
                  <span className="qdot" style={{ background: QMETA[q as keyof typeof QMETA].color }} />
                  <span className="qlab">{q}</span><span className="qname2">{QMETA[q as keyof typeof QMETA].name}</span><span className="grow" />
                  <span className="qact">{((mix[q] / total) * 100).toFixed(1)}%</span>
                  <span className="qtgt">target {Math.round(QTARGET[q as keyof typeof QTARGET] * 100)}%</span>
                  <span className={cx("qgap", gap > 0 ? "short" : gap < 0 ? "overq" : "bal")}>{gap > 0 ? `+${gap}` : gap}</span>
                </div>
              );
            })}
          </div>
          <div className="q12">Q1 + Q2 = <strong>{(((mix.Q1 + mix.Q2) / total) * 100).toFixed(1)}%</strong> <em>· target 70% — the low-price image</em></div>
        </div>

        <div className="panel">
          <div className="ptitle">Validation progress<span className="phint">{subs.length.toLocaleString()} subtypes · file: {state.fileLabel}</span></div>
          <div className="funnel">
            {[["Validated", validatedN, "#0B7A4B"], ["Review again", reviewAgain, "#E8590C"], ["To review", toReview, "#CBD5E1"], ["No products", noData, "#E2E8F0"]].map(([l, n, c]: any) => (
              <div key={l} className="frow"><span className="flab">{l}</span><div className="fbar"><span style={{ width: `${(n / subs.length) * 100}%`, background: c }} /></div><span className="fn">{n}</span></div>
            ))}
          </div>
          <div className="valsummary">
            <span className="valbig">{Math.round((validatedN / subs.length) * 100)}%</span>
            <span className="vallab">of subtypes validated</span>
          </div>
        </div>
      </div>

      <div className="panel">
        <div className="ptitle">Departments × waves<span className="phint">shade = share of that wave built</span></div>
        <table className="heat">
          <thead><tr><th></th><th></th>{waveCols.map((w) => <th key={w}>{w}</th>)}</tr></thead>
          <tbody>
            {heat.map((r: any) => (
              <tr key={r.d}>
                <td className="hd">{r.d}</td><td className="hn">{r.name}</td>
                {waveCols.map((w) => {
                  const c = r[w];
                  if (!c) return <td key={w} className="hcell hnone">·</td>;
                  const p = c.done / c.n;
                  return <td key={w} className="hcell" style={{ background: p === 0 ? "#F1F5F9" : `rgba(11,122,75,${0.15 + p * 0.85})`, color: p > 0.5 ? "#fff" : "#16202A" }} title={`${c.done}/${c.n}`}>{c.n}</td>;
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <div className="panel">
        <div className="ptitle">Validation burn-up to 31 Dec 2027<span className="phint">subtypes validated vs the flat rate needed to finish</span></div>
        <ResponsiveContainer width="100%" height={180}>
          <LineChart data={burn} margin={{ top: 6, right: 12, bottom: 0, left: -18 }}>
            <CartesianGrid stroke="#EEF1F4" vertical={false} />
            <XAxis dataKey="m" tick={{ fontSize: 9, fill: "#64748B" }} interval={2} />
            <YAxis tick={{ fontSize: 9, fill: "#64748B" }} />
            <Tooltip />
            <Line type="monotone" dataKey="required" stroke="#94A3B8" strokeDasharray="4 3" dot={false} name="Required" />
            <Line type="monotone" dataKey="done" stroke="#0B7A4B" strokeWidth={2} dot={{ r: 3 }} name="Validated" connectNulls />
          </LineChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
}

/* ============================================================
   DATA — runtime import
   ============================================================ */
function DataView({ state, set, reset }: any) {
  const [msg, setMsg] = useState<any>(null);
  const [busy, setBusy] = useState(false);
  const fileRef = useRef<any>();
  const norm = (h: any) => String(h).toLowerCase().replace(/[\s_]/g, "");

  const onFile = async (file: any) => {
    setBusy(true); setMsg(null);
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: "array", raw: false });
      const rows: any[] = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: null });
      if (!rows.length) throw new Error("That sheet is empty.");
      const map: any = {}; Object.keys(rows[0]).forEach((k) => (map[norm(k)] = k));
      const need = ["department", "subdepartment", "type", "subtype", "eancode", "commercialname"];
      const missing = need.filter((n) => !map[n]);
      if (missing.length) throw new Error(`Missing columns: ${missing.join(", ")}.`);
      const num = (v: any) => { const n = parseFloat(String(v ?? "").replace(/[^0-9.\-]/g, "")); return isNaN(n) ? null : n; };
      const ean = (v: any) => { // keep barcodes exact — never let xlsx hand back a float in scientific notation
        if (v == null) return "";
        if (typeof v === "number") return v.toLocaleString("fullwide", { useGrouping: false });
        return String(v).trim();
      };
      const parsed: any[] = rows.map((r: any) => ({
        d: +r[map.department], sd: +r[map.subdepartment], t: +r[map.type], st: +r[map.subtype],
        ean: ean(r[map.eancode]), name: String(r[map.commercialname] ?? "").slice(0, 60),
        supplier: String(r[map.suppliername] ?? "—").slice(0, 40), sp: num(r[map.salesprice]),
        margin: num(r[map.margin]), rangeCode: String(r[map.range] ?? ""),
      })).filter((r: any) => r.ean && !isNaN(r.d));
      // Resolve each product to a leaf: its own subtype if that's a leaf, else the type-leaf (stype 0).
      const subLeaves = new Set(state.subtypes.filter((s: any) => !s.leafIsType).map(code));
      const typeLeaves = new Set(state.subtypes.filter((s: any) => s.leafIsType).map((s: any) => `${s.d}/${s.sd}/${s.t}`));
      const resolved: any[] = [];
      let unplaced = 0;
      parsed.forEach((r: any) => {
        if (subLeaves.has(code(r))) resolved.push(r);
        else if (typeLeaves.has(`${r.d}/${r.sd}/${r.t}`)) resolved.push({ ...r, st: 0 });
        else unplaced++;
      });
      const orphans = unplaced;

      // --- COMPARE against the file currently loaded, per subtype ---
      const oldByEan = new Map(state.refs.map((r: any) => [r.ean, r]));
      const newByEan = new Map(resolved.map((r: any) => [r.ean, r]));
      const newEans: any = {};
      const changedSubs = new Set<string>();
      let cameIn = 0, wentOut = 0, priceMoved = 0;
      resolved.forEach((r: any) => {
        const prev: any = oldByEan.get(r.ean);
        if (!prev) { newEans[r.ean] = true; cameIn++; changedSubs.add(code(r)); }
        else if (prev.sp !== r.sp) { priceMoved++; changedSubs.add(code(r)); }
      });
      state.refs.forEach((r: any) => { if (!newByEan.has(r.ean)) { wentOut++; changedSubs.add(code(r)); } });

      const bySub: any = {}; resolved.forEach((r: any) => (bySub[code(r)] ||= []).push(r));
      const sug: any = {}; Object.values(bySub).forEach((l: any) => Object.assign(sug, suggestQuartiles(l)));

      // Keep validations, but any subtype whose products changed drops to "review again".
      const changedSince: any = {};
      changedSubs.forEach((k: string) => { if (state.validated[k]) changedSince[k] = true; });

      set((s: any) => ({
        ...s, refs: resolved, suggested: sug, confirmed: {},
        changedSince, newEans, fileLabel: file.name.replace(/\.(xlsx|xls|csv)$/i, ""),
        loaded: [...new Set(resolved.map((r: any) => r.d))],
        lastCompare: { cameIn, wentOut, priceMoved, changedSubs: changedSubs.size, total: resolved.length },
      }));
      setMsg({ ok: true, text: `Loaded ${resolved.length.toLocaleString()} products. Since the previous file: ${cameIn.toLocaleString()} came in, ${wentOut.toLocaleString()} went out, ${priceMoved.toLocaleString()} changed price. ${changedSubs.size.toLocaleString()} subtypes changed — validated ones among them are flagged “review again.”${orphans ? ` ${orphans.toLocaleString()} rows didn’t match the typology.` : ""}` });
    } catch (e: any) { setMsg({ ok: false, text: e.message }); }
    setBusy(false);
  };

  const exportWork = () => {
    const blob = new Blob([JSON.stringify({ validated: state.validated, fileLabel: state.fileLabel }, null, 2)], { type: "application/json" });
    const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
    a.download = `range-validations-${new Date().toISOString().slice(0, 10)}.json`; a.click();
  };
  const importWork = async (file: any) => {
    try { const j = JSON.parse(await file.text()); set((s: any) => ({ ...s, validated: j.validated || {} })); setMsg({ ok: true, text: `Restored ${Object.keys(j.validated || {}).length} validations.` }); }
    catch { setMsg({ ok: false, text: "That isn’t a validations file this app wrote." }); }
  };

  const c = state.lastCompare as any;
  const valN = Object.keys(state.validated).length;


  return (
    <div className="dash">
      <div className="dashhead"><h1>Data</h1><p className="lede">Current file: <strong>{state.fileLabel}</strong> — {state.refs.length.toLocaleString()} products. Every two weeks, drop the new range file below. The tool compares it to this one, shows what moved, and keeps your validations — flagging only the subtypes that changed.</p></div>

      <div className="panel">
        <div className="ptitle">Load the next range file</div>
        <div className="dstat">
          <Stat label="Products in file" value={state.refs.length.toLocaleString()} />
          <Stat label="Departments" value={Object.keys(RAW.depts).length} sub="all present" />
          <Stat label="Subtypes validated" value={valN.toLocaleString()} tone={valN ? "ok" : null} />
        </div>
        <div className="drop" onClick={() => fileRef.current.click()}>
          <Upload size={18} />
          <div><strong>{busy ? "Comparing…" : "Drop the new range file here (.xlsx or .csv)"}</strong>
            <p>Reads the file directly — no conversion. It’s compared against the current file to find products in, out and re-priced. EAN codes stay exact.</p></div>
        </div>
        <input ref={fileRef} type="file" accept=".xlsx,.xls,.csv" hidden onChange={(e) => e.target.files[0] && onFile(e.target.files[0])} />
        {msg && <div className={cx("msg", msg.ok ? "ok" : "bad")}>{msg.ok ? <Check size={13} /> : <AlertTriangle size={13} />} {msg.text}</div>}
      </div>

      {c && (
        <div className="panel">
          <div className="ptitle">What moved since the last file</div>
          <div className="movegrid">
            <div className="movecell in"><span className="moven">{c.cameIn.toLocaleString()}</span><span className="movel">came in</span></div>
            <div className="movecell out"><span className="moven">{c.wentOut.toLocaleString()}</span><span className="movel">went out</span></div>
            <div className="movecell price"><span className="moven">{c.priceMoved.toLocaleString()}</span><span className="movel">re-priced</span></div>
            <div className="movecell flagc"><span className="moven">{c.changedSubs.toLocaleString()}</span><span className="movel">subtypes to re-validate</span></div>
          </div>
        </div>
      )}

      <div className="panel">
        <div className="ptitle">Validations<span className="phint">this preview keeps them in memory — export before closing the tab</span></div>
        <div className="drow">
          <button className="primary" onClick={exportWork}><Download size={13} /> Export validations</button>
          <label className="ghost filelabel"><Upload size={13} /> Restore<input type="file" accept=".json" hidden onChange={(e) => e.target.files[0] && importWork(e.target.files[0])} /></label>
          <span className="grow" />
          <button className="ghost danger" onClick={reset}><RotateCcw size={13} /> Reset</button>
        </div>
      </div>
    </div>
  );
}

/* ============================================================
   SHELL — three places to be: Department, Overview, Calendar.
   Data lives quietly at the bottom.
   ============================================================ */
export default function App() {
  const [state, setState] = useState(buildState);
  const [view, setView] = useState("dept");
  const [dept, setDept] = useState(1);
  const [query, setQuery] = useState("");
  const [open, setOpen] = useState<any>(null);
  const [expanded, setExpanded] = useState<any>({});
  const { subs, byKey } = useEngine(state);
  const set = useCallback((fn: any) => setState((s: any) => (typeof fn === "function" ? fn(s) : fn)), []);
  const toggle = (k: any) => setExpanded((e: any) => ({ ...e, [k]: !(e[k] ?? !!query.trim()) }));
  const deptName = (RAW.depts as any)[dept];
  const openSub = (key: any) => { setOpen(key); setView("dept"); };
  const jumpTo = (s: any) => { setDept(s.d); setOpen(s.key); setView("dept"); };

  const deptSubs = subs.filter((s: any) => s.d === dept);
  const doneN = deptSubs.filter((s: any) => s.status === "Validated").length;
  const unconf = deptSubs.reduce((a: number, s: any) => a + s.refs.filter((r: any) => !(state as any).confirmed[r.ean]).length, 0);

  const NAV = [{ id: "dept", label: "Department", icon: Boxes }, { id: "over", label: "Overview", icon: LayoutGrid }, { id: "cal", label: "Calendar", icon: CalendarDays }];

  return (
    <div className="app">
      <Styles />
      <aside className="rail">
        <div className="brand"><span className="bmark">40<i>30</i>25<b>5</b></span><span className="btext">Range<br /><em>Construction</em></span></div>
        <nav>
          {NAV.map((n) => (
            <button key={n.id} className={cx("nav", view === n.id && "on")} onClick={() => { setView(n.id); if (n.id !== "dept") setOpen(null); }}>
              <n.icon size={16} /> <span>{n.label}</span>
            </button>
          ))}
          <button className={cx("nav navdata", view === "data" && "on")} onClick={() => { setView("data"); setOpen(null); }}><Database size={15} /> <span>Data</span></button>
        </nav>
        <div className="railfoot"><div className="dl">{daysLeft()}</div><div className="dltext">days to<br /><strong>31 Dec 2027</strong></div></div>
      </aside>

      <main className="main">
        {/* One header, always the same: which department, and a filter. */}
        {(view === "dept" || view === "cal") && !open && (
          <header className="top">
            <label className="deptwrap">
              <span className="deptlabel">Department</span>
              <select className="deptpick" value={dept} onChange={(e) => { setDept(+e.target.value); setOpen(null); }}>
                {Object.entries(RAW.depts).map(([k, v]) => <option key={k} value={k}>{k} · {v}</option>)}
              </select>
            </label>
            {view === "dept" && (
              <div className="searchbox">
                <Search size={14} />
                <input value={query} onChange={(e) => setQuery(e.target.value)} placeholder="Filter this department — a product word or a code" />
                {query && <button onClick={() => setQuery("")} aria-label="clear"><ChevronLeft size={13} /></button>}
              </div>
            )}
          </header>
        )}

        {view === "dept" && (open ? (
          <Construction sub={byKey[open]} deptName={deptName} state={state} set={set} onBack={() => setOpen(null)} />
        ) : (
          <div className="deptview">
            <div className="kpis">
              <Stat label="References" value={deptSubs.reduce((a, s) => a + s.count, 0).toLocaleString()} sub={`across ${deptSubs.length} subtypes`} />
              <Stat label="Subtypes validated" value={doneN} sub={`of ${deptSubs.length}`} tone={doneN ? "ok" : null} />
              <Stat label="Quartiles to confirm" value={unconf.toLocaleString()} tone={unconf ? "warn" : "ok"} />
            </div>
            <Tree subs={subs} dept={dept} query={query} onOpen={openSub} expanded={expanded} toggle={toggle} />
          </div>
        ))}
        {view === "over" && <Overview subs={subs} state={state} />}
        {view === "cal" && (open ? (
          <Construction sub={byKey[open]} deptName={deptName} state={state} set={set} onBack={() => setOpen(null)} />
        ) : (
          <Calendar subs={subs} dept={dept} deptName={deptName} onOpen={(k) => { setOpen(k); }} />
        ))}
        {view === "data" && <DataView state={state} set={set} reset={() => setState(buildState())} />}
      </main>
    </div>
  );
}

/* ============================================================
   STYLES
   ============================================================ */
function Styles() {
  return (
    <style>{`
@import url('https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@600;700;800&family=IBM+Plex+Sans:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500&display=swap');
:root{
  --rail:#0F1720;--rail2:#18232F;--ink:#16202A;--muted:#64748B;--faint:#94A3B8;
  --line:#E3E7EA;--panel:#F7F8F9;
  --q1:#FFE500;--q2:#A6E200;--q3:#00C2F0;--q4:#0B0B0B;
  --short:#1D6FB8;--over:#E8590C;--ok:#0B7A4B;--warn:#B45309;
  --disp:'Barlow Condensed',system-ui,sans-serif;--body:'IBM Plex Sans',system-ui,sans-serif;--mono:'IBM Plex Mono',monospace;
}
*{box-sizing:border-box}
.app{display:flex;min-height:100vh;background:#fff;color:var(--ink);font-family:var(--body);font-size:13px;-webkit-font-smoothing:antialiased}
.grow{flex:1}.muted{color:var(--muted)}.mono{font-family:var(--mono);font-size:11px;letter-spacing:-.02em}
button{font-family:inherit;cursor:pointer;border:0;background:none;color:inherit}
.link{color:var(--short);text-decoration:underline;padding:0}
.mini{font-size:10.5px;color:var(--muted);white-space:nowrap}

/* rail — 3 clear destinations */
.rail{width:190px;flex:0 0 190px;background:var(--rail);color:#CBD5E1;display:flex;flex-direction:column;position:sticky;top:0;height:100vh}
.brand{padding:20px 16px 18px;border-bottom:1px solid #22303F;display:flex;gap:10px;align-items:center}
.bmark{font-family:var(--disp);font-weight:800;font-size:15px;line-height:1;color:var(--q1)}
.bmark i{color:var(--q2);font-style:normal}.bmark b{color:var(--q3)}
.btext{font-family:var(--disp);font-weight:700;font-size:15px;line-height:1.05;color:#fff;text-transform:uppercase;letter-spacing:.02em}
.btext em{font-style:normal;color:var(--faint)}
.rail nav{padding:12px 10px;display:flex;flex-direction:column;gap:3px}
.nav{display:flex;align-items:center;gap:11px;padding:11px 12px;border-radius:7px;font-size:14px;font-weight:500;color:#AEBBC7;text-align:left;width:100%;transition:.12s}
.nav:hover{background:var(--rail2);color:#fff}
.nav.on{background:#fff;color:var(--rail);font-weight:700}
.navdata{margin-top:8px;font-size:12.5px;font-weight:400;color:#7C8B9A;padding:8px 12px}
.navdata.on{color:var(--rail)}
.railfoot{margin-top:auto;padding:16px;border-top:1px solid #22303F;display:flex;gap:10px;align-items:baseline}
.dl{font-family:var(--disp);font-weight:800;font-size:34px;line-height:.9;color:var(--q1)}
.dltext{font-size:10px;line-height:1.3;color:var(--faint)}.dltext strong{color:#E2E8F0}

/* main + header */
.main{flex:1;min-width:0;display:flex;flex-direction:column}
.top{display:flex;gap:14px;align-items:center;padding:14px 24px;border-bottom:1px solid var(--line);position:sticky;top:0;background:rgba(255,255,255,.95);backdrop-filter:blur(6px);z-index:20}
.deptwrap{display:flex;flex-direction:column;gap:1px}
.deptlabel{font-size:9px;text-transform:uppercase;letter-spacing:.08em;color:var(--faint);font-weight:600;padding-left:2px}
.deptpick{font-family:var(--disp);font-weight:700;font-size:22px;text-transform:uppercase;letter-spacing:-.01em;border:0;background:none;padding:0 24px 0 2px;max-width:420px;cursor:pointer;
  appearance:none;background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 24 24' fill='none' stroke='%2316202A' stroke-width='3'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E");background-repeat:no-repeat;background-position:right center}
.searchbox{margin-left:auto;display:flex;align-items:center;gap:8px;background:var(--panel);border:1px solid var(--line);border-radius:7px;padding:8px 11px;width:380px;color:var(--muted)}
.searchbox input{border:0;background:none;outline:none;flex:1;font-family:inherit;font-size:12.5px;color:var(--ink)}

.deptview,.dash,.road,.cal,.construct{padding:20px 24px 64px}
.dashhead h1{font-family:var(--disp);font-weight:700;font-size:30px;text-transform:uppercase;letter-spacing:-.01em;margin:0 0 4px}
.lede{color:var(--muted);font-size:12.5px;margin:0 0 18px;max-width:80ch;line-height:1.5}

/* kpis */
.kpis,.dstat{display:grid;grid-template-columns:repeat(3,1fr);gap:1px;background:var(--line);border:1px solid var(--line);border-radius:7px;overflow:hidden;margin-bottom:16px}
.stat{background:#fff;padding:12px 15px}
.stat-label{font-size:9.5px;text-transform:uppercase;letter-spacing:.07em;color:var(--muted);font-weight:600}
.stat-value{font-family:var(--disp);font-weight:700;font-size:28px;line-height:1.05;margin-top:2px}
.stat-value.t-ok{color:var(--ok)}.stat-value.t-warn{color:var(--over)}
.stat-sub{font-size:10.5px;color:var(--faint);margin-top:1px}

/* quartile bar */
.qbar{display:flex;width:100%;border-radius:2px;overflow:hidden;background:#EEF1F4}
.qbar-empty{width:100%;background:#F1F5F9;border-radius:2px}
.qseg{transition:width .18s}
.trule{position:relative;height:5px;margin-top:1px}
.tmark{position:absolute;top:0;width:1px;height:5px;background:var(--ink);opacity:.45}
.barwrap{width:150px;flex:0 0 150px}.barwrap.sm{width:104px;flex:0 0 104px}
.bigmix{margin:6px 0 14px}

/* tree — lighter */
.tree{border:1px solid var(--line);border-radius:7px;overflow:hidden}
.node{border-bottom:1px solid #F1F4F6}.node:last-child{border-bottom:0}
.row{display:flex;align-items:center;gap:9px;width:100%;text-align:left;padding:9px 14px;transition:.1s}
.row:hover{background:var(--panel)}
.row-sd{background:#FBFCFC}
.row-t{padding-left:30px;border-top:1px solid #F5F7F8}
.rowclick{cursor:pointer}.rowclick .name{font-weight:500}
.row-st{padding-left:52px;border-top:1px solid #F7F9FA;font-size:12.5px}
.name{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:340px}
.name-sd{font-family:var(--disp);font-size:16px;font-weight:700;text-transform:uppercase;letter-spacing:.01em}
.minibar{width:60px;height:5px;background:#E8EDF0;border-radius:3px;overflow:hidden}
.minibar span{display:block;height:100%;background:var(--ok)}
.chev{color:#CBD5E1;flex:0 0 auto}
.refcount{display:inline-flex;flex-direction:column;align-items:flex-end;line-height:1.05;min-width:52px;flex:0 0 auto}
.refcount b{font-family:var(--disp);font-weight:700;font-size:16px;color:var(--ink)}
.refcount em{font-style:normal;font-family:var(--mono);font-size:9px;color:var(--faint)}
.sdrefs{font-family:var(--disp);font-weight:700;font-size:14px;color:var(--ink);letter-spacing:.01em}
.trefs{font-family:var(--mono);font-size:10.5px;color:var(--muted)}
.sdot{font-size:10px;font-weight:600;padding:2px 8px;border-radius:20px;min-width:58px;text-align:center}
.sdot.ok{background:#DCF0E6;color:var(--ok)}.sdot.work{background:#E0F5FC;color:#0785A8}
.sdot.warn2{background:#FDECD8;color:#B45309}
.sdot.todo{background:#F1F5F9;color:var(--muted)}.sdot.none{background:#F8FAFB;color:#B8C2CC}

/* validation bar — the one action on the review page */
.valbar{display:flex;align-items:center;gap:12px;padding:12px 16px;border-radius:8px;margin-bottom:16px;border:1px solid var(--line);background:var(--panel)}
.valbar.done{background:#F0FAF5;border-color:#B7E0C9}
.valbar.flag{background:#FFF7ED;border-color:#FCD9B6}
.valtext{display:flex;align-items:center;gap:9px;font-size:12.5px;color:var(--ink)}
.valbar.done .valtext svg{color:var(--ok)} .valbar.flag .valtext svg{color:var(--over)} .valbar .valtext svg{color:var(--short)}
.validate{display:inline-flex;align-items:center;gap:7px;background:var(--ok);color:#fff;font-weight:700;font-size:13px;padding:10px 16px;border-radius:7px;transition:.12s}
.validate:hover{background:#0A6A41}
.valnote{display:flex;align-items:center;gap:6px}
.valnote input{border:1px solid var(--line);border-radius:6px;padding:8px 10px;font-family:inherit;font-size:12px;width:280px}
.valnote input:focus{outline:2px solid var(--short);outline-offset:-1px;border-color:var(--short)}

/* movement grid on Data */
.movegrid{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}
.movecell{border:1px solid var(--line);border-radius:8px;padding:14px;display:flex;flex-direction:column;gap:2px}
.movecell.in{background:#EFF6FF;border-color:#BFDBFE} .movecell.out{background:#FEF2F2;border-color:#FECACA}
.movecell.price{background:#FFFBEB;border-color:#FDE68A} .movecell.flagc{background:#F0FAF5;border-color:#B7E0C9}
.moven{font-family:var(--disp);font-weight:800;font-size:30px;line-height:1}
.movecell.in .moven{color:#1D4ED8}.movecell.out .moven{color:#B91C1C}.movecell.price .moven{color:#B45309}.movecell.flagc .moven{color:var(--ok)}
.movel{font-size:11px;color:var(--muted);font-weight:500}

/* readonly product cards + new tag */
.card.readonly{cursor:default}
.card.readonly:hover{border-color:var(--line);box-shadow:none}
.card.isnew{border-color:#93C5FD;background:#F5FAFF}
.newtag{font-size:8.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:#fff;background:#1D4ED8;padding:1px 5px;border-radius:3px;margin-left:6px;vertical-align:1px}
.cardflag{display:flex;align-items:center;gap:4px;font-size:9.5px;color:var(--over);margin-top:5px}

/* validation summary block */
.valsummary{display:flex;align-items:baseline;gap:9px;margin-top:14px;padding-top:12px;border-top:1px solid var(--line)}
.valbig{font-family:var(--disp);font-weight:800;font-size:32px;color:var(--ok);line-height:1}
.vallab{font-size:11.5px;color:var(--muted)}
.empty{padding:40px;text-align:center;color:var(--muted);border:1px dashed var(--line);border-radius:7px}
.empty code{font-family:var(--mono);background:var(--panel);padding:1px 5px;border-radius:3px}

/* pills */
.pill{font-size:9.5px;font-weight:600;padding:2px 7px;border-radius:3px;white-space:nowrap;letter-spacing:.02em}
.pill-core{background:#0B7A4B;color:#fff}.pill-p1{background:#DDEAE3;color:#2C5D48}
.pill-p2{background:#EEF1F4;color:#5A6672}.pill-exit{background:#FBE4DA;color:#9C4221}
.pill-grey{background:var(--panel);color:var(--muted);border:1px solid var(--line)}
.pill-ok{background:#DCF0E6;color:var(--ok)}.pill-warn{background:#FDECD8;color:var(--warn)}
.pill-sug{background:#F1F5F9;color:var(--faint);border:1px dashed #CBD5E1}

/* notice */
.notice{display:flex;gap:10px;padding:13px 15px;background:#F0F9FF;border:1px solid #BAE6FD;border-radius:7px;margin-bottom:16px;color:#0C4A6E}
.notice p{margin:3px 0 0;font-size:11.5px;color:#0369A1;line-height:1.5}

/* construction — big back bar */
.backbar{display:flex;align-items:center;gap:9px;font-family:var(--disp);font-weight:700;font-size:18px;text-transform:uppercase;letter-spacing:.02em;color:var(--ink);
  background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:11px 16px;width:100%;margin-bottom:16px;transition:.12s}
.backbar:hover{background:#EEF2F4;border-color:#CBD5E1;gap:12px}
.backbar svg{color:var(--muted)}
.chead{display:flex;align-items:flex-start;gap:16px;margin-bottom:16px}
.ctitle{font-family:var(--disp);font-weight:700;font-size:28px;text-transform:uppercase;letter-spacing:-.01em;margin:0}
.csub{font-size:11.5px;color:var(--muted);margin-top:2px}
.chips{display:flex;gap:6px;margin-left:auto;flex-wrap:wrap;padding-top:4px}
.cstrip{display:grid;grid-template-columns:1fr 1fr 1fr 2fr;gap:1px;background:var(--line);border:1px solid var(--line);border-radius:7px;overflow:hidden;margin-bottom:14px}
.mixnow{background:#fff;padding:12px 15px}
.howto{display:flex;align-items:center;gap:7px;font-size:11.5px;color:var(--muted);background:var(--panel);border-radius:6px;padding:8px 12px;margin:0 0 16px}
.howto svg{color:var(--short);flex:0 0 auto}

/* board */
.board{display:grid;grid-template-columns:repeat(4,1fr);gap:11px}
.col{border:1px solid var(--line);border-radius:8px;overflow:hidden;background:#FCFDFD;transition:.12s;display:flex;flex-direction:column}
.col.over{border-color:var(--short);box-shadow:0 0 0 3px rgba(29,111,184,.16);background:#F7FBFF}
.colhead{padding:10px 13px;display:flex;align-items:baseline;gap:8px}
.qnum{font-family:var(--disp);font-weight:800;font-size:24px;line-height:.9}
.qname{font-size:12px;font-weight:600}
.qtarget{font-family:var(--mono);font-size:10px;opacity:.72;margin-left:auto}
.gapbadge{font-family:var(--disp);font-weight:700;font-size:12px;letter-spacing:.04em;text-transform:uppercase;padding:5px 13px;border-bottom:1px solid var(--line)}
.gapbadge.short{background:#EFF6FF;color:var(--short)}.gapbadge.overq{background:#FFF4ED;color:var(--over)}.gapbadge.bal{background:#F0FAF5;color:var(--ok)}
.cards{padding:9px;display:flex;flex-direction:column;gap:7px;min-height:130px}
.card{background:#fff;border:1px solid var(--line);border-radius:6px;padding:8px 9px;cursor:grab;transition:.1s}
.card:hover{border-color:#B8C4CE;box-shadow:0 1px 3px rgba(15,23,32,.08)}
.card:active{cursor:grabbing}
.card.sug{border-style:dashed;background:#FDFDFE}
.cname{font-size:11px;font-weight:600;line-height:1.3;margin-bottom:3px}
.cmeta{display:flex;align-items:center;gap:5px;font-size:9.5px;color:var(--muted)}
.csup{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:110px}
.cprice{font-family:var(--mono);color:var(--ink);font-weight:500}
.ctags{display:flex;align-items:center;gap:5px;margin-top:6px}
.flag{color:var(--over);display:flex}
.tick{width:19px;height:19px;display:flex;align-items:center;justify-content:center;border:1px solid var(--line);border-radius:4px;color:var(--muted);margin-left:auto}
.tick:hover{background:var(--ok);color:#fff;border-color:var(--ok)}
.colempty{text-align:center;font-size:10px;color:#CBD5E1;padding:14px}

/* panels + overview */
.panel{border:1px solid var(--line);border-radius:7px;padding:13px 15px;margin-bottom:14px;background:#fff}
.ptitle{font-family:var(--disp);font-weight:700;font-size:15px;text-transform:uppercase;letter-spacing:.03em;display:flex;align-items:baseline;gap:9px;margin-bottom:9px}
.phint{font-family:var(--body);font-weight:400;font-size:10.5px;text-transform:none;letter-spacing:0;color:var(--muted)}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
.excep{border:1px solid var(--line);border-left:3px solid var(--over);border-radius:7px;padding:13px 15px;margin-bottom:14px}
.exrow{display:flex;align-items:baseline;gap:11px;padding:5px 0;border-bottom:1px solid #F5F7F8}
.exrow:last-child{border-bottom:0}
.exn{font-family:var(--disp);font-weight:800;font-size:23px;min-width:46px;text-align:right;line-height:1}
.exrow.warn .exn{color:var(--over)}.exrow.info .exn{color:var(--faint)}
.extext{font-size:12.5px}.extext em{font-style:normal;color:var(--faint)}
.mixtable{display:flex;flex-direction:column}
.mixrow{display:flex;align-items:center;gap:8px;padding:5px 0;border-bottom:1px solid #F5F7F8;font-size:11.5px}
.qdot{width:10px;height:10px;border-radius:2px;border:.5px solid rgba(0,0,0,.2)}
.qlab{font-family:var(--disp);font-weight:700;font-size:14px;min-width:22px}
.qname2{color:var(--muted)}.qact{font-family:var(--mono);font-weight:500}
.qtgt{font-size:10px;color:var(--faint);min-width:64px;text-align:right}
.qgap{font-family:var(--mono);font-size:10.5px;min-width:36px;text-align:right}
.qgap.short{color:var(--short)}.qgap.overq{color:var(--over)}.qgap.bal{color:var(--ok)}
.q12{margin-top:9px;padding-top:9px;border-top:1px solid var(--line);font-size:11.5px}.q12 em{font-style:normal;color:var(--muted)}
.funnel{display:flex;flex-direction:column;gap:6px}
.frow{display:flex;align-items:center;gap:10px;font-size:11px}
.flab{min-width:110px;color:var(--muted)}
.fbar{flex:1;height:12px;background:#F1F5F9;border-radius:3px;overflow:hidden}.fbar span{display:block;height:100%;transition:width .3s}
.fn{font-family:var(--mono);font-size:10.5px;min-width:84px;text-align:right}
.confbig{display:flex;align-items:center;gap:10px}
.heat{width:100%;border-collapse:collapse;font-size:10.5px}
.heat th{font-family:var(--mono);font-size:9px;color:var(--muted);padding:3px;font-weight:400}
.heat .hd{font-family:var(--mono);color:var(--faint);width:18px}
.heat .hn{white-space:nowrap;padding-right:10px;font-size:11px}
.hcell{text-align:center;padding:5px 3px;border:1px solid #fff;border-radius:2px;font-family:var(--mono);font-size:10px;font-weight:500}
.hnone{color:#CBD5E1;background:#FAFBFC}

/* CALENDAR */
.callegend{display:flex;align-items:center;gap:16px;font-size:10.5px;color:var(--muted);margin-bottom:16px;flex-wrap:wrap}
.callegend i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:5px;vertical-align:-1px}
.legnow .nowdot{width:10px;height:10px;border-radius:50%;background:#fff;border:2px solid var(--short)}
.calyear{margin-bottom:22px}
.calyearhead{font-family:var(--disp);font-weight:800;font-size:22px;letter-spacing:.02em;margin-bottom:8px;display:flex;align-items:baseline;gap:12px}
.wall{font-family:var(--body);font-weight:600;font-size:10.5px;color:var(--over);background:#FFF4ED;border:1px solid #FCD9C4;padding:2px 9px;border-radius:20px;text-transform:uppercase;letter-spacing:.04em}
.calgrid{display:grid;grid-template-columns:64px repeat(5,1fr);gap:5px}
.calcorner{}
.calwk{font-size:9px;text-transform:uppercase;letter-spacing:.06em;color:var(--faint);text-align:center;font-weight:600;padding-bottom:2px}
.calmonth{font-family:var(--disp);font-weight:700;font-size:15px;text-transform:uppercase;color:var(--ink);display:flex;align-items:center;height:46px}
.calcell{height:46px;border-radius:6px;border:1px solid var(--line);background:#FCFDFD;display:flex;align-items:center;justify-content:center;position:relative;transition:.1s}
.calcell.calnil{background:transparent;border:0}
.calcell.calempty{background:#FAFBFC;border-style:dashed;border-color:#EEF1F4}
.calcell.calhas{background:#fff;border-left:4px solid var(--tc);cursor:pointer}
.calcell.calhas:hover{box-shadow:0 2px 8px rgba(15,23,32,.1);transform:translateY(-1px)}
.calcell.calsel{outline:2px solid var(--rail);outline-offset:1px}
.calcell.calnow{box-shadow:0 0 0 2px var(--short)}
.calcell.callast{border-color:var(--over);border-width:2px}
.caln{font-family:var(--disp);font-weight:800;font-size:20px;color:var(--ink)}
.weekpanel .wlist{max-height:none}
.wlist{display:flex;flex-direction:column;max-height:440px;overflow:auto}
.wrow{display:flex;align-items:center;gap:10px;padding:8px 5px;border-bottom:1px solid #F5F7F8;text-align:left;width:100%}
.wrow:hover{background:var(--panel)}
.wname{font-size:12px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:220px}
.wtype{font-size:10.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:150px}

/* data */
.drop{display:flex;gap:12px;align-items:flex-start;border:1.5px dashed #CBD5E1;border-radius:7px;padding:15px;cursor:pointer;color:var(--muted);transition:.12s}
.drop:hover{border-color:var(--short);background:#F7FBFF;color:var(--short)}
.drop strong{color:var(--ink);font-size:12.5px;display:block}
.drop p{margin:3px 0 0;font-size:11px;line-height:1.5;color:var(--muted);max-width:70ch}
.msg{display:flex;align-items:flex-start;gap:6px;margin-top:10px;font-size:11.5px;padding:8px 10px;border-radius:5px;line-height:1.45}
.msg.ok{background:#F0FAF5;color:var(--ok)}.msg.bad{background:#FEF2F2;color:#B91C1C}
.drow{display:flex;gap:8px;align-items:center}
.primary{background:var(--rail);color:#fff;padding:8px 14px;border-radius:6px;font-size:12px;font-weight:600;display:inline-flex;align-items:center;gap:6px}
.ghost{border:1px solid var(--line);padding:8px 14px;border-radius:6px;font-size:12px;display:inline-flex;align-items:center;gap:6px;cursor:pointer}
.ghost:hover{background:var(--panel)}.ghost.danger:hover{background:#FEF2F2;color:#B91C1C;border-color:#FCA5A5}

@media(max-width:1080px){.grid2{grid-template-columns:1fr}.board{grid-template-columns:1fr 1fr}.cstrip{grid-template-columns:1fr 1fr}.kpis,.dstat{grid-template-columns:1fr}.calgrid{grid-template-columns:52px repeat(5,1fr)}}
@media(prefers-reduced-motion:reduce){*{transition:none!important}}
:focus-visible{outline:2px solid var(--short);outline-offset:2px}
`}</style>
  );
}
