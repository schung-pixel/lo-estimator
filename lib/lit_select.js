/* 벤치마크 문헌 자동 선택(설계서 '벤치마크 문헌 자동 선택'). 브라우저와 Node 겸용.
   규칙은 순서대로 적용하고 앞 규칙에서 우열이 갈리면 뒤 규칙은 보지 않는다(가중 점수 없음). */
(function (root) {
  "use strict";
  const isNode = typeof module !== "undefined" && module.exports;
  const B = isNode ? require("../data/bench.js") : root.LO_BENCH;

  const TRANS = ["", "1상→2상", "2상→3상", "3상→허가 신청", "허가 신청→승인"]; // 엔진 단계 k(1~4)의 전이
  const DUR_STAGE = ["전임상", "1상", "2상", "3상", "허가 신청"];
  const BASE_SEG = new Set(["", "전체", "All", "전체 적응증(All)"]);
  // rNPV 계산기 치료영역 → 벤치마크 DB 적응증 표준값 [세부, 치료영역]
  const TA_MAP = {
    "항암-고형암": ["종양: 고형암", "종양"], "항암-혈액암": ["종양: 혈액암", "종양"], "항암-면역항암(IO)": ["종양: 면역항암", "종양"], "항암-전체": [null, "종양"],
    자가면역: [null, "자가면역, 염증"], 신경질환: ["신경", "중추신경(신경, 정신)"], 정신질환: ["정신", "중추신경(신경, 정신)"],
    대사질환: ["대사", "내분비, 대사"], 내분비: ["내분비", "내분비, 대사"], 심혈관: [null, "심혈관"], 감염질환: [null, "감염"], 안과: [null, "안과"],
    호흡기: [null, "호흡기"], 혈액질환: [null, "혈액(비종양)"], 알레르기: [null, "알레르기"], "소화기(비IBD)": [null, "소화기"], 비뇨기: [null, "비뇨생식"],
  };
  const LEVEL_NAME = ["세부 적응증군", "치료영역", "전체"];

  function srcName(id) {
    const m = String(id).match(/^([A-Z_]+?)(\d{4})?$/);
    if (!m) return id;
    const w = m[1].replace(/_/g, " ");
    const ACR = ["BIO", "ASPE", "HHS", "IQVIA", "KDDF", "BCG", "PWC", "LEK", "DDT", "KHIDI", "GLOBALDATA", "BTG"];
    const nm = ACR.includes(w) ? (w === "GLOBALDATA" ? "GlobalData" : w === "PWC" ? "PwC" : w) : w.split(" ").map((x) => x.charAt(0) + x.slice(1).toLowerCase()).join(" ");
    return m[2] ? nm + " " + m[2] : nm;
  }
  // 받침 유무로 조사 선택(숫자로 끝나는 문헌명 대응)
  function josa(word, a, b) {
    const ch = String(word).trim().slice(-1);
    const digit = { 0: 1, 1: 1, 2: 0, 3: 1, 4: 0, 5: 0, 6: 1, 7: 1, 8: 1, 9: 0 };
    let has;
    if (ch in digit) has = !!digit[ch];
    else if (/[가-힣]/.test(ch)) has = (ch.charCodeAt(0) - 0xac00) % 28 !== 0;
    else has = /[lmnr]/i.test(ch);
    return word + (has ? a : b);
  }
  const natRank = (nat) => {
    if (/2차 인용/.test(nat)) return 3;
    if (/^파생/.test(nat)) return 2;
    if (/판독|추정|근사/.test(nat)) return 1;
    return 0;
  };
  const natName = ["원문값", "그림 판독값 또는 추정값", "파생값", "2차 인용"];
  const isModel = (nat) => /모델 가정치|가상 사례/.test(nat);
  const fmtN = (n) => n == null ? "미기재" : n.toLocaleString("en-US") + "건";

  function ctxLevel(row, ta) {
    const map = TA_MAP[ta] || [null, null];
    if (map[0] && row.ind === map[0]) return 0;
    if (map[1] && row.ind === map[1]) return 1;
    if (row.ind === "전체") return 2;
    return null; // 다른 치료영역
  }
  // 표본 30건 미만은 한 단계 넓은 범주로 취급
  const effLevel = (row, ta) => { const l = ctxLevel(row, ta); if (l == null) return null; return row.n != null && row.n < 30 ? Math.min(2, l + 1) : l; };

  function rowsFor(slot, key) {
    const ms = new Set(B.slots[slot]);
    return B.rows.filter((r) => ms.has(r.m) && r.st === key && BASE_SEG.has(r.seg) && !r.mod && r.st_type === "point");
  }
  function durRows(k) {
    const keyT = TRANS[k], keyP = DUR_STAGE[k];
    return B.rows.filter((r) => B.slots.dur.includes(r.m) && (r.st === keyT || r.st === keyP) && BASE_SEG.has(r.seg) && !r.mod && r.st_type === "point" && /년|개월|month|year/.test(r.u))
      .map((r) => ({ ...r, v: /개월|month/.test(r.u) ? r.v / 12 : r.v, u: "년" }));
  }

  // 문헌 단위 후보 만들기: 같은 문헌의 행 가운데 맥락, 성격, 표본 순으로 대표 행 하나
  function bySource(rows, ta) {
    const g = {};
    rows.forEach((r) => {
      const lv = effLevel(r, ta);
      if (lv == null) return;
      const c = { row: r, src: r.src, name: srcName(r.src), level: lv, rawLevel: ctxLevel(r, ta), nat: natRank(r.nat), model: isModel(r.nat), end: r.end, n: r.n, cited: B.cited.includes(r.src) };
      const o = g[r.src];
      if (!o || c.level < o.level || (c.level === o.level && (c.nat < o.nat || (c.nat === o.nat && (c.n || 0) > (o.n || 0))))) g[r.src] = c;
    });
    return Object.values(g);
  }

  function rules(audit) {
    const R = [
      { key: "elig", cmp: (a, b) => (a.model ? 1 : 0) - (b.model ? 1 : 0) },
      { key: "method", cmp: (a, b) => (a.cover ? 0 : 1) - (b.cover ? 0 : 1) },
      { key: "ctx", cmp: (a, b) => a.level - b.level || (a.n == null ? 1 : 0) - (b.n == null ? 1 : 0) },
      { key: "nat", cmp: (a, b) => a.nat - b.nat },
      { key: "recent", cmp: (a, b) => (b.end || 0) - (a.end || 0) },
      { key: "n", cmp: (a, b) => (b.n || 0) - (a.n || 0) },
      { key: "cite", cmp: (a, b) => (a.cited ? 0 : 1) - (b.cited ? 0 : 1) },
    ];
    if (audit) { const c = R.pop(); R.splice(3, 0, c); }
    return R;
  }
  const decisive = (a, b, R) => { for (const r of R) { if (r.cmp(a, b) !== 0) return r.key; } return null; };

  function ctxPhrase(c, ta) {
    const map = TA_MAP[ta] || [];
    if (c.rawLevel === 0) return String(map[0]).replace(/^종양: /, "") + " 세부 구분이 일치하고";
    if (c.rawLevel === 1) return String(map[1]) + " 치료영역이 일치하고";
    return "전체 평균 값이고";
  }
  function why(win, other, key) {
    switch (key) {
      case "elig": return josa(other.name, "은", "는") + " 모델 가정치나 가상 사례 값입니다";
      case "method": return josa(other.name, "은", "는") + " 전 단계 값이 없어 한 문헌으로 단계를 맞출 수 없습니다";
      case "ctx": return other.level > win.level ? other.name + "보다 맥락 일치 수준이 높습니다(" + LEVEL_NAME[win.level] + " 대 " + LEVEL_NAME[other.level] + ")" : "같은 수준의 " + other.name + "와 달리 표본 수가 적혀 있습니다";
      case "nat": return "같은 조건의 " + josa(other.name, "은", "는") + " " + natName[other.nat] + "입니다";
      case "recent": return "같은 조건의 " + other.name + "보다 자료 기간이 최근(" + win.row.per + ")입니다";
      case "n": return "같은 조건의 " + other.name + "보다 표본이 큽니다";
      case "cite": return "국내 증권신고서 인용 실적이 있습니다";
      default: return "다른 후보와 조건이 같아 먼저 정렬된 값을 썼습니다";
    }
  }
  function loseWhy(c, win, key) {
    switch (key) {
      case "elig": return "모델 가정치나 가상 사례 값이라 다른 후보가 있을 때 쓰지 않음";
      case "method": return "전 단계 값이 없어 방법론 일관성에서 제외";
      case "ctx": return LEVEL_NAME[c.level] + " 수준이라 맥락 일치에서 밀림";
      case "nat": return natName[c.nat] + "이라 값의 성격에서 밀림";
      case "recent": return "일치 수준과 값의 성격은 같고 자료 기간이 더 이름";
      case "n": return "다른 조건은 같고 표본이 더 작음";
      case "cite": return "다른 조건은 같고 증권신고서 인용 실적이 없음";
      default: return "동순위";
    }
  }

  /* slot: 'pos' | 'dur', k: 엔진 단계(1~4, dur 은 0~4), ta: rNPV 치료영역, audit: 심사 대응 모드 */
  function select(slot, k, ta, audit) {
    let rows, cover;
    if (slot === "pos") {
      rows = rowsFor("pos", TRANS[k]);
      const need = [1, 2, 3, 4].map((j) => TRANS[j]);
      const all = B.rows.filter((r) => B.slots.pos.includes(r.m) && BASE_SEG.has(r.seg) && !r.mod && r.st_type === "point");
      cover = (src) => need.every((st) => all.some((r) => r.src === src && r.st === st && ctxLevel(r, ta) != null));
    } else {
      rows = durRows(k);
      cover = () => true;
    }
    const cands = bySource(rows, ta).map((c) => ({ ...c, cover: cover(c.src) }));
    const R = rules(audit);
    cands.sort((a, b) => { for (const r of R) { const v = r.cmp(a, b); if (v) return v; } return 0; });
    if (!cands.length) return null;
    const win = cands[0], second = cands[1];
    const key = second ? decisive(win, second, R) : null;
    const lead = josa(win.name, "을", "를") + " 선택했습니다.";
    const body = ctxPhrase(win, ta) + " 표본이 " + fmtN(win.n) + (second ? "이며, " + why(win, second, key) + "." : "입니다.");
    const reason = lead + " " + body;
    const table = cands.slice(0, 6).map((c, i) => ({
      role: i === 0 ? "선택" : i === 1 ? "차순위" : "제외", src: c.name, id: c.row.id, value: c.row.v, n: c.n, period: c.row.per, nature: c.row.nat,
      level: LEVEL_NAME[c.level], judge: i === 0 ? [ctxPhrase(c, ta).replace(/하고$|이고$/, ""), natName[c.nat], key === "recent" ? "자료 기간이 가장 최근" : ""].filter(Boolean).join(", ") : loseWhy(c, win, decisive(win, c, R)),
    }));
    return { slot, k, key: slot === "pos" ? TRANS[k] : DUR_STAGE[k], selected: win.row, name: win.name, reason, decisiveRule: key, table, audit: !!audit, nCand: cands.length };
  }

  /* 선택 결과를 엔진 직접 입력 자리(posOv, durOv)로 바꾼다. 내장값과 같으면 비워 둔다.
     성공확률은 엔진과 같은 계수(posCoef)를 곱하고 상한 0.99, 전임상과 허가심사에는 계수 미적용. */
  // PoS 출처 지정(신고서 관행: 전임상 자산에 Paul 2010, Takebe 2018 인용). 문헌의 단계 표기가 다르면 아래 대응표로 찾음
  const FORCE_KEY = { PAUL2010: ["전임상", "1상", "2상", "3상", "허가 신청→출시"], TAKEBE2018: ["전임상→1상"].concat(TRANS.slice(1)) };
  const FORCE_NAME = { BIO2021: "BIO 2021", PAUL2010: "Paul 2010(모델 가정치)", TAKEBE2018: "Takebe 2018(미국 학계 기원 약물)" };
  function forced(k, ta, src) {
    const key = (FORCE_KEY[src] || TRANS)[k];
    const rows = B.rows.filter((r) => r.src === src && B.slots.pos.includes(r.m) && r.st === key && BASE_SEG.has(r.seg) && !r.mod && r.st_type === "point");
    if (!rows.length) return null;
    const lv = (r) => { const l = ctxLevel(r, ta); return l == null ? 9 : l; };
    rows.sort((a, b) => lv(a) - lv(b) || (b.n || 0) - (a.n || 0));
    const w = rows[0];
    return { slot: "pos", k, key: TRANS[k], selected: w, name: srcName(src), reason: josa(FORCE_NAME[src] || srcName(src), "을", "를") + " 사용자가 지정했습니다(" + w.st + ", " + (w.loc || "") + ").", decisiveRule: "user", table: [{ role: "지정", src: srcName(src), id: w.id, value: w.v, n: w.n, period: w.per, nature: w.nat, level: LEVEL_NAME[Math.min(2, lv(w))] || "", judge: "사용자 지정" }], audit: false, nCand: 1, forced: true };
  }
  // 엔진과 같은 계수 규칙(rnpv_engine.js phases): 모달리티 계수가 1 미만이면 그 하향 계수, 1 이상이면 max(모달리티, 바이오마커). 전임상과 허가심사는 1
  const posCoef = (p, k) => (k === 0 || k === 4 ? 1 : p.C < 1 ? p.C : Math.max(p.C, p.D));
  // PoS 문헌 고정만(자동 선택 없음): 직접 입력하지 않은 칸에 지정 문헌 값 × 엔진 계수. rNPV 앱과 다적응증 추가 적응증에서 사용
  function fixedPos(S, D, E, src) {
    const posOv = [null, null, null, null, null], label = [null, null, null, null, null], picks = [];
    if (!src || !FORCE_KEY[src] && src !== "BIO2021") return null;
    const Z = JSON.parse(JSON.stringify(S)); Z.posOv = [null, null, null, null, null]; delete Z.addInd;
    const e = E.compute(Z, D, { noMulti: true });
    for (let k = 0; k <= 4; k++) {
      const s = forced(k, S.ta, src);
      picks[k] = s;
      if (!s) continue;
      const p = e.phases[k], c = posCoef(p, k);
      posOv[k] = Math.min(0.99, s.selected.v * c);
      label[k] = srcName(src) + " " + s.selected.st + " " + (Math.round(s.selected.v * 1000) / 10) + "%" + (c !== 1 ? " × 계수 " + (Math.round(c * 100) / 100) : "") + " (" + s.selected.ind + ", " + s.selected.id + ")";
    }
    return { posOv, label, picks };
  }
  function toOverrides(S, D, E, audit, posSrc) {
    const e = E.compute(S, D);
    const posOv = [null, null, null, null, null], durOv = [null, null, null, null, null], picks = { pos: [], dur: [] };
    for (let k = posSrc ? 0 : 1; k <= 4; k++) { // 출처 지정 시에는 전임상 PoS도 그 문헌 값으로
      const s = (posSrc && forced(k, S.ta, posSrc)) || (k > 0 ? select("pos", k, S.ta, audit) : null);
      picks.pos[k] = s;
      if (!s) continue;
      const p = e.phases[k];
      if (Math.abs(s.selected.v - p.B) > 1e-9) {
        posOv[k] = Math.min(0.99, s.selected.v * posCoef(p, k));
      }
    }
    for (let k = 1; k <= 4; k++) {
      const s = select("dur", k, S.ta, audit);
      picks.dur[k] = s;
      if (s && Math.abs(s.selected.v - e.phases[k].H) > 1e-9) durOv[k] = s.selected.v;
    }
    return { posOv, durOv, picks };
  }

  // 단순 후보 목록(로열티, 선급금 비중, 가치 배분, 출시 곡선, 할인율)
  const candidates = (slot) => B.rows.filter((r) => B.slots[slot].includes(r.m)).map((r) => ({ ...r, name: srcName(r.src) }));

  const api = { select, toOverrides, fixedPos, posCoef, FORCE_KEY, FORCE_NAME, candidates, srcName, josa, TA_MAP, TRANS, meta: B.meta, sources: B.sources };
  if (isNode) module.exports = api; else root.LIT = api;
})(typeof window !== "undefined" ? window : globalThis);
