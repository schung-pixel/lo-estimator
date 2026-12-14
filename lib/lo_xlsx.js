// 기술이전 추정 제출용 엑셀: rNPV 통합문서(기술이전 시점 자산, 세전)에 체결 시점, 유사 거래, 계약 조건, 배분율 판정, 수취 일정, 손익 시트를 앞에 붙인다.
// 시장 조건 구성, 배분율, 가치 기준 조건, 수취 일정, 손익은 셀 수식으로 잇고, 반복 계산(내재 피크매출)과 표본 선정 규칙은 앱 계산값으로 넣는다.
(function (root) {
  "use strict";
  const isNode = typeof module !== "undefined" && module.exports;
  const RX = isNode ? require("./rnpv_xlsx.js") : root.RNPV_XLSX;
  const XW = isNode ? require("./xlsx_core.js") : root.XLSXW;
  const { col } = XW;
  const has = (x) => x !== null && x !== undefined && x !== "";
  const clone = (x) => JSON.parse(JSON.stringify(x));
  const PRE = ["기술이전 요약", "체결 시점", "유사 거래", "계약 조건", "배분율 판정", "격차 분해", "추가 적응증", "수취 일정", "손익", "공모가 연결", "기술이전 계산방법"];

  /* LR: LO.run 결과(앱의 LR, opts와 S 포함), E: RNPV 엔진, D: RNPV_DATA, DEALS_META: LO_DEALS.meta, BENCH: LO_BENCH(출처), meta: { dateStr, appVer, date, noCache, warnings, lit } */
  function prepare(LR, E, D) {
    const o = LR.opts, tm = LR.timing;
    const S = clone(LR.S);
    if (o.exUplift) { const b = E.compute(S, D); for (const rg of E.REGIONS) S.reg[rg].peak = b.reg[rg].peak * (1 + o.exUplift); }
    const X = clone(S);
    X.stage = E.PHASES[tm.engStage]; X.progress = tm.engProgress; X.baseYear = S.baseYear + tm.T; X.tax = 0;
    const t = LR.market.terms;
    X.lic = { upfront: t.up, academic: o.academic || 0, royEndOv: o.royEnd == null ? null : o.royEnd, ms: t.ms.slice(), sms: t.sms.map((x) => x.slice()), tiers: t.tiers.map((x) => x.slice()) };
    return { S, X, R: E.compute(X, D) };
  }

  function build(LR, E, D, DEALS_META, BENCH, meta) {
    meta = meta || {};
    const { S, X, R } = prepare(LR, E, D);
    const o = LR.opts, tm = LR.timing, c = LR.comps, mk = LR.market.terms, set = LR.settings;
    const NEU = meta.NEU[mk.comp], PH = E.PHASES;
    const cite = (id) => { const s = BENCH && BENCH.sources && BENCH.sources[id]; return s ? `${s.authors} (${s.year}). ${s.title}. ${s.pub}${s.doi ? ". doi:" + s.doi : ""}` : id; };
    const q = (n) => "'" + n + "'!";
    const TMs = q("체결 시점"), CPs = q("유사 거래"), CTs = q("계약 조건"), THs = q("배분율 판정"), SCs = q("수취 일정");
    const A$ = (ref) => ref.replace(/^([A-Z]+)(\d+)$/, "$$$1$$$2");
    const TMc = (ref) => TMs + A$(ref), CTc = (ref) => CTs + A$(ref), THc = (ref) => THs + A$(ref);

    // 유사 거래 표 위치
    const smp = c.sample.slice().sort((a, b) => b.date.localeCompare(a.date));
    const CP0 = 14, CP1 = CP0 + smp.length - 1;
    const roy = c.roy, RY0 = CP1 + 5, RY1 = RY0 + roy.deals.length - 1;
    // 계약 조건 행
    const CT = { qUp: 5, qTot: 6, upMode: 7, btg: 17, level: 8, li: 9, up: 10, tot: 11, msTot: 12, r0: 14, n0: 20, maxRev: 29, sm0: 31, cut0: 36, acad: 40, royEnd: 41 };
    // 체결 시점 행
    const TM = { T: 15, base: 16, year: 17, label: 18, fast: 19, slow: 20, lf: 21, ls: 22, P: 31, ss: 33, engStage: 34, engProg: 35, devR: 37, devN: 38 };

    const inLink = {
      baseYear: { f: TMc("C" + TM.year), desc: "체결 시점 시트의 체결 연도(현재 기준연도 + 체결까지 기간, 소수 연도: 예 2027.87 = 2027년 11월경). 모든 시점 t는 체결 시점 기준" },
      stage: { f: TMc("C" + TM.engStage), desc: "체결 시점의 엔진 단계 번호(체결 시점 시트)" },
      progress: { f: TMc("C" + TM.engProg), desc: "체결 시점의 단계 진행률(체결 시점 시트)" },
      tax: { where: "고정", desc: "배분율을 세전으로 비교하기 위해 자산 모델의 법인세율은 0%로 둠. 손익 시트의 법인세율은 따로 입력" },
      upfront: { f: CTc("C" + CT.up), desc: "계약 조건 시트(유사 거래 분위 또는 총액 × Venture Valuation 단계 비중)" },
      academic: { f: CTc("C" + CT.acad), desc: "계약 조건 시트" },
      royEnd: { f: `IF(${CTc("C" + CT.royEnd)}="","",${CTc("C" + CT.royEnd)})`, desc: "계약 조건 시트. 비우면 지역별 LOE 연도에 종료" },
    };
    for (let i = 0; i < 6; i++) inLink["ms" + i] = { f: CTc("E" + (CT.n0 + (i < 5 ? i : 6))), desc: "계약 조건 시트의 Neuendorf 2023 구성비 배분" };
    for (let i = 0; i < 3; i++) { inLink["smTh" + i] = { f: CTc("E" + (CT.sm0 + i)), desc: "계약 조건 시트" }; inLink["smAmt" + i] = { f: CTc("G" + (CT.sm0 + i)), desc: "계약 조건 시트" }; inLink["tRate" + i] = { f: CTc("C" + (CT.r0 + i)), desc: "계약 조건 시트(유사 거래 로열티)" }; }
    for (let i = 0; i < 2; i++) inLink["tCap" + i] = { f: CTc("E" + (CT.cut0 + i)), desc: "계약 조건 시트" };

    const hook = (h) => {
      const { sh, st, F, fx, bm, inp, IN, VA, PA, AF, T, M, MR, YC, NY, wRow } = h;
      const B = (n) => sh[n];
      const fb = (fmt) => Object.assign(fx(fmt), { font: "bold" });
      const head = (S_, row, arr, c0 = 0) => arr.forEach((x, i) => S_.set(col(c0 + i) + row, x, st.head));
      const yrLabel = (y) => Math.floor(y) + (y - Math.floor(y) < 0.5 ? " 상반기" : " 하반기");
      const LBLF = (ref) => `INT(${ref})&IF(${ref}-INT(${ref})<0.5," 상반기"," 하반기")`;
      const disc = AF("disc"), LOA = PA("LOA");

      // ======================================================= 체결 시점
      const G = B("체결 시점");
      G.set("A1", "체결 시점: 기술이전까지 걸리는 기간과 도달 확률", st.title);
      G.set("A2", "구간 기간과 단계별 PoS는 현재 시점 자산 기준 앱 계산값입니다(현재 단계 잔여분은 진행률 반영). 이 시트의 체결 연도, 단계, 진행률이 자산 모델 입력으로 연결됩니다.", st.note);
      G.set("A4", "현재 자산과 목표", st.sub);
      [["현재 단계", S.stage], ["현재 진행률", S.progress, "pct"], ["목표 기술이전 단계", PH[tm.ss]], ["체결 시점 유형", tm.after ? "단계 결과 확인 후" : "단계 진행 중"], ["단계 내 체결 위치", tm.after ? "해당 없음" : tm.alpha, "pct"]]
        .forEach(([a, v, f], i) => { G.set("A" + (5 + i), a); G.set("C" + (5 + i), v, bm(f)); });
      G.set("E4", "체결까지 구간", st.sub); head(G, 5, ["구간", "기간(년)"], 4);
      tm.parts.forEach(([n, y], i) => { G.set("E" + (6 + i), n); G.set("F" + (6 + i), y, bm("yr")); });
      const pEnd = 6 + Math.max(tm.parts.length, 1) - 1;
      G.set("A14", "체결 시점", st.sub);
      const gRow = (rr, label, val, style, note) => { G.set("A" + rr, label); G.set("C" + rr, val, style); if (note) G.set("D" + rr, note, st.note); };
      gRow(TM.T, "체결까지 기간(년)", F(`SUM(F6:F${pEnd})`, tm.T), fx("yr"), "오른쪽 구간 합계");
      gRow(TM.base, "현재 평가 기준연도", S.baseYear, inp("year"), "엑셀에서 변경 가능");
      gRow(TM.year, "체결 연도(자산 모델 기준연도)", F(`C${TM.base}+C${TM.T}`, X.baseYear), fx("y1"), "입력 시트 평가 기준연도로 연결");
      gRow(TM.label, "체결 예상 시기", F(LBLF("C" + TM.year), tm.label), {}, "");
      gRow(TM.fast, "빠른 경우 계수", set.rangeFast, inp("x"), "근거 문헌 없는 설정값");
      gRow(TM.slow, "느린 경우 계수", set.rangeSlow, inp("x"), "근거 문헌 없는 설정값");
      gRow(TM.lf, "빠른 경우 시기", F(LBLF(`(C${TM.base}+C${TM.T}*C${TM.fast})`), tm.labelFast), {}, "");
      gRow(TM.ls, "느린 경우 시기", F(LBLF(`(C${TM.base}+C${TM.T}*C${TM.slow})`), tm.labelSlow), {}, "");
      G.set("A24", "체결 시점까지 도달 확률", st.sub); head(G, 25, ["단계", "", "PoS"]);
      const upto = tm.after ? tm.ss : tm.ss - 1;
      const pRows = [];
      for (let k = tm.s0, rr = 26; k <= upto; k++, rr++) { G.set("A" + rr, PH[k]); G.set("C" + rr, tm.p[k], bm("pct")); pRows.push(rr); }
      if (!pRows.length) G.set("A26", "같은 단계 안에서 체결하므로 곱할 PoS 없음", st.note);
      gRow(TM.P, (tm.after ? PH[tm.ss] + " 성공" : PH[tm.ss] + " 도달") + " 확률", F(pRows.length ? `PRODUCT(C${pRows[0]}:C${pRows[pRows.length - 1]})` : "1", tm.P), fb("pct"), "현재 단계부터 체결 직전 단계까지 PoS의 곱");
      G.set("A32", "자산 모델에 넘기는 값", st.sub);
      gRow(TM.ss, "체결 단계 번호(목표 단계)", tm.ss, bm("int"), "0 전임상 ~ 4 허가심사, 목표 배분율 기본값 선택에 사용");
      gRow(TM.engStage, "체결 후 엔진 단계 번호", tm.engStage + 1, bm("int"), "1 전임상 ~ 5 허가심사. 결과 확인 후 체결이면 다음 단계");
      gRow(TM.engProg, "체결 후 단계 진행률", tm.engProgress, bm("pct"), "");
      gRow(TM.devR, "체결 전 자체 개발비(위험조정 PV, $mm)", LR.devBefore.riskPV, bm("usd"), "현재 시점 엔진의 개발비 중 체결 시점까지, 단계 도달 확률 반영");
      gRow(TM.devN, "체결 전 자체 개발비(명목 PV, $mm)", LR.devBefore.nomPV, bm("usd"), "참고");
      G.width("A", 34); G.width("B", 4); G.width("C", 16); G.width("D", 44); G.width("E", 30); G.width("F", 12);

      // ======================================================= 유사 거래
      const C = B("유사 거래");
      C.set("A1", "유사 거래: 딜북 표본과 선정 단계", st.title);
      C.set("A2", `딜북 ${DEALS_META.source} (${DEALS_META.rev}). 체결 단계 ${LR.dealStageLabel}, 딜북 모달리티 ${LR.dealMod}, 치료영역 ${o.dealArea || "자동"}. 공동개발과 이익 분담 거래 제외.`, st.note);
      const filt = [o.scope === "global" ? "권리 범위 글로벌(일부 지역 제외 포함)" : o.scope === "regional" ? "권리 범위 지역 한정" : "권리 범위 무관", o.lrReg ? "라이선서 " + o.lrReg : "", o.leType ? "도입사 " + o.leType : "", o.yearFrom ? o.yearFrom + "년 이후" : ""].filter(Boolean).join(", ");
      C.set("A3", "필터: " + filt + ". 선급금과 총액이 모두 공개된 표본이 8건 이상인 첫 완화 단계를 씁니다." + (c.relaxedUsed ? " 선택 필터 적용 표본이 부족해 필터를 푼 결과입니다." : "") + (c.short ? " 표본 8건 미만." : ""), st.note);
      C.set("A5", "완화 단계", st.sub); head(C, 6, ["단계", "기준", "거래 수", "금액 공개", "채택"]);
      c.levels.forEach((L, i) => { const rr = 7 + i; C.set("A" + rr, L.no, { align: "center" }); C.set("B" + rr, L.name); C.set("C" + rr, L.nAll, bm("int")); C.set("D" + rr, L.n, bm("int")); C.set("E" + rr, L.no === c.level ? "채택" : L.n >= 8 ? "" : "8건 미만", L.no === c.level ? st.bold : st.note); });
      C.set("A12", `표본 거래 ${smp.length}건(최근 순)`, st.sub);
      head(C, 13, ["번호", "계약일", "라이선서", "도입사", "자산", "모달리티", "치료영역", "라이선서 지역", "선급금($mm)", "총액($mm)", "로열티 하단", "로열티 상단", "출처"]);
      smp.forEach((d, i) => {
        const rr = CP0 + i;
        [i + 1, d.date, d.lrKo || d.lr, d.leKo || d.le, d.asset || "", d.mod, d.areaRaw || d.area || "", d.lrReg || ""].forEach((v, j) => C.set(col(j) + rr, v, j === 0 ? { align: "center" } : {}));
        C.set("I" + rr, d.up, bm("usd")); C.set("J" + rr, d.tot, bm("usd"));
        C.set("K" + rr, d.royKind === "range" ? d.royLo / 100 : "", bm("pct")); C.set("L" + rr, d.royKind === "range" ? d.royHi / 100 : "", bm("pct")); C.set("M" + rr, d.src || "", st.note);
      });
      C.set("A" + (RY0 - 2), roy.fromLit ? "로열티 근거: 문헌값" : `로열티 근거: 완화 ${roy.level}단계(${roy.levelName}) 중 하단과 상단이 모두 공개된 ${roy.n}건`, st.sub);
      if (roy.fromLit) C.set("A" + (RY0 - 1), `${roy.note} (${roy.id}). 수치화 거래 5건 미만이라 세 구간에 같은 값을 씁니다.`, st.note);
      else {
        head(C, RY0 - 1, ["번호", "계약일", "라이선서", "도입사", "로열티 하단", "로열티 상단", "중간값"]);
        roy.deals.forEach((d, i) => { const rr = RY0 + i; C.set("A" + rr, i + 1, { align: "center" }); C.set("B" + rr, d.date); C.set("C" + rr, d.lrKo || d.lr); C.set("D" + rr, d.leKo || d.le); C.set("E" + rr, d.royLo / 100, bm("pct")); C.set("F" + rr, d.royHi / 100, bm("pct")); C.set("G" + rr, F(`(E${rr}+F${rr})/2`, (d.royLo + d.royHi) / 200), fx("pct")); });
      }
      C.width("A", 7); C.width("B", 22); C.width("C", 20); C.width("D", 20); C.width("E", 34); C.width("F", 16); C.width("G", 14); C.width("H", 14); C.width("I", 12); C.width("J", 12); C.width("K", 11); C.width("L", 11); C.width("M", 40);
      C.freeze = "A14";

      // ======================================================= 계약 조건
      const K = B("계약 조건");
      K.set("A1", "계약 조건: 유사 거래 분위와 문헌 구성비로 만든 시장 사례 조건", st.title);
      K.set("A2", "선급금과 총액은 표본 분위, 마일스톤은 Neuendorf 2023 체결 단계별 구성비, 로열티는 표본 중앙값입니다. 파란 글씨 셀을 바꾸면 자산 모델의 기술이전 조건까지 다시 계산됩니다.", st.note);
      head(K, 4, ["구분", "", "1사분위", "중앙값", "3사분위", "평균"]);
      const qRng = (cc) => `${CPs}$${cc}$${CP0}:$${cc}$${CP1}`;
      [["선급금($mm)", "I", c.up, CT.qUp], ["총액($mm)", "J", c.tot, CT.qTot]].forEach(([n, cc, v, rr]) => {
        K.set("A" + rr, n); [0.25, 0.5, 0.75].forEach((p, i) => K.set(col(2 + i) + rr, F(`PERCENTILE(${qRng(cc)},${p})`, v[i]), fx("usd")));
        K.set("F" + rr, F(`AVERAGE(${qRng(cc)})`, v[3]), fx("usd"));
      });
      const UPL = ["유사 거래 분위", "총액 × Venture Valuation 단계 비중", "총액 × Venture Valuation 비중 절반"], upm = { comps: 0, btg: 1, btgHalf: 2 }[mk.upMode || "comps"];
      K.set("A" + CT.upMode, "선급금 기준"); K.set("C" + CT.upMode, UPL[upm], inp(null)); K.set("D" + CT.upMode, "유사 거래 분위(기본) 또는 총액 × 아래 Venture Valuation 비중(신고서 관행, 절반 적용 2건)", st.note);
      K.validate("C" + CT.upMode, { list: UPL, msg: UPL.join(", ") + " 중 하나" });
      K.set("A" + CT.level, "조건 수준"); K.set("C" + CT.level, { q1: "1사분위", med: "중앙값", q3: "3사분위", mean: "평균" }[LR.level], inp(null)); K.set("D" + CT.level, "1사분위, 중앙값, 3사분위, 평균 중 선택. 평균은 증권신고서 관행(고액 거래에 끌려 올라감)", st.note);
      K.validate("C" + CT.level, { list: ["1사분위", "중앙값", "3사분위", "평균"], msg: "1사분위, 중앙값, 3사분위, 평균 중 하나" });
      const li = { q1: 1, med: 2, q3: 3, mean: 4 }[LR.level];
      K.set("A" + CT.li, "분위 번호"); K.set("C" + CT.li, F(`IF(C${CT.level}="1사분위",1,IF(C${CT.level}="3사분위",3,IF(C${CT.level}="평균",4,2)))`, li), fx("int"));
      K.set("A" + CT.btg, `Venture Valuation 2021 체결 단계 선급금 비중(${LR.dealStageLabel})`); K.set("C" + CT.btg, mk.btgShare, bm("pct")); K.set("D" + CT.btg, `${mk.btgId}: 2010~2020 2,766건, 총 잠재 딜 가치 중 선급금. 증권신고서 6건이 인용한 자료`, st.note);
      K.set("A" + CT.up, "선급금($mm)", st.bold); K.set("C" + CT.up, F(`IF(C${CT.upMode}="${UPL[0]}",INDEX(C${CT.qUp}:F${CT.qUp},C${CT.li}),C${CT.tot}*C${CT.btg}*IF(C${CT.upMode}="${UPL[2]}",0.5,1))`, mk.up), fb("usd"));
      K.set("A" + CT.tot, "총액($mm)", st.bold); K.set("C" + CT.tot, F(`INDEX(C${CT.qTot}:F${CT.qTot},C${CT.li})`, mk.tot), fb("usd"));
      K.set("A" + CT.msTot, "마일스톤 총액($mm)"); K.set("C" + CT.msTot, F(`MAX(0,C${CT.tot}-C${CT.up})`, Math.max(0, mk.tot - mk.up)), fx("usd")); K.set("D" + CT.msTot, "총액 − 선급금", st.note);
      K.set("A" + (CT.r0 - 1), "로열티 요율(3구간)", st.sub);
      ["1구간(하단)", "2구간(중간)", "3구간(상단)"].forEach((n, i) => {
        const rr = CT.r0 + i; K.set("A" + rr, n);
        if (roy.fromLit) K.set("C" + rr, roy.rates[i], bm("pct"));
        else K.set("C" + rr, F(`MEDIAN(${CPs}$${["E", "G", "F"][i]}$${RY0}:$${["E", "G", "F"][i]}$${RY1})`, roy.rates[i]), fx("pct"));
        K.set("D" + rr, roy.fromLit ? roy.id : "유사 거래 시트 로열티 표의 " + ["하단", "중간값", "상단"][i] + " 중앙값", st.note);
      });
      K.set("A" + (CT.n0 - 2), `마일스톤 배분(Neuendorf 2023 Fig 1b 회귀식 산출값, 체결 ${({ I: "1상 이전", II: "2상", III: "3상 이후" })[mk.comp]} 기준 구성비)`, st.sub);
      head(K, CT.n0 - 1, ["항목", "", "구성비", "엔진 단계 번호", "배분액($mm)", "포함", "자산 모델 칸"]);
      const nNames = ["임상 1상 진입", "임상 2상 진입", "임상 3상 진입", "허가 신청(Approval)", "미국 허가 승인(Registration)", "판매 마일스톤(Sales)"];
      const tgt = ["임상 1상 진입", "임상 2상 진입", "임상 3상 진입", "허가 신청(NDA/BLA 제출)", "미국 허가 승인", "판매 마일스톤 1~3"];
      const stg = IN("stage");
      const nR0 = CT.n0, nR5 = CT.n0 + 5;
      const sumInc = NEU.items.reduce((a, v, i) => a + (i === 5 || [2, 3, 4, 5, 6][i] > tm.engStage + 1 ? v : 0), 0);
      NEU.items.forEach((v, i) => {
        const rr = CT.n0 + i, incV = i === 5 || [2, 3, 4, 5, 6][i] > tm.engStage + 1 ? 1 : 0;
        K.set("A" + rr, nNames[i]); K.set("C" + rr, v, bm("pct"));
        K.set("D" + rr, i < 5 ? [2, 3, 4, 5, 6][i] : "항상", i < 5 ? { fmt: "int", align: "center" } : { align: "center" });
        K.set("F" + rr, F(i < 5 ? `IF(D${rr}>${stg},1,0)` : "1", incV), fx("int"));
        K.set("E" + rr, F(`$C$${CT.msTot}*C${rr}*F${rr}/SUMPRODUCT($C$${nR0}:$C$${nR5},$F$${nR0}:$F$${nR5})`, sumInc > 0 ? (Math.max(0, mk.tot - mk.up) * v * incV) / sumInc : 0), fx("usd"));
        K.set("G" + rr, tgt[i], st.note);
      });
      K.set("A" + (CT.n0 + 6), "유럽 출시"); K.set("E" + (CT.n0 + 6), 0, bm("usd")); K.set("G" + (CT.n0 + 6), "문헌 구성비에 항목 없음", st.note);
      K.set("A" + (CT.n0 + 7), `통계 번호: ${NEU.ids}. 체결 시점에 이미 지난 단계의 몫은 남은 항목에 비례 재배분.`, st.note);
      K.set("A" + CT.maxRev, "연매출 최대치($mm)"); K.set("C" + CT.maxRev, F(`MAX(${M.abs(YC(0) + MR.rev)}:${M.abs(YC(NY - 1) + MR.rev)})`, LR.maxRev), fx("usd")); K.set("D" + CT.maxRev, "연도별모델 시트 매출 합계의 최대값", st.note);
      head(K, CT.sm0 - 1, ["판매 마일스톤", "", "기준 비율", "절대 기준($mm)", "적용 기준($mm)", "배분 비율", "금액($mm)"]);
      K.set("A" + (CT.sm0 + 3), set.smMode === "ratio" ? "절대 기준 칸이 비어 있으면 기준 비율 × 연매출 최대치를 씁니다." : "기본 절대 기준은 연매출 5억, 10억, 20억 달러(공시 거래 관행을 옮긴 추정치, 딜북 통계 아님). 칸을 비우면 기준 비율 × 연매출 최대치를 씁니다.", st.note);
      mk.sms.forEach(([th, amt], i) => {
        const rr = CT.sm0 + i, ab = o.set && o.set.smAbs && has(o.set.smAbs[i]) ? +o.set.smAbs[i] : set.smMode === "ratio" ? "" : set.smAbsDef[i];
        K.set("A" + rr, "판매 마일스톤 " + (i + 1)); K.set("C" + rr, set.smAt[i], inp("pct")); K.set("D" + rr, ab, inp("usd"));
        K.set("E" + rr, F(`IF(D${rr}="",C${rr}*$C$${CT.maxRev},D${rr})`, th), fx("usd")); K.set("F" + rr, set.smSplit[i], inp("pct"));
        K.set("G" + rr, F(`$E$${nR5}*F${rr}`, amt), fx("usd"));
      });
      head(K, CT.cut0 - 1, ["로열티 구간 경계", "", "기준 비율", "직접 입력($mm)", "적용 경계($mm)"]);
      mk.tiers.slice(0, 2).forEach(([, cap], i) => {
        const rr = CT.cut0 + i, ab = o.set && o.set.cutAbs && has(o.set.cutAbs[i]) ? +o.set.cutAbs[i] : "";
        K.set("A" + rr, "구간 경계 " + (i + 1)); K.set("C" + rr, set.tierCuts[i], inp("pct")); K.set("D" + rr, ab, inp("usd"));
        K.set("E" + rr, F(`IF(D${rr}="",C${rr}*$C$${CT.maxRev},D${rr})`, cap), fx("usd"));
      });
      K.set("A" + (CT.acad - 1), "기타 조건", st.sub);
      K.set("A" + CT.acad, "원개발자 등 배분 비율"); K.set("C" + CT.acad, o.academic || 0, inp("pct")); K.set("D" + CT.acad, "대학, 연구소, 공동개발사 등 수취액을 나눠 갖는 상대. 세전 배분율에는 영향 없음", st.note);
      K.set("A" + CT.royEnd, "로열티 종료 연도(선택)"); K.set("C" + CT.royEnd, has(o.royEnd) ? o.royEnd : "", inp("year")); K.set("D" + CT.royEnd, "비우면 지역별 LOE 연도", st.note);
      for (const rr of [CT.sm0, CT.sm0 + 1, CT.sm0 + 2, CT.cut0, CT.cut0 + 1]) { K.validate("C" + rr, { type: "decimal", min: 0, max: 5, msg: "0% 이상" }); }
      K.validate("C" + CT.acad, { type: "decimal", min: 0, max: 1, msg: "0%~100%" });
      K.width("A", 30); K.width("B", 2); K.width("C", 14); K.width("D", 16); K.width("E", 16); K.width("F", 12); K.width("G", 26);

      // ======================================================= 배분율 판정
      const H = B("배분율 판정");
      H.set("A1", "배분율 판정: 시장 사례 조건이 자산 가치의 몇 %를 라이선서에 주는가", st.title);
      H.set("A2", "배분율 = 라이선서 수취액 위험조정 PV ÷ 체결 시점 세전 자산 rNPV. 판정 구간과 목표 배분율은 실증 통계가 아닌 설정값입니다.", st.note);
      const hRow = (rr, label, val, style, note) => { H.set("A" + rr, label, style && style.font === "bold" ? st.bold : {}); H.set("C" + rr, val, style); if (note) H.set("D" + rr, note, st.note); };
      const V = LR.V, pv = LR.market.pv;
      H.set("A4", "시장 사례 조건의 배분율", st.sub);
      hRow(5, "체결 시점 세전 자산 rNPV($mm)", F(VA("N5"), V), fx("usd"), "rNPV 시트(법인세 0%)");
      hRow(6, "라이선서 수취액 위험조정 PV($mm)", F(T.abs("B24"), pv), fx("usd"), "기술이전 시트 세전 딜 가치");
      hRow(7, "라이선서 배분율(세전)", F(`IF(C5<=0,"",C6/C5)`, LR.theta == null ? "" : LR.theta), fb("pct"), "");
      hRow(8, "판정 경계 1", o.bands[0], inp("pct"), "미만이면 라이선서 몫이 작음");
      hRow(9, "판정 경계 2", o.bands[1], inp("pct"), "미만이면 통상 범위");
      hRow(10, "판정 경계 3", o.bands[2], inp("pct"), "이상이면 자산 가정으로 설명되지 않음");
      const vf = (x) => `IF(C5<=0,"자산 rNPV가 0 이하라 계산 불가",IF(${x}<SMALL($C$8:$C$10,1),"라이선서 몫이 통상 수준보다 작음",IF(${x}<SMALL($C$8:$C$10,2),"통상 범위",IF(${x}<SMALL($C$8:$C$10,3),"도입사 부담이 큼. 성사 가능성 재검토","자산 가정으로 설명되지 않음. 매출 가정 또는 유사 거래 선정 재검토"))))`;
      const AD = LR.add;
      const JV = AD ? "C59" : "C5", JN = AD ? "C60" : "C6", JT = AD ? "C61" : "C7";
      const vf2 = (x) => `IF(${x}<SMALL($C$8:$C$10,1),"라이선서 몫이 통상 수준보다 작음",IF(${x}<SMALL($C$8:$C$10,2),"통상 범위",IF(${x}<SMALL($C$8:$C$10,3),"도입사 부담이 큼. 성사 가능성 재검토","자산 가정으로 설명되지 않음. 매출 가정 또는 유사 거래 선정 재검토")))`;
      const jf = `IF(${JV}<=0,"자산 rNPV가 0 이하라 계산 불가",IF(${JV}<${CTc("C" + CT.up)},"선급금만으로 자산 가치를 넘음. 배분율은 참고값",IF(${TMc("C" + TM.ss)}<=1,"초기 단계 체결이라 판정 없이 참고 지표로 봄",${vf2(JT)})))`;
      hRow(11, "판정", F(jf, LR.judge.text), st.bold, (AD ? "추가 적응증 포함 값으로 판정. " : "") + "자산 rNPV가 선급금보다 작으면 도입사 NPV로, 전임상과 1상 체결은 참고 지표로 봄" + (LR.judge.p2 ? ". 2상 체결 100% 초과: 격차 분해 시트를 함께 확인" : ""));
      hRow(13, "도입사 NPV($mm)", F(`${JV}-${JN}`, LR.judge.licNPV), fb("usd"), "자산 rNPV − 라이선서 수취액 PV. 음수면 시장 조건으로는 도입사가 손실");
      hRow(12, "총액 대비 현재가치 비율", F(`IF(${CTc("C" + CT.tot)}=0,"",C6/${CTc("C" + CT.tot)})`, LR.market.ratioToTotal == null ? "" : LR.market.ratioToTotal), fx("pct"), "");
      H.set("A14", "가치 기준 조건(목표 배분율 역산)", st.sub);
      hRow(15, "목표 배분율 기본값: 전임상과 1상 체결", set.thetaEarly, inp("pct"), o.thetaPreset === "filing" ? "증권신고서 관행(2024~2026 신약 기술특례 신고서 대조: 전임상 35~40%). 학계 기준은 Frei 2016 33%" : "Frei 2016(FREI2016-0003): 실무 관행(정성 서술), 통계 아님");
      hRow(16, "목표 배분율 기본값: 2상 이후 체결", set.thetaLate, inp("pct"), o.thetaPreset === "filing" ? "증권신고서 관행(PoC 이후 라이선서와 도입사 50:50). 학계 기준은 Frei 2016 40%" : "Frei 2016(FREI2016-0004): 모델 가정치(원문 계산 예시 1건의 값). 증권신고서 관행은 PoC 이후 50:50");
      hRow(17, "목표 배분율 직접 입력", has(o.theta) ? o.theta : "", inp("pct"), "비우면 체결 단계에 맞는 기본값");
      hRow(18, "적용 목표 배분율", F(`IF(C17="",IF(${TMc("C" + TM.ss)}<=1,C15,C16),C17)`, LR.thetaTarget), fb("pct"), "");
      hRow(19, "고정 지급 PV($mm)", F(`${T.abs("B23")}+${T.abs("G12")}+${T.abs("E19")}`, mk.up + LR.market.lic.msPV + LR.market.lic.smPV), fx("usd"), "선급금 + 개발 마일스톤 + 판매 마일스톤");
      hRow(20, "로열티 PV($mm)", F(T.abs("B22"), LR.market.lic.royPV), fx("usd"), "로열티는 요율을 그대로 둠");
      hRow(21, "배율 k", F(`IF(OR(C5<=0,C19<=0),"",(C18*C5-C20)/C19)`, LR.k == null || !(LR.V > 0) ? "" : LR.k), fb("x"), "(목표 배분율 × 자산 rNPV − 로열티 PV) ÷ 고정 지급 PV");
      hRow(22, "가치 기준 선급금($mm)", F(`IF(N(C21)<=0,"",C21*${CTc("C" + CT.up)})`, LR.value ? LR.value.terms.up : ""), fb("usd"), "k가 0 이하이면 로열티만으로 목표를 넘음");
      hRow(23, "가치 기준 총액($mm)", F(`IF(N(C21)<=0,"",C21*${CTc("C" + CT.tot)})`, LR.value ? LR.value.terms.tot : ""), fb("usd"), "");
      hRow(24, "가치 기준 수취액 PV($mm)", F(`IF(N(C21)<=0,"",C21*C19+C20)`, LR.value ? LR.value.pv : ""), fx("usd"), "= 목표 배분율 × 자산 rNPV");
      hRow(25, "참고: 배분율 50:50 기준 선급금($mm)", F(`IF(OR(C5<=0,C19<=0),"",IF((0.5*C5-C20)/C19<=0,"",(0.5*C5-C20)/C19*${CTc("C" + CT.up)}))`, LR.half ? LR.half.up : ""), fx("usd"), "증권신고서 관행(PoC 이후 라이선서와 도입사 50:50)으로 역산한 비교값" + (LR.half ? `. 총액 ${LR.half.tot.toFixed(1)}` : ""));
      H.set("A26", "가치 기준 마일스톤 세부($mm)", st.sub);
      const vt = LR.value ? LR.value.terms : null;
      ["임상 1상 진입", "임상 2상 진입", "임상 3상 진입", "허가 신청", "미국 허가 승인"].forEach((n, i) => { const rr = 27 + i; H.set("A" + rr, n); H.set("C" + rr, F(`IF(N($C$21)<=0,"",$C$21*${CTc("E" + (CT.n0 + i))})`, vt ? vt.ms[i] : ""), fx("usd")); });
      [0, 1, 2].forEach((i) => { const rr = 32 + i; H.set("A" + rr, "판매 마일스톤 " + (i + 1)); H.set("C" + rr, F(`IF(N($C$21)<=0,"",$C$21*${CTc("G" + (CT.sm0 + i))})`, vt ? vt.sms[i][1] : ""), fx("usd")); H.set("D" + rr, "기준 연매출은 시장 조건과 같음", st.note); });
      H.set("A36", "오늘 기준 기대가치", st.sub);
      hRow(37, "체결 시점 도달 확률", F(TMc("C" + TM.P), tm.P), fx("pct"), "체결 시점 시트");
      hRow(38, "체결까지 기간(년)", F(TMc("C" + TM.T), tm.T), fx("yr"), "");
      hRow(39, "체결 전 자체 개발비(위험조정 PV)", F(TMc("C" + TM.devR), LR.devBefore.riskPV), fx("usd"), "");
      const PAR = AD && AD.mode === "parallel"; // 병행 다적응증: 추가 적응증 로열티도 받음
      hRow(40, "오늘 기준 기대가치($mm)", F(`C37*${PAR ? "(C6+C58)" : "C6"}*(1+${disc})^(-C38)-C39`, LR.DV0), fb("usd"), "도달 확률 × 수취액 PV" + (PAR ? "(병행 적응증 로열티 포함)" : "") + " × 할인 − 체결 전 개발비" + (LR.dv0Warn ? ". ⚠ " + LR.dv0Warn : ""));
      H.set("A42", "보조 지표(앱 계산값, 엑셀 수식 아님)", st.sub);
      const aux = [["세후 기준 배분율", LR.thetaPost, "pct", `라이선서 세후 수취 ${LR.postDetail.recv.toFixed(1)} ÷ 세후 자산 rNPV ${LR.postDetail.rnpv.toFixed(1)}, 판정: ${LR.verdictPost.text}`],
        ["도입사 관점 배분율", LR.thetaLe, "pct", `도입사 할인율 ${(LR.leDetail.disc * 100).toFixed(2)}% 적용, 판정: ${LR.verdictLe.text}`],
        [`배분율 ${(LR.thetaTarget * 100).toFixed(0)}%가 되는 내재 피크매출($mm)`, LR.implied ? LR.implied.peak : "", "usd", LR.implied ? `현재 피크매출 합계의 ${LR.implied.mult.toFixed(2)}배, 지역별 같은 배율, 이분법 반복 계산` : "해 없음"],
        ["참고: 다른 목표 배분율일 때 내재 피크매출($mm)", LR.impliedAlt ? LR.impliedAlt.peak : "", "usd", LR.impliedAlt ? `${LR.impliedAlt.mult.toFixed(2)}배` : "해 없음"],
        ["현재 가정 지역별 피크매출 합계($mm)", LR.peakSum, "usd", ""],
        ["현재 시점 자산 rNPV 세전($mm)", LR.rnpvTodayPre, "usd", "체결 전, 현재 단계 기준"], ["현재 시점 자산 rNPV 세후($mm)", LR.rnpvToday, "usd", ""]];
      aux.forEach(([a, v, f, n], i) => hRow(43 + i, a, v == null ? "" : v, bm(f), n));
      const eb = LR.errBand, kr = LR.comps && LR.comps.kr;
      [["판매 마일스톤 제외 배분율(세전)", LR.thetaNoSm, "pct", "분자에서 판매 마일스톤 PV를 뺀 값. 판매 마일스톤은 피크매출 가정에 크게 좌우되므로 함께 봄"],
       ["유사 거래 예측 오차범위: 선급금($mm)", eb ? `${eb.upLo.toFixed(1)} ~ ${eb.upHi.toFixed(1)}` : "", "", "딜북 330건 LOO 백테스트 오차배수 2.26(선급금), 1.64(총액) 적용. 범위 밖 체결도 흔함"],
       ["유사 거래 예측 오차범위: 총액($mm)", eb ? `${eb.totLo.toFixed(1)} ~ ${eb.totHi.toFixed(1)}` : "", "", ""],
       ["한국 라이선서 거래 중앙값: 선급금 / 총액($mm)", kr ? `${kr.up.toFixed(1)} / ${kr.tot.toFixed(1)}` : "해당 거래 없음", "", kr ? `한국 라이선서 ${kr.n}건(${kr.sameStage ? "같은 단계" : "단계 무관, 같은 단계 5건 미만"}). 백테스트상 전체 표본 선급금이 한국 라이선서 실제보다 약 2배 큼` : ""]]
        .forEach(([a, v, f, n], i) => hRow(50 + i, a, v == null ? "" : v, f ? bm(f) : {}, n));
      H.set("A56", "추가 적응증 포함", st.sub);
      if (AD) {
        const nI = AD.mode === "mult" ? 1 : AD.items.length, aEnd = 6 + nI - 1;
        hRow(57, "추가 적응증 rNPV 합계(체결 시점, $mm)", F(AD.mode === "mult" ? `C5*'추가 적응증'!C5` : `SUM('추가 적응증'!K6:K${aEnd})`, AD.addV), fx("usd"), "추가 적응증 시트");
        hRow(58, "추가 적응증 로열티 PV($mm)", F(AD.mode === "mult" ? `${T.abs("B22")}*'추가 적응증'!C5` : `SUM('추가 적응증'!L6:L${aEnd})`, AD.addRoy), fx("usd"), "판매 마일스톤과 개발 마일스톤은 더하지 않음");
        hRow(59, "자산 rNPV(추가 적응증 포함, $mm)", F("C5+C57", AD.V), fx("usd"), "");
        hRow(60, "라이선서 수취액 PV(추가 적응증 포함, $mm)", F("C6+C58", AD.num), fx("usd"), "");
        hRow(61, "라이선서 배분율(추가 적응증 포함)", F(`IF(C59<=0,"",C60/C59)`, AD.theta == null ? "" : AD.theta), fb("pct"), "판정에 쓰는 값");
      } else H.set("A57", "반영하지 않음(입력 화면의 추가 적응증에서 켤 수 있음)", st.note);
      if (LR.scen) { // 설계서 D4
        H.set("A64", "보수, 중립, 낙관 시나리오(앱 계산값, 엑셀 수식 아님)", st.sub);
        H.set("A65", "중립은 현재 입력값. 보수: 피크 −20%, 할인율 15%, 유사 거래 1사분위, 판매 마일스톤 제외(신고서 관행). 낙관: 피크 +20%, 할인율 11%, 3사분위. 각 경우 체결 시점 자산 rNPV와 시장 사례 조건을 전체 재계산. 배분율은 분모와 분자가 함께 움직이므로 금액과 함께 볼 것.", st.note);
        ["시나리오", "피크 배율", "할인율", "세전 자산 rNPV($mm)", "선급금($mm)", "총액($mm)", "수취액 PV($mm)", "배분율(세전)", "오늘 기준 기대가치($mm)"].forEach((h, i) => H.set("ACDEFGHIJ"[i] + "66", h, st.head));
        LR.scen.forEach((x, i) => { const rr = 67 + i; const v = [x.name, x.peakMult, x.disc, x.V, x.up, x.noSm ? x.totNoSm : x.tot, x.pv, x.theta == null ? "" : x.theta, x.DV0], f = [null, "x", "pct", "usd", "usd", "usd", "usd", "pct", "usd"];
          v.forEach((val, j) => H.set("ACDEFGHIJ"[j] + rr, val, f[j] ? bm(f[j]) : (i === 1 ? st.bold : {}))); });
      }
      H.validate("C17", { type: "decimal", min: 0.01, max: 1, msg: "1%~100%" });
      H.width("A", 40); H.width("B", 2); H.width("C", 16); H.width("D", 60);

      // ======================================================= 격차 분해
      const GP = B("격차 분해");
      GP.set("A1", "격차 분해: 배분율을 움직이는 가정", st.title);
      GP.set("A2", "가정 하나만 바꿨을 때의 배분율과, 목표 배분율에 닿으려면 필요한 단일 가정 값입니다. 앱 계산값(필요한 값은 이분법 반복 계산)이라 엑셀에서 입력을 바꿔도 다시 계산되지 않습니다.", st.note);
      GP.set("A4", "가정 하나만 바꿨을 때", st.sub); head(GP, 5, ["가정", "", "배분율(세전)"]);
      const gp = LR.gap;
      if (gp) {
        gp.rows.forEach((x, i) => { GP.set("A" + (6 + i), x.name); GP.set("C" + (6 + i), x.theta == null ? "" : x.theta, bm("pct")); });
        const g0 = 6 + gp.rows.length + 1;
        GP.set("A" + g0, `목표 배분율 ${(LR.thetaTarget * 100).toFixed(0)}%에 닿으려면 필요한 값(다른 가정은 그대로)`, st.sub); head(GP, g0 + 1, ["가정", "", "필요 값", "설명"]);
        gp.need.forEach((x, i) => { const rr = g0 + 2 + i; GP.set("A" + rr, x.name); GP.set("C" + rr, x.value == null ? "불가" : x.value, x.value == null ? {} : bm(x.key === "disc" ? "pct2" : "x")); GP.set("D" + rr, x.text, st.note); });
        const g1 = g0 + 3 + gp.need.length;
        GP.set("A" + g1, "읽는 법", st.sub);
        ["선급금은 확률 100%로 분자에 들어가므로, 자산 rNPV가 선급금보다 작으면 PoS나 할인율만 바꿔서는 목표 배분율에 닿지 않을 수 있습니다.",
          "피크매출 배수가 크게 나오면 단일 적응증 가정으로는 유사 거래 가격을 설명하기 어렵다는 뜻입니다. 추가 적응증, 플랫폼 가치, 도입사의 더 큰 매출 가정 중 무엇을 근거로 들지 정해야 합니다.",
          "기타 지역 가산 시험값은 추정치이며, 기본 계산에는 넣지 않았습니다."].forEach((t, i) => GP.set("A" + (g1 + 1 + i), t, st.note));
      } else GP.set("A6", "자산 rNPV가 0 이하라 계산하지 않음", st.note);
      GP.width("A", 46); GP.width("B", 2); GP.width("C", 14); GP.width("D", 44);

      // ======================================================= 추가 적응증
      const AS = B("추가 적응증");
      AS.set("A1", "추가 적응증: 주 적응증 외 가치(선택)", st.title);
      if (!AD) AS.set("A3", "반영하지 않음. 입력 화면의 추가 적응증에서 적응증별 계산 또는 가치 배수 직접 입력을 고르면 이 시트와 배분율 판정 시트에 반영됩니다.", st.note);
      else if (AD.mode === "mult") {
        AS.set("A2", "주 적응증 자산 rNPV와 로열티 PV에 같은 배수를 곱해 더합니다.", st.note);
        AS.set("A5", "가치 배수"); AS.set("C5", AD.mult, inp("pct")); AS.set("D5", "주 적응증 rNPV 대비 추가 가치 비율", st.note);
        AS.set("A6", "근거"); AS.set("C6", AD.note || "(입력 없음)", AD.note ? {} : { font: "warn" });
      } else if (AD.mode === "parallel") {
        AS.set("A1", "추가 적응증: 같은 물질로 병행 개발하는 적응증(다적응증 입력)", st.title);
        AS.set("A2", "단계형 입력의 다른 적응증마다 엔진으로 체결 시점 rNPV(법인세 0%)와 로열티 PV를 계산한 앱 값입니다. 적응증별 단계 PoS를 독립으로 쓰고(주 적응증 승인확률을 곱하지 않음), 주 적응증과 같은 단계면 같은 시험으로 보아 그 단계 비용은 주 적응증에만 셉니다. 약가, 투여 기간, 경쟁, 비용률, 특허 만료는 주 적응증과 같고 환자 풀, 세팅, 바이오마커, 차수는 적응증 값입니다. 판매, 개발 마일스톤은 더하지 않습니다. 다적응증 rNPV 입력 설계안(2026-12-13) 기준.", st.noteW);
        head(AS, 5, ["번호", "적응증", "치료 차수", "바이오마커", "체결 시점 단계", "체결 후 시작까지(년)", "할인계수", "추가 확률 곱", "rNPV(시작 시점, $mm)", "로열티 PV(시작 시점, $mm)", "체결 시점 가치($mm)", "체결 시점 로열티 PV($mm)", "합산 피크매출($mm)", "자체 승인확률", "시작 연도"]);
        AD.items.forEach((x, i) => {
          const rr = 6 + i;
          [i + 1, x.name, x.line, x.biomarker, x.stage + (x.shared ? "(주 적응증과 같은 시험)" : "")].forEach((v, j) => AS.set(col(j) + rr, v, j === 0 ? { align: "center" } : {}));
          AS.set("F" + rr, x.lagAtDeal, bm("yr"));
          AS.set("G" + rr, F(`(1+${disc})^(-F${rr})`, x.df), fx("x"));
          AS.set("H" + rr, 1, bm("pct2"));
          AS.set("I" + rr, x.rnpv, bm("usd")); AS.set("J" + rr, x.royPVz, bm("usd"));
          AS.set("K" + rr, F(`I${rr}*G${rr}*H${rr}`, x.addV), fx("usd")); AS.set("L" + rr, F(`J${rr}*G${rr}*H${rr}`, x.addRoy), fx("usd"));
          AS.set("M" + rr, x.peak, bm("usd")); AS.set("N" + rr, x.LOA, bm("pct")); AS.set("O" + rr, x.startYear, bm("y1"));
        });
        const ae = 6 + AD.items.length;
        AS.set("A" + ae, "합계", st.bold); AS.set("K" + ae, F(`SUM(K6:K${ae - 1})`, AD.addV), fb("usd")); AS.set("L" + ae, F(`SUM(L6:L${ae - 1})`, AD.addRoy), fb("usd"));
        AS.set("A" + (ae + 2), "결손금은 적응증마다 따로 계산되지만 이 시트는 법인세 0% 기준이라 영향이 없습니다. 수취 일정과 손익 시트는 주 적응증 기준입니다.", st.note);
      } else {
        AS.set("A2", "추가 적응증마다 엔진으로 rNPV(법인세 0%)와 로열티 PV를 계산한 앱 값입니다. 시작 시점은 주 적응증 미국 승인 연도 + 지연이며, 주 적응증이 실패하면 함께 중단된다고 보아 주 적응증 승인확률을 곱합니다. 경쟁, 점유율, 치료기간, 비용률 가정은 주 적응증과 같고 환자 풀, 세팅, 약가는 그 적응증의 내장값입니다.", st.note);
        head(AS, 5, ["번호", "적응증", "치료 차수", "바이오마커", "시작 단계", "시작까지 기간(년)", "할인계수", "주 적응증 승인확률", "rNPV(시작 시점, $mm)", "로열티 PV(시작 시점, $mm)", "체결 시점 가치($mm)", "체결 시점 로열티 PV($mm)", "합산 피크매출($mm)", "자체 승인확률", "시작 연도"]);
        AD.items.forEach((x, i) => {
          const rr = 6 + i;
          [i + 1, x.name, x.line, x.biomarker, x.stage].forEach((v, j) => AS.set(col(j) + rr, v, j === 0 ? { align: "center" } : {}));
          AS.set("F" + rr, Math.max(0, R.tAppr + x.lag), bm("yr"));
          AS.set("G" + rr, F(`(1+${disc})^(-F${rr})`, x.df), fx("x"));
          AS.set("H" + rr, F(LOA, x.gate), fx("pct2"));
          AS.set("I" + rr, x.rnpv, bm("usd")); AS.set("J" + rr, x.royPVz, bm("usd"));
          AS.set("K" + rr, F(`I${rr}*G${rr}*H${rr}`, x.addV), fx("usd")); AS.set("L" + rr, F(`J${rr}*G${rr}*H${rr}`, x.addRoy), fx("usd"));
          AS.set("M" + rr, x.peak, bm("usd")); AS.set("N" + rr, x.LOA, bm("pct")); AS.set("O" + rr, x.startYear, bm("y1"));
        });
        const ae = 6 + AD.items.length;
        AS.set("A" + ae, "합계", st.bold); AS.set("K" + ae, F(`SUM(K6:K${ae - 1})`, AD.addV), fb("usd")); AS.set("L" + ae, F(`SUM(L6:L${ae - 1})`, AD.addRoy), fb("usd"));
        if (AD.items.some((x) => x.zeroPeak)) AS.set("A" + (ae + 2), "⚠ 피크매출이 0인 적응증이 있습니다. 비항암 세그먼트는 미국 약가를 직접 입력해야 하므로 이 기능으로는 계산되지 않습니다.", { font: "warn" });
        AS.width("A", 7); AS.width("B", 26); for (const cc of "CDEFGHIJKLMNO") AS.width(cc, 14);
      }
      if (AD && AD.big) AS.set("A" + (AD.mode === "mult" ? 8 : 9 + AD.items.length), "⚠ 추가 적응증 가치가 주 적응증 가치보다 큽니다. 근거를 확인하세요.", { font: "warn" });
      if (AD) AS.width("A", 16);

      // ======================================================= 수취 일정
      const Q = B("수취 일정");
      Q.set("A1", "수취 일정: 라이선서가 받는 금액의 시점과 기대값", st.title);
      Q.set("A2", "명목은 성공 경로 금액, 기대값은 오늘부터 그 시점까지 누적 성공확률을 곱한 값(할인 전). 달력 연도는 엔진 시점 연도의 정수 부분.", st.note);
      head(Q, 4, ["항목", "엔진 시점 연도", "달력 연도", "명목($mm)", "확률", "기대값($mm)", "판매 마일스톤 몫(명목)"]);
      const P = TMc("C" + TM.P), base = IN("baseYear");
      const L = R.lic;
      const qr = [];
      const qset = (rr, item, yF, yV, nF, nV, pF, pV) => {
        Q.set("A" + rr, item); Q.set("B" + rr, F(yF, yV), fx("y1")); Q.set("C" + rr, F(`INT(B${rr}+0.000000001)`, Math.floor(yV + 1e-9)), fx("year"));
        Q.set("D" + rr, F(nF, nV), fx("usd")); Q.set("E" + rr, F(pF, pV), fx("pct2")); Q.set("F" + rr, F(`D${rr}*E${rr}`, nV * pV), fx("usd")); qr.push(rr);
      };
      qset(5, "선급금", base, X.baseYear, CTc("C" + CT.up), mk.up, P, tm.P);
      L.ms.forEach((x, i) => { const rr = 6 + i, tr = 6 + i; qset(rr, x.name + " 마일스톤", `${base}+${T.abs("E" + tr)}`, X.baseYear + x.t, `${T.abs("B" + tr)}*${T.abs("D" + tr)}`, x.amt * x.inc, `${P}*${T.abs("F" + tr)}`, tm.P * x.p); });
      const Q0 = 13;
      R.years.forEach((y, t) => {
        const rr = Q0 + t, cc = YC(t), ly = L.years[t];
        qset(rr, "로열티와 판매 마일스톤", T.abs(cc + "33"), y.year, `${T.abs(cc + "39")}+${T.abs(cc + "40")}+${T.abs(cc + "41")}+${T.abs(cc + "42")}`, ly.roy + ly.smPay, `${P}*${LOA}`, tm.P * R.LOA);
        Q.set("G" + rr, F(`${T.abs(cc + "40")}+${T.abs(cc + "41")}+${T.abs(cc + "42")}`, ly.smPay), fx("usd"));
      });
      for (let rr = 5; rr < Q0; rr++) Q.set("G" + rr, 0, fx("usd"));
      const QE = Q0 + NY - 1;
      Q.set("A" + (QE + 1), "합계", st.bold); Q.set("D" + (QE + 1), F(`SUM(D5:D${QE})`, LR.schedule.totNom), fb("usd")); Q.set("F" + (QE + 1), F(`SUM(F5:F${QE})`, LR.schedule.totExp), fb("usd"));
      Q.set("H4", "달력 연도별 합계", st.sub); head(Q, 5, ["연도", "명목($mm)", "기대값($mm)"], 7);
      const yrs = LR.schedule.years;
      yrs.forEach((y, i) => { const rr = 6 + i; Q.set("H" + rr, y.year, fx("year")); Q.set("I" + rr, F(`SUMIF($C$5:$C$${QE},H${rr},$D$5:$D$${QE})`, y.nom), fx("usd")); Q.set("J" + rr, F(`SUMIF($C$5:$C$${QE},H${rr},$F$5:$F$${QE})`, y.exp), fx("usd")); });
      const yE = 6 + yrs.length;
      Q.set("H" + yE, "합계", st.bold); Q.set("I" + yE, F(`SUM(I6:I${yE - 1})`, LR.schedule.totNom), fb("usd")); Q.set("J" + yE, F(`SUM(J6:J${yE - 1})`, LR.schedule.totExp), fb("usd"));
      const sR = yE + 2;
      Q.set("H" + sR, "중단 시나리오별 누적 수취(성공 경로 명목, $mm)", st.sub);
      let cum = "D5"; const stopRows = [["체결 후 다음 마일스톤 전 중단", "D5", mk.up]];
      let cv = mk.up;
      L.ms.forEach((x, i) => {
        if (!(x.inc && x.amt)) return;
        cum += "+D" + (6 + i); cv += x.amt;
        const nm = x.name.indexOf("진입") > 0 ? x.name.replace(" 진입", "") + " 진입 후 중단" : x.name.indexOf("신청") >= 0 ? "허가 신청 후 승인 실패" : null;
        if (nm) stopRows.push([nm, cum, cv]);
      });
      stopRows.push(["승인 후 전 기간 판매", `D${QE + 1}`, LR.schedule.totNom]);
      stopRows.forEach(([n, f, v], i) => { const rr = sR + 1 + i; Q.set("H" + rr, n); Q.set("J" + rr, F(f, v), fx("usd")); });
      Q.width("A", 28); Q.width("B", 14); Q.width("C", 10); Q.width("D", 12); Q.width("E", 10); Q.width("F", 12); Q.width("G", 14); Q.width("H", 30); Q.width("I", 12); Q.width("J", 12);
      Q.freeze = "A5";

      // ======================================================= 손익
      const Pn = B("손익");
      Pn.set("A1", "손익: 라이선서 자산 단위 손익(기술이전 후 개발비는 도입사 부담)", st.title);
      Pn.set("A2", "대표값은 아래 기대값 표(금액 × 누적 성공확률)이고, 위 성공 경로 명목 표는 모든 단계가 성공할 때의 참고값입니다. 기술료수익은 수취 일정 시트에서 연도별로 모읍니다. 체결 전 자체 개발비는 현재 시점 엔진의 연도별 값(앱 계산값). 판관비, 다른 파이프라인, 원천징수세는 넣지 않았습니다.", st.note);
      const pIn = (rr, label, v, s_, note) => { Pn.set("A" + rr, label); Pn.set("C" + rr, v, s_); if (note) Pn.set("D" + rr, note, st.note); };
      pIn(4, "법인세율(지방세 포함)", S.tax, inp("pct"), "자산 모델과 별도. 손익에만 사용");
      pIn(5, "원개발자 등 배분 비율", F(CTc("C" + CT.acad), o.academic || 0), fx("pct"), "계약 조건 시트");
      pIn(6, "이월결손금 반영", o.nol === false ? "아니오" : "예", inp(null), "예 또는 아니오");
      pIn(7, "선급금 안분 기간(년)", o.upfrontSpread || 0, inp("int"), "0이면 수취 연도에 일시 인식");
      pIn(8, "선급금 인식 시작 연도", F(`INT(${base}+0.000000001)+$C$10`, Math.floor(X.baseYear + 1e-9) + LR.pnl.delay), fx("year"), "체결 연도 + 체결 지연");
      pIn(9, "판매 마일스톤 포함", LR.pnl.smOn ? "예" : "아니오", inp(null), "증권신고서 관행은 아니오(신고서 21건 모두 추정 매출에서 제외)");
      pIn(10, "기술이전 체결 지연(년)", LR.pnl.delay, inp("int"), "수취 시점을 늦춤. 체결 전 개발비는 그대로(신고서 보수 시나리오 변수)");
      pIn(11, "기술이전 성사확률", LR.pnl.loProb, inp("pct"), "기대값 표의 기술료수익에만 곱함. 기본 100%");
      Pn.validate("C6", { list: ["예", "아니오"], msg: "예 또는 아니오" }); Pn.validate("C9", { list: ["예", "아니오"], msg: "예 또는 아니오" }); Pn.validate("C7", { min: 0, max: 20, msg: "0~20의 정수" }); Pn.validate("C10", { min: 0, max: 5, msg: "0~5의 정수" }); Pn.validate("C4", { type: "decimal", min: 0, max: 1, msg: "0%~100%" }); Pn.validate("C11", { type: "decimal", min: 0, max: 1, msg: "0%~100%" });
      const dev = LR.devBefore.byYear;
      const block = (r0, kind, rows) => {
        const nomK = kind === "nom";
        Pn.set("A" + r0, nomK ? "성공 경로 명목($mm)" : "기대값($mm)", st.sub);
        head(Pn, r0 + 1, ["연도", "기술료수익", "원개발자 등 배분", "자체 개발비", "영업손익", "결손금 기초", "법인세", "순손익", "결손금 기말"]);
        const vc = nomK ? "D" : "F", pf = nomK ? "1" : P;
        rows.forEach((x, i) => {
          const rr = r0 + 2 + i, yr = "A" + rr, ys = `(${yr}-$C$10)`; // 체결 지연만큼 앞 연도의 수취를 가져옴
          Pn.set(yr, x.year, fx("year"));
          const recog = `IF(AND(${yr}>=$C$8,${yr}<$C$8+$C$7),${CTc("C" + CT.up)}/$C$7,0)*${pf}`;
          const smPart = `IF($C$9="예",0,SUMIF(${SCs}$C$5:$C$${QE},${ys},${SCs}$G$5:$G$${QE})${nomK ? "" : "*" + P + "*" + LOA})`;
          Pn.set("B" + rr, F(`(SUMIF(${SCs}$C$5:$C$${QE},${ys},${SCs}$${vc}$5:$${vc}$${QE})-${smPart}-IF($C$7>0,SUMIFS(${SCs}$${vc}$5:$${vc}$${QE},${SCs}$C$5:$C$${QE},${ys},${SCs}$A$5:$A$${QE},"선급금")-${recog},0))${nomK ? "" : "*$C$11"}`, x.rev), fx("usd"));
          Pn.set("C" + rr, F(`-B${rr}*$C$5`, x.acad), fx("usd"));
          Pn.set("D" + rr, -(dev[x.year] ? dev[x.year][kind] : 0), bm("usd"));
          Pn.set("E" + rr, F(`B${rr}+C${rr}+D${rr}`, x.op), fx("usd"));
          Pn.set("F" + rr, F(i === 0 ? "0" : `I${rr - 1}`, 0), fx("usd"));
          Pn.set("G" + rr, F(`IF($C$6="예",IF(E${rr}<0,0,-(E${rr}-MIN(F${rr},E${rr}))*$C$4),-MAX(0,E${rr})*$C$4)`, x.tax), fx("usd"));
          Pn.set("H" + rr, F(`E${rr}+G${rr}`, x.net), fx("usd"));
          Pn.set("I" + rr, F(`IF($C$6="예",IF(E${rr}<0,F${rr}-E${rr},F${rr}-MIN(F${rr},E${rr})),0)`, 0), fx("usd"));
        });
        const re = r0 + 2 + rows.length, sumv = (f) => rows.reduce((a, x) => a + x[f], 0);
        Pn.set("A" + re, "합계", st.bold);
        [["B", "rev"], ["C", "acad"], ["D", "dev"], ["E", "op"], ["G", "tax"], ["H", "net"]].forEach(([cc, f]) => Pn.set(cc + re, F(`SUM(${cc}${r0 + 2}:${cc}${re - 1})`, sumv(f)), fb("usd")));
        return re;
      };
      const rowsN = LR.pnl.nom, rowsE = LR.pnl.exp;
      const endN = block(13, "nom", rowsN);
      const endE = block(endN + 2, "exp", rowsE);
      // 결손금 기말 캐시값 보정(앱과 같은 순서로 재계산)
      const fixNol = (r0, rows) => { if (o.nol === false) return; let nol = 0; rows.forEach((x, i) => { const rr = r0 + 2 + i; const op = x.op; Pn.set("F" + rr, F(i === 0 ? "0" : `I${rr - 1}`, nol), fx("usd")); if (op < 0) nol += -op; else nol -= Math.min(nol, op); Pn.set("I" + rr, F(`IF($C$6="예",IF(E${rr}<0,F${rr}-E${rr},F${rr}-MIN(F${rr},E${rr})),0)`, nol), fx("usd")); }); };
      fixNol(13, rowsN); fixNol(endN + 2, rowsE);
      // ======================================================= 공모가 연결
      {
        const BG = B("공모가 연결"), Pq = "'손익'!";
        const vy0 = Math.floor(S.baseYear + 1e-9), bo = Object.assign({ valYear: vy0, target: vy0 + 3, years: 1, disc: 0.25, per: null, ipoDisc: 0 }, meta.bridge || {});
        const eS = endN + 4, eE = endE - 1, fxv = S.fx;
        BG.set("A1", "공모가 연결: 목표연도 확률 가중 순이익 × PER(증권신고서 관행)", st.title);
        BG.set("A2", "손익 시트 기대값 표의 순손익을 연 할인율로 평가 기준 연도까지 할인합니다. 평균 연수가 2 이상이면 목표연도부터 연속 연도의 현가를 평균합니다. 이 자산 하나의 라이선서 손익이므로 회사 전체 공모가에는 다른 파이프라인, 판관비, 기존 사업을 더해야 합니다.", st.note);
        const bIn = (rr, label, v, s_, note) => { BG.set("A" + rr, label); BG.set("C" + rr, v, s_); if (note) BG.set("D" + rr, note, st.note); };
        bIn(4, "평가 기준 연도", bo.valYear, inp("year"), "공모 시점(기본: 평가 기준연도)");
        bIn(5, "목표연도", bo.target, inp("year"), "신고서는 상장 후 3~5년 뒤 연도");
        bIn(6, "평균 연수", bo.years, inp("int"), "1 = 목표연도 단일, 2~3 = 연속 연도 현가 평균(신고서 15건 중 4건)");
        bIn(7, "연 할인율", bo.disc, inp("pct"), "신고서 15건: 15% 3건, 20% 4건, 25% 6건, 30% 2건(중앙값 25%, 평균 22.3%). 관행값이며 문헌 근거 없음");
        bIn(8, "적용 PER(배)", bo.per == null ? "" : bo.per, inp("x"), "비교기업 PER 직접 입력. 신고서 15건 19.15~29.58배, 중앙값 23.59배");
        bIn(9, "공모가 할인율", bo.ipoDisc || 0, inp("pct"), "평가 시가총액 대비 할인율");
        bIn(10, "환율(원/USD)", F(IN("fx"), fxv), fx("krw"), "입력 시트");
        BG.validate("C6", { min: 1, max: 3, msg: "1~3의 정수" }); BG.validate("C7", { type: "decimal", min: 0, max: 1, msg: "0%~100%" }); BG.validate("C9", { type: "decimal", min: 0, max: 0.9, msg: "0%~90%" });
        head(BG, 12, ["순서", "연도", "순손익 기대값($mm)", "할인 기간(년)", "할인계수", "현가($mm)"]);
        const n = Math.max(1, Math.min(3, Math.round(bo.years || 1)));
        let pvSum = 0;
        for (let i = 0; i < 3; i++) {
          const rr = 13 + i, yr = bo.target + i, on = i < n;
          const xr = rowsE.find((z) => z.year === yr), net = xr ? xr.net : 0, per = yr - bo.valYear, df = Math.pow(1 + bo.disc, -per), pv = net * df;
          if (on) pvSum += pv;
          BG.set("A" + rr, i + 1, { align: "center" });
          BG.set("B" + rr, F(`IF(${i}<$C$6,$C$5+${i},"")`, on ? yr : ""), fx("year"));
          BG.set("C" + rr, F(`IF(B${rr}="","",SUMIF(${Pq}$A$${eS}:$A$${eE},B${rr},${Pq}$H$${eS}:$H$${eE}))`, on ? net : ""), fx("usd"));
          BG.set("D" + rr, F(`IF(B${rr}="","",B${rr}-$C$4)`, on ? per : ""), fx("int"));
          BG.set("E" + rr, F(`IF(B${rr}="","",1/(1+$C$7)^D${rr})`, on ? df : ""), fx("x"));
          BG.set("F" + rr, F(`IF(B${rr}="","",C${rr}*E${rr})`, on ? pv : ""), fx("usd"));
        }
        const pvAvg = pvSum / n, val = bo.per ? pvAvg * bo.per : null, ipo = val == null ? null : val * (1 - (bo.ipoDisc || 0));
        const bR = (rr, label, f, v, fmt, note, bold) => { BG.set("A" + rr, label, bold ? st.bold : {}); BG.set("F" + rr, F(f, v), bold ? fb(fmt) : fx(fmt)); if (note) BG.set("G" + rr, note, st.note); };
        bR(17, "현가 평균 순이익($mm)", "SUM(F13:F15)/$C$6", pvAvg, "usd", "", true);
        bR(18, "평가 시가총액($mm)", `IF($C$8="","",F17*$C$8)`, val == null ? "" : val, "usd", "PER 미입력 시 빈칸", true);
        bR(19, "공모가 할인 후 시가총액($mm)", `IF(F18="","",F18*(1-$C$9))`, ipo == null ? "" : ipo, "usd", "");
        bR(20, "현가 평균 순이익(억원)", "F17*$C$10/100", (pvAvg * fxv) / 100, "krw", "");
        bR(21, "평가 시가총액(억원)", `IF(F18="","",F18*$C$10/100)`, val == null ? "" : (val * fxv) / 100, "krw", "");
        bR(22, "공모가 할인 후 시가총액(억원)", `IF(F19="","",F19*$C$10/100)`, ipo == null ? "" : (ipo * fxv) / 100, "krw", "");
        BG.set("A24", "증권신고서 관행 참고(2024~2026 신약 기술특례 증권신고서 21건 대조, 추정 손익 기준 15건)", st.sub);
        [["평가모형", "21건 모두 PER. DCF와 rNPV는 배제 사유만 기재"], ["목표연도", "상장 후 3~5년 뒤. 단일 연도 11건, 2~3개년 현가 평균 4건(알지노믹스, 셀비온, 인제니아, 아델)"],
          ["연 할인율", "15% 3건, 20% 4건, 25% 6건, 30% 2건. 중앙값 25%, 평균 22.3%"], ["적용 PER", "19.15~29.58배, 중앙값 23.59배. 비교기업은 상위 제약사 2~6개"],
          ["추정 매출의 확률 반영", "매출 × 누적 PoS 11건. 이 시트의 기대값 순이익이 같은 방식"], ["판매 마일스톤", "추정 매출 포함 0건(손익 시트 기본값과 같음)"],
          ["보수 시나리오 변수", "기술이전 1년 지연 6건, 딜 규모 ±50% 3건. 손익 시트의 체결 지연 칸으로 재현"]].forEach(([k, v], i) => { BG.set("A" + (25 + i), k); BG.set("C" + (25 + i), v, st.noteW); });
        BG.set("A33", "출처: 각 사 증권신고서(투자설명서) IV. 인수인의 의견 공모가격 산정 근거. 접수번호와 항목별 분포는 Claude Doc 「최근 3년 신약 기술특례 신고서 전수 대조와 앱 수정 권고」(2026-12-14).", st.note);
        BG.width("A", 30); BG.width("B", 10); BG.width("C", 16); BG.width("D", 50); BG.width("E", 10); BG.width("F", 14); BG.width("G", 20);
      }
      Pn.width("A", 24); Pn.width("B", 13); Pn.width("C", 13); Pn.width("D", 13); Pn.width("E", 13); Pn.width("F", 13); Pn.width("G", 13); Pn.width("H", 13); Pn.width("I", 13);

      // ======================================================= 기술이전 요약
      const Y = B("기술이전 요약");
      Y.set("A1", "기술이전 추정 결과 요약", st.title);
      Y.set("A2", `${S.name || ""}  |  내보낸 날짜 ${meta.dateStr || ""}  |  앱 판 ${meta.appVer || ""}`, st.note);
      const band = (rr, label, f, v, fmt) => { Y.set("A" + rr, label, { font: "bandk", fill: "band" }); Y.set("B" + rr, "", { fill: "band" }); Y.set("C" + rr, F(f, v), { font: "bandv", fill: "band", fmt }); Y.set("D" + rr, "", { fill: "band" }); };
      // 판정이 '참고값'인 경우(선급금 > 자산 가치, 초기 단계 체결) 배분율을 머리 수치로 내세우지 않고 판정을 먼저 보임
      const refOnly = LR.judge.mode !== "verdict";
      const thLab = (LR.add ? "라이선서 배분율(세전, 주 적응증만" : "라이선서 배분율(세전, 시장 사례 조건") + (refOnly ? ", 참고값)" : ")");
      if (refOnly) { band(4, "판정", THc("C11"), LR.judge.text, null); band(5, thLab, THc("C7"), LR.theta == null ? "" : LR.theta, "pct"); }
      else { band(4, thLab, THc("C7"), LR.theta == null ? "" : LR.theta, "pct"); band(5, "판정", THc("C11"), LR.judge.text, null); }
      band(6, "오늘 기준 기대가치($mm)", THc("C40"), LR.DV0, "usd");
      const yRow = (rr, label, f, v, fmt, note) => { Y.set("A" + rr, label); Y.set("C" + rr, F(f, v), fx(fmt)); Y.set("D" + rr, note || "", st.note); };
      Y.set("A8", "자산과 체결 시점", st.sub);
      Y.set("A9", "적응증, 모달리티"); Y.set("C9", `${S.indication}, ${S.modality}`);
      Y.set("A10", "현재 단계 → 목표 단계"); Y.set("C10", `${S.stage} ${Math.round(S.progress * 100)}% → ${PH[tm.ss]} ${tm.after ? "결과 확인 후" : "진행 중 " + Math.round(tm.alpha * 100) + "% 지점"}`);
      yRow(11, "체결 예상 시기", TMc("C" + TM.label), tm.label, null, `범위 ${tm.labelFast} ~ ${tm.labelSlow}`);
      yRow(12, "체결 시점 도달 확률", TMc("C" + TM.P), tm.P, "pct", "");
      yRow(13, "체결 시점 세전 자산 rNPV($mm)", THc("C5"), LR.V, "usd", "분모");
      yRow(14, "도입사 NPV($mm)", THc("C13"), LR.judge.licNPV, "usd", "자산 rNPV − 수취액 PV" + (LR.add ? ", 추가 적응증 포함" : ""));
      Y.set("A15", "시장 사례 조건", st.sub); Y.set("D15", `유사 거래 ${c.sample.length}건, 완화 ${c.level}단계, ${({ q1: "1사분위(보수)", med: "중앙값(기본)", q3: "3사분위(낙관)", mean: "평균(신고서 관행)" })[LR.level] + (mk.upMode && mk.upMode !== "comps" ? ", 선급금 = 총액 × VV " + Math.round(mk.btgShare * 100) + "%" + (mk.upMode === "btgHalf" ? " × 50%" : "") : "")}`, st.note);
      yRow(16, "선급금($mm)", CTc("C" + CT.up), mk.up, "usd", "");
      yRow(17, "총액($mm)", CTc("C" + CT.tot), mk.tot, "usd", "");
      yRow(18, "로열티(3구간)", `TEXT(${CTc("C" + CT.r0)},"0.0%")&" / "&TEXT(${CTc("C" + (CT.r0 + 1))},"0.0%")&" / "&TEXT(${CTc("C" + (CT.r0 + 2))},"0.0%")`, mk.tiers.map((x) => (x[0] * 100).toFixed(1) + "%").join(" / "), null, "");
      yRow(19, "라이선서 수취액 위험조정 PV($mm)", THc("C6"), pv, "usd", "분자");
      Y.set("A21", "가치 기준 조건", st.sub);
      yRow(22, "목표 배분율", THc("C18"), LR.thetaTarget, "pct", "설정값");
      yRow(23, "배율 k", THc("C21"), LR.k == null || !(LR.V > 0) ? "" : LR.k, "x", "시장 조건의 고정 지급에 곱하는 값");
      yRow(24, "가치 기준 선급금($mm)", THc("C22"), LR.value ? LR.value.terms.up : "", "usd", "");
      yRow(25, "가치 기준 총액($mm)", THc("C23"), LR.value ? LR.value.terms.tot : "", "usd", "");
      Y.set("A27", "수취와 손익", st.sub);
      yRow(28, "수취 합계 기대값($mm, 대표값)", SCs + `$F$${QE + 1}`, LR.schedule.totExp, "usd", "금액 × 누적 성공확률, 할인 전");
      yRow(29, "순손익 합계 기대값($mm, 대표값)", `'손익'!H${endE}`, rowsE.reduce((a, x) => a + x.net, 0), "usd", "확률 가중 손익");
      yRow(30, "수취 합계 명목($mm, 참고)", SCs + `$D$${QE + 1}`, LR.schedule.totNom, "usd", "성공 경로(모든 단계 성공 가정)");
      yRow(31, "순손익 합계 명목($mm, 참고)", `'손익'!H${endN}`, rowsN.reduce((a, x) => a + x.net, 0), "usd", "성공 경로");
      Y.set("A33", "점검 메시지(내보낼 때 앱 기준)", st.sub);
      let yr = 34;
      const ws = meta.warnings || [];
      if (!ws.length) { Y.set("A" + yr, "없음", st.note); yr++; }
      ws.forEach((w) => { Y.set("A" + yr, w, w.startsWith("⚠") ? { font: "warn" } : st.note); yr++; });
      yr++;
      Y.set("A" + yr, "시트 안내", st.sub); yr++;
      [["체결 시점", "체결까지 기간, 도달 확률, 자산 모델에 넘기는 체결 시점 값"], ["유사 거래", "딜북 표본, 완화 단계, 로열티 근거 거래"], ["계약 조건", "분위 선택, Neuendorf 구성비 배분, 판매 마일스톤과 로열티 구간"],
        ["배분율 판정", "배분율, 판정, 도입사 NPV, 가치 기준 조건, 오늘 기준 기대가치, 추가 적응증 포함 값"], ["격차 분해", "가정 하나씩 바꿨을 때의 배분율과 목표에 필요한 값"], ["추가 적응증", "주 적응증 외 적응증의 가치(선택)"], ["수취 일정", "시점별 명목과 기대값, 중단 시나리오"], ["손익", "라이선서 자산 단위 손익(명목, 기대값)"],
        ["공모가 연결", "기대값 순손익 × PER(증권신고서 관행: 목표연도, 연 할인율, 평균 연수)"], ["자산 요약 이후", "체결 시점 기준 자산 rNPV 통합문서(법인세 0%). 기술이전 시트가 수취액 PV를 계산"], ["검증", "엑셀 수식 결과와 앱 계산값 대조(기술이전 추정 항목 포함)"]]
        .forEach(([a, b]) => { Y.set("A" + yr, a); Y.set("C" + yr, b, st.note); yr++; });
      if (meta.lit) { yr++; Y.set("A" + yr, "문헌 자동 선택", st.sub); yr++; Y.set("A" + yr, meta.lit, st.note); }
      Y.width("A", 34); Y.width("B", 2); Y.width("C", 22); Y.width("D", 50);

      // ======================================================= 계산방법
      const MZ = B("기술이전 계산방법");
      MZ.set("A1", "기술이전 계산방법과 근거", st.title);
      head(MZ, 3, ["순서", "단계", "계산", "위치"]);
      const steps = [
        ["1", "체결 시점", "현재 단계 잔여 기간(1 − 진행률) + 중간 단계 기간 + 목표 단계 체결 위치까지 기간. 도달 확률은 현재 단계부터 체결 직전 단계(결과 확인 후 체결이면 목표 단계 포함)까지 PoS의 곱.", "체결 시점"],
        ["2", "자산 모델 재설정", "체결 연도를 평가 기준연도로, 체결 후 단계와 진행률을 현재 단계로 두고 법인세 0%로 자산 rNPV를 다시 계산(세전 배분율 분모).", "입력, 자산 요약 이후 시트"],
        ["3", "유사 거래 선정", "딜북에서 체결 단계와 권리 범위가 맞는 거래 중 모달리티와 치료영역 일치 → 모달리티군과 치료영역 일치 → 모달리티 일치 → 치료영역 일치 → 치료영역 대분류(항암, 비항암) 일치 → 단계만 일치 순으로 완화하며 금액 공개 8건 이상인 첫 단계 채택. 한 라이선서 국가가 70% 이상이면 경고.", "유사 거래"],
        ["4", "선급금과 총액", "표본 선급금, 총액의 분위(PERCENTILE, 선형 보간)와 평균. 조건 수준에서 선택. 선급금 기준을 Venture Valuation으로 바꾸면 선급금 = 총액 × Venture Valuation 2021 체결 단계 비중(절반 선택 가능).", "계약 조건"],
        ["5", "마일스톤 배분", "(총액 − 선급금)을 Neuendorf 2023 체결 단계별 구성비로 나눔. 이미 지난 단계 항목은 제외하고 남은 항목에 비례 재배분. Sales 몫은 판매 마일스톤 3개로 20%, 30%, 50% 분할하고, 기준 연매출은 기본 5억, 10억, 20억 달러(추정치).", "계약 조건"],
        ["6", "로열티", "같은 완화 단계 표본 중 하단과 상단이 공개된 거래가 5건 이상이면 하단, 중간값, 상단의 중앙값. 부족하면 다음 완화 단계, 끝까지 부족하면 Trigeorgis 2023 체결 단계별 중위 로열티.", "계약 조건, 유사 거래"],
        ["7", "수취액 PV", "자산 모델의 기술이전 시트에서 마일스톤 × 도달 확률 × 할인, 판매 마일스톤과 로열티 × LOA × 할인.", "기술이전"],
        ["8", "배분율과 판정", "배분율 = 수취액 PV ÷ 세전 자산 rNPV. 자산 rNPV가 선급금보다 작으면 도입사 NPV(자산 rNPV − 수취액 PV)를 대표 지표로, 전임상과 1상 체결은 판정 없이 참고 지표로 보고, 그 밖에는 판정 경계 3개로 구간 판정. 추가 적응증을 켜면 포함 값으로 판정.", "배분율 판정, 격차 분해, 추가 적응증"],
        ["9", "가치 기준 조건", "로열티 요율은 그대로 두고 선급금, 마일스톤에 같은 배율 k를 곱해 배분율이 목표값이 되게 함.", "배분율 판정"],
        ["10", "오늘 기준 기대가치", "체결 시점 도달 확률 × 수취액 PV × (1 + 할인율)^(−체결까지 기간) − 체결 전 자체 개발비 위험조정 PV.", "배분율 판정"],
        ["11", "수취 일정과 손익", "각 지급을 엔진 시점 연도의 달력 연도로 모아 명목과 기대값을 구하고, 원개발자 배분, 체결 전 개발비, 법인세(이월결손금 선택)를 반영. 판매 마일스톤은 기본 제외(증권신고서 관행), 체결 지연은 수취 연도를 뒤로 미루고, 성사확률은 기대값 기술료수익에 곱함.", "수취 일정, 손익"],
        ["11-1", "공모가 연결", "목표연도(또는 연속 n개년) 기대값 순손익 × (1 + 연 할인율)^(−(연도 − 평가 기준 연도))의 평균 × PER × (1 − 공모가 할인율).", "공모가 연결"],
        ["12", "앱 계산값으로 넣은 항목", "유사 거래 선정 규칙, 체결 시점 구간 기간과 PoS, 체결 전 개발비, 세후 및 도입사 관점 배분율, 내재 피크매출(이분법), 격차 분해, 추가 적응증별 rNPV는 앱 값을 넣었으며 엑셀에서 입력을 바꿔도 다시 계산되지 않습니다.", "각 시트 비고"],
      ];
      steps.forEach((s, i) => { const rr = 4 + i; s.forEach((v, j) => MZ.set(col(j) + rr, v, j === 2 ? { wrap: true } : j === 0 ? { align: "center" } : st.labW)); MZ.height(rr, 44); });
      let mr = 4 + steps.length + 1;
      MZ.set("A" + mr, "근거 문헌과 자료", st.sub); mr++;
      const refs = [["NEUENDORF2023", "체결 단계별 딜 구성비(마일스톤 배분)"], ["BTG2021", "체결 단계별 선급금 비중(선급금 기준 선택 시)"], ["TRIGEORGIS2023", "체결 단계별 중위 로열티(표본 부족 시)"], ["FREI2016", "목표 배분율 33%, 40%(근거 약함)"], ["PAUL2010", "후보물질 도출 기간 2년(모델 가정치)"]];
      refs.forEach(([id, use]) => { MZ.set("A" + mr, id, st.note); MZ.set("B" + mr, use, st.labW); MZ.set("C" + mr, cite(id), { wrap: true }); MZ.height(mr, 30); mr++; });
      MZ.set("A" + mr, "딜북", st.note); MZ.set("B" + mr, "유사 거래 표본", st.labW); MZ.set("C" + mr, `${DEALS_META.source}, ${DEALS_META.rev}. 수집 하한 총액 $200M(2026년 11월 이후 $100M)이라 소형 거래가 빠져 금액이 높게 잡힙니다.`, { wrap: true }); MZ.height(mr, 30); mr++;
      MZ.set("A" + mr, "설정값", st.note); MZ.set("B" + mr, "근거 문헌 없음", st.labW); MZ.set("C" + mr, "판정 경계, 시점 범위 계수, 판매 마일스톤 기준선과 분할, 로열티 구간 경계는 화면과 엑셀에서 바꿀 수 있는 설정값입니다.", { wrap: true }); MZ.height(mr, 30);
      MZ.width("A", 16); MZ.width("B", 22); MZ.width("C", 100); MZ.width("D", 26);

      // ======================================================= 검증
      const vw = (label, f, v, fmt) => wRow("기술이전 추정: " + label, f, v, fmt);
      vw("체결까지 기간", TMc("C" + TM.T), tm.T, "yr");
      vw("체결 시점 도달 확률", TMc("C" + TM.P), tm.P, "pct2");
      vw("체결 시점 세전 자산 rNPV", THc("C5"), LR.V, "usd");
      vw("선급금 1사분위/중앙값/3사분위 중 선택값", CTc("C" + CT.up), mk.up, "usd");
      vw("총액 선택값", CTc("C" + CT.tot), mk.tot, "usd");
      vw("선급금 평균", CTs + "F" + CT.qUp, c.up[3], "usd"); vw("총액 평균", CTs + "F" + CT.qTot, c.tot[3], "usd");
      [0, 1, 2].forEach((i) => { vw("선급금 분위 " + (i + 1), CTs + col(2 + i) + CT.qUp, c.up[i], "usd"); vw("총액 분위 " + (i + 1), CTs + col(2 + i) + CT.qTot, c.tot[i], "usd"); vw("로열티 " + (i + 1) + "구간", CTc("C" + (CT.r0 + i)), mk.tiers[i][0], "pct2"); });
      mk.ms.slice(0, 5).forEach((v, i) => vw("마일스톤 배분 " + (i + 1), CTc("E" + (CT.n0 + i)), v, "usd"));
      mk.sms.forEach(([th, a], i) => { vw("판매 마일스톤 기준 " + (i + 1), CTc("E" + (CT.sm0 + i)), th, "usd"); vw("판매 마일스톤 금액 " + (i + 1), CTc("G" + (CT.sm0 + i)), a, "usd"); });
      vw("라이선서 수취액 PV", THc("C6"), pv, "usd");
      if (LR.theta != null) vw("배분율(세전)", THc("C7"), LR.theta, "pct2");
      if (LR.value) { vw("배율 k", THc("C21"), LR.k, "x"); vw("가치 기준 선급금", THc("C22"), LR.value.terms.up, "usd"); vw("가치 기준 수취액 PV", THc("C24"), LR.value.pv, "usd"); }
      vw("오늘 기준 기대가치", THc("C40"), LR.DV0, "usd");
      vw("도입사 NPV", THc("C13"), LR.judge.licNPV, "usd");
      if (AD && AD.theta != null) vw("배분율(추가 적응증 포함)", THc("C61"), AD.theta, "pct2");
      vw("수취 합계 명목", SCs + `$D$${QE + 1}`, LR.schedule.totNom, "usd");
      vw("수취 합계 기대값", SCs + `$F$${QE + 1}`, LR.schedule.totExp, "usd");
      vw("순손익 합계 명목", `'손익'!$H$${endN}`, rowsN.reduce((a, x) => a + x.net, 0), "usd");
      vw("순손익 합계 기대값", `'손익'!$H$${endE}`, rowsE.reduce((a, x) => a + x.net, 0), "usd");
    };

    return RX.build(X, D, R, {
      dateStr: meta.dateStr, appVer: meta.appVer, date: meta.date, noCache: meta.noCache,
      preSheets: PRE, rename: { 요약: "자산 요약" }, inLink, hook, pnl: { smOn: !!LR.pnl.smOn },
      tabs: { "기술이전 요약": "FF26215C", "계약 조건": "FF0000FF", 요약: null },
      noFit: ["유사 거래", "수취 일정", "손익", "공모가 연결"],
      bookTitle: (S.name || "기술이전") + " 기술이전 추정", creator: "기술이전 추정",
    });
  }

  function fileName(S, dateStr) { return ((S.name || "기술이전").replace(/[\\/:*?"<>|]/g, "").trim() || "기술이전") + "_기술이전추정_" + dateStr + ".xlsx"; }
  const api = { build, fileName, prepare };
  if (isNode) module.exports = api; else root.LO_XLSX = api;
})(typeof window !== "undefined" ? window : globalThis);
