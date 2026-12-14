/* 기술이전 추정 계산 모듈(설계서 모듈 A~D). 브라우저와 Node 겸용.
   의존: RNPV(엔진), RNPV_DATA(엔진 내장 데이터), LO_DEALS(딜북 변환 파일).
   금액 단위는 USD 백만. 설계서: 「기술이전 추정 도구 계산 로직 설계서」(2026-12-10). */
(function (root) {
  "use strict";
  const isNode = typeof module !== "undefined" && module.exports;
  const E = isNode ? require("../engine/rnpv_engine.js") : root.RNPV;
  const MU = isNode ? require("./multi.js") : root.RNPV_MULTI; // 다적응증(병행) 입력 정리와 적응증 시나리오
  const PH = E.PHASES; // 전임상, 임상 1상, 임상 2상, 임상 3상, 허가심사(NDA/BLA)
  const DEAL_STAGE = ["PC", "P1", "P2", "P3", "AP"];
  const DEAL_STAGE_LABEL = { D: "Discovery", PC: "전임상", P1: "1상", P2: "2상", P3: "3상", AP: "허가 신청 및 승인" };

  // ---------------- 문헌 상수(벤치마크 DB 값, 통계 번호 병기)
  // Neuendorf 2023 Fig 1b: 체결 단계별 총 딜 대비 구성요소 비중. 항목 순서: [1상 진입, 2상 진입, 3상 진입, Approval, Registration, Sales]
  const NEU = {
    I: { up: 0.14, items: [0.016, 0.038, 0.059, 0.072, 0.209, 0.466], ids: "NEUENDORF2023-0005, 0008, 0009, 0011, 0014, 0017, 0020" },
    II: { up: 0.19, items: [0, 0.036, 0.057, 0.07, 0.201, 0.447], ids: "NEUENDORF2023-0006, 0010, 0012, 0015, 0018, 0021" },
    III: { up: 0.259, items: [0, 0, 0.059, 0.065, 0.189, 0.429], ids: "NEUENDORF2023-0007, 0013, 0016, 0019, 0022" },
  };
  const NEU_OF = { D: "I", PC: "I", P1: "I", P2: "II", P3: "III", AP: "III" };
  // Trigeorgis 2023 Table 1 체결 단계별 중위 로열티
  const TRI_ROY = { D: [0.05, "TRIGEORGIS2023-0004", "Preclinical 대용"], PC: [0.05, "TRIGEORGIS2023-0004", "Preclinical"],
    P1: [0.08, "TRIGEORGIS2023-0008", "Phase I"], P2: [0.10, "TRIGEORGIS2023-0012", "Phase II"],
    P3: [0.145, "TRIGEORGIS2023-0016", "Phase III"], AP: [0.13, "TRIGEORGIS2023-0020", "Approval"] };
  // Paul 2010 사이클타임(모델 가정치): 후보물질 도출(Lead optimization) 2년
  const PAUL_LEADOPT = { years: 2, id: "PAUL2010-0027" };

  // ---------------- 설정값(근거 문헌이 없거나 약한 가정, 화면에서 수정 가능)
  const SETTINGS = {
    thetaEarly: 0.33, thetaLate: 0.40, // 목표 배분율: 전임상과 1상 체결 / 2상 이후 체결 (Frei 2016, FREI2016-0003, 0004)
    bands: [0.20, 0.50, 1.00], // 판정 구간 경계
    rangeFast: 0.8, rangeSlow: 1.25, // 시점 범위 계수
    smAt: [0.40, 0.70, 0.90], smSplit: [0.20, 0.30, 0.50], // 판매 마일스톤 기준선(연매출 최대치 대비)과 배분
    smMode: "abs", smAbsDef: [500, 1000, 2000], // 판매 마일스톤 기준선 기본: 절대 기준 연매출($mm, 공시 거래 관행을 옮긴 추정치). "ratio"면 연매출 최대치 비례
    concShare: 0.7, // 유사 거래 표본에서 한 라이선서 국가 비중이 이 값 이상이면 편중 경고
    gapUplift: 0.12, // 격차 분해표의 기타 지역 가산 시험값(추정치)
    tierCuts: [1 / 3, 2 / 3], // 로열티 구간 경계(연매출 최대치 대비)
    minComps: 8, minRoy: 5,
    licenseeDisc: 0.0785, // 대형 제약 WACC(rNPV 계산기 할인율 목록)
    // 증권신고서 관행 배분율 프리셋(2026-12-14 신고서 21건 대조: 전임상 35~40%, PoC 이후 50:50)
    thetaFiling: [0.40, 0.50],
  };
  // Venture Valuation(Biotechgate) 2021 Slide 7 체결 단계별 총 잠재 딜 가치 중 선급금 비중(2010~2020, 2,766건, 통계 번호 BTG2021). 증권신고서 6건이 인용
  const BTG_UP = { PC: [0.11, "BTG2021-0002"], P1: [0.18, "BTG2021-0003"], P2: [0.19, "BTG2021-0004"], P3: [0.21, "BTG2021-0005"], AP: [0.37, "BTG2021-0006"] };
  // 공모가 연결(신고서 21건 대조, 본표 15건): 연 할인율 15/20/25/30%, 중앙값 25%, 평균 22.3%. PER 19.15~29.58배, 중앙값 23.59배
  const BRIDGE_REF = { disc: 0.25, discMean: 0.223, perMed: 23.59, perLo: 19.15, perHi: 29.58, n: 15 };

  // ---------------- 분류 매핑
  const MOD_GROUP = { "Small Molecule": "저분자계", "Protein Degrader": "저분자계", Peptide: "펩타이드와 단백질", "Protein Therapeutic": "펩타이드와 단백질",
    Antibody: "항체계", "Multispecific Antibody": "항체계", ADC: "항체계", "RNA Therapeutics": "핵산과 유전자", "Gene Therapy": "핵산과 유전자",
    "Gene Editing": "핵산과 유전자", "Cell Therapy": "세포" };
  const modGroup = (m) => MOD_GROUP[m] || "기타";
  const DEAL_MODS = ["Small Molecule", "Protein Degrader", "Peptide", "Protein Therapeutic", "Antibody", "Multispecific Antibody", "ADC", "Vaccine",
    "RNA Therapeutics", "Gene Therapy", "Gene Editing", "Cell Therapy", "Radiopharmaceutical", "Microbiome/Other", "Discovery/AI Platform", "Delivery/Formulation Platform"];
  const RNPV_TO_DEAL_MOD = { "저분자(Small molecule)": "Small Molecule", 펩타이드: "Peptide", 단백질: "Protein Therapeutic", "단일클론항체(mAb)": "Antibody",
    ADC: "ADC", 백신: "Vaccine", "siRNA/RNAi": "RNA Therapeutics", 안티센스: "RNA Therapeutics", 유전자치료: "Gene Therapy", "CAR-T": "Cell Therapy" };
  function taToArea(ta) {
    if (/^항암/.test(ta)) return "항암";
    const m = { 자가면역: "자가면역", 신경질환: "신경질환", 정신질환: "신경질환", 대사질환: "대사질환", 내분비: "대사질환", 심혈관: "심혈관",
      감염질환: "감염질환", 안과: "안과", 호흡기: "호흡기", 혈액질환: "혈액질환", "희귀질환(비항암)": "희귀질환" };
    return m[ta] || "기타";
  }

  // ---------------- 공통 도구
  const clone = (x) => JSON.parse(JSON.stringify(x));
  function quant(a, p) {
    if (!a.length) return null;
    const s = a.slice().sort((x, y) => x - y), i = (s.length - 1) * p, l = Math.floor(i), h = Math.ceil(i);
    return s[l] + (s[h] - s[l]) * (i - l);
  }
  const mean = (a) => (a.length ? a.reduce((x, y) => x + y, 0) / a.length : null);
  const q3 = (a) => [quant(a, 0.25), quant(a, 0.5), quant(a, 0.75), mean(a)]; // 네 번째 칸은 평균(신고서 관행 병기용)
  const LV = { q1: 0, med: 1, q3: 2, mean: 3 };
  const halfYear = (y) => Math.floor(y) + (y - Math.floor(y) < 0.5 ? " 상반기" : " 하반기");
  const calYear = (y) => Math.floor(y + 1e-9);

  // ================= 모듈 A: 시점
  function timing(S, D, o) {
    const e0 = E.compute(S, D);
    const d = e0.phases.map((p) => p.J), p = e0.phases.map((x) => x.G);
    const s0 = PH.indexOf(S.stage), g = S.progress, ss = o.target, a = o.alpha;
    const after = o.type === "after";
    if (ss < s0) throw new Error("목표 단계가 현재 단계보다 앞섭니다.");
    if (after && ss === 4) throw new Error("허가심사 단계는 결과 확인 후 체결을 선택할 수 없습니다.");
    if (!after && ss === s0 && a < g) throw new Error("체결 위치는 현재 진행률 이상이어야 합니다.");
    const parts = [];
    let T;
    if (ss === s0) {
      T = after ? (1 - g) * d[s0] : Math.max(0, a - g) * d[s0];
      parts.push([PH[s0], T]);
    } else {
      T = (1 - g) * d[s0]; parts.push([PH[s0] + " 잔여", (1 - g) * d[s0]]);
      for (let k = s0 + 1; k < ss; k++) { T += d[k]; parts.push([PH[k], d[k]]); }
      const last = after ? d[ss] : a * d[ss]; T += last; parts.push([PH[ss] + (after ? " 전체" : " 중 " + Math.round(a * 100) + "% 지점"), last]);
    }
    const extra = o.discoveryYears || 0; // 후보물질 도출 단계 가산(모델 가정치)
    if (extra) { T += extra; parts.unshift(["후보물질 도출 잔여(가정)", extra]); }
    let P = 1;
    const upto = after ? ss : ss - 1;
    for (let k = s0; k <= upto; k++) P *= p[k];
    const fast = o.rangeFast || SETTINGS.rangeFast, slow = o.rangeSlow || SETTINGS.rangeSlow;
    return { T, Tfast: T * fast, Tslow: T * slow, P, parts, year: S.baseYear + T, label: halfYear(S.baseYear + T),
      labelFast: halfYear(S.baseYear + T * fast), labelSlow: halfYear(S.baseYear + T * slow), e0, d, p, s0, g, ss, alpha: a, after,
      engStage: after ? ss + 1 : ss, engProgress: after ? 0 : a };
  }

  // 기술이전 시점 기준 시나리오
  function dealScenario(S, tm) {
    const X = clone(S);
    X.stage = PH[tm.engStage]; X.progress = tm.engProgress; X.baseYear = S.baseYear + tm.T;
    return X;
  }

  // ================= 유사 거래 선정
  function findComps(DEALS, q) {
    const st = q.dealStage;
    const scopeOk = (d) => q.scope === "all" ? true : q.scope === "regional" ? d.scope === "regional" : (d.scope === "global" || d.scope === "global_ex");
    const filt = (d, useOpt) => !d.excl && d.stage === st && scopeOk(d) &&
      (!useOpt || ((!q.lrReg || d.lrReg === q.lrReg) && (!q.leType || d.leType === q.leType) && (!q.yearFrom || +d.date.slice(0, 4) >= q.yearFrom)));
    const onc = (a) => a === "항암";
    const levels = [
      { no: 1, name: "모달리티, 단계, 치료영역 일치", f: (d) => d.mod === q.mod && d.area === q.area },
      { no: 2, name: "모달리티군(" + modGroup(q.mod) + "), 단계, 치료영역 일치", f: (d) => modGroup(d.mod) === modGroup(q.mod) && d.area === q.area },
      { no: 3, name: "모달리티, 단계 일치", f: (d) => d.mod === q.mod },
      { no: 4, name: "치료영역, 단계 일치", f: (d) => d.area === q.area },
      { no: 5, name: "치료영역 대분류(" + (onc(q.area) ? "항암" : "비항암") + "), 단계 일치", f: (d) => onc(d.area) === onc(q.area) },
      { no: 6, name: "단계 일치", f: () => true },
    ];
    const optOn = !!(q.lrReg || q.leType || q.yearFrom);
    const run = (useOpt) => {
      const base = DEALS.filter((d) => filt(d, useOpt));
      const lv = levels.map((L) => { const all = base.filter(L.f); return { ...L, all, sample: all.filter((d) => d.up != null && d.tot != null) }; });
      const pick = lv.find((L) => L.sample.length >= SETTINGS.minComps) || null;
      return { lv, pick };
    };
    let r = run(true), short = false, relaxed = null;
    if (!r.pick) { short = true; if (optOn) relaxed = run(false); }
    const NL = levels.length;
    const chosen = r.pick || (relaxed && relaxed.pick) || r.lv[NL - 1];
    const sample = chosen.sample;
    const up = q3(sample.map((d) => d.up)), tot = q3(sample.map((d) => d.tot));
    const reg = {}; sample.forEach((d) => { reg[d.lrReg] = (reg[d.lrReg] || 0) + 1; });
    // 라이선서 국가 편중: 최다 국가 비중과 그 국가를 뺀 표본의 중앙값
    const topE = Object.entries(reg).sort((a, b) => b[1] - a[1])[0];
    let conc = null;
    if (topE && sample.length) {
      const rest = sample.filter((d) => d.lrReg !== topE[0]);
      conc = { reg: topE[0], n: topE[1], share: topE[1] / sample.length, restN: rest.length,
        restUp: rest.length ? quant(rest.map((d) => d.up), 0.5) : null, restTot: rest.length ? quant(rest.map((d) => d.tot), 0.5) : null };
    }
    // 로열티: 채택 단계 표본에서 하단과 상단이 모두 수치화된 거래 5건 이상, 부족하면 로열티만 완화
    const lvSrc = (r.pick ? r : relaxed && relaxed.pick ? relaxed : r).lv;
    let roy = null;
    for (let i = chosen.no - 1; i < NL; i++) {
      const rr = lvSrc[i].sample.filter((d) => d.royKind === "range");
      if (rr.length >= SETTINGS.minRoy) {
        roy = { level: i + 1, levelName: lvSrc[i].name, n: rr.length, deals: rr, fromLit: false,
          rates: [quant(rr.map((d) => d.royLo), 0.5), quant(rr.map((d) => (d.royLo + d.royHi) / 2), 0.5), quant(rr.map((d) => d.royHi), 0.5)].map((v) => v / 100),
          widened: i + 1 > chosen.no };
        break;
      }
    }
    if (!roy) { const t = TRI_ROY[st]; roy = { level: null, n: 0, deals: [], fromLit: true, rates: [t[0], t[0], t[0]], id: t[1], note: "Trigeorgis 2023 Table 1 " + t[2] + " 중위 로열티" }; }
    const fl = r.pick ? null : r.lv[NL - 1];
    // 한국 라이선서 참고값(설계서 C3): 같은 체결 단계 한국 라이선서 거래, 5건 미만이면 전 단계
    const krAll = DEALS.filter((d) => !d.excl && d.lrReg === "한국" && d.up != null && d.tot != null);
    const krSt = krAll.filter((d) => d.stage === st), krUse = krSt.length >= 5 ? krSt : krAll;
    const kr = krUse.length ? { n: krUse.length, sameStage: krSt.length >= 5, up: quant(krUse.map((d) => d.up), 0.5), tot: quant(krUse.map((d) => d.tot), 0.5) } : null;
    return { kr, level: chosen.no, levelName: chosen.name, sample, conc, nLevels: NL, nAll: chosen.all.length, nFiltered: fl ? fl.sample.length : null, filteredSample: fl && relaxed && relaxed.pick ? fl.sample : null, up, tot, regions: reg, short, optOn,
      relaxedUsed: !r.pick && !!(relaxed && relaxed.pick), levels: lvSrc.map((L) => ({ no: L.no, name: L.name, n: L.sample.length, nAll: L.all.length })), roy };
  }

  // ================= 계약 조건 구성
  // 마일스톤 배분: 엔진의 마일스톤 칸 [1상 진입, 2상 진입, 3상 진입, 허가 신청, 미국 허가 승인, 유럽 출시] + 판매 마일스톤
  function allocate(up, tot, dealStage, engStage1, maxRev, rates, set) {
    const comp = NEU[NEU_OF[dealStage]];
    const stageNo = [2, 3, 4, 5, 6]; // 엔진 msDef 의 단계 번호(1상 진입=2 ... 승인=6)
    const inc = comp.items.map((v, i) => (i < 5 ? stageNo[i] > engStage1 : true));
    const sumInc = comp.items.reduce((a, v, i) => a + (inc[i] ? v : 0), 0);
    const msTot = Math.max(0, tot - up);
    const amt = comp.items.map((v, i) => (inc[i] ? (msTot * v) / sumInc : 0));
    const smTot = amt[5];
    const at = set.smAt, sp = set.smSplit;
    const abs = (a, i) => (a && a[i] != null && a[i] !== "" ? +a[i] : null);
    const def = set.smMode === "ratio" ? null : set.smAbsDef;
    const sms = at.map((f, i) => [abs(set.smAbs, i) ?? (def ? def[i] : f * maxRev), smTot * sp[i]]);
    const cuts = set.tierCuts.map((f, i) => abs(set.cutAbs, i) ?? f * maxRev);
    return { up, tot, ms: [amt[0], amt[1], amt[2], amt[3], amt[4], 0], sms, tiers: [[rates[0], cuts[0]], [rates[1], cuts[1]], [rates[2], null]],
      comp: NEU_OF[dealStage], compIds: comp.ids, inc, passedShare: comp.items.reduce((a, v, i) => a + (inc[i] ? 0 : v), 0) };
  }
  const scaleTerms = (t, k) => ({ ...t, up: t.up * k, tot: t.tot * k, ms: t.ms.map((v) => v * k), sms: t.sms.map(([th, a]) => [th, a * k]) });
  function withLic(X, t, extra) {
    const Y = clone(X);
    Y.lic = { upfront: t.up, academic: extra.academic || 0, royEndOv: extra.royEnd == null ? null : extra.royEnd, ms: t.ms.slice(), sms: t.sms.map((x) => x.slice()), tiers: t.tiers.map((x) => x.slice()) };
    return Y;
  }
  function runDeal(X, t, extra, mod) {
    const Y = withLic(X, t, extra);
    if (mod) mod(Y);
    return E.compute(Y, extra.D);
  }
  const scalePeaks = (X, R0, m) => { for (const rg of E.REGIONS) X.reg[rg].peak = R0[rg].peak * m; };

  // ================= 판정
  function verdict(theta, bands) {
    const b = (bands || SETTINGS.bands).slice().sort((x, y) => x - y); // 경계를 어떤 순서로 넣어도 작은 값부터 적용(설계서 C11)
    if (theta == null || !isFinite(theta)) return { code: "na", text: "자산 rNPV가 0 이하라 배분율을 계산할 수 없음" };
    if (theta < b[0]) return { code: "low", text: "라이선서 몫이 통상 수준보다 작음" };
    if (theta < b[1]) return { code: "ok", text: "통상 범위" };
    if (theta < b[2]) return { code: "high", text: "도입사 부담이 큼. 성사 가능성 재검토" };
    return { code: "over", text: "자산 가정으로 설명되지 않음. 매출 가정 또는 유사 거래 선정 재검토" };
  }

  // ================= 판정 방식(설계서 보정 1, 6)
  /* 대표 지표를 고른다. 자산 rNPV가 선급금보다 작으면 도입사 NPV, 전임상과 1상 체결이면 참고 지표(판정 없음), 그 밖에는 구간 판정.
     th: 판정에 쓰는 배분율(추가 적응증이 있으면 포함 값), V: 그 분모, num: 그 분자, up: 시장 조건 선급금, ss: 체결 단계 번호 */
  function judge(th, V, num, up, ss, bands) {
    const v = verdict(th, bands);
    if (!(V > 0)) return { mode: "na", code: "na", text: "자산 rNPV가 0 이하라 계산 불가", band: v, licNPV: V - num };
    if (V < up) return { mode: "licensee", code: "lic", text: "선급금만으로 자산 가치를 넘음. 배분율은 참고값", band: v, licNPV: V - num };
    if (ss <= 1) return { mode: "reference", code: "ref", text: "초기 단계 체결이라 판정 없이 참고 지표로 봄", band: v, licNPV: V - num };
    return { mode: "verdict", code: v.code, text: v.text, band: v, licNPV: V - num, p2: ss === 2 && v.code === "over" };
  }

  // ================= 추가 적응증(설계서 보정 2)
  /* 주 적응증 승인 연도(+지연)에 시작 단계부터 개발하는 추가 적응증의 세전 rNPV와 로열티 PV를 엔진으로 계산해 체결 시점으로 할인하고,
     주 적응증 승인확률을 곱한다(주 적응증이 실패하면 함께 중단된다고 봄). 판매 마일스톤과 개발 마일스톤은 더하지 않는다. */
  const AI_RESET = ["pool", "setting", "recur", "bio", "line", "avail", "target", "treat", "priceRatio", "price", "gtn", "lag", "peak", "loe"];
  function addIndications(X0, eBase, D, market, o) {
    const mode = o.addMode || "none";
    if (mode === "none") return null;
    const r = eBase.disc, V = eBase.rnpv;
    if (mode === "mult") {
      const m = +o.addMult || 0;
      if (!(m > 0)) return null;
      return { mode, items: [{ name: "가치 배수 직접 입력", mult: m, rnpv: null, addV: V * m, addRoy: null }], addV: V * m, mult: m, note: o.addNote || "" };
    }
    const items = [];
    (o.addInd || []).forEach((ai) => {
      if (!ai || !ai.indication || ai.indication === "없음") return;
      const ep = D.epi.find((x) => x[0] === ai.indication);
      if (!ep) return;
      const Z = clone(X0);
      Z.indication = ai.indication; Z.ta = ep[19]; Z.line = ai.line || "해당 없음";
      const bmOk = D.biom.some((b) => b[0] === ai.biomarker && (b[0] === "없음" || b[1] === ai.indication));
      Z.biomarker = bmOk ? ai.biomarker : "없음";
      Z.poolBasis = "자동(적응증 기본)"; Z.setting = "표 정의 세팅"; Z.priceSeg = "자동(적응증 기본)";
      for (const rg of E.REGIONS) for (const k of AI_RESET) Z.reg[rg][k] = null;
      Z.stage = ai.stage || "임상 2상"; Z.progress = 0;
      Z.posOv = [null, null, null, null, null]; Z.durOv = [null, null, null, null, null]; Z.costOv = [null, null, null, null, null];
      const lag = +ai.lag || 0, t0 = Math.max(0, eBase.tAppr + lag);
      Z.baseYear = X0.baseYear + t0; Z.tax = 0;
      Z.lic = { upfront: 0, academic: 0, royEndOv: market.royEndOv == null ? null : market.royEndOv, ms: [0, 0, 0, 0, 0, 0],
        sms: [[1e12, 0], [1e12, 0], [1e12, 0]], tiers: market.tiers.map((x) => x.slice()) };
      if (o.exUplift) { const b = E.compute(Z, D); for (const rg of E.REGIONS) Z.reg[rg].peak = b.reg[rg].peak * (1 + o.exUplift); }
      const e = E.compute(Z, D);
      const df = Math.pow(1 + r, -t0), g = eBase.LOA;
      items.push({ name: ai.indication, line: Z.line, biomarker: Z.biomarker, stage: Z.stage, lag, ta: Z.ta, startYear: Z.baseYear, peak: e.peakTotal, LOA: e.LOA,
        rnpv: e.rnpv, royPVz: e.lic.royPV, df, gate: g, addV: e.rnpv * df * g, addRoy: e.lic.royPV * df * g, zeroPeak: !(e.peakTotal > 0) });
    });
    if (!items.length) return null;
    return { mode, items, addV: items.reduce((a, x) => a + x.addV, 0), addRoy: items.reduce((a, x) => a + x.addRoy, 0) };
  }

  // ================= 다적응증 병행(설계안 D6, 2026-12-13 승인): S.addInd 적응증을 체결 시점 자산 가치(분모)와 로열티 PV(분자)에 더함
  /* 주 적응증과 같은 단계(단계 미지정 포함)인 적응증은 같은 시험으로 보고 체결 시점 단계와 진행률을 그대로 따름. 다른 단계면 입력 단계, 진행 0%(체결까지의 진전은 보수적으로 무시).
     시작 시차는 체결까지 기간만큼 줄임. PoS는 적응증별 독립(주 적응증 승인확률을 곱하지 않음). 같은 시험의 현재 단계 비용은 한 번만. 판매, 개발 마일스톤은 더하지 않음. */
  function parallelIndications(list, S, X0, eBase, D, market, tm) {
    if (!MU || !list || !list.length) return null;
    const r = eBase.disc, items = [];
    list.forEach((a) => {
      const same = !a.stage || a.stage === S.stage;
      const lagRem = Math.max(0, (a.lag || 0) - tm.T);
      const a2 = Object.assign({}, a, { stage: same ? null : a.stage, progress: same ? null : 0, lag: same && !(a.lag > 0) ? 0 : lagRem });
      const { Z, lag, shared } = MU.scen(X0, D, a2, E);
      Z.tax = 0;
      Z.lic = { upfront: 0, academic: 0, royEndOv: market.royEndOv == null ? null : market.royEndOv, ms: [0, 0, 0, 0, 0, 0],
        sms: [[1e12, 0], [1e12, 0], [1e12, 0]], tiers: market.tiers.map((x) => x.slice()) };
      let e; try { e = E.compute(Z, D); } catch (er) { items.push({ name: a.indication, err: er.message }); return; }
      const df = Math.pow(1 + r, -lag);
      items.push({ name: a.indication, line: Z.line, biomarker: Z.biomarker, stage: Z.stage, lag: a.lag || 0, lagAtDeal: lag, shared, ta: Z.ta, startYear: Z.baseYear,
        peak: e.peakTotal, LOA: e.LOA, rnpv: e.rnpv, royPVz: e.lic.royPV, df, gate: 1, addV: e.rnpv * df, addRoy: e.lic.royPV * df, zeroPeak: !(e.peakTotal > 0) });
    });
    const ok = items.filter((x) => !x.err);
    if (!ok.length) return null;
    return { mode: "parallel", items: ok, errs: items.filter((x) => x.err), addV: ok.reduce((a, x) => a + x.addV, 0), addRoy: ok.reduce((a, x) => a + x.addRoy, 0) };
  }

  // ================= 격차 분해(설계서 보정 1)
  /* 가정 하나만 바꿨을 때의 배분율과, 목표 배분율에 닿으려면 필요한 단일 가정 값(이분법). 앱 계산값. */
  function gapTable(X0, eBase, D, market, extra0, tm, thetaT, set, ld, add, thetaBase) {
    const th = (Y) => { const e = runDeal(Y, market, extra0); return e.rnpv > 0 ? e.lic.pre / e.rnpv : null; };
    const rows = [{ key: "base", name: "현행", theta: thetaBase }];
    { const Y = clone(X0); Y.discOv = ld; rows.push({ key: "disc", name: "할인율 " + (eBase.disc * 100).toFixed(2) + "% → " + (ld * 100).toFixed(2) + "%(도입사 WACC)", theta: th(Y) }); }
    { const Y = clone(X0); scalePeaks(Y, eBase.reg, 1 + set.gapUplift); rows.push({ key: "uplift", name: "기타 지역 매출 +" + Math.round(set.gapUplift * 100) + "%(시험값)", theta: th(Y) }); }
    if (add) rows.push({ key: "add", name: "추가 적응증 포함", theta: add.theta });
    // 목표에 필요한 값
    const need = [];
    const bis = (f, lo, hi, n = 50) => { for (let i = 0; i < n; i++) { const m = (lo + hi) / 2; if (f(m) > 0) lo = m; else hi = m; } return (lo + hi) / 2; };
    // 1) 잔여 단계 PoS 배수
    const k0 = tm.engStage, G = eBase.phases.map((p) => p.G);
    const posAt = (m) => { const Y = clone(X0); for (let k = k0; k < 5; k++) Y.posOv[k] = Math.min(0.99, G[k] * m); return th(Y); };
    const mMax = Math.max(...G.slice(k0).map((g) => 0.99 / g));
    const fPos = (m) => { const t = posAt(m); return t == null ? -1 : t - thetaT; };
    if (thetaBase != null && thetaBase > thetaT) {
      if (fPos(mMax) > 0) need.push({ key: "pos", name: "잔여 단계 PoS 배수", value: null, text: "모든 단계 99%로도 목표에 못 미침" });
      else { const m = bis(fPos, 1, mMax); const Y = clone(X0); for (let k = k0; k < 5; k++) Y.posOv[k] = Math.min(0.99, G[k] * m); const eY = E.compute(Y, D);
        need.push({ key: "pos", name: "잔여 단계 PoS 배수", value: m, text: "승인확률 " + (eBase.LOA * 100).toFixed(1) + "% → " + (eY.LOA * 100).toFixed(1) + "%" }); }
      // 2) 할인율
      const dAt = (rr) => { const Y = clone(X0); Y.discOv = rr; const t = th(Y); return t == null ? -1 : t - thetaT; };
      if (dAt(0.005) > 0) need.push({ key: "disc", name: "할인율", value: null, text: "0.5%로 낮춰도 목표에 못 미침" });
      else { const rr = bis((x) => -dAt(x), 0.005, eBase.disc); need.push({ key: "disc", name: "할인율", value: rr, text: (eBase.disc * 100).toFixed(2) + "% → " + (rr * 100).toFixed(2) + "%" }); }
    }
    return { rows, need };
  }

  // ================= 전체 실행
  /* S: rNPV 시나리오, D: RNPV_DATA, DEALS: LO_DEALS.deals, o: 옵션
     o = { target, type:'during'|'after', alpha, scope, lrReg, leType, yearFrom, level:'q1'|'med'|'q3', dealMod, theta, bands,
           academic, royEnd, exUplift, licenseeDisc, termsOv:{up,tot,ms,sms,tiers}, discoveryYears, set:{...} } */
  function run(S0, D, DEALS, o) {
    const set = { ...SETTINGS, ...(o.set || {}) };
    if (o.thetaPreset === "filing") { set.thetaEarly = set.thetaFiling[0]; set.thetaLate = set.thetaFiling[1]; }
    const S = clone(S0);
    const parList = MU ? MU.clean(S.addInd, D) : []; delete S.addInd; // 다적응증(병행)은 아래에서 따로 계산
    if (o.exUplift) { // 엔진 밖 지역 매출 가산(선택)
      const b = E.compute(S, D);
      for (const rg of E.REGIONS) S.reg[rg].peak = b.reg[rg].peak * (1 + o.exUplift);
    }
    const tm = timing(S, D, o);
    const X = dealScenario(S, tm);
    const X0 = clone(X); X0.tax = 0;
    const eBase = E.compute(X0, D); // 기술이전 시점 세전 자산 rNPV
    const V = eBase.rnpv;
    const maxRev = Math.max(...eBase.years.map((y) => y.rev));
    const dealStage = DEAL_STAGE[tm.ss];
    const dealMod = o.dealMod || RNPV_TO_DEAL_MOD[S.modality] || "Small Molecule";
    const comps = findComps(DEALS, { dealStage, mod: dealMod, area: o.dealArea || taToArea(S.ta), scope: o.scope || "global",
      lrReg: o.lrReg, leType: o.leType, yearFrom: o.yearFrom });
    const li = LV[o.level || "med"];
    const engStage1 = tm.engStage + 1;
    // 선급금 기준: 유사 거래 분위(기본) 또는 총액 × Venture Valuation 2021 체결 단계 비중(신고서 관행, 절반 적용 선택)
    const btg = BTG_UP[dealStage], upMode = o.upMode || "comps";
    const upUse = upMode === "comps" ? comps.up[li] : comps.tot[li] * btg[0] * (upMode === "btgHalf" ? 0.5 : 1);
    let market = allocate(upUse, comps.tot[li], dealStage, engStage1, maxRev, comps.roy.rates, set);
    market.upMode = upMode; market.btgShare = btg[0]; market.btgId = btg[1];
    if (o.termsOv) market = { ...market, ...o.termsOv };
    const extra0 = { D, academic: 0, royEnd: o.royEnd };
    const eM = runDeal(X0, market, extra0);
    const L = eM.lic;
    const num = L.pre, theta = V > 0 ? num / V : null;
    // 판매 마일스톤 제외 배분율(설계서 C8, 신고서는 판매 마일스톤을 대체로 제외)
    const thetaNoSm = V > 0 ? (num - L.smPV) / V : null;
    if (o.lite) { const dv = devBeforeDeal(tm, S, D);
      const pa = parallelIndications(parList, S, X0, eBase, D, Object.assign({ royEndOv: o.royEnd == null ? null : o.royEnd }, market), tm);
      if (pa) { const V2 = V + pa.addV, n2 = num + pa.addRoy;
        return { V: V2, theta: V2 > 0 ? n2 / V2 : null, thetaNoSm: V2 > 0 ? (n2 - L.smPV) / V2 : null, terms: market, pv: n2, smPV: L.smPV, disc: eBase.disc, peakSum: E.REGIONS.reduce((a, rg) => a + eBase.reg[rg].peak, 0) + pa.items.reduce((a, x) => a + x.peak, 0),
          DV0: tm.P * n2 * Math.pow(1 + eBase.disc, -tm.T) - dv.riskPV, DV0noSm: tm.P * (n2 - L.smPV) * Math.pow(1 + eBase.disc, -tm.T) - dv.riskPV }; }
      return { V, theta, thetaNoSm, terms: market, pv: num, smPV: L.smPV, disc: eBase.disc, peakSum: E.REGIONS.reduce((a, rg) => a + eBase.reg[rg].peak, 0),
      DV0: tm.P * num * Math.pow(1 + eBase.disc, -tm.T) - dv.riskPV, DV0noSm: tm.P * (num - L.smPV) * Math.pow(1 + eBase.disc, -tm.T) - dv.riskPV }; }
    // 유사 거래 오차범위(설계서 C1, 딜북 LOO 백테스트 330건: 선급금 오차배수 2.26, 총액 1.64, 실제값이 표본 IQR 안 42~44%)
    const errBand = { upLo: market.up / 2.26, upHi: market.up * 2.26, totLo: market.tot / 1.64, totHi: market.tot * 1.64, upMult: 2.26, totMult: 1.64 };
    // 보조 지표
    const X1 = clone(X);
    const eTax = runDeal(X1, market, { D, academic: o.academic || 0, royEnd: o.royEnd });
    const thetaPost = eTax.rnpv > 0 ? eTax.lic.value / eTax.rnpv : null;
    const ld = o.licenseeDisc != null ? o.licenseeDisc : set.licenseeDisc;
    const eLe = runDeal(X0, market, extra0, (Y) => { Y.discOv = ld; });
    const thetaLe = eLe.rnpv > 0 ? eLe.lic.pre / eLe.rnpv : null;
    // 목표 배분율과 가치 기준 조건
    const thetaT = o.theta != null ? o.theta : (tm.ss <= 1 ? set.thetaEarly : set.thetaLate);
    const pvFixed = market.up + L.msPV + L.smPV; // 배율 k 를 곱하는 부분
    const k = pvFixed > 0 ? (thetaT * V - L.royPV) / pvFixed : null;
    const value = k != null && k > 0 ? scaleTerms(market, k) : null;
    const eV = value ? runDeal(X0, value, extra0) : null;
    // 50:50 기준선(증권신고서 관행: PoC 이후 배분율 50%)
    const k50 = pvFixed > 0 ? (0.5 * V - L.royPV) / pvFixed : null;
    const half = k50 != null && k50 > 0 ? { k: k50, up: market.up * k50, tot: market.tot * k50 } : null;
    // 내재 피크매출(시장 조건 고정, 지역별 피크 동일 배율)
    const peakSum = E.REGIONS.reduce((a, rg) => a + eBase.reg[rg].peak, 0);
    const implied = (tt) => {
      const f = (m) => { const Y = clone(X0); scalePeaks(Y, eBase.reg, m); const r = runDeal(Y, market, extra0); return r.lic.pre - tt * r.rnpv; };
      let lo = 0.01, hi = 1, fh = f(hi);
      while (fh > 0 && hi < 1e4) { hi *= 2; fh = f(hi); }
      if (fh > 0) return null;
      if (f(lo) < 0) return { mult: lo, peak: lo * peakSum, below: true };
      for (let i = 0; i < 60; i++) { const mid = (lo + hi) / 2; if (f(mid) > 0) lo = mid; else hi = mid; }
      const m = (lo + hi) / 2; return { mult: m, peak: m * peakSum };
    };
    const imp = implied(thetaT);
    const impAlt = implied(thetaT === set.thetaEarly ? set.thetaLate : set.thetaEarly);
    // 추가 적응증
    const mkR = Object.assign({ royEndOv: o.royEnd == null ? null : o.royEnd }, market);
    const ad = parList.length ? parallelIndications(parList, S, X0, eBase, D, mkR, tm) : addIndications(X0, eBase, D, mkR, o);
    let add = null;
    if (ad) {
      const addRoy = ad.mode === "mult" ? L.royPV * ad.mult : ad.addRoy;
      const Vall = V + ad.addV, numAll = num + addRoy;
      add = { ...ad, addRoy, V: Vall, num: numAll, theta: Vall > 0 ? numAll / Vall : null, big: ad.mode !== "parallel" && ad.addV > V };
    }
    const thJ = add ? add.theta : theta, VJ = add ? add.V : V, numJ = add ? add.num : num;
    const judgeR = judge(thJ, VJ, numJ, market.up, tm.ss, o.bands || set.bands);
    const gap = V > 0 ? gapTable(X0, eBase, D, market, extra0, tm, thetaT, set, ld, add, theta) : null;
    if (gap && imp) gap.need.unshift({ key: "peak", name: "피크매출 배수", value: imp.mult, text: "합산 피크 " + Math.round(peakSum).toLocaleString("en-US") + " → " + Math.round(imp.peak).toLocaleString("en-US") });
    // 오늘 기준 기대가치
    const r = eBase.disc;
    const dev = devBeforeDeal(tm, S, D);
    const DV0 = tm.P * (num + (add && add.mode === "parallel" ? add.addRoy : 0)) * Math.pow(1 + r, -tm.T) - dev.riskPV; // 병행 다적응증은 로열티를 함께 받음
    // 설계서 C9: 시장 조건 수취액으로 계산하므로 자산 가치가 0 이하이거나 선급금보다 작으면 실현 근거가 약함
    const dv0Warn = !(V > 0) ? "자산 rNPV가 0 이하라 이 기대가치는 시장 조건이 그대로 성사된다는 가정에서만 성립" : V < market.up ? "자산 rNPV가 선급금보다 작아 이 기대가치는 시장 조건이 그대로 성사된다는 가정에서만 성립" : null;
    const eToday = (() => { const Z = clone(S); Z.tax = 0; return E.compute(Z, D); })();
    const res = {
      settings: set, timing: tm, dealStage, dealStageLabel: DEAL_STAGE_LABEL[dealStage], dealMod, comps, level: o.level || "med",
      V, maxRev, peakSum, disc: r, approvalProb: eBase.LOA,
      market: { terms: market, lic: L, pv: num, ratioToTotal: market.tot > 0 ? num / market.tot : null },
      theta, verdict: verdict(theta, o.bands || set.bands), thetaPost, verdictPost: verdict(thetaPost, o.bands || set.bands),
      postDetail: { recv: eTax.lic.value, rnpv: eTax.rnpv }, thetaLe, verdictLe: verdict(thetaLe, o.bands || set.bands), leDetail: { recv: eLe.lic.pre, rnpv: eLe.rnpv, disc: ld },
      thetaTarget: thetaT, k, half, thetaNoSm, errBand, value: value ? { terms: value, lic: eV.lic, pv: eV.lic.pre } : null,
      royTooHigh: V > 0 && k != null && k <= 0, vNonPos: !(V > 0),
      implied: imp, impliedAlt: impAlt, add, judge: judgeR, gap, DV0, dv0Warn, devBefore: dev, rnpvTodayPre: eToday.rnpv, rnpvToday: tm.e0.rnpv,
    };
    // 설계서 D4: 보수(피크 -20%, 할인율 15%, 1사분위, 판매 마일스톤 제외), 중립(현재 입력), 낙관(피크 +20%, 할인율 11%, 3사분위)
    if (!o.noScen) {
      const sc = (name, pm, dr, lv, noSm) => { const S3 = clone(S0); S3.peakMult = (S0.peakMult || 1) * pm; if (dr != null) S3.discOv = dr;
        const z = run(S3, D, DEALS, { ...o, level: lv, lite: true, noScen: true });
        return { name, peakMult: pm, disc: z.disc, level: lv, noSm, V: z.V, up: z.terms.up, tot: z.terms.tot, totNoSm: z.terms.tot - z.terms.sms.reduce((a, x) => a + x[1], 0),
          pv: noSm ? z.pv - z.smPV : z.pv, theta: noSm ? z.thetaNoSm : z.theta, DV0: noSm ? z.DV0noSm : z.DV0, peakSum: z.peakSum }; };
      res.scen = [sc("보수", 0.8, 0.15, "q1", true), sc("중립", 1, null, o.level || "med", false), sc("낙관", 1.2, 0.11, "q3", false)];
    }
    res.schedule = schedule(res, S, X0, market, extra0, tm, eM, eToday);
    res.pnl = pnl(res, S, tm, o);
    return res;
  }

  // 기술이전 전까지 라이선서 개발비(현재 시점 엔진, 위험조정 PV 와 연도별 명목)
  function devBeforeDeal(tm, S, D) {
    const e = tm.e0, m = e.model, Y = e.years;
    const s0 = tm.s0, ss = tm.ss;
    const ext = tm.T - (tm.parts[0] && tm.parts[0][0].indexOf("후보물질") === 0 ? tm.parts[0][1] : 0); // 엔진 시간축의 체결 시점
    let riskPV = 0, nomPV = 0; const byYear = {};
    for (let k = s0; k <= ss; k++) {
      const p = m[k];
      if (p.E === 0) continue;
      const end = Math.min(p.G, ext); // 체결 시점까지만
      if (end <= p.F) continue;
      Y.forEach((y) => {
        const ov = Math.max(0, Math.min(y.t + 1, end) - Math.max(y.t, p.F));
        if (ov <= 0) return;
        const c = (p.I * ov) / p.E;
        riskPV += c * p.H * y.df; nomPV += c * y.df;
        // 연도 배분: 엔진 1년 구간의 시작 달력연도
        const cy = calYear(y.year);
        byYear[cy] = byYear[cy] || { nom: 0, exp: 0 };
        byYear[cy].nom += c; byYear[cy].exp += c * p.H;
      });
    }
    return { riskPV, nomPV, byYear };
  }

  // ================= 모듈 D: 수취 일정
  function schedule(res, S, X0, t, extra0, tm, eM, eToday) {
    const L = eM.lic, base = X0.baseYear, LOA = eM.LOA, P = tm.P;
    const rows = [];
    const add = (year, item, nom, prob) => { if (!nom) return; rows.push({ year: calYear(year), item, nom, exp: nom * prob }); };
    add(base, "선급금", t.up, P);
    L.ms.forEach((x) => { if (x.inc && x.amt) add(base + x.t, x.name + " 마일스톤", x.amt, P * x.p); });
    eM.years.forEach((y, i) => {
      const ly = L.years[i];
      if (ly.smPay) add(y.year, "판매 마일스톤", ly.smPay, P * LOA);
      if (ly.roy) add(y.year, "로열티", ly.roy, P * LOA);
    });
    const byYear = {};
    rows.forEach((r) => { const b = (byYear[r.year] = byYear[r.year] || { year: r.year, items: [], nom: 0, exp: 0 }); if (!b.items.includes(r.item)) b.items.push(r.item); b.nom += r.nom; b.exp += r.exp; });
    const years = Object.values(byYear).sort((a, b) => a.year - b.year);
    const totNom = rows.reduce((a, r) => a + r.nom, 0), totExp = rows.reduce((a, r) => a + r.exp, 0);
    // 중단 시나리오별 누적 수취액(성공 경로 명목)
    const stops = [];
    let cum = t.up;
    const msOrd = L.ms.filter((x) => x.inc && x.amt);
    const stopNames = ["임상 1상", "임상 2상", "임상 3상", "허가심사(NDA/BLA)"];
    stops.push({ at: "체결 후 다음 마일스톤 전 중단", cum });
    msOrd.forEach((x) => { cum += x.amt; const nm = x.name.indexOf("진입") > 0 ? x.name.replace(" 진입", "") + " 진입 후 중단" : x.name.indexOf("신청") >= 0 ? "허가 신청 후 승인 실패" : null; if (nm) stops.push({ at: nm, cum }); });
    stops.push({ at: "승인 후 전 기간 판매", cum: totNom });
    // 제품 매출 곡선(성공 경로, 지역별)
    const sales = eM.years.map((y) => ({ year: calYear(y.year), us: y.sUS, eu: y.sEU, kr: y.sKR, rev: y.rev })).filter((y) => y.rev > 0.01);
    return { rows, years, totNom, totExp, stops, sales, peakYear: sales.reduce((a, y) => (y.rev > a.rev ? y : a), { rev: 0 }) };
  }

  // ================= 모듈 D: 라이선서 자산 단위 손익
  /* 신고서 관행 반영(2026-12-14): 판매 마일스톤은 기본 제외(o.pnlSm=true면 포함), L/O 체결 지연(o.loDelay 년, 수취만 뒤로 이동),
     L/O 성사확률(o.loProb, 기대값 표의 기술료수익에만 곱함). 체결 전 자체 개발비는 지연과 무관하게 현재 일정 유지(보수적). */
  function pnl(res, S, tm, o) {
    const sch = res.schedule, dev = res.devBefore.byYear;
    const ac = o.academic || 0, tax = S.tax, nolOn = o.nol !== false;
    const smOn = !!o.pnlSm, dly = Math.max(0, Math.round(o.loDelay || 0)), pLO = o.loProb == null ? 1 : o.loProb;
    const rows = sch.rows.filter((r) => smOn || r.item !== "판매 마일스톤");
    const rev = {}; // 지연 반영 달력 연도별 [명목, 기대값(성사확률 제외)]
    rows.forEach((r) => { const y = r.year + dly; rev[y] = rev[y] || { nom: 0, exp: 0, up: [0, 0] }; rev[y].nom += r.nom; rev[y].exp += r.exp; if (r.item === "선급금") { rev[y].up[0] += r.nom; rev[y].up[1] += r.exp; } });
    const up = res.market.terms.up, upYear = calYear(S.baseYear + tm.T) + dly;
    const spread = o.upfrontSpread || 0; // 선급금 기간 안분(년), 0이면 일시 인식
    const recog = {};
    for (let i = 0; i < spread; i++) recog[upYear + i] = (recog[upYear + i] || 0) + up / spread;
    const list = [...new Set([...Object.keys(dev).map(Number), ...Object.keys(rev).map(Number), ...Object.keys(recog).map(Number)])].sort((a, b) => a - b);
    const mk = (kind) => {
      let nol = 0;
      const ki = kind === "nom" ? 0 : 1, pf = kind === "nom" ? 1 : pLO;
      return list.map((yr) => {
        const s = rev[yr];
        let rv = s ? s[kind] : 0;
        if (spread > 0) rv = rv - (s ? s.up[ki] : 0) + (recog[yr] || 0) * (kind === "nom" ? 1 : tm.P);
        rv *= pf;
        const acad = -rv * ac;
        const dv = -(dev[yr] ? dev[yr][kind] : 0);
        const op = rv + acad + dv;
        let tx;
        if (nolOn) { if (op < 0) { nol += -op; tx = 0; } else { const use = Math.min(nol, op); nol -= use; tx = -(op - use) * tax; } } else tx = -Math.max(0, op) * tax;
        return { year: yr, rev: rv, acad, dev: dv, op, tax: tx, net: op + tx };
      });
    };
    const fx = S.fx;
    return { nom: mk("nom"), exp: mk("exp"), fx, krw: (v) => (v * fx) / 100, smOn, delay: dly, loProb: pLO };
  }

  /* 공모가 연결(신고서 관행): 목표연도(또는 연속 n개년) 확률 가중 순이익을 연 할인율로 평가 시점까지 할인해 평균하고 PER을 곱함.
     b = { target, years, disc, valYear, per, ipoDisc }. 금액은 USD 백만, 억원 환산은 fx(원/달러) 사용. */
  function bridge(P, b, fx) {
    const rows = P.exp, n = Math.max(1, Math.round(b.years || 1)), r = b.disc == null ? BRIDGE_REF.disc : b.disc;
    const items = [];
    for (let i = 0; i < n; i++) {
      const yr = b.target + i, x = rows.find((z) => z.year === yr), net = x ? x.net : 0, per = yr - b.valYear;
      items.push({ year: yr, net, period: per, df: Math.pow(1 + r, -per), pv: net * Math.pow(1 + r, -per) });
    }
    const pvAvg = items.reduce((a, x) => a + x.pv, 0) / n;
    const value = b.per ? pvAvg * b.per : null, ipo = value != null ? value * (1 - (b.ipoDisc || 0)) : null;
    const eok = (v) => (v == null ? null : (v * fx) / 100);
    return { items, n, disc: r, pvAvg, value, ipo, pvAvgKRW: eok(pvAvg), valueKRW: eok(value), ipoKRW: eok(ipo), ref: BRIDGE_REF };
  }

  // ================= 기술이전 시점별 비교
  function compareStages(S, D, DEALS, o) {
    const s0 = PH.indexOf(S.stage), out = [];
    for (let ss = s0; ss <= 4; ss++) {
      const oo = { ...o, target: ss, type: "during", alpha: ss === s0 ? Math.max(o.alpha || 0.5, S.progress) : (o.alpha == null ? 0.5 : o.alpha), theta: null, termsOv: null };
      try {
        const r = run(S, D, DEALS, oo);
        out.push({ stage: PH[ss], label: r.timing.label, T: r.timing.T, P: r.timing.P, up: r.market.terms.up, tot: r.market.terms.tot, n: r.comps.sample.length,
          level: r.comps.level, theta: r.theta, verdict: r.verdict, judge: r.judge, DV0: r.DV0, valueUp: r.value ? r.value.terms.up : null });
      } catch (e) { out.push({ stage: PH[ss], error: e.message }); }
    }
    return out;
  }

  const api = { run, bridge, BRIDGE_REF, BTG_UP, timing, findComps, allocate, compareStages, verdict, judge, SETTINGS, NEU, TRI_ROY, PAUL_LEADOPT, DEAL_MODS, RNPV_TO_DEAL_MOD, taToArea, modGroup, DEAL_STAGE, DEAL_STAGE_LABEL, quant };
  if (isNode) module.exports = api; else root.LO = api;
})(typeof window !== "undefined" ? window : globalThis);
