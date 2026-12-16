// 다적응증 합산(설계안 「다적응증 rNPV 입력 설계안」 권장안, 2026-12-13 승인). 엔진은 고치지 않고 적응증마다 엔진을 따로 돌려 더한다.
// D1 적응증별 단계와 시작 시차(기본: 주 적응증과 같은 단계에서 동시 시작) / D2 PoS는 적응증별 단계값 독립 / D3 주 적응증과 같은 단계, 시차 0이면 현재 단계 잔여 비용 1회
// D5 물질특허 공통: 특허 만료, 지역 LOE 직접 입력, 약가, GTN, 투여 기간, 출시 시차는 주 적응증 값 사용. 시차 L년은 기준연도를 L년 뒤로 두고 (1+할인율)^-L을 곱함(달력 연도 의존 항목 보존).
(function (root) {
  "use strict";
  const MAX_ADD = 3; // 주 적응증 포함 4개
  const RESET = ["pool", "setting", "recur", "bio", "line", "avail", "target", "treat", "peak"]; // 적응증에 따라 달라지는 지역 항목
  const clone = (o) => JSON.parse(JSON.stringify(o));
  const has = (x) => x !== null && x !== undefined && x !== "";

  // 저장값 정리: 목록에 있는 적응증만, 최대 3개
  function clean(list, D) {
    if (!Array.isArray(list)) return [];
    return list.filter((a) => a && a.indication && D.epi.some((x) => x[0] === a.indication)).slice(0, MAX_ADD).map((a) => ({
      indication: a.indication, line: a.line || "해당 없음", biomarker: a.biomarker || "없음", stage: a.stage || null,
      progress: has(a.progress) ? +a.progress : null, lag: has(a.lag) ? Math.max(0, +a.lag) : 0, shareOv: has(a.shareOv) ? +a.shareOv : null,
      classShare: has(a.classShare) ? +a.classShare : null, targetUS: has(a.targetUS) ? +a.targetUS : null }));
  }

  // 적응증 하나의 시나리오
  function scen(S, D, a, E) {
    const Z = clone(S); delete Z.addInd; delete Z.custom;
    const ep = D.epi.find((x) => x[0] === a.indication);
    Z.indication = a.indication;
    // 치료영역: 주 적응증이 같은 질환군이면 주 적응증 선택(예: 항암-면역항암)을 유지, 아니면 질환 기본값
    if (!ep || ep[1] !== ((D.epi.find((x) => x[0] === S.indication) || [])[1])) Z.ta = ep ? ep[19] : Z.ta;
    Z.line = a.line;
    const bmOk = D.biom.some((b) => b[0] === a.biomarker && (b[0] === "없음" || b[1] === a.indication));
    Z.biomarker = bmOk ? a.biomarker : "없음";
    Z.poolBasis = "자동(적응증 기본)"; Z.setting = "표 정의 세팅"; Z.priceSeg = "자동(적응증 기본)";
    for (const rg of E.REGIONS) for (const k of RESET) Z.reg[rg][k] = null;
    if (has(a.targetUS)) Z.reg.US.target = a.targetUS;
    Z.stage = a.stage || S.stage;
    const same = Z.stage === S.stage;
    Z.progress = has(a.progress) ? a.progress : same ? S.progress : 0;
    Z.posOv = [null, null, null, null, null]; Z.durOv = [null, null, null, null, null]; Z.costOv = [null, null, null, null, null]; Z.posLit = null;
    // PoS 문헌 고정(앱이 RNPV_POSFIX를 정의한 경우): 추가 적응증도 주 적응증과 같은 문헌, 적응증별 치료영역과 계수로
    if (typeof root.RNPV_POSFIX === "function") { try { const f = root.RNPV_POSFIX(Z, D); if (f) { Z.posOv = f.posOv.slice(); Z.posLit = f.label.slice(); } } catch (e) { /* 문헌 없음: 엔진 값 */ } }
    Z.shareOv = a.shareOv; Z.classShare = has(a.classShare) ? a.classShare : S.classShare;
    const lag = a.lag || 0, k = E.PHASES.indexOf(Z.stage);
    const shared = same && lag === 0 && k >= 0;
    if (shared) Z.costOv[k] = 0; // 같은 시험(바스켓, 확장 코호트)에서 함께 보는 현재 단계: 비용은 주 적응증에 한 번만
    Z.baseYear = S.baseYear + lag;
    return { Z, lag, shared, k };
  }

  // S: 주 적응증 시나리오(S.addInd 포함), R0: 주 적응증 결과. compute: 원래 엔진 함수
  function run(S, D, R0, E, compute) {
    const list = clean(S.addInd, D);
    if (!list.length) return null;
    const items = list.map((a, i) => {
      const { Z, lag, shared, k } = scen(S, D, a, E);
      let R;
      try { R = compute(Z, D, {}); } catch (e) { return { i: i + 2, a, err: e.message }; }
      const df = Math.pow(1 + R.disc, -lag);
      return { i: i + 2, a, Z, R, lag, shared, sharedStage: shared ? E.PHASES[k] : null, df, rnpv: R.rnpv * df, unrisked: R.unrisked * df,
        peak: R.peakTotal, LOA: R.LOA, apprYear: R.apprYear, startYear: Z.baseYear };
    });
    const ok = items.filter((x) => !x.err);
    const total = R0.rnpv + ok.reduce((s, x) => s + x.rnpv, 0);
    return { items, main: R0.rnpv, total, krw: total * S.fx / 100, unrisked: R0.unrisked + ok.reduce((s, x) => s + x.unrisked, 0),
      peak: R0.peakTotal + ok.reduce((s, x) => s + x.peak, 0), n: 1 + ok.length,
      note: "적응증별 엔진 결과의 합. 결손금(이월결손금)은 적응증마다 따로 계산되어 합산 시 공제가 덜 잡힐 수 있음(보수적)" };
  }

  // 브라우저: RNPV.compute를 감싸 S.addInd가 있으면 결과에 multi를 붙임(o.noMulti면 생략)
  function wrap(R0) {
    if (!R0 || R0.__multi) return;
    const c0 = R0.compute;
    R0.compute = function (X, D2, o) {
      const r = c0.call(this, X, D2, o);
      if (X && Array.isArray(X.addInd) && X.addInd.length && !(o && o.noMulti) && r) {
        try { r.multi = run(X, D2, r, R0, (Z, DD, oo) => c0.call(R0, Z, DD, oo)); } catch (e) { r.multi = null; r.multiErr = e.message; }
      }
      return r;
    };
    R0.__multi = true;
  }

  const api = { run, clean, scen, wrap, MAX_ADD };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else { root.RNPV_MULTI = api; wrap(root.RNPV); }
})(typeof window !== "undefined" ? window : globalThis);
