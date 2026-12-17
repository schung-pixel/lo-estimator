// rNPV 제출용 엑셀: 앱 엔진(RNPV.compute)과 같은 산식을 셀 수식으로 옮기고, 앱 계산값을 캐시값으로 넣는다.
(function (root) {
  "use strict";
  const XW = (typeof module !== "undefined" && module.exports) ? require("./xlsx_core.js") : root.XLSXW;
  const { Book, col } = XW;
  const has = (x) => x !== null && x !== undefined && x !== "";
  const isNum = (x) => typeof x === "number" && isFinite(x);
  const NY = 35;
  const YC = (t) => col(2 + t); // 연도 t의 열 (C..AK)
  const YL = YC(NY - 1);
  const PH = ["전임상", "임상 1상", "임상 2상", "임상 3상", "허가심사(NDA/BLA)"];
  const RG = ["US", "EU", "KR"], RGK = { US: "미국", EU: "EU4+UK", KR: "한국" };

  function build(S, D, R, meta) {
    meta = meta || {};
    const bk = new Book();
    const sh = {};
    for (const n of meta.preSheets || []) sh[n] = bk.sheet(n);
    // 다적응증(rNPV 앱 단계형 입력, 설계안 D4): 추가 적응증마다 수식 시트 1장 + 합산 시트. 기술이전 추정 통합문서는 자체 '추가 적응증' 시트를 씀
    const MI = !meta.preSheets && R.multi ? R.multi.items.filter((x) => !x.err) : [];
    const MSN = MI.map((x) => "적응증 " + x.i);
    for (const n of ["요약", "입력", "가정", "개발단계", "피크매출", "연도별모델", "rNPV"].concat(MI.length ? ["적응증 합산"].concat(MSN) : [], ["민감도", "기술이전", "계산방법", "출처", "검증"], S.nl && S.nl.rows ? ["자연어 입력"] : [])) sh[n] = bk.sheet((meta.rename && meta.rename[n]) || n);
    const st = {
      title: { font: "title" }, sub: { font: "sub" }, note: { font: "note", wrap: false }, noteW: { font: "note", wrap: true },
      head: { font: "head", fill: "head", align: "center", valign: "center", wrap: true }, headL: { font: "head", fill: "head", valign: "center", wrap: true },
      sec: { font: "bold", fill: "sec" }, lab: {}, labW: { wrap: true }, bold: { font: "bold" },
    };
    const inp = (fmt) => ({ font: "input", fill: "input", fmt, border: true });
    const bm = (fmt) => ({ fmt });                          // 벤치마크와 앱 값 상수(검은 글씨, 바탕 없음). 파란 글씨는 사용자 입력 전용
    const fx = (fmt) => ({ fmt });                          // 수식(글꼴은 참조에 따라 자동)
    const na = { fill: "na" };
    const F = (f, v) => ({ f, v });
    const IF0 = (o, b) => (has(o) ? o : b);

    // 출처 번호 (출처 시트와 같은 번호)
    const TA = D.pos.find((r) => r[0] === S.ta), MOD = D.mod.find((r) => r[0] === S.modality), BIO = D.bio.find((r) => r[0] === S.bioSel);
    const COST = D.cost.find((r) => r[0] === TA[15]);
    const EP = R.epiRow, BM = R.biomRow, SEG = D.seg.find((r) => r[0] === R.segment);
    const LOE = D.loeTab.find((r) => r[0] === R.com.loeType);
    const discRow = D.disc.find((r) => r[0] === S.discBasis) || D.disc[0];
    const discIdx = D.disc.indexOf(discRow);
    const discSrc = discIdx === 0 ? 3 : discIdx <= 2 ? 24 : 25;
    const posSrc = /Citeline/.test(S.ta) ? 2 : 1;
    const CUST = EP[1] === "직접 입력"; // 단계형 입력에서 사용자가 넣은 목록 외 질환
    const epiSrc = CUST ? "사용자 입력" : EP[1] === "신경퇴행" ? "17" : EP[1] === "혈액암" ? "14, 31, 32, 33, 34" : "14, 15, 16, 31";
    const nNum = (x) => (isNum(x) ? x : null);
    const bioN = String(BIO[9] || "").split("/");

    // =========================================================== 입력
    const I = sh["입력"]; const iR = {};
    I.set("A1", "입력: 사용자가 정한 항목", st.title);
    I.set("A2", "파란 글씨와 노란 바탕 셀만 바꾸면 모든 시트가 다시 계산됩니다. '앱에서 변경' 표시 항목은 벤치마크 DB 조회를 바꾸므로 앱에서 고친 뒤 다시 내보내야 합니다.", st.note);
    ["구분", "항목", "값", "단위", "바꾸는 곳", "설명"].forEach((h, i) => I.set(col(i) + "4", h, st.head));
    let r = 5;
    const inRow = (key, grp, label, val, unit, where, desc, fmt) => {
      I.set("A" + r, grp, st.lab); I.set("B" + r, label, st.lab);
      const lk = meta.inLink && meta.inLink[key];
      if (lk) { where = lk.where || (lk.f ? "연결 수식" : where); desc = lk.desc || desc; }
      const editable = where === "엑셀에서 변경 가능";
      if (lk && lk.f) I.set("C" + r, F(lk.f, val), { fmt });
      else I.set("C" + r, val === null || val === undefined ? "" : val, editable ? inp(fmt) : { fmt, fill: "na" });
      I.set("D" + r, unit || "", st.note); I.set("E" + r, where, editable ? { font: "input" } : st.note); I.set("F" + r, desc || "", st.note);
      iR[key] = "C" + r; r++;
    };
    const XL = "엑셀에서 변경 가능", APP = "앱에서 변경";
    const sec = (t) => { I.set("A" + r, t, st.sec); for (let c = 1; c < 6; c++) I.set(col(c) + r, "", st.sec); r++; };
    sec("기본");
    inRow("name", "기본", "자산명(시나리오)", S.name || "", "", APP, "");
    inRow("date", "기본", "내보낸 날짜", meta.dateStr || "", "", APP, "");
    inRow("baseYear", "기본", "평가 기준연도", S.baseYear, "년", XL, "모든 시점 t는 이 연도 1월 1일 기준", Number.isInteger(S.baseYear) ? "year" : "yr");
    inRow("fx", "기본", "환율", S.fx, "원/USD", XL, "요약, rNPV, 기술이전 시트의 원화 환산에 사용", "krw");
    inRow("tax", "기본", "법인세율(지방세 포함)", S.tax, "%", XL, "출처 13", "pct");
    inRow("discBasis", "기본", "할인율 기준", S.discBasis, "", APP, "적용 할인율은 가정 시트", null);
    inRow("comparator", "기본", "약가 비교 약물", S.comparator || "", "", XL, "약가 근거. 공시 핵심 가정 표(요약 시트)에 표시");
    inRow("p3", "기본", "3상 설계(단계형 입력)", S.p3 && S.p3.n > 0 ? `${S.p3.design}, ${S.p3.n}명 × ${S.p3.trials || 1}건` : "미입력(치료영역 평균 비용)", "", APP, S.p3 && S.p3.n > 0 ? "3상 비용 = 환자당 $93,145(ASPE 종양 3상) × 환자 수 × 시험 수 × 1.3, 가정 시트 3상 비용 직접 수정 칸에 반영" : "");
    inRow("regRisk", "기본", "허가 위험(서술)", S.regRisk || "", "", XL, "공시 핵심 가정 표(요약 시트)에 표시");
    sec("대상 적응증과 PoS 범주");
    inRow("indication", "대상", "적응증", S.indication, "", APP, "역학 벤치마크 조회 키");
    inRow("ta", "대상", "치료영역(PoS)", S.ta, "", APP, "PoS, 기간, 비용, 피크도달기간 조회 키");
    inRow("modality", "대상", "모달리티", S.modality, "", APP, "PoS 보정 계수와 LOE 유형 조회 키");
    inRow("bioSel", "대상", "바이오마커 환자선별(PoS)", S.bioSel, "", APP, "PoS 보정 계수 조회 키");
    inRow("biomarker", "대상", "대상 바이오마커", S.biomarker, "", APP, "양성률 조회 키");
    inRow("line", "대상", "치료 차수", S.line, "", XL, "해당 없음, 1차, 2차, 3차 이상 중 하나. 차수 도달률 수식에 사용");
    inRow("poolBasis", "대상", "환자 풀 기준(적용)", R.basis, "", APP, S.poolBasis.startsWith("자동") ? "적응증 기본값 자동 적용" : "직접 선택");
    inRow("setting", "대상", "대상 세팅", S.setting, "", APP, EP[9] ? "표 정의 세팅: " + EP[9] : "");
    inRow("segment", "대상", "약가 세그먼트(적용)", R.segment, "", APP, S.priceSeg.startsWith("자동") ? "적응증 기본값 자동 적용" : "직접 선택");
    sec("개발 단계");
    inRow("stageName", "개발", "현재 개발 단계", F(`CHOOSE(C${r + 1},"전임상","임상 1상","임상 2상","임상 3상","허가심사(NDA/BLA)")`, S.stage), "", "번호에서 자동", "아래 단계 번호를 바꾸면 함께 바뀜");
    inRow("stage", "개발", "현재 단계 번호", PH.indexOf(S.stage) + 1, "1~5", XL, "1 전임상, 2 임상 1상, 3 임상 2상, 4 임상 3상, 5 허가심사", "int");
    inRow("progress", "개발", "현재 단계 진행률", S.progress, "%", XL, "잔여 기간과 잔여 비용에만 반영. PoS는 그대로", "pct");
    inRow("costFactor", "개발", "개발비 배수", S.costFactor, "배", XL, "치료영역 평균 비용(ERG)에 곱함", "yr");
    sec("경쟁과 독점");
    inRow("entryOrder", "경쟁", "시장 진입 순서", S.entryOrder, "번째", XL, "1~6", "int");
    inRow("nComp", "경쟁", "경쟁군 총 제품 수", S.nComp, "개", XL, "1~8, 자사 포함. 진입 순서가 제품 수보다 크면 점유율 0", "int");
    inRow("diff", "경쟁", "차별화 수준", S.diff, "", APP, "계수는 가정 시트");
    inRow("classShare", "경쟁", "계열 점유율(해당 차수 중 경쟁 계열 비중)", has(S.classShare) ? S.classShare : "", "%", XL, "비우면 100%로 계산", "pct");
    inRow("loeTypeSel", "경쟁", "LOE 유형 선택", S.loeType, "", APP, "적용 유형은 가정 시트");
    inRow("orphan", "경쟁", "희귀의약품 지정", S.orphan, "예/아니오", XL, "LOE 연도 계산의 독점 기간 선택에 사용");
    inRow("patent", "경쟁", "물질특허 만료연도", S.patentExpiry, "년", XL, "", "year");
    sec("재무");
    inRow("cogs", "재무", "매출원가율", S.cogs, "%", XL, "", "pct");
    inRow("sga", "재무", "판관비율", S.sga, "%", XL, "", "pct");
    inRow("royIn", "재무", "로열티 지급률(도입 기술)", S.royIn, "%", XL, "", "pct");
    inRow("launchCost", "재무", "출시 전 상업화 비용", S.launchCost, "$mm", XL, "미국 출시 전 3년에 균등 배분. 출시까지 3년 미만이면 기준일 이전 몫은 이미 지출된 것으로 보고 제외", "usd");
    inRow("nolOn", "재무", "이월결손금 반영", S.nolOn, "예/아니오", XL, "성공 경로에서 개발비와 출시비를 결손금으로 누적");
    inRow("nolStart", "재무", "기존 이월결손금", S.nolStart || 0, "$mm", XL, "반영 '예'일 때만 사용", "usd");
    sec("민감도 폭");
    inRow("sPeak", "민감도", "피크매출 변동폭", S.sens.peak, "±%", XL, "", "pct");
    inRow("sDisc", "민감도", "할인율 변동폭", S.sens.disc, "±%p", XL, "", "pct");
    inRow("sMargin", "민감도", "비용률 변동폭", S.sens.margin, "±%p", XL, "", "pct");
    inRow("sPos", "민감도", "PoS 변동폭", S.sens.pos, "±%p", XL, "", "pct");
    sec("기술이전 조건");
    const L = S.lic;
    // 기술이전 조건을 입력하지 않은 rNPV 앱 내보내기: 앱 기본 예시 조건임을 시트마다 밝힘(기술이전 추정 앱은 preSheets로 구분)
    const RNE = root.RNPV || (typeof module !== "undefined" && module.exports ? (() => { try { return require("../engine/rnpv_engine.js"); } catch (e) { return null; } })() : null);
    const licDef = !meta.preSheets && !!(RNE && RNE.defaults) && JSON.stringify(L) === JSON.stringify(RNE.defaults(D).lic);
    const LDN = licDef ? "앱 기본 예시값(사용자 미입력)" : "";
    inRow("upfront", "기술이전", "선급금", L.upfront, "$mm", XL, LDN, "usd");
    inRow("academic", "기술이전", "원개발자 등 배분율(대학, 연구소, 공동개발사)", L.academic, "%", XL, "", "pct");
    inRow("royEnd", "기술이전", "로열티 종료연도 직접 입력", has(L.royEndOv) ? L.royEndOv : "", "년", XL, "비우면 지역별 LOE 연도에 종료", "year");
    const msNames = ["임상 1상 진입", "임상 2상 진입", "임상 3상 진입", "허가 신청(NDA/BLA 제출)", "미국 허가 승인", "유럽 출시"];
    msNames.forEach((nm, i) => inRow("ms" + i, "기술이전", "개발 마일스톤: " + nm, L.ms[i], "$mm", XL, "", "usd"));
    L.sms.forEach(([th, amt], i) => { inRow("smTh" + i, "기술이전", `판매 마일스톤 ${i + 1}: 연매출 기준`, th, "$mm", XL, "", "usd"); inRow("smAmt" + i, "기술이전", `판매 마일스톤 ${i + 1}: 금액`, amt, "$mm", XL, "", "usd"); });
    L.tiers.forEach(([rate, cap], i) => { inRow("tRate" + i, "기술이전", `로열티 ${i + 1}구간 요율`, rate, "%", XL, "", "pct"); if (i < 2) inRow("tCap" + i, "기술이전", `로열티 ${i + 1}구간 상한 매출`, cap, "$mm", XL, "", "usd"); });
    const yn = { list: ["예", "아니오"], msg: "예 또는 아니오" };
    I.validate(iR.line, { list: D.lists["치료 차수"], msg: "해당 없음, 1차, 2차, 3차 이상 중 하나" });
    I.validate(iR.orphan, yn); I.validate(iR.nolOn, yn);
    I.validate(iR.stage, { min: 1, max: 5, msg: "1~5의 정수" }); I.validate(iR.entryOrder, { min: 1, max: 6, msg: "1~6의 정수" }); I.validate(iR.nComp, { min: 1, max: 8, msg: "1~8의 정수" });
    I.validate(iR.progress, { type: "decimal", min: 0, max: 0.95, msg: "0%~95%" });
    for (const k of ["tax", "classShare", "cogs", "sga", "royIn", "academic", "tRate0", "tRate1", "tRate2"]) I.validate(iR[k], { type: "decimal", min: 0, max: 1, msg: "0%~100%" });
    for (const k of ["baseYear", "patent"]) I.validate(iR[k], { min: 2000, max: 2100, msg: "2000~2100" });
    I.width("A", 12); I.width("B", 40); I.width("C", 26); I.width("D", 10); I.width("E", 18); I.width("F", 60); I.freeze = "A5";
    // 문장으로 입력(자연어 입력 설계안 N4): 항목별 입력 경로. 자연어를 쓰지 않은 시나리오는 열이 생기지 않음
    if (S.nl && S.nl.rows) { I.set("G4", "입력 경로(문장 입력)", st.head); for (const x of S.nl.rows) if (x.ik && iR[x.ik]) I.set("G" + iR[x.ik].slice(1), x.kind, st.note); I.width("G", 16); }
    const IN = (k) => I.abs(iR[k]);

    // =========================================================== 가정
    const A = sh["가정"]; const aR = {};
    A.set("A1", "가정: 벤치마크 DB에서 고른 값", st.title);
    A.set("A2", "적용값(F열)만 계산에 쓰입니다. 적용값 = 직접 수정값(E열)이 있으면 그 값, 없으면 벤치마크 값(D열). E열에 값을 넣으면 벤치마크를 대체합니다.", st.note);
    ["구분", "항목", "단위", "벤치마크 값", "직접 수정", "적용값", "출처 번호", "원문 위치", "값의 성격", "비고", "적용 구분"].forEach((h, i) => A.set(col(i) + "4", h, st.head));
    r = 5;
    const asec = (t) => { A.set("A" + r, t, st.sec); for (let c = 1; c < 11; c++) A.set(col(c) + r, "", st.sec); r++; };
    // 원문 위치: 2026-12-13 원문 대조(Claude Doc 「앱 기본값 출처 원문 감사」)로 확인한 표·그림만 적고, 대조하지 않은 출처는 그렇게 표시
    const LOC = (key, src) => {
      const k = key.replace(/[0-9]+$/, ""), n = +String(key).replace(/^\D+/, "") || 0;
      if (key === "disc") return src === 3 ? "ASPE Ch.5 5.7절" : src === 24 ? "Damodaran wacc.html(2026-01), 해당 업종 행" : "원문 쪽·표 미대조";
      if (key === "posB0" || key === "dur0" || k === "costB" || k === "cost") return "ASPE Ch.5 Table 2";
      if (k === "posB") return src === 1 ? "BIO 2021 Fig 2, 7, 8b(치료영역 행)" : src === 2 ? "Norstella 2024 본문" : "원문 쪽·표 미대조";
      if (k === "posC") return (n === 0 || n === 4 || src === "") ? "해당 없음" : "BIO 2021 Fig 10b";
      if (k === "posD") return (n === 0 || n === 4) ? "해당 없음" : "BIO 2021 Fig 11";
      if (k === "pos") return n === 0 ? "ASPE Ch.5 Table 2" : "산출값(위 행들의 곱, 원문 값은 각 행 위치)";
      if (k === "dur") return "BIO 2021 Fig 17";
      if (key === "ttp") return "Tendler 2026 Table 2";
      if (src === "" || src === null || src === undefined) return "해당 없음(산출값 또는 모델 가정치)";
      return "원문 쪽·표 미대조(출처 시트 비고 참조)";
    };
    // bench: number | {f,v}; ovr: 사용자 수정값(없으면 ""); applied: 엔진 적용값
    const aRow = (key, grp, label, unit, bench, ovr, applied, src, loc, nature, note, fmt, opt = {}) => {
      A.set("A" + r, grp); A.set("B" + r, label, st.labW); A.set("C" + r, unit || "", st.note);
      A.set("D" + r, bench, (bench && typeof bench === "object") ? fx(fmt) : bm(fmt));
      if (opt.noOv) { A.set("E" + r, "", na); A.set("F" + r, F(`D${r}`, applied), fx(fmt)); A.set("K" + r, "벤치마크", st.note); }
      else {
        A.set("E" + r, has(ovr) ? ovr : "", inp(fmt));
        A.set("F" + r, F(`IF(E${r}="",D${r},E${r})`, applied), fx(fmt));
        A.set("K" + r, F(`IF(E${r}="","벤치마크","벤치마크를 직접 수정")`, has(ovr) ? "벤치마크를 직접 수정" : "벤치마크"), st.note);
      }
      A.set("G" + r, src === null || src === undefined ? "" : String(src), { align: "center" }); A.set("H" + r, loc || LOC(key, src), st.note);
      A.set("I" + r, nature || "", st.labW); A.set("J" + r, note || "", st.noteW);
      aR[key] = r; r++;
    };
    const AF = (k) => A.abs("F" + aR[k]);
    asec("할인율");
    aRow("disc", "재무", "할인율", "%", discRow[1], S.discOv, R.disc, discSrc, "", "기관 자료 값", discRow[0] + ". " + discRow[2], "pct");
    asec("단계별 PoS, 기간, 비용 (치료영역: " + S.ta + ", 모달리티: " + S.modality + ", 바이오마커 선별: " + S.bioSel + ")");
    for (let k = 0; k < 5; k++) {
      const p = R.phases[k], nm = PH[k];
      const nTA = k === 0 ? null : TA[7 + k - 1], nMod = (k === 0 || k === 4) ? null : MOD[5 + k - 1];
      if (k === 0) aRow("posB0", "개발", nm + " 다음 단계 전환확률(비임상)", "%", p.B, "", p.B, 3, "", "실측(ERG 모델 파라미터)", "치료영역 구분 없음", "pct", { noOv: true });
      else aRow("posB" + k, "개발", nm + " PoS: 치료영역 값", "%", p.B, "", p.B, posSrc, "", isNum(nTA) ? `실측(n=${nTA.toLocaleString("en-US")})${nTA < 30 ? ", 소표본" : ""}` : "실측(n 미공개)", "", "pct", { noOv: true });
      if (k === 0 || k === 4) {
        aRow("posC" + k, "개발", nm + " 모달리티 계수", "배", 1, "", 1, "", "", "해당 없음", k === 0 ? "전임상은 보정 미적용" : "허가심사는 보정 미적용", "x", { noOv: true });
        aRow("posD" + k, "개발", nm + " 바이오마커 계수", "배", 1, "", 1, "", "", "해당 없음", k === 0 ? "전임상은 보정 미적용" : "허가심사는 보정 미적용", "x", { noOv: true });
      } else {
        aRow("posC" + k, "개발", nm + " 모달리티 계수", "배", p.C, "", p.C, S.modality === "미적용" ? "" : 1, "", S.modality === "미적용" ? "보정 없음(1.0)" : `모달리티 PoS ÷ 전체평균 PoS(n=${isNum(nMod) ? nMod : "미공개"})${isNum(nMod) && nMod < 30 ? ", 소표본" : ""}`, "", "x", { noOv: true });
        aRow("posD" + k, "개발", nm + " 바이오마커 계수", "배", p.D, "", p.D, 1, "", `바이오마커 ${S.bioSel} PoS ÷ 전체평균 PoS(n=${bioN[k - 1] || "미공개"})`, "", "x", { noOv: true });
      }
      const pb = aR["posB" + k], pc = aR["posC" + k], pd = aR["posD" + k];
      aRow("pos" + k, "개발", nm + " PoS(다음 단계 전환확률)", "%", F(`MIN(0.99,F${pb}*IF(F${pc}<1,F${pc},MAX(F${pc},F${pd})))`, p.E), S.posOv[k], p.G, k === 0 ? 3 : posSrc, "", "산출값", "모달리티 계수가 1 미만이면 치료영역 값 × 모달리티 계수(하향 보정은 항상 반영), 1 이상이면 치료영역 값 × max(모달리티 계수, 바이오마커 계수). 상한 99%. 계수 곱은 모달리티, 바이오마커, 치료영역이 서로 독립이라는 모델 가정에 따른 결합이며 원문 통계가 아님" + (S.posLit && S.posLit[k] && has(S.posOv[k]) ? ". 직접 수정값은 PoS 문헌 고정: " + S.posLit[k] : ""), "pct");
      aRow("dur" + k, "개발", nm + " 기간", "년", p.H, S.durOv[k], p.J0, k === 0 ? 3 : 1, "", k === 0 ? "실측(ERG)" : (/기간/.test(TA[18] || "") ? "대리값: " + TA[18] : "실측"), "", "yr");
      aRow("costB" + k, "개발", nm + " 비용 기준값(" + COST[1] + ")", "$mm", COST[2 + k], "", COST[2 + k], 3, "", "모델 파라미터(치료영역 평균, 시험 설계 미반영)" + (COST[1] !== S.ta ? ", 대리값(" + COST[1] + " 비용 사용)" : ""), (TA[18] && /비용/.test(TA[18]) ? TA[18] : "치료영역 비용 매핑: " + TA[15]) + (k === 3 ? ". ASPE 3상 평균은 시험 1건 약 293명 기준이라 무작위 확증 시험에는 낮을 수 있음(Hsiue 2020 활성대조 중앙값 $67.6M, PMID 32114790)" : ""), "usd", { noOv: true });
      aRow("cost" + k, "개발", nm + " 비용", "$mm", F(`F${aR["costB" + k]}*${IN("costFactor")}`, p.K), S.costOv[k], p.M, 3, "", "산출값", "기준값 × 개발비 배수(입력 시트)" + (k === 3 && S.p3 && S.p3.n > 0 ? `. 직접 수정값은 단계형 입력 3상 설계(${S.p3.design}, ${S.p3.n}명 × ${S.p3.trials || 1}건 × $93,145 × 1.3)` : ""), "usd");
    }
    asec("상업화");
    aRow("ttp", "상업화", "피크 도달기간", "년", R.com.ttpB, S.ttpOv, R.com.ttp, 4, "Tendler 2026 Table 2", `실측 중앙값(n=${TA[17]})${TA[17] < 10 ? ", 소표본" : ""}`, (TA[18] && /피크/.test(TA[18]) ? TA[18] + ". " : "") + "모델은 이 값을 피크의 약 90% 도달 시점으로 씀(원문의 피크 도달 정의와 같지 않을 수 있음)", "yr");
    // 진입 순서 점유율 표는 아래에 따로 둔다(행 번호는 나중에 채움)
    const entryRowAt = r; r++;
    aRow("diff", "상업화", "차별화 계수(앱 선택: " + S.diff + ")", "배", R.com.diffB, S.diffOv, R.com.diffF, 6, "", "모델 가정치", "열위 0.7, 동등 1.0, 우위 1.3", "x2");
    const classF = `IF(${IN("classShare")}="",1,${IN("classShare")})`;
    const shareRowAt = r; r++;
    aRow("loe1", "상업화", "LOE 후 1년차 잔존율", "%", R.com.loe1B, S.loe1Ov, R.com.loe1, R.com.loeType === D.loeSM ? 9 : 10, "", "2차 자료 근사", LOE[5], "pct");
    aRow("loe2", "상업화", "LOE 후 2년차 잔존율", "%", R.com.loe2B, S.loe2Ov, R.com.loe2, R.com.loeType === D.loeSM ? 9 : 10, "", "모델 가정치", "", "pct");
    aRow("loe3", "상업화", "LOE 후 3년차 잔존율", "%", R.com.loe3B, S.loe3Ov, R.com.loe3, R.com.loeType === D.loeSM ? 9 : 8, "", "모델 가정치", "", "pct");
    aRow("decay", "상업화", "LOE 4년차부터 연간 감소율", "%", R.com.decayB, S.decayOv, R.com.decay, 8, "", "모델 가정치", "", "pct");
    A.set("A" + r, "상업화"); A.set("B" + r, "LOE 잠식 유형(적용)"); A.set("D" + r, "", {}); A.set("F" + r, R.com.loeType, { align: "left" }); A.set("I" + r, S.loeType.startsWith("자동") ? "모달리티 기준 자동" : "직접 선택", st.labW); aR.loeType = r; r++;
    const l12B = isNum(EP[14]) ? EP[14] : D.gen[0], l23B = isNum(EP[15]) ? EP[15] : D.gen[1];
    aRow("l12", "시장", "1차→2차 치료 전환율", "%", l12B, "", l12B, isNum(EP[14]) ? 37 : "", "", isNum(EP[14]) ? "실측(적응증 자료)" : "모델 가정치(적응증 자료 없음)", "", "pct", { noOv: true });
    aRow("l23", "시장", "2차→3차 치료 전환율", "%", l23B, "", l23B, isNum(EP[15]) ? 37 : "", "", isNum(EP[15]) ? "실측(적응증 자료)" : "모델 가정치(적응증 자료 없음)", "", "pct", { noOv: true });
    const ln = IN("line");
    aRow("line", "시장", F(`"차수 도달률("&${ln}&")"`, "차수 도달률(" + S.line + ")"), "%", F(`IF(OR(${ln}="해당 없음",${ln}="1차"),1,IF(${ln}="2차",F${aR.l12},F${aR.l12}*F${aR.l23}))`, R.reg.US.lineB), "", R.reg.US.lineB, "", "", "산출값", "1차 이하 100%, 2차 = 1→2 전환율, 3차 이상 = 1→2 × 2→3", "pct", { noOv: true });
    // 진입 순서 점유율 + 시장 점유율
    const er = entryRowAt;
    A.set("A" + er, "상업화"); A.set("B" + er, F(`"진입 순서 점유율("&${IN("entryOrder")}&"번째 / "&${IN("nComp")}&"개)"`, `진입 순서 점유율(${S.entryOrder}번째 / ${S.nComp}개)`), st.labW); A.set("C" + er, "%", st.note);
    aR.entry = er;
    A.set("I" + er, "모델 가정치(타 산업 일반화): 후발주자 점유율 ≈ 1/√진입순서를 제품 수로 정규화. 의약품 교차점검은 Ridley 2015 참고", st.labW); A.set("G" + er, "5", { align: "center" }); A.set("H" + er, "아래 진입 순서 표", st.note);
    A.set("K" + er, "벤치마크", st.note);
    const sr = shareRowAt; aR.share = sr;
    A.set("A" + sr, "상업화"); A.set("B" + sr, "피크 시장 점유율", st.labW); A.set("C" + sr, "%", st.note);
    A.set("D" + sr, F(`MIN(0.9,F${er}*F${aR.diff})*${classF}`, R.com.shareB), fx("pct"));
    A.set("E" + sr, has(S.shareOv) ? S.shareOv : "", inp("pct"));
    A.set("F" + sr, F(`IF(E${sr}="",D${sr},E${sr})`, R.com.share), fx("pct"));
    A.set("G" + sr, "5, 6", { align: "center" }); A.set("H" + sr, "", st.note); A.set("I" + sr, "산출값", st.labW);
    A.set("J" + sr, "min(90%, 진입 순서 점유율 × 차별화 계수) × 계열 점유율", st.noteW);
    A.set("K" + sr, F(`IF(E${sr}="","벤치마크","벤치마크를 직접 수정")`, has(S.shareOv) ? "벤치마크를 직접 수정" : "벤치마크"), st.note);
    asec("규제: 출시 시차와 독점 규칙");
    aRow("apEU", "규제", "EU 승인 시차(미국 승인 후)", "년", D.apLag[0], "", D.apLag[0], 19, "", "실측 코호트 값", "FDA→EMA 승인 약 13개월", "yr", { noOv: true });
    aRow("apKR", "규제", "한국 승인 시차(미국 승인 후)", "년", D.apLag[1], "", D.apLag[1], 20, "", "실측 코호트 값", "MFDS 승인 시차 약 18개월(Choi 2023)", "yr", { noOv: true });
    aRow("euNew", "규제", "EU 신규 제약 패키지 적용 시작 연도", "년", D.euNewYr, "", D.euNewYr, 28, "", "모델 가정치", "이 연도 이후 EMA 허가분에 신규 규칙 적용 가정", "year", { noOv: true });
    r++;
    A.set("A" + r, "독점 규칙", st.sub); r++;
    const RH = ["D", "E", "F", "G", "H"];
    A.set("B" + r, "규칙", st.headL); A.set("C" + r, "", st.head); ["특허연장 상한(년)", "허가 후 잔존 상한(년)", "저분자 독점(년)", "바이오 독점(년)", "희귀 독점(년)"].forEach((h, i) => A.set(RH[i] + r, h, st.head));
    A.set("I" + r, "", st.head); A.set("J" + r, "근거", st.headL); A.height(r, 30); r++;
    const rulesTop = r;
    D.loeRules.forEach((row) => { A.set("B" + r, row[0]); for (let j = 1; j <= 5; j++) A.set(RH[j - 1] + r, row[j], bm("y1")); A.set("J" + r, row[6] || "", st.noteW); r++; });
    const RU = (i, j) => A.abs(RH[j - 1] + (rulesTop + i)); // i: 0 US,1 EU현행,2 EU신규,3 KR; j: 1 cap,2 pc,3 sm,4 bio,5 orphan
    r++;
    A.set("A" + r, `진입 순서 점유율 표 (행: 경쟁군 총 제품 수, 열: 진입 순서)`, st.sub); r++;
    const EH = ["D", "E", "F", "G", "H", "I"];
    A.set("B" + r, "총 제품 수(행), 진입 순서(열)", st.headL); A.set("C" + r, "", st.head); EH.forEach((c, i) => A.set(c + r, i + 1, st.head)); r++;
    const entTop = r;
    for (let j = 0; j < 8; j++) { A.set("B" + r, j + 1, { font: "bold", align: "center" }); EH.forEach((c, i) => { const v = D.entry[i][j]; A.set(c + r, isNum(v) ? v : "", bm("pct")); }); r++; }
    const entRange = `$D$${entTop}:$I$${entTop + 7}`;
    A.set("D" + er, F(`IF(${IN("entryOrder")}>${IN("nComp")},0,INDEX(${entRange},${IN("nComp")},${IN("entryOrder")}))`, R.com.entryShare), fx("pct"));
    A.set("E" + er, "", na); A.set("F" + er, F(`D${er}`, R.com.entryShare), fx("pct"));
    A.width("A", 9); A.width("B", 38); A.width("C", 7); A.width("D", 13); A.width("E", 11); A.width("F", 13); A.width("G", 9); A.width("H", 12); A.width("I", 30); A.width("J", 48); A.width("K", 16);
    A.freeze = "C5";

    // =========================================================== 개발단계
    const P = sh["개발단계"]; const pR = {};
    const MR = { t: 16, year: 17, mid: 18, df: 19, dev0: 20, devTot: 25, launch: 26, lf: { US: 27, EU: 28, KR: 29 }, s: { US: 30, EU: 31, KR: 32 }, rev: 33,
      cogs: 34, sga: 35, roy: 36, ebit: 37, nolOpen: 38, taxable: 39, taxv: 40, tax0: 41, ccf: 42, ccfRisk: 43, devRisk: 44, launchRisk: 45, fcf: 46, pv: 47, cum: 48,
      unr: 49, unrPV: 50, d: { US: 51, EU: 52, KR: 53 }, revDelay: 54, launchD: 55, nolOpenD: 56, taxableD: 57, taxD: 58, ccfDelay: 59, launchRiskD: 60, pvD: 61, lk0: 63 };
    const M = sh["연도별모델"];
    const MROW = (row) => M.range(YC(0) + row, YL + row);
    P.set("A1", "개발단계: 단계별 잔여 기간, 비용, 도달 확률", st.title);
    P.set("A2", "현재 단계 번호와 진행률은 입력 시트, PoS와 기간과 비용은 가정 시트의 적용값을 씁니다.", st.note);
    const ph = ["단계", "번호", "포함(1=남은 단계)", "PoS 적용", "기간 적용(년)", "비용 적용($mm)", "잔여 기간(년)", "시작 시점(t)", "종료 시점(t)", "도달 확률", "잔여 비용($mm)", "개발비 현재가치($mm)", "위험조정 개발비 PV($mm)", "PoS(치료영역 원값, 보정 제외)", "도달 확률(보정 제외)", "출시비 PV: 이 구간 지출분($mm)", "위험조정 출시비 PV($mm)"];
    ph.forEach((h, i) => P.set(col(i) + "4", h, st.head)); P.height(4, 45);
    const stg = IN("stage"), prog = IN("progress");
    for (let k = 0; k < 5; k++) {
      const rr = 5 + k, m = R.model[k], o = k + 1;
      P.set("A" + rr, PH[k], st.bold); P.set("B" + rr, o, { align: "center" });
      P.set("C" + rr, F(`IF(B${rr}>=${stg},1,0)`, m.inc), fx("int"));
      P.set("D" + rr, F(AF("pos" + k), m.D), fx("pct"));
      P.set("E" + rr, F(`MAX(0.1,${AF("dur" + k)})`, R.phases[k].J), fx("yr"));
      P.set("F" + rr, F(AF("cost" + k), R.phases[k].M), fx("usd"));
      P.set("G" + rr, F(`IF(B${rr}<${stg},0,IF(B${rr}=${stg},E${rr}*(1-${prog}),E${rr}))`, m.E), fx("yr"));
      P.set("H" + rr, k === 0 ? F("0", 0) : F(`I${rr - 1}`, m.F), fx("yr"));
      P.set("I" + rr, F(`H${rr}+G${rr}`, m.G), fx("yr"));
      P.set("J" + rr, k === 0 ? F(`IF(B${rr}<${stg},0,1)`, m.H) : F(`IF(B${rr}<${stg},0,IF(B${rr}=${stg},1,J${rr - 1}*D${rr - 1}))`, m.H), fx("pct"));
      P.set("K" + rr, F(`IF(B${rr}<${stg},0,IF(B${rr}=${stg},F${rr}*(1-${prog}),F${rr}))`, m.I), fx("usd"));
      P.set("L" + rr, F(`SUMPRODUCT(${MROW(MR.dev0 + k)},${MROW(MR.df)})`, m.J), fx("usd"));
      P.set("M" + rr, F(`J${rr}*L${rr}`, m.K), fx("usd"));
      const pTA = IF0(S.posOv[k], R.phases[k].B);
      P.set("N" + rr, F(`IF(${A.abs("E" + aR["pos" + k])}="",${AF("posB" + k)},${A.abs("E" + aR["pos" + k])})`, pTA), fx("pct"));
      P.set("O" + rr, k === 0 ? F(`IF(B${rr}<${stg},0,1)`, R.hTA[0]) : F(`IF(B${rr}<${stg},0,IF(B${rr}=${stg},1,O${rr - 1}*N${rr - 1}))`, R.hTA[k]), fx("pct"));
    }
    for (let k = 0; k < 6; k++) {
      const rr = 5 + k;
      P.set("P" + rr, F(`SUMPRODUCT(${MROW(MR.lk0 + k)},${MROW(MR.df)})`, R.launchPV[k]), fx("usd"));
      P.set("Q" + rr, F(`J${rr}*P${rr}`, R.launchPV[k] * (k < 5 ? R.model[k].H : R.LOA)), fx("usd"));
    }
    P.set("A10", "허가 승인 후(출시비 가중용)", st.bold); P.set("J10", F("C11", R.LOA), fx("pct"));
    P.set("A11", "누적 승인확률(LOA)", st.bold); P.set("C11", F("J9*D9", R.LOA), fx("pct2")); pR.LOA = "C11"; P.set("D11", "허가심사 도달 확률 × 허가심사 PoS", st.note);
    P.set("A12", "미국 승인 시점(t, 년)", st.bold); P.set("C12", F("I9", R.tAppr), fx("yr")); pR.tAppr = "C12"; P.set("D12", "허가심사 종료 시점", st.note);
    P.set("A13", "미국 승인 연도", st.bold); P.set("C13", F(`${IN("baseYear")}+C12`, R.apprYear), fx("y1")); pR.apprYear = "C13"; P.set("D13", "기준연도 + 승인 시점", st.note);
    P.set("A14", "누적 승인확률(보정 제외)", st.bold); P.set("C14", F("O9*N9", R.loaTA), fx("pct2")); pR.loaTA = "C14"; P.set("D14", "모달리티와 바이오마커 보정을 뺀 값. rNPV 시트의 보정 제외 rNPV에 사용", st.note);
    P.set("A15", "위험조정 개발비 PV 합계($mm)", st.bold); P.set("C15", F("SUM(M5:M9)", R.model.reduce((a, p) => a + p.K, 0)), fx("usd")); pR.sumK = "C15";
    P.set("A16", "위험조정 출시비 PV 합계($mm)", st.bold); P.set("C16", F("SUM(Q5:Q10)", R.N8r), fx("usd")); pR.launchR = "C16"; P.set("D16", "출시비를 지출 시점이 속한 구간의 도달 확률로 가중(허가 후는 LOA)", st.note);
    P.set("A18", "PoS 결합 규칙", st.sub);
    P.set("A19", "D열 PoS = 치료영역 원값(N열) × 계수. 모달리티 계수가 1 미만이면 그 계수를 그대로 곱하고, 1 이상이면 모달리티와 바이오마커 계수 중 큰 값 하나만 곱함(상한 99%). 계수 결합은 세 분류가 서로 독립이라는 모델 가정이며 BIO 원문 통계에는 없는 방식.", st.note);
    P.set("A20", "C14(보정 제외 LOA)는 원문 치료영역 PoS만으로 계산한 누적 승인확률로, 계수 보정의 영향을 비교하기 위한 값.", st.note);
    P.width("A", 30); for (let c = 1; c < 17; c++) P.width(c, 13); P.width("B", 6);
    P.freeze = "B5";
    const PA = (k) => P.abs(pR[k]);

    // =========================================================== 피크매출
    const K = sh["피크매출"]; const kR = {};
    K.set("A1", "피크매출: 지역별 환자 풀에서 피크매출까지", st.title);
    K.set("A2", `적응증: ${S.indication}, 환자 풀 기준: ${R.basis}, 세팅: ${S.setting}${EP[9] ? " (" + EP[9] + ")" : ""}, 바이오마커: ${S.biomarker}, 약가 세그먼트: ${R.segment}`, st.note);
    K.set("A3", F(`"치료 차수: "&${IN("line")}`, "치료 차수: " + S.line), st.note);
    K.set("A4", "항목", st.head); K.set("B4", "단위", st.head);
    const RC = { US: ["C", "D", "E"], EU: ["F", "G", "H"], KR: ["I", "J", "K"] };
    RG.forEach((rg) => { K.set(RC[rg][0] + "4", RGK[rg], st.head); K.set(RC[rg][1] + "4", "", st.head); K.set(RC[rg][2] + "4", "", st.head); K.merge(RC[rg][0] + "4", RC[rg][2] + "4");
      ["벤치마크", "직접 수정", "적용값"].forEach((h, i) => K.set(RC[rg][i] + "5", h, st.head)); });
    ["출처 번호", "값의 성격", "비고", "직접 수정 지역"].forEach((h, i) => { K.set(col(11 + i) + "4", h, st.head); K.set(col(11 + i) + "5", "", st.head); K.merge(col(11 + i) + "4", col(11 + i) + "5"); });
    K.set("A5", "", st.head); K.set("B5", "", st.head); K.merge("A4", "A5"); K.merge("B4", "B5");
    r = 6;
    // spec per region: {bench: number|{f,v}|null(n/a), ov, applied, fmt}
    const kRow = (key, label, unit, spec, src, nature, note, opt = {}) => {
      K.set("A" + r, label, st.labW); K.set("B" + r, unit, st.note);
      for (const rg of RG) {
        const [cB, cO, cA] = RC[rg], x = spec(rg);
        if (x.direct) { // 사용자 입력 값만 있는 항목
          K.set(cB + r, "", na); K.set(cO + r, "", na); K.set(cA + r, x.applied, inp(x.fmt));
        } else if ("only" in x) { // 수식만 있는 항목
          K.set(cB + r, "", na); K.set(cO + r, "", na); K.set(cA + r, x.only, fx(x.fmt));
        } else {
          K.set(cB + r, x.bench, (x.bench && typeof x.bench === "object") ? fx(x.fmt) : bm(x.fmt));
          K.set(cO + r, has(x.ov) ? x.ov : "", inp(x.fmt));
          K.set(cA + r, F(`IF(${cO}${r}="",${cB}${r},${cO}${r})`, x.applied), fx(x.fmt));
        }
      }
      K.set("L" + r, src == null ? "" : String(src), { align: "center" }); K.set("M" + r, nature || "", st.labW); K.set("N" + r, note || "", st.noteW);
      if (!opt.noOvCol) {
        const parts = RG.filter((rg) => !spec(rg).direct && !("only" in spec(rg))).map((rg) => `IF(${RC[rg][1]}${r}<>"","${RGK[rg]} ","")`);
        const cur = RG.filter((rg) => { const x = spec(rg); return !x.direct && !("only" in x) && has(x.ov); }).map((rg) => RGK[rg]).join(" ");
        K.set("O" + r, parts.length ? F(`TRIM(${parts.join("&")})`, cur) : "", st.note);
      }
      kR[key] = r; r++;
    };
    const KA = (key, rg) => RC[rg][2] + kR[key];
    const reg = R.reg, O = S.reg;
    const ki = { US: 0, EU: 1, KR: 2 };
    const poolRaw = (rg) => (R.basis === "연간 발생" ? EP[3 + ki[rg]] : EP[6 + ki[rg]]);
    kRow("pool", "환자 풀(" + R.basis + ")", "명", (rg) => ({ bench: reg[rg].poolB, ov: O[rg].pool, applied: reg[rg].pool, fmt: "int" }), epiSrc,
      CUST ? "사용자 입력" + (RG.some((rg) => !isNum(poolRaw(rg))) ? "(비운 지역은 0)" : "") : RG.some((rg) => !isNum(poolRaw(rg))) ? "실측(자료 없는 지역은 0)" : "실측", CUST ? EP[20] : "적응증 비고는 출처 시트 참조");
    kRow("setting", "세팅 비율", "%", (rg) => ({ bench: reg[rg].settingB, ov: O[rg].setting, applied: reg[rg].setting, fmt: "pct" }), CUST ? "사용자 입력" : "14, 15, 16, 31",
      S.setting === "전체 환자" ? "전체 환자 선택(100%)" : CUST ? "사용자 입력(대상 비율)" : "실측" + (RG.some((rg) => reg[rg].settingMiss) ? "(자료 없는 지역은 0)" : ""), EP[9] ? "정의: " + EP[9] : "");
    kRow("recur", "재발 가산 비율", "%", (rg) => ({ bench: reg[rg].recurB, ov: O[rg].recur, applied: reg[rg].recur, fmt: "pct" }), 30,
      S.setting === "전체 환자" ? "전체 환자 선택(0)" : "실측 조합(국소 비율 × 재발률)", EP[25] || "");
    kRow("bio", "바이오마커 양성률", "%", (rg) => ({ bench: reg[rg].bioB, ov: O[rg].bio, applied: reg[rg].bio, fmt: "pct" }), S.biomarker === "없음" ? "" : 18,
      S.biomarker === "없음" ? "해당 없음(100%)" : "실측", typeof BM[5] === "string" ? BM[5] : "");
    kRow("line", "차수 도달률", "%", (rg) => ({ bench: F(AF("line"), reg[rg].lineB), ov: O[rg].line, applied: reg[rg].line, fmt: "pct" }), "", "가정 시트 산출값", R.lineNote);
    kRow("avail", "급여, 가용률", "%", (rg) => ({ bench: reg[rg].availB, ov: O[rg].avail, applied: reg[rg].avail, fmt: "pct" }), "19, 20", "실측(EU WAIT, 한국 급여율)", "미국은 100% 가정");
    const tgt = (rg) => { const c = RC[rg][2]; return `${c}${kR.pool}*(${c}${kR.setting}+${c}${kR.recur})*${c}${kR.bio}*${c}${kR.line}*${c}${kR.avail}`; };
    kRow("target", "대상 환자 수", "명", (rg) => ({ bench: F(tgt(rg), reg[rg].targetB), ov: O[rg].target, applied: reg[rg].target, fmt: "int" }), "", "산출값", "환자 풀 × (세팅 + 재발 가산) × 바이오마커 × 차수 도달 × 급여");
    kRow("treat", "치료율", "%", (rg) => ({ bench: reg[rg].treatB, ov: O[rg].treat, applied: reg[rg].treat, fmt: "pct" }), CUST ? "사용자 입력" : 38, CUST ? "사용자 입력" : "실측 또는 문헌 추정", "");
    kRow("share", "피크 시장 점유율", "%", (rg) => ({ only: F(AF("share"), reg[rg].share), fmt: "pct" }), "5, 6", "가정 시트 적용값", "세 지역 공통", { noOvCol: true });
    kRow("dur", "연간 치료기간", "년", (rg) => ({ direct: true, applied: reg[rg].dur, fmt: "yr" }), "", "사용자 입력", "1년 = 연간 약가 전액. 유병 기준이면 연간 지속률(≤1)", { noOvCol: true });
    kRow("priceRatio", "약가 비율(미국 대비)", "배", (rg) => ({ bench: reg[rg].priceRatioB, ov: O[rg].priceRatio, applied: reg[rg].priceRatio, fmt: "pct" }), 21, "실측", "미국은 1.0");
    const usPriceNote = (reg.US.priceNeed ? `비항암 세그먼트는 미국 약가를 직접 입력해야 함. 미입력 시 0(참고 중앙값 $${Math.round(SEG[10]).toLocaleString("en-US")}, 대리값: 전체 신약)` : "미국 항암 출시가 중앙값: ICER 2025 보고서의 2024년 출시 16개 품목 한 해 정가(2022년 $357,623, 2023년 $346,980으로 해마다 차이 큼). GTN 20%는 업계 평균 가정이며 ICER 순가격 기준 할인은 정가 대비 8.8%로 더 작음")
      + (S.comparator ? `. 비교 약물: ${S.comparator}` : "");
    kRow("price", "연간 약가", "USD", (rg) => rg === "US"
      ? ({ bench: reg.US.priceMiss ? 0 : reg.US.priceB, ov: O.US.price, applied: reg.US.price, fmt: "int" })
      : ({ bench: F(`$E$${r}*${RC[rg][2]}${kR.priceRatio}`, reg[rg].priceB), ov: O[rg].price, applied: reg[rg].price, fmt: "int" }), 26, has(O.US.price) ? "사용자 입력(미국), 산출값(EU, 한국 = 미국 약가 × 비율)" : reg.US.priceNeed ? "대리값(전체 신약, 미입력 시 0)" : "실측 단년 중앙값(미국, n=16), 산출값(EU, 한국 = 미국 약가 × 비율)", usPriceNote);
    kRow("gtn", "GTN 할인율", "%", (rg) => ({ bench: reg[rg].gtnB, ov: O[rg].gtn, applied: reg[rg].gtn, fmt: "pct" }), 22, "실측", "");
    kRow("lag", "출시 지연(미국 승인 대비)", "년", (rg) => ({ bench: reg[rg].lagB, ov: O[rg].lag, applied: reg[rg].lag, fmt: "yr" }), "19, 20", "모델 가정치(코호트 합산)", D.lagNote[2] ? "EU: " + D.lagNote[1] + " / 한국: " + D.lagNote[2] : "");
    const pk = (rg) => { const c = RC[rg][2]; return `${c}${kR.target}*${c}${kR.treat}*${c}${kR.share}*${c}${kR.dur}*${c}${kR.price}*(1-${c}${kR.gtn})/1000000`; };
    kRow("peak", "피크매출", "$mm", (rg) => ({ bench: F(pk(rg), reg[rg].peakB), ov: O[rg].peak, applied: reg[rg].peak, fmt: "usd" }), "", "산출값", "대상 환자 × 치료율 × 점유율 × 치료기간 × 약가 × (1 − GTN) ÷ 100만");
    kRow("appr", "승인 연도", "년", (rg) => ({ only: rg === "US" ? F(PA("apprYear"), reg.US.apprYear) : F(`$E$${r}+${AF(rg === "EU" ? "apEU" : "apKR")}`, reg[rg].apprYear), fmt: "y1" }), "19, 20", "산출값", "미국 = 기준연도 + 승인 시점, EU와 한국 = 미국 + 승인 시차", { noOvCol: true });
    kRow("euNew", "EU 신규 제도 적용", "", (rg) => (rg === "EU" ? { only: F(`IF(INT(H${r - 1})>=${AF("euNew")},"예","아니오")`, reg.EU.euNewRegime ? "예" : "아니오"), fmt: null } : { only: "", fmt: null }), 28, "", "EU 승인 연도가 신규 패키지 시작 연도(가정 시트) 이상이면 신규 독점 규칙 적용", { noOvCol: true });
    const sm = `${A.abs("F" + aR.loeType)}="${D.loeSM}"`;
    const orp = `${IN("orphan")}="예"`, pe = IN("patent");
    const loeF = (ap, cap, pc, smv, biov, orpv) => { const excl = `IF(${sm},${smv},${biov})`; return `MAX(${pe}+MIN(${cap},MAX(0,${ap}+${pc}-${pe})),${ap}+IF(${orp},MAX(${orpv},${excl}),${excl}))`; };
    const ar = kR.appr, eur = kR.euNew;
    const newOr = (j) => `IF($H$${eur}="예",${RU(2, j)},${RU(1, j)})`;
    kRow("loe", "LOE 연도(독점 종료)", "년", (rg) => ({
      bench: rg === "US" ? F(loeF(`E${ar}`, RU(0, 1), RU(0, 2), RU(0, 3), RU(0, 4), RU(0, 5)), reg.US.loeB)
        : rg === "EU" ? F(loeF(`H${ar}`, RU(1, 1), RU(1, 2), newOr(3), newOr(4), newOr(5)), reg.EU.loeB)
          : F(loeF(`K${ar}`, RU(3, 1), RU(3, 2), RU(3, 3), RU(3, 4), RU(3, 5)), reg.KR.loeB),
      ov: O[rg].loe, applied: reg[rg].loe, fmt: "y1" }), "27, 28, 29", "산출값(법정 규칙)", "max(물질특허 만료 + 특허연장, 승인 연도 + 독점 기간). 연장 = min(상한, max(0, 승인 + 허가 후 잔존 상한 − 특허 만료))");
    r++;
    K.set("A" + r, "합산 피크매출", st.bold); K.set("B" + r, "$mm", st.note);
    K.set("C" + r, F(`E${kR.peak}+H${kR.peak}+K${kR.peak}`, R.peakTotal), Object.assign(fx("usd"), { font: "bold" })); kR.total = r; r++;
    K.width("A", 26); K.width("B", 6); for (let c = 2; c < 11; c++) K.width(c, 12); K.width("L", 10); K.width("M", 24); K.width("N", 50); K.width("O", 12);
    K.freeze = "C6";
    const KK = (key, rg) => K.abs(KA(key, rg));

    // =========================================================== 연도별모델
    M.set("A1", "연도별모델: 35년 현금흐름 (USD 백만)", st.title);
    M.set("A2", "t는 기준연도 1월 1일부터 경과 연수, 현금흐름은 연중(t + 0.5)에 발생한다고 보고 할인합니다.", st.note);
    M.set("A3", "주요 시점과 계수", st.sub);
    const key = (rr, label, f, v, fmt, note) => { M.set("A" + rr, label); M.set("C" + rr, F(f, v), fx(fmt)); M.set("D" + rr, note || "", st.note); };
    key(4, "미국 출시 시점(t)", `${PA("tAppr")}+${KK("lag", "US")}`, R.B15, "yr", "승인 시점 + 출시 지연");
    key(5, "EU 출시 시점(t)", `${PA("tAppr")}+${KK("lag", "EU")}`, R.B16, "yr", "");
    key(6, "한국 출시 시점(t)", `${PA("tAppr")}+${KK("lag", "KR")}`, R.B17, "yr", "");
    key(7, "미국 LOE 시점(t)", `${KK("loe", "US")}-${IN("baseYear")}`, R.B18, "yr", "LOE 연도 − 기준연도");
    key(8, "EU LOE 시점(t)", `${KK("loe", "EU")}-${IN("baseYear")}`, R.B21, "yr", "");
    key(9, "한국 LOE 시점(t)", `${KK("loe", "KR")}-${IN("baseYear")}`, R.B22, "yr", "");
    key(10, "출시 곡선 기울기 k", `6.089/${AF("ttp")}`, R.kS, "f4", "로지스틱: 출시 시점에 피크의 약 2%, 피크 도달기간에 약 90% 도달");
    key(11, "출시 곡선 중앙점 m(년)", `0.63915*${AF("ttp")}`, R.mS, "f4", "");
    key(12, "영업이익률(1 − 원가 − 판관비 − 로열티)", `1-${IN("cogs")}-${IN("sga")}-${IN("royIn")}`, 1 - S.cogs - S.sga - S.royIn, "pct", "");
    key(13, "누적 승인확률(LOA)", PA("LOA"), R.LOA, "pct2", "");
    const MK = { L: { US: "$C$4", EU: "$C$5", KR: "$C$6" }, E: { US: "$C$7", EU: "$C$8", KR: "$C$9" }, k: "$C$10", m: "$C$11", marg: "$C$12", LOA: "$C$13" };
    M.set("A15", "항목", st.headL); M.set("B15", "설명", st.headL);
    for (let t = 0; t < NY; t++) M.set(YC(t) + "15", "Y" + (t + 1), st.head);
    const Y = R.years;
    const rowLab = (rr, label, note, bold) => { M.set("A" + rr, label, bold ? st.bold : {}); M.set("B" + rr, note || "", st.note); };
    const fill = (rr, fn, fmt, bold) => { for (let t = 0; t < NY; t++) { const c = YC(t), [f, v] = fn(t, c, t ? YC(t - 1) : null); M.set(c + rr, F(f, v), Object.assign(fx(fmt), bold ? { font: "bold" } : {})); } };
    rowLab(MR.t, "t(경과 연수)"); for (let t = 0; t < NY; t++) M.set(YC(t) + MR.t, t, { fmt: "int", align: "center" });
    rowLab(MR.year, "연도"); fill(MR.year, (t, c) => [`${IN("baseYear")}+${c}${MR.t}`, Y[t].year], "year");
    rowLab(MR.mid, "연중 시점(t + 0.5)"); fill(MR.mid, (t, c) => [`${c}${MR.t}+0.5`, Y[t].mid], "y1");
    rowLab(MR.df, "할인계수", "(1 + 할인율)^−연중 시점"); fill(MR.df, (t, c) => [`(1+${AF("disc")})^(-${c}${MR.mid})`, Y[t].df], "f4");
    for (let k = 0; k < 5; k++) {
      const pr = 5 + k;
      rowLab(MR.dev0 + k, "개발비: " + PH[k], k === 0 ? "잔여 비용을 단계 기간에 균등 배분" : "");
      fill(MR.dev0 + k, (t, c) => [`IF(${P.abs("G" + pr)}=0,0,${P.abs("K" + pr)}*MAX(0,MIN(${c}${MR.t}+1,${P.abs("I" + pr)})-MAX(${c}${MR.t},${P.abs("H" + pr)}))/${P.abs("G" + pr)})`, Y[t].dev[k]], "usd");
    }
    rowLab(MR.devTot, "개발비 합계", "", true); fill(MR.devTot, (t, c) => [`SUM(${c}${MR.dev0}:${c}${MR.dev0 + 4})`, Y[t].devTot], "usd", true);
    rowLab(MR.launch, "출시 전 상업화 비용", "미국 출시 전 3년 균등, 기준일 이전 몫 제외"); fill(MR.launch, (t, c) => [`${IN("launchCost")}*MAX(0,MIN(${c}${MR.t}+1,${MK.L.US})-MAX(${c}${MR.t},${MK.L.US}-3))/3`, Y[t].launch], "usd");
    const gF = (x) => `IF(${x}<0,1,IF(${x}<1,${AF("loe1")},IF(${x}<2,${AF("loe2")},${AF("loe3")}*(1-${AF("decay")})^INT(${x}-2))))`;
    const lfF = (c, rg) => { const u = `(${c}${MR.t}-${MK.E[rg]})`, i = `INT${u}`, fr = `(${u}-${i})`; return `(1-${fr})*${gF(i)}+${fr}*${gF(`(${i}+1)`)}`; };
    for (const rg of RG) { rowLab(MR.lf[rg], "LOE 잔존 계수: " + RGK[rg], rg === "US" ? "그해 1년 구간 평균. LOE 전 1, 이후 1년차, 2년차, 3년차 이후 감소. LOE가 든 해는 전후를 일할 가중" : ""); fill(MR.lf[rg], (t, c) => [lfF(c, rg), Y[t]["lf" + rg]], "pct"); }
    const salesF = (c, rg, Lx, lfRow) => `IF(${c}${MR.t}+1<=${Lx},0,${KK("peak", rg)}*(${c}${MR.t}+1-MAX(${c}${MR.t},${Lx}))/(1+EXP(-${MK.k}*((MAX(${c}${MR.t},${Lx})+${c}${MR.t}+1)/2-${Lx}-${MK.m})))*${c}${lfRow})`;
    for (const rg of RG) { rowLab(MR.s[rg], "매출: " + RGK[rg], rg === "US" ? "피크 × 로지스틱 곡선(그해 판매 구간의 중앙 시점) × 판매 일할 × LOE 잔존" : ""); fill(MR.s[rg], (t, c) => [salesF(c, rg, MK.L[rg], MR.lf[rg]), Y[t]["s" + rg]], "usd"); }
    rowLab(MR.rev, "매출 합계", "", true); fill(MR.rev, (t, c) => [`SUM(${c}${MR.s.US}:${c}${MR.s.KR})`, Y[t].rev], "usd", true);
    rowLab(MR.cogs, "매출원가"); fill(MR.cogs, (t, c) => [`-${c}${MR.rev}*${IN("cogs")}`, Y[t].cogs], "usd");
    rowLab(MR.sga, "판관비"); fill(MR.sga, (t, c) => [`-${c}${MR.rev}*${IN("sga")}`, Y[t].sga], "usd");
    rowLab(MR.roy, "로열티 지급"); fill(MR.roy, (t, c) => [`-${c}${MR.rev}*${IN("royIn")}`, Y[t].roy], "usd");
    rowLab(MR.ebit, "영업이익", "", true); fill(MR.ebit, (t, c) => [`${c}${MR.rev}+${c}${MR.cogs}+${c}${MR.sga}+${c}${MR.roy}`, Y[t].ebit], "usd", true);
    const nol = `${IN("nolOn")}="예"`;
    rowLab(MR.nolOpen, "기초 이월결손금", "전년 기초 − 전년 과세표준(0 미만이면 0)");
    fill(MR.nolOpen, (t, c, p) => [t === 0 ? `IF(${nol},${IN("nolStart")},0)` : `MAX(0,${p}${MR.nolOpen}-${p}${MR.taxable})`, Y[t].nolOpen], "usd");
    rowLab(MR.taxable, "과세표준(결손금 반영 전)", "영업이익 − (반영 시) 개발비와 출시비"); fill(MR.taxable, (t, c) => [`${c}${MR.ebit}-IF(${nol},${c}${MR.devTot}+${c}${MR.launch},0)`, Y[t].taxable], "usd");
    rowLab(MR.taxv, "법인세", "−max(0, 과세표준 − 기초 결손금) × 세율"); fill(MR.taxv, (t, c) => [`-MAX(0,${c}${MR.taxable}-${c}${MR.nolOpen})*${IN("tax")}`, Y[t].taxv], "usd");
    rowLab(MR.tax0, "법인세(결손금 미반영 비교용)"); fill(MR.tax0, (t, c) => [`-MAX(0,${c}${MR.ebit})*${IN("tax")}`, Y[t].tax0], "usd");
    rowLab(MR.ccf, "상업화 현금흐름(세후)", "영업이익 + 법인세", true); fill(MR.ccf, (t, c) => [`${c}${MR.ebit}+${c}${MR.taxv}`, Y[t].ccf], "usd", true);
    rowLab(MR.ccfRisk, "위험조정 상업화 현금흐름", "× LOA"); fill(MR.ccfRisk, (t, c) => [`${c}${MR.ccf}*${MK.LOA}`, Y[t].ccfRisk], "usd");
    rowLab(MR.devRisk, "위험조정 개발비", "각 단계 개발비 × 그 단계 도달 확률");
    fill(MR.devRisk, (t, c) => [`-SUMPRODUCT(${c}${MR.dev0}:${c}${MR.dev0 + 4},${P.range("J5", "J9")})`, Y[t].devRisk.reduce((a, b) => a + b, 0)], "usd");
    rowLab(MR.launchRisk, "위험조정 출시 비용", "지출 시점 구간별 출시비(63~68행) × 그 구간 도달 확률(허가 후는 LOA)"); fill(MR.launchRisk, (t, c) => [`-SUMPRODUCT(${c}${MR.lk0}:${c}${MR.lk0 + 5},${P.range("J5", "J10")})`, Y[t].launchRisk], "usd");
    rowLab(MR.fcf, "위험조정 현금흐름", "", true); fill(MR.fcf, (t, c) => [`${c}${MR.ccfRisk}+${c}${MR.devRisk}+${c}${MR.launchRisk}`, Y[t].fcf], "usd", true);
    rowLab(MR.pv, "현재가치", "× 할인계수", true); fill(MR.pv, (t, c) => [`${c}${MR.fcf}*${c}${MR.df}`, Y[t].pv], "usd", true);
    rowLab(MR.cum, "누적 현재가치"); fill(MR.cum, (t, c, p) => [t === 0 ? `${c}${MR.pv}` : `${p}${MR.cum}+${c}${MR.pv}`, Y[t].cum], "usd");
    rowLab(MR.unr, "비위험 현금흐름", "상업화 − 개발비 − 출시비"); fill(MR.unr, (t, c) => [`${c}${MR.ccf}-${c}${MR.devTot}-${c}${MR.launch}`, Y[t].unr], "usd");
    rowLab(MR.unrPV, "비위험 현재가치"); fill(MR.unrPV, (t, c) => [`${c}${MR.unr}*${c}${MR.df}`, Y[t].unrPV], "usd");
    for (const rg of RG) {
      const k = ki[rg];
      rowLab(MR.d[rg], "1년 지연 매출: " + RGK[rg], rg === "US" ? "민감도용. 출시 시점 + 1년" : "");
      fill(MR.d[rg], (t, c) => [salesF(c, rg, `(${MK.L[rg]}+1)`, MR.lf[rg]), Y[t]["d" + rg]], "usd");
    }
    const LD = `(${MK.L.US}+1)`, nolD = `${IN("nolOn")}="예"`;
    rowLab(MR.revDelay, "1년 지연 매출 합계"); fill(MR.revDelay, (t, c) => [`SUM(${c}${MR.d.US}:${c}${MR.d.KR})`, Y[t].revDelay], "usd");
    rowLab(MR.launchD, "1년 지연 출시 전 상업화 비용", "지연된 미국 출시 전 3년 균등"); fill(MR.launchD, (t, c) => [`${IN("launchCost")}*MAX(0,MIN(${c}${MR.t}+1,${LD})-MAX(${c}${MR.t},${LD}-3))/3`, Y[t].launchDelay], "usd");
    rowLab(MR.nolOpenD, "1년 지연 기초 이월결손금"); fill(MR.nolOpenD, (t, c, p) => [t === 0 ? `IF(${nolD},${IN("nolStart")},0)` : `MAX(0,${p}${MR.nolOpenD}-${p}${MR.taxableD})`, Y[t].nolOpenDelay], "usd");
    rowLab(MR.taxableD, "1년 지연 과세표준"); fill(MR.taxableD, (t, c) => [`${c}${MR.revDelay}*${MK.marg}-IF(${nolD},${c}${MR.devTot}+${c}${MR.launchD},0)`, Y[t].taxableDelay], "usd");
    rowLab(MR.taxD, "1년 지연 법인세"); fill(MR.taxD, (t, c) => [`-MAX(0,${c}${MR.taxableD}-${c}${MR.nolOpenD})*${IN("tax")}`, Y[t].taxDelay], "usd");
    rowLab(MR.ccfDelay, "1년 지연 상업화 현금흐름", "영업이익 + 법인세(결손금 반영)"); fill(MR.ccfDelay, (t, c) => [`${c}${MR.revDelay}*${MK.marg}+${c}${MR.taxD}`, Y[t].ccfDelay], "usd");
    const lkTerm = (c, Lx, k) => k < 5 ? `${P.abs("J" + (5 + k))}*MAX(0,MIN(${c}${MR.t}+1,${Lx},${P.abs("I" + (5 + k))})-MAX(${c}${MR.t},${Lx}-3,${P.abs("H" + (5 + k))}))`
      : `${P.abs("J10")}*MAX(0,MIN(${c}${MR.t}+1,${Lx})-MAX(${c}${MR.t},${Lx}-3,${PA("tAppr")}))`;
    rowLab(MR.launchRiskD, "1년 지연 위험조정 출시 비용", "지출 시점 구간의 도달 확률로 가중"); fill(MR.launchRiskD, (t, c) => [`-${IN("launchCost")}/3*(${[0, 1, 2, 3, 4, 5].map((k) => lkTerm(c, LD, k)).join("+")})`, Y[t].launchRiskDelay], "usd");
    rowLab(MR.pvD, "1년 지연 현재가치", "(상업화 × LOA + 위험조정 개발비 + 위험조정 출시비) × 할인계수"); fill(MR.pvD, (t, c) => [`(${c}${MR.ccfDelay}*${MK.LOA}+${c}${MR.devRisk}+${c}${MR.launchRiskD})*${c}${MR.df}`, Y[t].pvDelay], "usd");
    const LKN = ["전임상", "임상 1상", "임상 2상", "임상 3상", "허가심사", "허가 승인 후"];
    for (let k = 0; k < 6; k++) {
      rowLab(MR.lk0 + k, "출시비 중 " + LKN[k] + " 구간 지출", k === 0 ? "출시비를 지출 시점이 속한 개발 구간별로 나눔(합 = 26행)" : "");
      fill(MR.lk0 + k, (t, c) => [k < 5 ? `${IN("launchCost")}*MAX(0,MIN(${c}${MR.t}+1,${MK.L.US},${P.abs("I" + (5 + k))})-MAX(${c}${MR.t},${MK.L.US}-3,${P.abs("H" + (5 + k))}))/3`
        : `${IN("launchCost")}*MAX(0,MIN(${c}${MR.t}+1,${MK.L.US})-MAX(${c}${MR.t},${MK.L.US}-3,${PA("tAppr")}))/3`, Y[t].launchK[k]], "usd");
    }
    M.width("A", 30); M.width("B", 34); for (let t = 0; t < NY; t++) M.width(2 + t, 10); M.width("C", 11);
    M.freeze = "C16";
    const MRg = (row) => MROW(row);

    // =========================================================== rNPV
    const V = sh["rNPV"]; const vR = {};
    V.set("A1", "rNPV: 결과와 분해", st.title);
    V.set("A2", "rNPV는 두 가지 방식으로 계산해 일치 여부를 점검합니다: 연도별 위험조정 현금흐름의 현재가치 합(방식 1)과, 상업화 가치 × LOA − 위험조정 개발비 − 위험조정 출시비(방식 2).", st.note);
    ["항목", "값", "단위", "산식"].forEach((h, i) => V.set(col(i) + "4", h, st.head));
    r = 5;
    const vRow = (k, label, f, v, fmt, note, bold) => { V.set("A" + r, label, bold ? st.bold : {}); V.set("B" + r, F(f, v), Object.assign(fx(fmt), bold ? { font: "bold" } : {})); V.set("C" + r, fmt && fmt.startsWith("usd") ? "$mm" : fmt && fmt.startsWith("pct") ? "%" : "", st.note); V.set("D" + r, note || "", st.noteW); vR[k] = "B" + r; r++; };
    const B4cost = R.model.reduce((a, p) => a + p.K, 0) + R.N8r;
    vRow("N5", "rNPV(방식 1)", `SUM(${MRg(MR.pv)})`, R.rnpv, "usd", "연도별모델 현재가치 합", true);
    vRow("KRW", "rNPV(원화, 억 원)", `B5*${IN("fx")}/100`, R.rnpvKRW, "krw", "억 원 = $mm × 환율 ÷ 100");
    vRow("N6", "Unrisked NPV", `SUM(${MRg(MR.unrPV)})`, R.unrisked, "usd", "성공 확률을 곱하지 않은 현재가치 합");
    vRow("N7", "상업화 현금흐름 현재가치(비위험)", `SUMPRODUCT(${MRg(MR.ccf)},${MRg(MR.df)})`, R.N7, "usd", "");
    vRow("N8", "출시 전 상업화 비용 현재가치", `SUMPRODUCT(${MRg(MR.launch)},${MRg(MR.df)})`, R.N8, "usd", "");
    vRow("sumK", "위험조정 개발비 현재가치", PA("sumK"), R.model.reduce((a, p) => a + p.K, 0), "usd", "개발단계 시트 M열 합");
    vRow("N9", "rNPV(방식 2)", `${PA("LOA")}*B8-B10-${PA("launchR")}`, R.N9, "usd", "LOA × 상업화 가치 − 위험조정 개발비 − 위험조정 출시비(개발단계 C16)", true);
    vRow("check", "방식 1 − 방식 2", "B5-B11", R.check, "usd3", "0이어야 함");
    vRow("checkOk", "일치 여부", `IF(ABS(B12)<=0.001,"일치","불일치")`, Math.abs(R.check) <= 0.001 ? "일치" : "불일치", null, "허용 오차 USD 0.001백만");
    vRow("LOA", "누적 승인확률(LOA)", PA("LOA"), R.LOA, "pct2", "");
    vRow("appr", "미국 승인 연도", PA("apprYear"), R.apprYear, "y1", "");
    vRow("peak", "합산 피크매출", K.abs("C" + kR.total), R.peakTotal, "usd", "");
    vRow("N11", "매출 현재가치(비위험)", `SUMPRODUCT(${MRg(MR.rev)},${MRg(MR.df)})`, R.N11, "usd", "민감도용");
    vRow("N12", "1년 지연 상업화 현금흐름 현재가치(결손금 반영)", `SUMPRODUCT(${MRg(MR.ccfDelay)},${MRg(MR.df)})`, R.N12, "usd", "민감도용");
    vRow("N13", "미국 LOE 이후 위험조정 상업화 가치(전 지역 합산)", `SUMPRODUCT((${MRg(MR.mid)}>=${M.abs("C7")})*${MRg(MR.ccfRisk)},${MRg(MR.df)})`, R.N13, "usd", "미국 LOE 시점 이후 연도의 세 지역 현금흐름 합. EU와 한국 LOE 시점과는 다를 수 있음");
    vRow("N14", "미국 LOE 이후 가치 비중", `IF(${PA("LOA")}*B8<=0,"",B19/(${PA("LOA")}*B8))`, R.loeShare === null ? "" : R.loeShare, "pct", "40%를 넘으면 LOE 가정 점검 권장");
    vRow("N15", "이월결손금 절세 효과(비위험 PV)", `SUMPRODUCT(${MRg(MR.taxv)}-${MRg(MR.tax0)},${MRg(MR.df)})`, R.nolPV, "usd", "");
    vRow("N16", "누적 승인확률(보정 제외)", PA("loaTA"), R.loaTA, "pct2", "모달리티와 바이오마커 보정 제외. 직접 수정한 PoS는 유지");
    vRow("N17", "rNPV(보정 제외)", `B22*B8-SUMPRODUCT(${P.range("O5", "O9")},${P.range("L5", "L9")})-SUMPRODUCT(${P.range("O5", "O9")},${P.range("P5", "P9")})-B22*${P.abs("P10")}`, R.rnpvTA, "usd", "모달리티와 바이오마커 보정 효과를 보이기 위한 비교값. 직접 수정한 PoS는 유지");
    vRow("sell", "미국 독점 판매 기간(년)", `${M.abs("C7")}-${M.abs("C4")}`, R.sellYears, "yr", "LOE 시점 − 출시 시점");
    vRow("alt", "rNPV(할인율 11% 병기)", `SUMPRODUCT(${MRg(MR.fcf)},(1+0.11)^(-${MRg(MR.mid)}))`, R.rnpvAlt, "usd", "ASPE 신약개발 기회비용 11%(원문상 실질 수익률)로 다시 할인한 값. 현금흐름은 불변가격이므로 명목 할인율(13% 등)을 쓰면 보수적");
    V.width("A", 36); V.width("B", 16); V.width("C", 7); V.width("D", 70);
    const VA = (k) => V.abs(vR[k]);

    // =========================================================== 민감도
    const Z = sh["민감도"];
    Z.set("A1", "민감도: 변수별 하향과 상향 시 rNPV", st.title);
    Z.set("A2", "앱과 같은 해석식으로 계산합니다. 출시 1년 지연은 연도별모델 51~61행에서 출시 시점을 1년 늦춰 모델 전체를 다시 계산합니다. 폭은 입력 시트 민감도 항목.", st.note);
    Z.set("A4", "기준 rNPV"); Z.set("C4", F(VA("N5"), R.rnpv), fx("usd"));
    Z.set("A5", "위험조정 비용 현재가치(개발비 + 출시비)"); Z.set("C5", F(`${VA("sumK")}+${PA("launchR")}`, B4cost), fx("usd"));
    Z.set("A6", "LOA"); Z.set("C6", F(PA("LOA"), R.LOA), fx("pct2"));
    ["변수", "하향 값(피크는 변동률)", "상향 값(피크는 변동률)", "하향 rNPV", "상향 rNPV", "하향 변화", "상향 변화", "범위", "정렬 키", "순위"].forEach((h, i) => Z.set(col(i) + "8", h, st.head));
    const zS = R.sens;
    const LOAc = "$C$6", B3 = "$C$4", B4 = "$C$5";
    const N7 = VA("N7"), N8 = VA("N8"), N11 = VA("N11"), N12 = VA("N12"), N15 = VA("N15");
    const zRows = [];
    const zRow = (i, name, loV, hiV, fLo, fHi, fmtLH) => {
      const rr = 9 + i; zRows.push(rr);
      Z.set("A" + rr, name);
      Z.set("B" + rr, loV, typeof loV === "object" ? fx(fmtLH) : { fmt: fmtLH, align: "right" }); Z.set("C" + rr, hiV, typeof hiV === "object" ? fx(fmtLH) : { fmt: fmtLH, align: "right" });
      Z.set("D" + rr, F(fLo, zS[i].vLo), fx("usd")); Z.set("E" + rr, F(fHi, zS[i].vHi), fx("usd"));
      Z.set("F" + rr, F(`D${rr}-${B3}`, zS[i].dLo), fx("usd")); Z.set("G" + rr, F(`E${rr}-${B3}`, zS[i].dHi), fx("usd"));
      Z.set("H" + rr, F(`MAX(D${rr},E${rr})-MIN(D${rr},E${rr})`, zS[i].range), fx("usd"));
      Z.set("I" + rr, F(`H${rr}+${13 + i}/1000000`, zS[i].key), fx("f4"));
    };
    const sP = IN("sPeak"), sD = IN("sDisc"), sM = IN("sMargin"), sQ = IN("sPos"), disc = AF("disc"), tax = IN("tax");
    zRow(0, "피크매출", F(`-${sP}`, -S.sens.peak), F(sP, S.sens.peak), `${LOAc}*(${N7}-${N15})*(1-${sP})+${LOAc}*${N15}-${B4}`, `${LOAc}*(${N7}-${N15})*(1+${sP})+${LOAc}*${N15}-${B4}`, "pct");
    const discAt = (x) => `SUMPRODUCT(${MRg(MR.fcf)},(1+${x})^(-${MRg(MR.mid)}))`;
    zRow(1, "할인율", F(`${disc}-${sD}`, R.disc - S.sens.disc), F(`${disc}+${sD}`, R.disc + S.sens.disc), discAt(`(${disc}-${sD})`), discAt(`(${disc}+${sD})`), "pct");
    const mUp = `(${M.abs("C12")}+${sM})`, mDn = `(${M.abs("C12")}-${sM})`;
    zRow(2, "매출원가 + 판관비율", F(`${IN("cogs")}+${IN("sga")}-${sM}`, S.cogs + S.sga - S.sens.margin), F(`${IN("cogs")}+${IN("sga")}+${sM}`, S.cogs + S.sga + S.sens.margin),
      `${LOAc}*${N11}*${mUp}*(1-IF(${mUp}>0,${tax},0))+${LOAc}*${N15}-${B4}`, `${LOAc}*${N11}*${mDn}*(1-IF(${mDn}>0,${tax},0))+${LOAc}*${N15}-${B4}`, "pct");
    for (let j = 1; j <= 5; j++) {
      const pr = 4 + j, posC = P.abs("D" + pr), incC = P.abs("C" + pr);
      const upto = j === 1 ? P.abs("M5") : `SUM(${P.range("M5", "M" + pr)})`;
      const later = j < 5 ? `SUM(${P.range("M" + (pr + 1), "M9")})` : "0";
      const lo = `MAX(0.01,${posC}-${sQ})`, hi = `MIN(0.99,${posC}+${sQ})`;
      const lUp = `SUM(${P.range("Q5", "Q" + pr)})`, lLa = `SUM(${P.range("Q" + (pr + 1), "Q10")})`;
      const f = (bound) => { const fxx = `(${bound}/${posC})`; return `IF(${incC}=0,${B3},IF(NOT(${posC}>0),${B3},${fxx}*${LOAc}*${N7}-${upto}-${fxx}*${later}-${lUp}-${fxx}*${lLa}))`; };
      const m = R.model[j - 1];
      zRow(1 + 1 + j, "PoS: " + PH[j - 1], F(`IF(${incC}=0,"해당없음",${lo})`, m.inc === 0 ? "해당없음" : Math.max(0.01, m.D - S.sens.pos)), F(`IF(${incC}=0,"해당없음",${hi})`, m.inc === 0 ? "해당없음" : Math.min(0.99, m.D + S.sens.pos)), f(lo), f(hi), "pct");
    }
    zRow(8, "출시 1년 지연", "1년 지연", "기준", `SUM(${MRg(MR.pvD)})`, B3, null);
    const keyR = `$I$9:$I$${9 + zS.length - 1}`;
    zRows.forEach((rr, i) => Z.set("J" + rr, F(`RANK(I${rr},${keyR})`, R.sensSorted.indexOf(zS[i]) + 1), fx("int")));
    Z.set("A" + (zRows[zRows.length - 1] + 2), "순위 1이 rNPV에 가장 큰 영향을 주는 변수. PoS 하향과 상향 값은 해당 단계 PoS ± 변동폭(1%~99%로 제한). 지나간 단계는 해당없음.", st.note);
    if (R.scen) { // 설계서 D4: 보수, 중립, 낙관 시나리오
      const z0 = zRows[zRows.length - 1] + 4;
      Z.set("A" + z0, "보수, 중립, 낙관 시나리오", st.sub);
      Z.set("A" + (z0 + 1), "피크매출(전 지역 같은 배율)과 할인율을 함께 바꿔 모델 전체를 다시 계산한 앱 계산값입니다(엑셀 수식 아님). 중립은 현재 입력값. 보수 할인율 15%는 기술특례 신고서 rNPV 단계 할인율(13.0~13.6%)보다 높은 쪽, 낙관 11%는 ASPE 실질 할인율입니다.", st.note);
      ["시나리오", "피크매출 배율", "할인율", "합산 피크매출($mm)", "rNPV($mm)", "중립 대비", "기술이전 rNPV($mm)"].forEach((h, i) => Z.set(col(i) + (z0 + 2), h, st.head));
      const nN = R.scen[1].rnpv;
      R.scen.forEach((x, i) => { const rr = z0 + 3 + i;
        Z.set("A" + rr, x.name, i === 1 ? st.bold : {}); Z.set("B" + rr, x.peakMult, bm("x")); Z.set("C" + rr, x.disc == null ? R.disc : x.disc, bm("pct"));
        Z.set("D" + rr, x.peakTotal, bm("usd")); Z.set("E" + rr, x.rnpv, bm("usd")); Z.set("F" + rr, nN ? x.rnpv / nN - 1 : "", bm("pct")); Z.set("G" + rr, x.lic == null ? "" : x.lic, bm("usd")); });
    }
    Z.width("A", 26); for (let c = 1; c < 10; c++) Z.width(c, 12);

    // =========================================================== 기술이전
    const T = sh["기술이전"]; const lic = R.lic;
    T.set("A1", "기술이전: 라이선서(기술 수출 회사) 관점의 딜 가치", st.title);
    T.set("A2", "모든 지급은 해당 시점 도달 확률을 곱하고 할인합니다. 유럽 출시 마일스톤은 LOA × EU 급여 가용률, 판매 마일스톤과 로열티는 LOA를 곱합니다.", st.note);
    if (licDef) T.set("A3", "주의: 기술이전 조건을 입력하지 않아 앱 기본 예시 조건(입력 시트 기술이전 행)으로 계산했습니다. 실제 계약이나 협상안이 아니며, 조건을 입력 시트에 넣으면 다시 계산됩니다.", { font: "warn" });
    T.set("A4", "개발 마일스톤", st.sub);
    ["이벤트", "금액($mm)", "단계 번호", "포함", "시점(t)", "도달 확률", "위험조정 PV($mm)"].forEach((h, i) => T.set(col(i) + "5", h, st.head));
    const msT = [P.abs("H6"), P.abs("H7"), P.abs("H8"), P.abs("H9"), PA("tAppr"), M.abs("C5")];
    const msP = [P.abs("J6"), P.abs("J7"), P.abs("J8"), P.abs("J9"), PA("LOA"), `${PA("LOA")}*${KK("avail", "EU")}`];
    lic.ms.forEach((x, i) => {
      const rr = 6 + i;
      T.set("A" + rr, x.name); T.set("B" + rr, F(IN("ms" + i), x.amt), fx("usd")); T.set("C" + rr, x.stageNo, { align: "center" });
      T.set("D" + rr, F(`IF(C${rr}>${stg},1,0)`, x.inc), fx("int")); T.set("E" + rr, F(msT[i], x.t), fx("yr")); T.set("F" + rr, F(msP[i], x.p), fx("pct"));
      T.set("G" + rr, F(`B${rr}*F${rr}*D${rr}*(1+${disc})^(-E${rr})`, x.pv), fx("usd"));
    });
    T.set("A12", "개발 마일스톤 합계", st.bold); T.set("G12", F("SUM(G6:G11)", lic.msPV), Object.assign(fx("usd"), { font: "bold" }));
    // 연도별 표 (행 위치)
    const LT = { year: 33, rev: 34, fr: { US: 35, EU: 36, KR: 37 }, base: 38, roy: 39, sm0: 40 };
    const LROW = (row) => T.range(YC(0) + row, YL + row);
    T.set("A14", "판매 마일스톤", st.sub);
    ["기준 연매출($mm)", "금액($mm)", "첫 지급 연도", "위험조정 PV($mm)"].forEach((h, i) => T.set(col(1 + i) + "15", h, st.head)); T.set("A15", "구분", st.head);
    lic.sm.forEach((x, i) => {
      const rr = 16 + i;
      T.set("A" + rr, "판매 마일스톤 " + (i + 1)); T.set("B" + rr, F(IN("smTh" + i), x.th), fx("usd")); T.set("C" + rr, F(IN("smAmt" + i), x.amt), fx("usd"));
      T.set("D" + rr, F(`IF(SUM(${LROW(LT.sm0 + i)})>0,SUMPRODUCT((${LROW(LT.sm0 + i)}>0)*${LROW(LT.year)}),"미달성")`, x.firstYear), fx("year"));
      T.set("E" + rr, F(`SUMPRODUCT(${LROW(LT.sm0 + i)},${MRg(MR.df)})*${PA("LOA")}`, x.pv), fx("usd"));
    });
    T.set("A19", "판매 마일스톤 합계", st.bold); T.set("E19", F("SUM(E16:E18)", lic.smPV), Object.assign(fx("usd"), { font: "bold" }));
    T.set("A21", "로열티와 딜 가치", st.sub);
    const tRow = (rr, label, f, v, fmt, note, bold) => { T.set("A" + rr, label, bold ? st.bold : {}); T.set("B" + rr, F(f, v), Object.assign(fx(fmt), bold ? { font: "bold" } : {})); T.set("C" + rr, note || "", st.note); };
    tRow(22, "로열티 위험조정 PV", `SUMPRODUCT(${LROW(LT.roy)},${MRg(MR.df)})*${PA("LOA")}`, lic.royPV, "usd", "구간 로열티 × LOA × 할인계수");
    tRow(23, "선급금", IN("upfront"), S.lic.upfront, "usd", "");
    tRow(24, "세전 딜 가치", "B23+G12+E19+B22", lic.pre, "usd", "선급금 + 개발 마일스톤 + 판매 마일스톤 + 로열티", true);
    tRow(25, "원개발자 등 배분", `-B24*${IN("academic")}`, lic.acad, "usd", "");
    tRow(26, "법인세", `-(B24+B25)*${tax}`, lic.tax, "usd", "");
    tRow(27, "세후 라이선서 가치", "B24+B25+B26", lic.value, "usd", "", true);
    tRow(28, "세후 라이선서 가치(원화)", `B27*${IN("fx")}/100`, lic.valueKRW, "krw", "억 원");
    tRow(29, "자산 rNPV 대비 비율", `IF(${VA("N5")}<=0,"",B27/${VA("N5")})`, lic.ratio === null ? "" : lic.ratio, "pct", "");
    tRow(30, "총 계약 규모(Biobucks)", `B23+SUMPRODUCT(B6:B11,D6:D11)+SUM(C16:C18)`, lic.bioBucks, "usd", "남은 개발 마일스톤 + 판매 마일스톤 + 선급금");
    tRow(31, "선급금 비중", "IF(B30=0,0,B23/B30)", lic.upfrontShare, "pct", "");
    // 시장 벤치마크 (오른쪽)
    T.set("I4", "단계별 시장 벤치마크(내보낼 때 단계: " + lic.bench.stageName + ")", st.sub);
    const bRows = [["로열티 하단", lic.bench.royLo, "pct"], ["로열티 상단", lic.bench.royHi, "pct"], ["선급금 비중 하단", lic.bench.upLo, "pct"], ["선급금 비중 상단", lic.bench.upHi, "pct"], ["선급금 중앙값($mm)", lic.bench.upMed, "usd"]];
    bRows.forEach(([n, v, f], i) => { T.set("I" + (5 + i), n); T.set("J" + (5 + i), v, bm(f)); });
    T.set("I10", "출처 11, 12. 업체 집계값(출처 11 원문 링크 접속 불가로 대조 불가, 참고용)", st.note);
    const dealNote = (D.deal[PH.indexOf(S.stage)] || [])[6]; if (dealNote) T.set("I11", "비고: " + dealNote, st.note);
    T.set("I14", "대표 단일 로열티율(같은 PV)"); T.set("J14", F(`IF(SUMPRODUCT(${LROW(LT.base)},${MRg(MR.df)})=0,0,B22/(SUMPRODUCT(${LROW(LT.base)},${MRg(MR.df)})*${PA("LOA")}))`, lic.flatRoy), fx("pct2"));
    T.set("I15", "구간 요율과 같은 로열티 PV를 내는 단일 요율. 신고서처럼 단일 요율로 표기할 때 사용", st.note);
    T.set("I13", "실효 로열티율(피크매출 기준)"); T.set("J13", F(`IF(${K.abs("C" + kR.total)}=0,0,(${IN("tRate0")}*MIN(${K.abs("C" + kR.total)},${IN("tCap0")})+${IN("tRate1")}*MAX(0,MIN(${K.abs("C" + kR.total)},${IN("tCap1")})-${IN("tCap0")})+${IN("tRate2")}*MAX(0,${K.abs("C" + kR.total)}-${IN("tCap1")}))/${K.abs("C" + kR.total)})`, lic.effRoy), fx("pct2"));
    // 연도별
    T.set("A32", "연도별 로열티와 판매 마일스톤", st.sub);
    T.set("A" + LT.year, "연도", st.headL); T.set("B" + LT.year, "설명", st.headL);
    const lfill = (rr, label, note, fn, fmt) => { T.set("A" + rr, label); T.set("B" + rr, note || "", st.note); for (let t = 0; t < NY; t++) { const c = YC(t), [f, v] = fn(t, c, t ? YC(t - 1) : null); T.set(c + rr, F(f, v), fx(fmt)); } };
    for (let t = 0; t < NY; t++) T.set(YC(t) + LT.year, F(M.abs(YC(t) + MR.year), Y[t].year), Object.assign(fx("year"), { font: "head", fill: "head", align: "center" }));
    lfill(LT.rev, "매출 합계", "", (t, c) => [M.abs(c + MR.rev), Y[t].rev], "usd");
    const royEndF = (rg) => `IF(${IN("royEnd")}="",${KK("loe", rg)},${IN("royEnd")})`;
    for (const rg of RG) lfill(LT.fr[rg], "로열티 대상 비율: " + RGK[rg], rg === "US" ? "종료 연도는 일할" : "", (t, c) => [`MIN(1,MAX(0,${royEndF(rg)}-${c}${LT.year}))`, Math.min(1, Math.max(0, lic.royEndRegion[rg] - Y[t].year))], "pct");
    lfill(LT.base, "로열티 대상 매출", "", (t, c) => [`${M.abs(c + MR.s.US)}*${c}${LT.fr.US}+${M.abs(c + MR.s.EU)}*${c}${LT.fr.EU}+${M.abs(c + MR.s.KR)}*${c}${LT.fr.KR}`, lic.years[t].royBase], "usd");
    const tierF = (x) => `${IN("tRate0")}*MIN(${x},${IN("tCap0")})+${IN("tRate1")}*MAX(0,MIN(${x},${IN("tCap1")})-${IN("tCap0")})+${IN("tRate2")}*MAX(0,${x}-${IN("tCap1")})`;
    lfill(LT.roy, "로열티", "구간 요율", (t, c) => [tierF(`${c}${LT.base}`), lic.years[t].roy], "usd");
    for (let i = 0; i < 3; i++) lfill(LT.sm0 + i, "판매 마일스톤 " + (i + 1) + " 지급", i === 0 ? "연매출이 처음 기준을 넘는 해에 한 번만 지급" : "", (t, c, p) => [`IF(AND(${c}${LT.rev}>=$B$${16 + i},${c}${LT.rev}>0${t === 0 ? "" : `,SUM($${YC(0)}${LT.sm0 + i}:${p}${LT.sm0 + i})=0`}),$C$${16 + i},0)`, (lic.sm[i].firstYear === Y[t].year) ? S.lic.sms[i][1] : 0], "usd");
    T.width("A", 26); T.width("B", 14); for (let c = 2; c < 2 + NY; c++) T.width(c, 11); T.width("I", 28);

    // =========================================================== 적응증별 시트와 합산(다적응증)
    const mR = {}; // 시트 이름 → rNPV 셀 주소
    MI.forEach((x, j) => {
      const G = sh[MSN[j]], Z = x.Z, Rx = x.R, a = x.a;
      G.set("A1", `${MSN[j]}: ${a.indication}`, st.title);
      G.set("A2", "같은 물질로 병행 개발하는 적응증을 엔진으로 따로 계산한 값입니다. 아래 표(17~24행)의 18~21행은 앱 계산값이고, 할인과 합계는 셀 수식입니다. 할인율은 가정 시트, 기준연도는 입력 시트와 연결됩니다. 적응증별 단계 PoS를 독립으로 쓰며(주 적응증 승인확률을 곱하지 않음), 약가, 투여 기간, 경쟁, 비용률, 특허 만료는 주 적응증과 같습니다.", st.noteW);
      G.set("A4", "입력과 주요 결과", st.sub);
      const gi = (rr, label, v, fmt, note) => { G.set("A" + rr, label); G.set("C" + rr, v, fmt ? bm(fmt) : {}); G.set("D" + rr, note || "", st.note); };
      gi(5, "적응증", a.indication); gi(6, "치료 차수", Z.line); gi(7, "바이오마커", Z.biomarker);
      gi(8, "개발 단계, 진행률", `${Z.stage}, ${Math.round(Z.progress * 100)}%`, null, x.shared ? `주 적응증과 같은 시험: ${x.sharedStage} 남은 비용은 주 적응증에만 셈` : "따로 진행하는 시험: 모든 단계 비용 포함");
      G.set("A9", "시작 시차(년)"); G.set("C9", x.lag, inp("yr")); G.set("D9", "주 기준연도로부터. 바꾸면 할인만 다시 계산되고 현금흐름 연도 배치는 앱 값 그대로", st.note);
      gi(10, "미국 대상 환자 수(명)", Rx.reg.US.target, "int"); gi(11, "피크매출 합계($mm)", Rx.peakTotal, "usd", `미국 ${Math.round(Rx.reg.US.peak)}, EU ${Math.round(Rx.reg.EU.peak)}, 한국 ${Math.round(Rx.reg.KR.peak)}`);
      gi(12, "누적 승인확률(LOA)", Rx.LOA, "pct2", "적응증 자체 단계 PoS 곱"); gi(13, "미국 승인 연도", Rx.apprYear, "y1", "");
      G.set("A14", "rNPV($mm)", st.bold);
      G.set("A16", "항목", st.headL); G.set("B16", "설명", st.headL);
      for (let t = 0; t < NY; t++) G.set(YC(t) + "16", t, st.head);
      const rows = [[17, "연도", "주 기준연도 + 시차 + t"], [18, "매출 합계", "미국 + EU + 한국, 성공 가정(앱 값)"], [19, "위험조정 상업 현금흐름", "세후, 출시 이후 LOA 반영(앱 값)"],
        [20, "위험조정 개발비", "단계별 도달 확률 반영(앱 값)"], [21, "위험조정 출시 준비비", "앱 값"], [22, "위험조정 현금흐름", "= 19 + 20 + 21"], [23, "할인계수", "(1 + 할인율)^-(t + 0.5 + 시차)"], [24, "현재가치", "= 22 × 23"]];
      for (const [rr, lb, ds] of rows) { G.set("A" + rr, lb); G.set("B" + rr, ds, st.note); }
      Rx.years.slice(0, NY).forEach((y, t) => {
        const c = YC(t), dv = y.devRisk.reduce((p, q) => p + q, 0), d = Math.pow(1 + Rx.disc, -(t + 0.5 + x.lag));
        G.set(c + "17", F(`${IN("baseYear")}+$C$9+${t}`, S.baseYear + x.lag + t), fx("year"));
        G.set(c + "18", y.sUS + y.sEU + y.sKR, bm("usd")); G.set(c + "19", y.ccfRisk, bm("usd")); G.set(c + "20", dv, bm("usd")); G.set(c + "21", y.launchRisk, bm("usd"));
        G.set(c + "22", F(`SUM(${c}19:${c}21)`, y.ccfRisk + dv + y.launchRisk), fx("usd"));
        G.set(c + "23", F(`(1+${AF("disc")})^(-(${t}+0.5+$C$9))`, d), fx("f4"));
        G.set(c + "24", F(`${c}22*${c}23`, (y.ccfRisk + dv + y.launchRisk) * d), fx("usd"));
      });
      G.set("C14", F(`SUM(${YC(0)}24:${YL}24)`, x.rnpv), Object.assign(fx("usd"), { font: "bold" })); G.set("D14", "현재가치 합계", st.note);
      G.width("A", 22); G.width("B", 30); G.freeze = "C17";
      mR[MSN[j]] = G.abs("C14");
    });
    let mTot = null;
    if (MI.length) {
      const H = sh["적응증 합산"];
      H.set("A1", `적응증 합산: 같은 물질 ${MI.length + 1}개 적응증 rNPV`, st.title);
      H.set("A2", "합산 rNPV = 적응증별 rNPV의 합. 기대값 기준이라 적응증 간 실패 상관은 합에 영향을 주지 않습니다. 결손금은 적응증마다 따로 계산되어 공제가 덜 잡힐 수 있습니다(보수적). 다적응증 rNPV 입력 설계안(2026-12-13) 기준.", st.noteW);
      ["적응증", "", "rNPV($mm)", "누적 승인확률", "미국 승인 연도", "피크매출 합계($mm)", "시작 시차(년)", "근거 시트"].forEach((h, i) => H.set(col(i) + "4", h, st.headL));
      H.set("A5", "주: " + S.indication); H.set("C5", F(VA("N5"), R.rnpv), fx("usd")); H.set("D5", F(PA("LOA"), R.LOA), fx("pct2")); H.set("E5", F(PA("apprYear"), R.apprYear), fx("y1")); H.set("F5", F(K.abs("C" + kR.total), R.peakTotal), fx("usd")); H.set("G5", 0, bm("yr")); H.set("H5", "rNPV 시트");
      MI.forEach((x, j) => { const rr = 6 + j, q = (c) => `'${MSN[j]}'!$${c.replace(/(\d+)/, "$$$1")}`;
        H.set("A" + rr, x.a.indication); H.set("C" + rr, F(mR[MSN[j]], x.rnpv), fx("usd")); H.set("D" + rr, F(q("C12"), x.R.LOA), fx("pct2")); H.set("E" + rr, F(q("C13"), x.R.apprYear), fx("y1"));
        H.set("F" + rr, F(q("C11"), x.R.peakTotal), fx("usd")); H.set("G" + rr, F(q("C9"), x.lag), fx("yr")); H.set("H" + rr, MSN[j]); });
      const tr = 6 + MI.length;
      H.set("A" + tr, "합계", st.bold); H.set("C" + tr, F(`SUM(C5:C${tr - 1})`, R.multi.total), Object.assign(fx("usd"), { font: "bold" })); H.set("F" + tr, F(`SUM(F5:F${tr - 1})`, R.multi.peak), fx("usd"));
      H.set("A" + (tr + 1), "합계(억 원)"); H.set("C" + (tr + 1), F(`C${tr}*${IN("fx")}/100`, R.multi.total * S.fx / 100), fx("krw"));
      H.width("A", 30); H.width("B", 2); for (let c = 2; c < 8; c++) H.width(c, 15);
      mTot = H.abs("C" + tr);
    }

    // =========================================================== 요약
    const Q = sh["요약"];
    const LOB = !!meta.preSheets; // 기술이전 추정 통합문서: 이 요약은 체결 시점, 세전 자산 가치
    Q.set("A1", LOB ? "자산 요약: 기술이전 체결 시점 기준 세전 rNPV" : "신약 가치평가 (rNPV) 결과 요약", st.title);
    Q.set("A2", `${S.name || ""}  |  내보낸 날짜 ${meta.dateStr || ""}  |  앱 판 ${meta.appVer || ""}`, st.note);
    const band = (rr, label, f, v, fmt) => { Q.set("A" + rr, label, { font: "bandk", fill: "band" }); Q.set("B" + rr, "", { fill: "band" }); Q.set("C" + rr, F(f, v), { font: "bandv", fill: "band", fmt }); Q.set("D" + rr, "", { fill: "band" }); };
    if (mTot) { // 다적응증: 머리 수치는 합산값, 주 적응증 값은 적응증 합산 시트
      band(4, `rNPV 합산(USD 백만, 적응증 ${MI.length + 1}개)`, mTot, R.multi.total, "usd");
      band(5, "rNPV 합산(억 원)", `${mTot}*${IN("fx")}/100`, R.multi.total * S.fx / 100, "krw");
    } else {
    band(4, LOB ? "체결 시점 세전 rNPV(USD 백만)" : "rNPV(USD 백만)", VA("N5"), R.rnpv, "usd");
    band(5, LOB ? "체결 시점 세전 rNPV(억 원)" : "rNPV(억 원)", VA("KRW"), R.rnpvKRW, "krw");
    }
    const qRow = (rr, label, f, v, fmt, note) => { Q.set("A" + rr, label); Q.set("C" + rr, F(f, v), fx(fmt)); Q.set("D" + rr, note || "", st.note); };
    Q.set("A7", "자산 개요", st.sub);
    const qText = (rr, label, val) => { Q.set("A" + rr, label); Q.set("C" + rr, val); };
    qText(8, "적응증", S.indication); qText(9, "모달리티", S.modality); Q.set("A10", "현재 개발 단계"); Q.set("C10", F(`${IN("stageName")}&", 진행률 "&TEXT(${IN("progress")},"0%")`, `${S.stage}, 진행률 ${Math.round(S.progress * 100)}%`), { font: "link" });
    Q.set("A11", "치료 차수, 바이오마커"); Q.set("C11", F(`${IN("line")}&", "&${IN("biomarker")}`, `${S.line}, ${S.biomarker}`), { font: "link" });
    Q.set("A13", "핵심 결과", st.sub);
    qRow(14, "Unrisked NPV($mm)", VA("N6"), R.unrisked, "usd", "성공 확률 미반영");
    qRow(15, "누적 승인확률(LOA)", PA("LOA"), R.LOA, "pct2", "현재 단계에서 미국 승인까지");
    qRow(16, "미국 승인 연도", PA("apprYear"), R.apprYear, "y1", "");
    qRow(17, "할인율", AF("disc"), R.disc, "pct", S.discBasis);
    qRow(18, "피크매출: 미국($mm)", KK("peak", "US"), reg.US.peak, "usd", "");
    qRow(19, "피크매출: EU($mm)", KK("peak", "EU"), reg.EU.peak, "usd", "");
    qRow(20, "피크매출: 한국($mm)", KK("peak", "KR"), reg.KR.peak, "usd", "");
    qRow(21, "피크매출 합계($mm)", K.abs("C" + kR.total), R.peakTotal, "usd", "");
    qRow(22, "미국 LOE 연도", KK("loe", "US"), reg.US.loe, "y1", "");
    qRow(23, "rNPV(보정 제외, $mm)", VA("N17"), R.rnpvTA, "usd", "모달리티와 바이오마커 보정 제외 비교값, 직접 수정한 PoS는 유지");
    qRow(24, licDef ? "기술이전 시 세후 라이선서 가치($mm, 기본 예시 조건)" : "기술이전 시 세후 라이선서 가치($mm)", T.abs("B27"), lic.value, "usd", licDef ? "기술이전 조건 미입력. 앱 기본 예시 조건으로 계산한 참고값" : "기술이전 시트 조건 기준");
    qRow(25, "모델 검증(두 계산 방식)", VA("checkOk"), Math.abs(R.check) <= 0.001 ? "일치" : "불일치", null, "rNPV 시트");
    qRow(26, "누적 승인확률(치료영역 원값 기준)", PA("loaTA"), R.loaTA, "pct2", "모달리티와 바이오마커 계수 보정 전. 개발단계 시트 C14");
    qRow(27, "rNPV(할인율 11% 병기, $mm)", VA("alt"), R.rnpvAlt, "usd", "ASPE 11%(실질). 불변가격 현금흐름에 명목 할인율을 쓰면 보수적");
    Q.set("A29", "점검 메시지(내보낼 때 앱 기준)", st.sub);
    const warns = (R.warnings || []).map((w) => w.replace("(N열)", "(가정 시트 값의 성격 열)"));
    let qr = 30;
    if (!warns.length) { Q.set("A" + qr, "없음", st.note); qr++; }
    warns.forEach((w) => { Q.set("A" + qr, w, w.startsWith("⚠") ? { font: "warn" } : st.note); qr++; });
    qr++;
    Q.set("A" + qr, "공시 핵심 가정(2026년 7월 증권신고서 공시 개선 4개 항목 순서)", st.sub); qr++;
    ["항목", "", "값", "근거와 위치"].forEach((h, i) => Q.set(col(i) + qr, h, st.headL)); qr++;
    const dRow = (label, f, v, fmt, note) => { Q.set("A" + qr, label, st.labW); Q.set("C" + qr, F(f, v), fmt ? fx(fmt) : { wrap: true }); Q.set("D" + qr, note || "", st.noteW); qr++; };
    dRow("1. 시장 규모: 합산 피크매출($mm)", K.abs("C" + kR.total), R.peakTotal, "usd", "피크매출 시트. 대상 환자 × 치료율 × 점유율 × 치료기간 × 약가 × (1 − GTN)");
    dRow("1. 시장 규모: 미국 대상 환자 수(명)", KK("target", "US"), reg.US.target, "int", `환자 수 기준: ${R.basis}`);
    dRow("1. 시장 규모: 미국 연간 약가(USD)", KK("price", "US"), reg.US.price, "int", S.comparator ? "비교 약물: " + S.comparator : (has(O.US.price) ? "사용자 입력" : "벤치마크 중앙값"));
    dRow("2. 성공확률: 누적 승인확률(LOA)", PA("LOA"), R.LOA, "pct2", `현재 단계(${S.stage})에서 미국 승인까지. 모달리티, 바이오마커 계수 적용 후`);
    dRow("2. 성공확률: 치료영역 원값 LOA", PA("loaTA"), R.loaTA, "pct2", "BIO 2011–2020 치료영역 원값만 쓴 값(계수 보정 전)");
    dRow("3. 허가 위험", `IF(${IN("regRisk")}="","입력 없음(입력 시트에 서술)",${IN("regRisk")})`, S.regRisk || "입력 없음(입력 시트에 서술)", null, "입력 시트 허가 위험 칸");
    dRow("4. 개발기간: 미국 승인 예상 연도", PA("apprYear"), R.apprYear, "y1", "개발단계 시트 C13");
    dRow("4. 개발비용: 잔여 개발비 합계($mm, 비위험)", `SUM(${P.range("K5", "K9")})`, R.model.reduce((a, p) => a + p.I, 0), "usd", "개발단계 시트 K열. 출시 전 상업화 비용 별도");
    dRow("4. 개발비용: 위험조정 개발비 PV($mm)", PA("sumK"), R.model.reduce((a, p) => a + p.K, 0), "usd", "개발단계 시트 C15");
    qr++;
    Q.set("A" + qr, licDef ? "기술이전 대가 4분류(조건 미입력, 앱 기본 예시 조건 기준 참고값)" : "기술이전 대가 4분류(기술이전 시트 조건 기준)", st.sub); qr++;
    ["분류", "", "명목 합계($mm)", "위험조정 PV($mm)", "추정 손익(공모가 산정) 반영"].forEach((h, i) => Q.set(col(i) + qr, h, st.headL)); qr++;
    // 공모가 반영 열: 증권신고서 관행(2024~2026 신약 기술특례 21건 대조). 기술이전 추정 앱은 손익 시트 설정을 따름
    const smIn = !!(meta.pnl && meta.pnl.smOn);
    const lRow = (label, fN, vN, fP, vP, use) => { Q.set("A" + qr, label); Q.set("C" + qr, F(fN, vN), fx("usd")); Q.set("D" + qr, F(fP, vP), fx("usd")); Q.set("E" + qr, use, st.noteW); qr++; };
    lRow("계약금(선급금)", IN("upfront"), S.lic.upfront, IN("upfront"), S.lic.upfront, "반영(체결 연도 일시 인식이 기본)");
    lRow("개발 마일스톤(1상 진입 ~ 허가 신청)", `SUMPRODUCT(${T.range("B6", "B9")},${T.range("D6", "D9")})`, lic.ms.slice(0, 4).reduce((a, x) => a + x.amt * x.inc, 0), `SUM(${T.range("G6", "G9")})`, lic.ms.slice(0, 4).reduce((a, x) => a + x.pv, 0), "반영(도달 확률 가중)");
    lRow("허가 마일스톤(승인, 출시)", `SUMPRODUCT(${T.range("B10", "B11")},${T.range("D10", "D11")})`, lic.ms.slice(4).reduce((a, x) => a + x.amt * x.inc, 0), `SUM(${T.range("G10", "G11")})`, lic.ms.slice(4).reduce((a, x) => a + x.pv, 0), "추정 기간 안에 있으면 반영");
    lRow("판매 마일스톤", `SUM(${T.range("C16", "C18")})`, lic.sm.reduce((a, x) => a + x.amt, 0), T.abs("E19"), lic.smPV, smIn ? "반영(사용자 선택, 신고서 관행은 제외)" : "제외(신고서 21건 모두 제외)");
    lRow("로열티", `SUMPRODUCT(${T.range(YC(0) + "39", YL + "39")})`, lic.years.reduce((a, y) => a + y.roy, 0), T.abs("B22"), lic.royPV, "추정 기간 안에 있으면 반영(신고서 3건만 기간 내 발생)");
    qr++;
    Q.set("A" + qr, "이용 시 유의사항", st.sub); qr++;
    ["이 파일은 rNPV 계산기 앱이 내보낸 것으로, 모든 계산 셀은 입력 시트와 가정 시트를 참조하는 수식입니다.",
      "파란 글씨와 노란 바탕 셀(입력 시트, 가정 시트 E열, 피크매출 시트 직접 수정 열)을 바꾸면 rNPV까지 다시 계산됩니다.",
      "적응증, 치료영역, 모달리티처럼 벤치마크 조회 키가 되는 항목은 앱에서 바꾼 뒤 다시 내보내야 합니다.",
      "벤치마크 값은 공개 통계와 업계 집계에 근거한 일반값입니다. 자산 고유 자료가 있으면 직접 수정 칸으로 대체하고 근거를 남기십시오.",
      "검증 시트는 내보낼 때의 앱 계산값과 대조합니다. 엑셀에서 입력을 바꾸면 불일치로 표시되는 것이 정상입니다."].forEach((t) => { Q.set("A" + qr, t, st.note); qr++; });
    Q.width("A", 36); Q.width("B", 2); Q.width("C", 26); Q.width("D", 50); Q.width("E", 40);

    // =========================================================== 계산방법
    const C = sh["계산방법"];
    C.set("A1", "계산방법: 시트별 계산 단계", st.title);
    ["순서", "단계", "계산 내용", "셀 위치"].forEach((h, i) => C.set(col(i) + "3", h, st.head));
    const steps = [
      ["1", "PoS", "단계별 PoS = min(99%, 치료영역 PoS × 계수). 모달리티 계수가 1 미만이면 그 계수(하향 보정은 항상 반영), 1 이상이면 max(모달리티 계수, 바이오마커 계수). 전임상과 허가심사는 보정하지 않음. 직접 수정값이 있으면 그 값을 씀. 단계 기간은 최소 0.1년.", "가정!D, F열 (PoS 행)"],
      ["2", "잔여 기간과 비용", "지나간 단계는 0, 현재 단계는 기간 × (1 − 진행률), 이후 단계는 전체 기간. 비용도 같은 방식이며 비용 = ERG 단계 평균 비용 × 개발비 배수.", "개발단계!G, K열"],
      ["3", "도달 확률과 LOA", "현재 단계 도달 확률 1, 다음 단계 = 앞 단계 도달 확률 × 앞 단계 PoS. LOA = 허가심사 도달 확률 × 허가심사 PoS. 미국 승인 시점 = 허가심사 종료 시점.", "개발단계!J열, C11:C13"],
      ["4", "대상 환자", "대상 환자 = 환자 풀 × (세팅 비율 + 재발 가산) × 바이오마커 양성률 × 차수 도달률 × 급여 가용률.", `피크매출!C${kR.target}:K${kR.target}`],
      ["5", "점유율", "피크 점유율 = min(90%, 진입 순서 점유율 × 차별화 계수) × 계열 점유율. 진입 순서 점유율은 1/√순서 경험식을 제품 수로 정규화한 표에서 찾음.", `가정!D${aR.entry}:F${aR.share}, 진입 순서 표`],
      ["6", "피크매출", "피크매출 = 대상 환자 × 치료율 × 점유율 × 연간 치료기간 × 연간 약가 × (1 − GTN) ÷ 100만. EU와 한국 약가 = 미국 약가 × 지역 약가 비율.", `피크매출!C${kR.peak}:K${kR.peak}`],
      ["7", "LOE 연도", "LOE = max(물질특허 만료 + 특허연장, 승인 연도 + 독점 기간). 특허연장 = min(연장 상한, max(0, 승인 연도 + 허가 후 잔존 상한 − 특허 만료)). 독점 기간은 LOE 유형(저분자, 바이오)과 희귀의약품 여부로 정하고, EU는 승인 연도가 신규 패키지 시작 연도 이후면 신규 규칙을 씀. 승인 연도는 기준연도 + 승인 시점이라 소수점(연중 시점)으로 표시됨.", `피크매출!C${kR.loe}:K${kR.loe}, 가정!독점 규칙 표`],
      ["8", "출시와 매출 곡선", "출시 시점 = 승인 시점 + 지역별 출시 지연. 연도 t 매출 = 피크 × 판매 일할 비율 ÷ (1 + exp(−k × (그해 판매 구간의 중앙 시점 − 출시 − m))) × LOE 잔존 계수. 출시 연도에는 판매 구간이 출시 시점부터 연말까지이고, 이후 연도는 연중 시점. k = 6.089 ÷ 피크 도달기간, m = 0.63915 × 피크 도달기간(출시 시점 약 2%, 피크 도달기간에 약 90%).", `연도별모델!C4:C11, ${MR.lf.US}~${MR.rev}행`],
      ["9", "LOE 이후 잠식", "LOE 후 1년차, 2년차는 각 잔존율, 3년차 이후는 3년차 잔존율 × (1 − 감소율)^INT(LOE 후 경과 연수 − 2). 연도별 계수는 그해 1년 구간의 평균으로, LOE가 든 해는 LOE 전 기간(계수 1)과 이후 기간을 일할 가중함(LOE 시점이 연중 어디냐에 따른 값 튐 방지).", `연도별모델!${MR.lf.US}~${MR.lf.KR}행`],
      ["10", "개발비 배분", "단계별 잔여 비용을 단계 시작부터 종료까지 시간 비례로 연도에 배분. 출시 전 상업화 비용은 미국 출시 전 3년에 균등 배분하며, 출시까지 3년 미만이면 기준일 이전 몫은 이미 지출된 것으로 보고 제외.", `연도별모델!${MR.dev0}~${MR.launch}행`],
      ["11", "세금과 이월결손금", "과세표준 = 영업이익 − (반영 시) 개발비와 출시비. 법인세 = max(0, 과세표준 − 기초 결손금) × 세율. 기초 결손금 = max(0, 전년 기초 − 전년 과세표준).", "연도별모델!38~42행"],
      ["12", "위험조정 현금흐름", "상업화 현금흐름 × LOA − Σ(단계 개발비 × 단계 도달 확률) − Σ(출시비 중 각 구간 지출분 × 그 구간 도달 확률, 허가 후는 LOA). 출시비는 지출 시점에 개발이 살아 있을 확률로 가중.", "연도별모델!43~46행"],
      ["13", "할인과 rNPV", "현재가치 = 위험조정 현금흐름 × (1 + 할인율)^−(t + 0.5). rNPV = 35년 현재가치 합. 분해식(방식 2)과 일치해야 함.", "rNPV!B5, B11, B12"],
      ["14", "민감도", "피크매출과 비용률은 상업화 가치에 비례 조정, 할인율은 위험조정 현금흐름을 다른 할인율로 재할인, PoS는 해당 단계 이후 가치를 비례 조정, 출시 지연은 지역별 출시를 1년 늦춰 매출, 출시비, 이월결손금까지 다시 계산(연도별모델 51~61행). 피크매출, 비용률, 출시 지연 경우에는 이월결손금 절세 효과(rNPV 시트)를 기준값으로 고정.", "민감도!D:E"],
      ["15", "기술이전", "개발 마일스톤 PV = 금액 × 도달 확률 × 할인계수(이벤트 시점). 유럽 출시 마일스톤의 확률은 LOA × EU 급여 가용률. 판매 마일스톤은 연매출이 처음 기준을 넘는 해에 한 번만 지급, 로열티는 구간 요율을 지역별 로열티 대상 매출에 적용, 둘 다 × LOA × 할인계수.", "기술이전 시트"],
    ];
    steps.forEach((s, i) => { const rr = 4 + i; s.forEach((v, j) => C.set(col(j) + rr, v, j === 2 ? { wrap: true } : j === 0 ? { align: "center" } : st.labW)); C.height(rr, 48); });
    C.width("A", 6); C.width("B", 18); C.width("C", 100); C.width("D", 30);

    // =========================================================== 출처
    const U = sh["출처"];
    U.set("A1", "출처: 벤치마크 근거 목록", st.title);
    ["번호", "자료", "URL", "사용 항목"].forEach((h, i) => U.set(col(i) + "3", h, st.head));
    r = 4;
    D.sources.slice().sort((a, b) => +a[0] - +b[0]).forEach((s) => { U.set("A" + r, +s[0], { align: "center" }); const s23 = s[0] === "23"; U.set("B" + r, s23 ? "적응증별 역학 벤치마크 작성 기록(2026-09, 내장 데이터 작성 시 조사 메모)" : s[1], st.labW); U.set("C" + r, s23 ? "미첨부" : (s[2] || ""), st.note); U.set("D" + r, s23 ? "외부 공개 자료 아님. 이 통합문서의 역학 값은 1차 출처 14~17, 31~39번으로 표시함" : (s[3] || ""), st.labW); r++; });
    r++;
    U.set("A" + r, "이 시나리오에 쓰인 자료 비고", st.sub); r++;
    const notes = [["적응증 역학(" + S.indication + ")", EP[20]], ["재발 가산", EP[25]], ["바이오마커(" + S.biomarker + ")", typeof BM[5] === "string" ? BM[5] : ""],
      ["치료영역 비고(" + S.ta + ")", TA[18]], ["LOE 잠식(" + R.com.loeType + ")", LOE[5]], ["EU 출시 지연", D.lagNote[1]], ["한국 출시 지연", D.lagNote[2]],
      ["할인율(" + discRow[0] + ")", String(discRow[3] || "").replace(/\n/g, " ")]].concat(D.loeRules.map((x) => ["독점 규칙: " + x[0], x[6]]));
    notes.forEach(([a, b]) => { if (!b) return; U.set("A" + r, a, st.labW); U.merge("A" + r, "A" + r); U.set("B" + r, b, st.labW); r++; });
    U.width("A", 26); U.width("B", 80); U.width("C", 40); U.width("D", 46);

    // =========================================================== 검증
    const W = sh["검증"];
    W.set("A1", "검증: 엑셀 수식 결과와 앱 계산값 대조", st.title);
    W.set("A2", "앱 계산값은 내보낼 때 고정된 값입니다. 엑셀에서 입력을 바꾸면 불일치가 나오는 것이 정상입니다. 허용 오차 0.001.", st.note);
    ["항목", "엑셀 수식 결과", "앱 계산값", "차이", "판정"].forEach((h, i) => W.set(col(i) + "4", h, st.head));
    r = 5;
    const wRow = (label, f, v, fmt) => { W.set("A" + r, label); W.set("B" + r, F(f, v), fx(fmt)); W.set("C" + r, v, bm(fmt)); W.set("D" + r, F(`ABS(B${r}-C${r})`, 0), fx("usd3")); W.set("E" + r, F(`IF(D${r}<=0.001,"일치","불일치")`, "일치"), { align: "center" }); r++; };
    wRow("rNPV($mm)", VA("N5"), R.rnpv, "usd");
    MI.forEach((x, j) => wRow(`${MSN[j]} rNPV($mm)`, mR[MSN[j]], x.rnpv, "usd"));
    if (mTot) wRow("rNPV 합산($mm)", mTot, R.multi.total, "usd");
    wRow("rNPV 분해식($mm)", VA("N9"), R.N9, "usd");
    wRow("Unrisked NPV($mm)", VA("N6"), R.unrisked, "usd");
    wRow("상업화 가치 PV($mm)", VA("N7"), R.N7, "usd");
    wRow("LOA", PA("LOA"), R.LOA, "pct2");
    wRow("미국 승인 시점(t)", PA("tAppr"), R.tAppr, "yr");
    for (const rg of RG) wRow("피크매출: " + RGK[rg], KK("peak", rg), reg[rg].peak, "usd");
    for (const rg of RG) wRow("LOE 연도: " + RGK[rg], KK("loe", rg), reg[rg].loe, "y1");
    wRow("피크 점유율", AF("share"), R.com.share, "pct");
    wRow("이월결손금 절세 효과($mm)", VA("N15"), R.nolPV, "usd");
    wRow("rNPV(보정 제외)", VA("N17"), R.rnpvTA, "usd");
    zS.forEach((x, i) => { wRow("민감도 하향: " + x.name, Z.abs("D" + (9 + i)), x.vLo, "usd"); wRow("민감도 상향: " + x.name, Z.abs("E" + (9 + i)), x.vHi, "usd"); });
    wRow("기술이전 세후 가치($mm)", T.abs("B27"), lic.value, "usd");
    wRow("개발 마일스톤 PV", T.abs("G12"), lic.msPV, "usd");
    wRow("판매 마일스톤 PV", T.abs("E19"), lic.smPV, "usd");
    wRow("로열티 PV", T.abs("B22"), lic.royPV, "usd");
    wRow("대표 단일 로열티율", T.abs("J14"), lic.flatRoy, "pct2");
    wRow("rNPV(할인율 11% 병기)", VA("alt"), R.rnpvAlt, "usd");
    wRow("위험조정 출시비 PV", PA("launchR"), R.N8r, "usd");
    if (sh["자연어 입력"]) {
      const N = sh["자연어 입력"], n = S.nl, dt = (x) => { if (!x) return ""; const d = new Date(x); return isNaN(d) ? String(x) : d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0") + " " + String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0"); };
      N.set("A1", "문장 입력 기록: 원문과 항목별 해석 근거", st.title);
      N.set("A2", "기록용 시트이며 계산에 쓰이지 않습니다. 계산은 입력, 가정 시트의 값으로 합니다. 입력 경로: 문장 = 문장에 적힌 값, 추론 = 문장에서 이끌어낸 값, 기본값 = 문장에 없어 앱 기본값, 사용자 수정 = 확인 화면에서 고른 값, 확인 후 변경 = 확인 뒤 앱에서 바꾼 값.", st.note);
      let q = 4;
      const kv = (k, v) => { N.set("A" + q, k, st.bold); N.set("B" + q, v || "", st.labW); q++; };
      kv("원문 문장", n.text); kv("해석 방식", n.method === "Claude" ? "Claude(앱 안에서 호출, 허용값 검사 통과 값만 반영)" : "규칙 기반(사전 일치)");
      kv("해석 일시", dt(n.at)); kv("확인", n.confirmedAt ? "확인 화면에서 '이대로 계산' 선택, " + dt(n.confirmedAt) : "단계형 입력으로 이어서 입력해 마침");
      q++;
      ["항목", "해석값", "현재 값", "입력 경로", "근거"].forEach((h, i) => N.set(col(i) + q, h, st.head)); q++;
      for (const x of n.rows) { N.set("A" + q, x.label); N.set("B" + q, x.val); N.set("C" + q, x.now); N.set("D" + q, x.kind, { align: "center" }); N.set("E" + q, x.note, st.noteW); q++; }
      if (n.addInd && n.addInd.length) { q++; kv("추가 적응증(문장)", n.addInd.join(", ")); }
      if (n.unused && n.unused.length) { q++; kv("반영하지 않은 내용", n.unused.join(" / ")); }
      N.width("A", 22); N.width("B", 40); N.width("C", 22); N.width("D", 14); N.width("E", 60);
    }
    if (meta.hook) meta.hook({ bk, sh, st, F, fx, bm, inp, IN, VA, PA, AF, KK, T, M, MR, MRg, YC, NY, col, wRow, W, I, iR, K, kR });
    r++;
    W.set("A" + r, "전체 판정", st.bold); W.set("E" + r, F(`IF(COUNTIF(E5:E${r - 2},"불일치")=0,"모두 일치","불일치 있음")`, "모두 일치"), { font: "ok", align: "center" });
    W.width("A", 34); W.width("B", 16); W.width("C", 16); W.width("D", 12); W.width("E", 12);

    for (const s of bk.sheets) s.fit = !["연도별모델", "기술이전"].includes(s.name);
    for (const s of bk.sheets) s.tab = ({ 요약: "FF26215C", 입력: "FF0000FF", 가정: "FF0000FF", 검증: "FF00803C" })[s.name] || null;
    if (meta.tabs) for (const s of bk.sheets) if (meta.tabs[s.name]) s.tab = meta.tabs[s.name];
    if (meta.noFit) for (const s of bk.sheets) if (meta.noFit.includes(s.name)) s.fit = false;
    return bk.build({ title: meta.bookTitle || (S.name || "rNPV") + " rNPV", creator: meta.creator || "rNPV 계산기", date: meta.date, noCache: meta.noCache });
  }

  function fileName(S, dateStr) { return ((S.name || "rNPV").replace(/[\\/:*?"<>|]/g, "").trim() || "rNPV") + "_rNPV_" + dateStr + ".xlsx"; }
  const api = { build, fileName };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.RNPV_XLSX = api;
})(typeof window !== "undefined" ? window : globalThis);
