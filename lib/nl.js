// ---------------------------------------------------------------- 문장으로 입력 (자연어 → 단계형 입력 값 → 확인 → 기존 엔진)
// 설계안: Claude Doc 「자연어 입력 기능 설계안」(2026-12-17 권장안 승인). 엔진, 내장 데이터, 엑셀 수식은 손대지 않는다.
// 해석: 아티팩트에서는 claude.use("sample"), 없으면(설치형, 손님 계정, 동의 거절) 규칙 기반 해석기. 어느 쪽이든 결과는 허용값 검사를 거친다.
// rNPV 앱과 기술이전 추정 앱이 같은 파일을 쓴다(WZ_LO로 기술이전 항목 추가).
const NL_MAX = 600;
let NL = null; // { text, method, W, src, unused, out, acad }
let NL_SAMPLE; // undefined: 아직 확인 안 함, null: 쓸 수 없음
async function nlSample() {
  if (NL_SAMPLE !== undefined) return NL_SAMPLE;
  NL_SAMPLE = null;
  try { if (window.claude && claude.use) NL_SAMPLE = (await Promise.race([claude.use("sample"), new Promise((r) => setTimeout(() => r(null), 12000))])) || null; } catch (e) { NL_SAMPLE = null; }
  return NL_SAMPLE;
}
const NL_HASPOS = WZ_LO ? !!(typeof LO_LISTS !== "undefined" && LO_LISTS.posSrc) : typeof POS_SRC_R !== "undefined"; // rNPV: S.posSrc, 기술이전: S.lo.posSrc
const NL_LO_KEYS = WZ_LO ? ["loTarget", "loType", "loScope", "loLe", "loLr", "loLevel"] : [];
const NL_LABEL = { name: "자산 이름", indication: "적응증", ta: "치료영역(PoS 범주)", modality: "모달리티", stage: "개발 단계", progress: "현재 단계 진행률", biomarker: "대상 바이오마커", bioSel: "바이오마커 환자선별", line: "치료 차수",
  entryOrder: "시장 진입 순서", nComp: "경쟁군 제품 수", diff: "차별화 수준", classShare: "계열 점유율", usPrice: "미국 연간 약가", dur: "연간 투여 기간", patentExpiry: "물질특허 만료연도", orphan: "희귀의약품 지정",
  posSrc: "PoS 출처", discOv: "할인율(직접 입력)", academic: "원개발자 등 배분", comparator: "약가 비교 약물",
  loTarget: "기술이전 목표 단계", loType: "체결 시점 유형", loScope: "권리 범위", loLe: "도입사 유형", loLr: "라이선서 지역", loLevel: "유사 거래 수준" };
// 엑셀 입력 시트 행 키(rnpv_xlsx의 iR)와의 대응
const NL_IK = { name: "name", indication: "indication", ta: "ta", modality: "modality", stage: "stage", progress: "progress", biomarker: "biomarker", bioSel: "bioSel", line: "line", entryOrder: "entryOrder", nComp: "nComp", diff: "diff", classShare: "classShare", patentExpiry: "patent", orphan: "orphan", discOv: "discBasis", comparator: "comparator" };
const NL_DUR = [1, 0.75, 0.5, 0.25];
const NL_LOL = WZ_LO ? { loType: ["type", LO_LISTS.type], loScope: ["scope", LO_LISTS.scope], loLe: ["leType", LO_LISTS.leType], loLr: ["lrReg", LO_LISTS.lrReg], loLevel: ["level", LO_LISTS.level] } : {};
function nlGet(W, k) {
  if (k === "usPrice") return W.reg.US.price;
  if (k === "dur") return W.reg.US.dur;
  if (k === "academic") return WZ_LO ? W.lo.academic : W.lic.academic;
  if (k === "loTarget") return W.lo.targetStage;
  if (k === "posSrc") return WZ_LO ? W.lo.posSrc : W.posSrc;
  if (NL_LOL[k]) return W.lo[NL_LOL[k][0]];
  return W[k];
}
function nlSet(W, k, v) {
  if (k === "usPrice") { W.reg.US.price = v; return; }
  if (k === "dur") { for (const g of E.REGIONS) W.reg[g].dur = v; return; }
  if (k === "academic") { if (WZ_LO) W.lo.academic = v || 0; else W.lic.academic = v || 0; return; }
  if (k === "loTarget") { W.lo.targetStage = v; return; }
  if (k === "posSrc") { if (WZ_LO) W.lo.posSrc = v; else W.posSrc = v; return; }
  if (NL_LOL[k]) { W.lo[NL_LOL[k][0]] = v; return; }
  if (k === "indication") { nlPickInd(W, v); return; }
  W[k] = v;
}
function nlPickInd(W, v) {
  W.indication = v || null; if (!W.indication) return;
  const e2 = D.epi.find((x) => x[0] === v);
  W.ta = taRec(v) || W.ta;
  if (!biomAllowed(v).includes(W.biomarker)) W.biomarker = "없음";
  W.line = e2 && e2[1] === "신경퇴행" ? "해당 없음" : (W.line === "해당 없음" ? "1차" : W.line);
  W.poolBasis = "자동(적응증 기본)"; W.priceSeg = "자동(적응증 기본)";
}
function nlIndList() { return D.epi.filter((x) => x[1] !== WZ_CG).map((x) => x[0]); }
// 허용값: 키마다 그 값이 될 수 있는 목록. 숫자는 [최소, 최대]
function nlAllowed(W, k) {
  switch (k) {
    case "indication": return nlIndList();
    case "ta": return W.indication ? taAllowed(W.indication) : D.lists["치료영역"];
    case "modality": return D.lists["모달리티"];
    case "stage": case "loTarget": return E.PHASES;
    case "biomarker": return W.indication ? biomAllowed(W.indication) : ["없음"];
    case "bioSel": case "orphan": return ["예", "아니오"];
    case "line": return D.lists["치료 차수"];
    case "diff": return D.lists["차별화"];
    case "posSrc": return !NL_HASPOS ? null : WZ_LO ? LO_LISTS.posSrc : [POS_SRC_DEF].concat(Object.keys(POS_SRC_R));
    case "dur": return NL_DUR;
    default: return NL_LOL[k] ? NL_LOL[k][1] : null;
  }
}
const NL_NUM = { progress: [0, 0.95], entryOrder: [1, 6, 1], nComp: [1, 8, 1], classShare: [0, 1], usPrice: [1000, 5e6], patentExpiry: [2020, 2070, 1], discOv: [0.03, 0.3], academic: [0, 0.6] };
function nlFmt(k, v) {
  if (!has(v)) return "";
  if (["progress", "classShare", "discOv", "academic"].includes(k)) return trim((v * 100).toFixed(2)) + "%";
  if (k === "usPrice") return "$" + Math.round(v).toLocaleString("en-US");
  if (k === "dur") return trim(Number(v).toFixed(2)) + "년";
  if (k === "patentExpiry") return v + "년";
  if (k === "entryOrder") return v + "번째";
  if (k === "nComp") return v + "개";
  return String(v);
}

// ---------- Claude 해석
function nlPrompt(text) {
  const biom = D.biom.filter((x) => x[0] !== "없음").map((x) => x[0] + " ← " + x[1]);
  const L = {
    indication: nlIndList(), modality: D.lists["모달리티"], stage: E.PHASES, line: D.lists["치료 차수"], biomarker: biom, diff: D.lists["차별화"],
    ta: D.lists["치료영역"], dur: NL_DUR,
  };
  if (NL_HASPOS) L.posSrc = nlAllowed(null, "posSrc");
  if (WZ_LO) { L.loTarget = E.PHASES; for (const k in NL_LOL) L[k] = NL_LOL[k][1]; }
  const keys = Object.keys(NL_LABEL).filter((k) => !k.startsWith("lo") || WZ_LO);
  return `너는 신약 가치평가 앱의 입력 해석기다. 사용자 문장을 아래 키의 값으로 바꿔 JSON 하나만 출력한다. 설명 문장, 코드 블록 표시 없이 JSON만.

규칙
- 목록이 있는 키는 목록의 문자열을 글자 그대로만 쓴다. 맞는 값이 없으면 그 키를 빼고 unused에 원문을 넣는다.
- 문장에 없는 키는 넣지 않는다. 추측으로 채우지 않는다. 단, 문장에서 분명히 이끌어낼 수 있으면 how를 "추론"으로 하고 note에 이유 한 줄.
- 값이 둘 이상으로 읽히면 그 키를 fields에 넣지 말고 ask에 후보(목록 값 2~4개, 가능성 높은 순)를 넣는다. 예: "폐암" → 비소세포폐암/소세포폐암, "1/2상" → 임상 1상/임상 2상.
- 비율은 0~1 소수(30% → 0.3). 연도는 정수. 약가는 미국 달러 연간 금액. dur는 환자 1명의 연간 투여 기간(년, 목록 값 중 가장 가까운 것).
- biomarker는 "이름 ← 해당 적응증" 목록에서 이름만 쓰고, indication과 맞는 것만. 바이오마커로 환자를 고르면 bioSel "예".
- 여러 적응증이면 첫째(주 적응증)를 indication에, 나머지(최대 3개)를 addInd에. addInd 항목: {"indication","line","biomarker","stage"(주 적응증과 같으면 null),"lag"(몇 년 뒤 시작, 기본 0),"quote"}.
- 목록에 없는 질환이 주 대상이면 unknownDisease에 그 이름.
- 신약 후보가 아닌 것(의료기기, 진단 키트, 플랫폼 기술 전체, 회사 전체 가치)이 대상이면 scope "out", scopeReason 한 줄.
- 엔진에 대응 항목이 없는 정보(병용 여부, 투여 경로, 임상 결과 수치 등)는 unused에 원문 그대로.
- quote는 그 값을 뒷받침하는 원문 일부를 그대로 복사.

키: ${keys.map((k) => k + "(" + NL_LABEL[k] + ")").join(", ")}
목록: ${JSON.stringify(L)}
${WZ_LO ? "기술이전 키 뜻: loTarget = 체결이 일어나는 개발 단계, loType = 그 단계 진행 중 체결인지 결과 확인 후인지, academic = 원개발자(대학 등) 배분 비율.\n" : ""}
출력 형식:
{"scope":"ok"|"out","scopeReason":"","fields":{"키":{"value":값,"how":"문장"|"추론","quote":"원문","note":""}},"addInd":[],"ask":[{"key":"키","options":[값,...],"why":""}],"unknownDisease":null,"unused":["원문 조각"]}

사용자 문장:
"""${text}"""`;
}
async function nlClaude(text) {
  const sm = await nlSample(); if (!sm) return null;
  const p = nlPrompt(text);
  let v = null;
  for (let i = 0; i < 2 && !v; i++) {
    try { v = await sm.json(p, { modelTier: "quick" }); }
    catch (e) {
      if (e && (e.code === "not_granted")) { NL_SAMPLE = null; return null; }
      if (e && e.code === "rate_limited") throw new Error("rate");
      try { const t = await sm(p, { modelTier: "quick" }); const m = String(t.text || "").match(/\{[\s\S]*\}/); v = m ? JSON.parse(m[0]) : null; } catch (e2) { if (e2 && e2.code === "not_granted") { NL_SAMPLE = null; return null; } v = null; }
    }
    if (v && typeof v !== "object") v = null;
  }
  if (!v) throw new Error("parse");
  return v;
}

// ---------- 규칙 기반 해석 (설치형, sample 없는 환경의 예비)
const NL_IND_SYN = [
  [/삼중\s*음성\s*유방암|tnbc/i, "유방암(Breast cancer)", "유방: TNBC"],
  [/비\s*소세포\s*폐암|nsclc/i, "비소세포폐암(NSCLC)"], [/(?<!비\s*)소세포\s*폐암|sclc/i, "소세포폐암(SCLC)"],
  [/유방암|breast/i, "유방암(Breast cancer)"], [/대장암|직장암|결장암|crc|colorectal/i, "대장암(CRC)"], [/위암|gastric/i, "위암(Gastric cancer)"], [/식도암|esophag/i, "식도암(Esophageal cancer)"],
  [/췌장암|pancrea|pdac/i, "췌장암(Pancreatic cancer)"], [/간세포암|간암|hcc/i, "간세포암(HCC)"], [/담도암|담관암|btc|cholangio/i, "담도암(BTC)"], [/전립선암|prostate|mcrpc/i, "전립선암(Prostate cancer)"],
  [/방광암|요로상피암|bladder|urothelial/i, "방광암(Bladder cancer)"], [/신장암|신세포암|rcc/i, "신장암(RCC)"], [/난소암|ovarian/i, "난소암(Ovarian cancer)"], [/자궁내막암|endometrial/i, "자궁내막암(Endometrial cancer)"],
  [/자궁경부암|cervical/i, "자궁경부암(Cervical cancer)"], [/흑색종|melanoma/i, "흑색종(Melanoma)"], [/두경부암|hnscc/i, "두경부암(HNSCC)"], [/교모세포종|gbm|glioblastoma/i, "교모세포종(GBM)"],
  [/급성\s*골수성\s*백혈병|aml/i, "급성골수성백혈병(AML)"], [/급성\s*림프모?구성?\s*백혈병|(?<![A-Za-z])ALL(?![A-Za-z])/, "급성림프모구백혈병(ALL)"], [/만성\s*골수성\s*백혈병|cml/i, "만성골수성백혈병(CML)"], [/만성\s*림프구성\s*백혈병|cll/i, "만성림프구성백혈병(CLL)"],
  [/미만성\s*거대\s*b\s*세포\s*림프종|dlbcl/i, "미만성거대B세포림프종(DLBCL)"], [/여포\s*림프종|(?<![A-Za-z])FL(?![A-Za-z])/, "여포림프종(FL)"], [/다발\s*골수종|(?<![A-Za-z])MM(?![A-Za-z])|[Mm]yeloma/, "다발골수종(MM)"],
  [/골수\s*형성\s*이상|mds/i, "골수형성이상증후군(MDS)"], [/호지킨|hodgkin/i, "호지킨림프종(HL)"],
  [/알츠하이머|[Aa]lzheimer|(?<![A-Za-z])AD(?![A-Za-z])/, "알츠하이머병(AD)"], [/파킨슨|parkinson/i, "파킨슨병(PD)"], [/근위축성\s*측삭\s*경화증|루게릭|(?<![A-Za-z])ALS(?![A-Za-z])/, "근위축성측삭경화증(ALS)"],
  [/헌팅턴|huntington/i, "헌팅턴병(Huntington disease)"], [/다발\s*경화증|(?<![A-Za-z])MS(?![A-Za-z])|[Mm]ultiple sclerosis/, "다발경화증(MS)"], [/척수성\s*근위축|(?<![A-Za-z])SMA(?![A-Za-z])/, "척수성근위축증(SMA)"],
  [/전측두엽?\s*치매|(?<![A-Za-z])FTD(?![A-Za-z])/, "전측두엽치매(FTD)"], [/진행성?\s*핵상\s*마비|(?<![A-Za-z])PSP(?![A-Za-z])/, "진행핵상마비(PSP)"], [/다계통\s*위축|(?<![A-Za-z])MSA(?![A-Za-z])/, "다계통위축증(MSA)"],
];
const NL_IND_AMB = [[/폐암|lung cancer/i, ["비소세포폐암(NSCLC)", "소세포폐암(SCLC)"]], [/백혈병|leukemia/i, ["급성골수성백혈병(AML)", "급성림프모구백혈병(ALL)", "만성골수성백혈병(CML)", "만성림프구성백혈병(CLL)"]], [/림프종|lymphoma/i, ["미만성거대B세포림프종(DLBCL)", "여포림프종(FL)", "호지킨림프종(HL)"]]];
const NL_BIOM = [
  ["NSCLC: EGFR 변이", /egfr/i], ["NSCLC: KRAS G12C", /kras\s*g12c/i], ["NSCLC: ALK 융합", /alk(?![a-z])/i], ["NSCLC: PD-L1 TPS≥50%", /pd-?l1/i], ["NSCLC: HER2 변이", /her2\s*(변이|mutation|mut)/i],
  ["유방: HR+/HER2−", /hr\s*\+|hr\s*양성|호르몬\s*수용체\s*양성/i], ["유방: HER2-low", /her2[\s-]*(low|저발현)/i], ["유방: HER2+", /her2\s*(\+|양성|positive)/i], ["유방: TNBC", /tnbc|삼중\s*음성/i],
  ["위: CLDN18.2 양성", /cldn\s*18\.?2|claudin/i], ["위: HER2 양성", /her2\s*(\+|양성|positive)/i], ["위: MSI-H", /msi-?h/i], ["대장: BRAF V600E", /braf/i], ["대장: KRAS G12C", /kras\s*g12c/i],
  ["담도: FGFR2 융합", /fgfr2/i], ["전립선(mCRPC): BRCA", /brca/i], ["AD: 아밀로이드 양성", /아밀로이드|amyloid/i], ["ALS: SOD1 변이", /sod1/i], ["FTD: 단일유전자형", /단일\s*유전자|grn|c9orf72|mapt/i],
];
const NL_MOD = [["ADC", /adc|항체\s*-?\s*약물\s*-?\s*접합/i], ["CAR-T", /car\s*-?\s*t/i], ["siRNA/RNAi", /sirna|rnai/i], ["안티센스", /안티센스|antisense|(?<![a-z])aso(?![a-z])/i], ["유전자치료", /유전자\s*치료|aav|gene therapy/i],
  ["백신", /백신|vaccine/i], ["단일클론항체(mAb)", /단일\s*클론|항체|mab(?![a-z])|antibody|이중항체/i], ["펩타이드", /펩타이드|peptide/i], ["단백질", /단백질|효소|protein/i], ["저분자(Small molecule)", /저분자|small molecule|화합물|경구/i]];
function nlRule(text) {
  const t = text, out = { scope: "ok", fields: {}, addInd: [], ask: [], unused: [] };
  const F = (k, value, how, quote, note) => { out.fields[k] = { value, how: how || "문장", quote: quote || "", note: note || "" }; };
  // 적응증: 문장에 나온 순서대로, 첫째가 주 적응증
  const hits = [];
  let rest = t;
  for (const [re, ind, bm] of NL_IND_SYN) { const m = rest.match(re); if (m) { hits.push({ at: m.index, ind, bm, q: m[0] }); rest = rest.slice(0, m.index) + " ".repeat(m[0].length) + rest.slice(m.index + m[0].length); } }
  hits.sort((a, b) => a.at - b.at);
  const seen = new Set(), inds = hits.filter((h) => !seen.has(h.ind) && seen.add(h.ind));
  if (inds.length) {
    F("indication", inds[0].ind, "문장", inds[0].q);
    if (inds[0].bm) F("biomarker", inds[0].bm, "문장", inds[0].q);
    for (const h of inds.slice(1, 4)) out.addInd.push({ indication: h.ind, biomarker: h.bm || "없음", stage: null, lag: 0, quote: h.q });
  } else for (const [re, opts] of NL_IND_AMB) { const m = rest.match(re); if (m) { out.ask.push({ key: "indication", options: opts, why: "'" + m[0] + "'은 여러 세부 질환에 해당합니다." }); break; } }
  // 바이오마커(주 적응증에 맞는 것만)
  if (out.fields.indication && !out.fields.biomarker) {
    const ind = out.fields.indication.value, ok = biomAllowed(ind), c = NL_BIOM.filter(([n, re]) => ok.includes(n) && re.test(t));
    const amy = c.filter(([n]) => n.startsWith("AD:"));
    if (amy.length && ok.includes("AD: 아밀로이드 양성 × 항체치료 적격")) out.ask.push({ key: "biomarker", options: ["AD: 아밀로이드 양성", "AD: 아밀로이드 양성 × 항체치료 적격"], why: "아밀로이드 양성 중 항체치료 적격 환자만 대상인지 확인이 필요합니다." });
    else if (c.length) F("biomarker", c[0][0], "문장", (t.match(c[0][1]) || [""])[0]);
  }
  if (out.fields.biomarker && out.fields.biomarker.value !== "없음") F("bioSel", "예", "추론", "", "바이오마커로 환자를 고르므로 환자선별 '예'");
  for (const [m, re] of NL_MOD) { const x = t.match(re); if (x) { F("modality", m, "문장", x[0]); break; } }
  if (/면역\s*항암|면역관문|checkpoint|pd-?1(?![0-9])|ctla/i.test(t) && out.fields.indication && String(taRec(out.fields.indication.value)).startsWith("항암")) F("ta", "항암-면역항암(IO)", "추론", (t.match(/면역\s*항암|면역관문|checkpoint|pd-?1|ctla/i) || [""])[0], "면역항암 기전");
  // 개발 단계
  const st = [];
  const mm = t.match(/([1-3])\s*\/\s*([1-3])\s*상/);
  if (mm) out.ask.push({ key: "stage", options: ["임상 " + mm[1] + "상", "임상 " + mm[2] + "상"], why: "'" + mm[0] + "'은 두 단계에 걸칩니다. 보통 앞 단계로 봅니다." });
  else {
    const S2 = [[/전임상|비임상|preclinical|후보\s*물질\s*도출/i, "전임상"], [/허가\s*(심사|신청)|(?<![a-z])(nda|bla)(?![a-z])/i, "허가심사(NDA/BLA)"], [/(임상\s*)?3\s*상|phase\s*(3|iii)|ph\s*3/i, "임상 3상"], [/(임상\s*)?2\s*[ab]?\s*상|phase\s*(2|ii)|ph\s*2/i, "임상 2상"], [/(임상\s*)?1\s*[ab]?\s*상|phase\s*(1|i)(?![iv])|ph\s*1/i, "임상 1상"]];
    for (const [re, v] of S2) { const x = t.match(re); if (x) st.push({ v, q: x[0], at: x.index }); }
    // 기술이전 목표 단계 표현("1상 진입 때 L/O")은 현재 단계에서 뺀다
    const loM = WZ_LO ? t.match(/(전임상|[1-3]\s*상|허가\s*심사)\s*(진입|시작|중|진행\s*중|종료|완료|끝|결과)[^.。]{0,20}(l\/o|기술\s*이전|라이선스|라이센스|license)/i) : null;
    const cur = st.filter((s) => !loM || s.at < loM.index || s.at > loM.index + loM[1].length).sort((a, b) => a.at - b.at);
    if (cur.length) F("stage", cur[0].v, "문장", cur[0].q);
    if (loM) {
      const s0 = /전임상/.test(loM[1]) ? "전임상" : /허가/.test(loM[1]) ? "허가심사(NDA/BLA)" : "임상 " + loM[1].replace(/\D/g, "") + "상";
      F("loTarget", s0, "문장", loM[0]);
      F("loType", /종료|완료|끝|결과/.test(loM[2]) ? "단계 결과 확인 후" : "단계 진행 중", "추론", loM[0], /종료|완료|끝|결과/.test(loM[2]) ? "단계를 마친 뒤 체결" : "단계 진행 중 체결");
    }
  }
  let x;
  if ((x = t.match(/(\d{1,2})\s*%\s*(진행|완료|등록)|진행률\s*(\d{1,2})\s*%/))) F("progress", Number(x[1] || x[3]) / 100, "문장", x[0]);
  else if ((x = t.match(/막\s*시작|개시\s*직후|첫\s*환자\s*투여/))) F("progress", 0, "추론", x[0], "막 시작한 단계로 보고 0%");
  else if ((x = t.match(/절반|중간\s*정도/))) F("progress", 0.5, "추론", x[0], "절반 진행으로 보고 50%");
  // 치료 차수
  if ((x = t.match(/3\s*차\s*(이상)?|3l(?![a-z0-9])|third[- ]line/i))) F("line", "3차 이상", "문장", x[0]);
  else if ((x = t.match(/2\s*차|2l(?![a-z0-9])|second[- ]line/i))) F("line", "2차", "문장", x[0]);
  else if ((x = t.match(/1\s*차|1l(?![a-z0-9])|first[- ]line|초\s*치료/i))) F("line", "1차", "문장", x[0]);
  else if ((x = t.match(/재발|불응|refractory|relapsed|r\/r/i))) F("line", "2차", "추론", x[0], "재발 또는 불응 환자는 2차 이상으로 보고 2차");
  // 경쟁
  if ((x = t.match(/first[- ]in[- ]class|계열\s*(내\s*)?(최초|첫\s*번째)/i))) F("entryOrder", 1, "추론", x[0], "계열 최초 진입");
  else if ((x = t.match(/([1-6])\s*번째\s*(진입|출시|약|제품)?/))) F("entryOrder", +x[1], "문장", x[0]);
  if ((x = t.match(/경쟁\s*(약|제품|약물)?\s*([1-8])\s*개/))) F("nComp", +x[2], "문장", x[0]);
  if ((x = t.match(/best[- ]in[- ]class|우위|우월/i))) F("diff", "우위", "문장", x[0]);
  else if ((x = t.match(/me[- ]?too|미투|동등/i))) F("diff", "동등", "문장", x[0]);
  else if ((x = t.match(/열위|열등/))) F("diff", "열위", "문장", x[0]);
  if ((x = t.match(/계열\s*점유율\s*(\d{1,3}(?:\.\d+)?)\s*%/))) F("classShare", Number(x[1]) / 100, "문장", x[0]);
  // 가격, 투여 기간, 특허, 희귀의약품
  if ((x = t.match(/\$\s*([\d,]+(?:\.\d+)?)\s*(k|천|만)?/i))) { let v = Number(x[1].replace(/,/g, "")); if (/k|천/i.test(x[2] || "")) v *= 1000; if (x[2] === "만") v *= 10000; F("usPrice", v, "문장", x[0]); }
  else if ((x = t.match(/약가\s*(연\s*)?([\d,]+)\s*(만)?\s*(달러|usd)/i))) { let v = Number(x[2].replace(/,/g, "")); if (x[3]) v *= 10000; F("usPrice", v, "문장", x[0]); }
  if ((x = t.match(/1\s*년\s*내내|만성\s*투여|평생\s*투여|매일\s*복용/))) F("dur", 1, "추론", x[0], "1년 내내 투여");
  else if ((x = t.match(/(\d{1,2})\s*개월\s*(간\s*)?(투여|치료|사용|복용)/))) { const v = Math.min(1, Number(x[1]) / 12); F("dur", NL_DUR.reduce((a, b) => (Math.abs(b - v) < Math.abs(a - v) ? b : a)), "문장", x[0], "가장 가까운 선택지로 맞춤"); }
  if ((x = t.match(/(20[2-6]\d)\s*년?\s*(~|-|에서)\s*(20[2-6]\d)\s*년?\s*(만료|까지)?/)) && /특허/.test(t)) F("patentExpiry", Math.round((+x[1] + +x[3]) / 2), "추론", x[0], "범위의 중간값");
  else if ((x = t.match(/특허[^0-9]{0,12}(20[2-6]\d)|(20[2-6]\d)\s*년?\s*(특허\s*)?만료/))) F("patentExpiry", +(x[1] || x[2]), "문장", x[0]);
  if ((x = t.match(/희귀\s*의약품|(?<![a-z])odd(?![a-z])|orphan/i))) F("orphan", /아니|없|미지정/.test(t.slice(x.index, x.index + x[0].length + 8)) ? "아니오" : "예", "문장", x[0]);
  // 재무와 출처
  if ((x = t.match(/(할인율|wacc)\s*([\d.]+)\s*%/i))) F("discOv", Number(x[2]) / 100, "문장", x[0]);
  if (NL_HASPOS) { if ((x = t.match(/bio\s*2021|bio\s*기준/i))) F("posSrc", "BIO 2021", "문장", x[0]); else if ((x = t.match(/paul/i))) F("posSrc", "Paul 2010", "문장", x[0]); else if ((x = t.match(/takebe/i))) F("posSrc", "Takebe 2018", "문장", x[0]); }
  if ((x = t.match(/(기술료|배분|원개발|대학|공동\s*개발)[^0-9]{0,12}(\d{1,2}(?:\.\d+)?)\s*%/))) F("academic", Number(x[2]) / 100, "문장", x[0]);
  else if (/원개발자?\s*(배분)?\s*(없|無)|배분\s*없/.test(t)) F("academic", 0, "문장", "배분 없음");
  if (WZ_LO) {
    if ((x = t.match(/빅\s*파마|글로벌\s*제약|top\s*20/i))) F("loLe", "글로벌 빅파마(Top20)", "문장", x[0]);
    else if ((x = t.match(/중국\s*(제약|바이오|회사|기업)/))) F("loLe", "중국 제약 및 바이오", "문장", x[0]);
    if ((x = t.match(/(중국|한국|국내|일본|아시아)\s*(판권|권리|지역)|지역\s*한정/))) F("loScope", "지역 한정", "문장", x[0]);
    else if ((x = t.match(/글로벌\s*(판권|권리)|전\s*세계/))) F("loScope", "글로벌(일부 지역 제외 포함)", "문장", x[0]);
  }
  if (/진단\s*(키트|기기|검사|제품)|키트|의료\s*기기|디바이스|(?<![가-힣])기기/.test(t) || (!inds.length && !out.ask.some((a) => a.key === "indication") && /진단/.test(t))) { out.scope = "out"; out.scopeReason = "진단 또는 의료기기는 이 도구의 계산 대상이 아닙니다."; }
  if ((x = t.match(/병용|단독|경구|정맥|피하/))) out.unused.push(x[0] + " (엔진에 대응 입력 없음)");
  return out;
}

// ---------- 허용값 검사: Claude든 규칙이든 같은 검사를 통과한 값만 W에 들어간다
function nlBuild(text, raw, method) {
  const W = wzBlank(); W.addInd = [];
  const src = {}, unused = [], asks = [];
  const rej = (k, v, why) => unused.push(`${NL_LABEL[k] || k}: ${typeof v === "object" ? JSON.stringify(v) : v} (${why})`);
  const f = (raw && raw.fields && typeof raw.fields === "object") ? raw.fields : {};
  const order = ["name", "indication", "ta", "modality", "stage", "progress", "biomarker", "bioSel", "line", "entryOrder", "nComp", "diff", "classShare", "usPrice", "dur", "patentExpiry", "orphan", "posSrc", "discOv", "academic", "comparator"].concat(NL_LO_KEYS);
  for (const k of order) {
    const e = f[k]; if (!e || typeof e !== "object" || !("value" in e)) continue;
    let v = e.value; const al = nlAllowed(W, k), nr = NL_NUM[k];
    if (k === "name" || k === "comparator") { if (typeof v !== "string" || !v.trim()) continue; v = v.trim().slice(0, 80); }
    else if (al) { if (k === "dur") { v = Number(v); if (!isFinite(v) || v <= 0) { rej(k, e.value, "숫자가 아님"); continue; } v = NL_DUR.reduce((a, b) => (Math.abs(b - v) < Math.abs(a - v) ? b : a)); } else if (!al.includes(v)) { rej(k, v, "허용 목록에 없는 값"); continue; } }
    else if (nr) { v = Number(v); if (!isFinite(v) || v < nr[0] || v > nr[1]) { rej(k, e.value, "허용 범위 밖"); continue; } if (nr[2]) v = Math.round(v); }
    else continue;
    if (k === "loTarget" && W.stage && E.PHASES.indexOf(v) < E.PHASES.indexOf(W.stage)) { rej(k, v, "현재 개발 단계보다 앞 단계"); continue; }
    nlSet(W, k, v);
    src[k] = { kind: e.how === "추론" ? "추론" : "문장", quote: String(e.quote || "").slice(0, 120), note: String(e.note || "").slice(0, 160) };
  }
  // 적응증을 넣으며 바뀐 연동 값(치료영역 권장값, 신경퇴행의 차수 '해당 없음')
  if (W.indication) {
    if (!src.ta) src.ta = { kind: "추론", note: "적응증의 권장 치료영역" };
    const ep = D.epi.find((r) => r[0] === W.indication);
    if (ep && ep[1] === "신경퇴행" && !src.line) src.line = { kind: "추론", note: "신경퇴행 질환은 치료 차수 구분 없음" };
  }
  if (W.biomarker !== "없음" && !src.bioSel) { W.bioSel = "예"; src.bioSel = { kind: "추론", note: "바이오마커로 환자를 고르므로 환자선별 '예'" }; }
  // 추가 적응증
  for (const a of (Array.isArray(raw && raw.addInd) ? raw.addInd : []).slice(0, 3)) {
    if (!a || !nlIndList().includes(a.indication) || a.indication === W.indication || W.addInd.some((b) => b.indication === a.indication)) { if (a && a.indication) rej("indication", a.indication, "추가 적응증: 목록에 없거나 중복"); continue; }
    const e2 = D.epi.find((x) => x[0] === a.indication);
    const line = D.lists["치료 차수"].includes(a.line) ? a.line : (e2 && e2[1] === "신경퇴행" ? "해당 없음" : W.line === "해당 없음" ? "2차" : W.line);
    W.addInd.push({ indication: a.indication, line, biomarker: biomAllowed(a.indication).includes(a.biomarker) ? a.biomarker : "없음", stage: E.PHASES.includes(a.stage) ? a.stage : null, lag: Math.max(0, Math.min(15, Number(a.lag) || 0)), quote: String(a.quote || "").slice(0, 80) });
  }
  if (Array.isArray(raw && raw.addInd) && raw.addInd.length > 3) unused.push("추가 적응증 4번째 이후(최대 4개 적응증)");
  // 되묻기: 후보가 허용값인 것만
  for (const q of (Array.isArray(raw && raw.ask) ? raw.ask : [])) {
    if (!q || !NL_LABEL[q.key] || has(nlGet(W, q.key)) && src[q.key]) continue;
    const al = nlAllowed(W, q.key); const opts = (q.options || []).filter((o) => !al || al.includes(o)).slice(0, 4);
    if (opts.length >= 2 && !asks.some((a) => a.key === q.key)) asks.push({ key: q.key, options: opts, why: String(q.why || "").slice(0, 160) });
  }
  for (const u of (Array.isArray(raw && raw.unused) ? raw.unused : [])) if (typeof u === "string" && u.trim()) unused.push(u.trim().slice(0, 160));
  const out = raw && raw.scope === "out" ? String(raw.scopeReason || "신약 후보의 적응증별 가치를 계산하는 도구입니다.") : "";
  const unknown = raw && typeof raw.unknownDisease === "string" && raw.unknownDisease.trim() ? raw.unknownDisease.trim().slice(0, 60) : "";
  if (WZ_LO && !src.loTarget) W.lo.targetStage = null; // 기술이전 목표 단계는 문장에 없으면 되묻는다(기본값 쓰지 않음)
  return { text, method, W, src, unused, asks, out, unknown, acad: src.academic ? "있음" : null };
}

// ---------- 필수 항목(단계형 입력의 필수 규칙과 같은 기준)
function nlNeeds(P) {
  const W = P.W, n = [];
  if (!W.indication) n.push("indication");
  if (!W.stage) n.push("stage");
  if (!has(W.reg.US.dur)) n.push("dur");
  if (!has(W.patentExpiry)) n.push("patentExpiry");
  if (W.indication && wzPrev(W) && !has(W.classShare)) n.push("classShare");
  if (W.indication && wzNeedPrice(W) && !has(W.reg.US.price)) n.push("usPrice");
  if (WZ_LO && !W.lo.targetStage) n.push("loTarget");
  if (WZ_LO && P.acad == null) n.push("academic");
  if (W.stage && wzPrevNonOnc(W) && !has(W.reg.US.setting)) n.push("__setting");
  return n;
}

// ---------- 화면
function openNl() {
  openPopup("문장으로 입력", `<div class="nl">
    <p class="wz-help" style="margin:0 0 8px">자산을 한두 문장으로 적으면 입력값으로 바꾼 뒤, 확인을 거쳐 계산합니다. 적응증과 개발 단계는 꼭 넣어 주세요.</p>
    <textarea id="nlText" class="wz-text" rows="4" maxlength="${NL_MAX}" aria-label="자산 설명 문장" placeholder="예: HER2-low 유방암 2차 치료제 ADC, 임상 1상 30% 진행, 물질특허 2041년 만료, 6개월 투여"></textarea>
    <p class="note" id="nlPriv" style="margin:6px 0 0"></p>
    <div class="wz-start"><button class="btn primary" type="button" id="nlGo">해석하기</button><button class="btn" type="button" id="nlWiz">질문에 답하며 입력</button></div>
    <p class="note" id="nlMsg" role="status" style="margin-top:10px"></p></div>`,
  (b) => {
    const ta = b.querySelector("#nlText"); if (NL && NL.text) ta.value = NL.text;
    nlSample().then((sm) => { const p = b.querySelector("#nlPriv"); if (p) p.textContent = sm ? "문장은 지금 보고 계신 분의 Claude 계정으로 보내 해석합니다. 미공개 정보는 필요한 만큼만 적어 주세요." : "이 화면에서는 Claude를 부를 수 없어 규칙 기반으로 해석합니다. 적응증, 단계, 모달리티, 차수, 특허, 투여 기간 등 핵심 항목만 읽습니다."; });
    b.querySelector("#nlWiz").onclick = () => openWizard("fresh");
    b.querySelector("#nlGo").onclick = async () => {
      const text = ta.value.trim(), msg = b.querySelector("#nlMsg"), go = b.querySelector("#nlGo");
      if (text.length < 4) { msg.textContent = "적응증과 개발 단계가 들어간 문장을 적어 주세요."; return; }
      go.disabled = true; msg.textContent = "해석하는 중입니다.";
      let raw = null, method = "규칙 기반";
      try { raw = await nlClaude(text); if (raw) method = "Claude"; }
      catch (e) { if (e.message === "rate") { msg.textContent = "Claude 사용량 한도에 걸렸습니다. 잠시 뒤 다시 누르거나, 규칙 기반 해석으로 진행합니다."; } }
      if (!raw) raw = nlRule(text);
      go.disabled = false;
      NL = nlBuild(text, raw, method);
      nlConfirm();
    };
    ta.focus();
  }, "pop-wiz");
}
const NL_BADGE = { 문장: "info", 추론: "ov", 기본값: "", "사용자 수정": "acc" };
function nlConfirm() {
  if (!NL) return;
  openPopup("해석 결과 확인", `<div class="wz"><div class="wz-body" id="nlBody"></div><div class="wz-foot"><div class="wz-live" id="nlLive"></div><div class="wz-nav"><span class="wz-why" id="nlWhy"></span><button class="btn" type="button" id="nlBack">다시 입력</button><button class="btn" type="button" id="nlToWiz">단계형 입력으로 이어서</button><button class="btn primary" type="button" id="nlOk">이대로 계산</button></div></div></div>`,
    (b) => { const nb = b.querySelector("#nlBody"); nb.addEventListener("click", (e) => { if (e.target.closest(".wz-opt")) setTimeout(nlRender, 0); }); nb.addEventListener("change", () => setTimeout(nlRender, 0)); b.querySelector("#nlBack").onclick = openNl; b.querySelector("#nlToWiz").onclick = nlToWizard; b.querySelector("#nlOk").onclick = nlFinish; nlRender(); }, "pop-wiz");
}
function nlRowCtrl(k) {
  const P = NL, W = P.W, cur = nlGet(W, k), al = nlAllowed(W, k);
  const pick = (v) => { nlSet(W, k, v); P.src[k] = { kind: "사용자 수정", note: "확인 화면에서 선택" }; if (k === "academic") P.acad = v > 0 ? "있음" : "없음"; if (k === "indication") { P.asks = P.asks.filter((a) => a.key !== "indication"); } };
  const ask = P.asks.find((a) => a.key === k);
  if (ask && !P.src[k]) return wzChips(ask.options.map((v) => ({ v })), null, pick, "wrap");
  if (k === "dur") return wzChips(NL_DUR.map((v) => ({ v, label: { 1: "1년 내내", 0.75: "9개월", 0.5: "6개월", 0.25: "3개월" }[v] })), cur, pick);
  if (k === "academic") {
    const g = document.createElement("div");
    g.append(wzChips([{ v: "없음", sub: "0%" }, { v: "있음", sub: "비율 입력" }], P.acad, (v) => { P.acad = v; P.src.academic = { kind: "사용자 수정", note: "확인 화면에서 선택" }; if (v === "없음") nlSet(W, "academic", 0); }));
    if (P.acad === "있음") { const nn = wzNum(cur || null, { pct: true, unit: "%", min: 0, max: 0.6, aria: "원개발자 등 배분 비율" }, (v) => { nlSet(W, "academic", v || 0); P.src.academic = { kind: "사용자 수정", note: "확인 화면에서 입력" }; }); nn.style.marginTop = "6px"; g.append(nn); }
    return g;
  }
  if (al && al.length <= 6) return wzChips(al.map((v) => ({ v })), cur, pick, "wrap");
  if (al) return wzSelect(al, cur, (v) => pick(v || null), "고르세요");
  const nr = NL_NUM[k] || [];
  if (k === "name" || k === "comparator") return wzText(cur, k === "name" ? "예: ABC-101" : "예: 엔허투 미국 정가", NL_LABEL[k], (v) => { W[k] = v; P.src[k] = { kind: "사용자 수정" }; });
  const pct = ["progress", "classShare", "discOv"].includes(k);
  return wzNum(cur, { pct, int: k === "usPrice", unit: pct ? "%" : k === "usPrice" ? "USD/년" : k === "patentExpiry" ? "년" : "", min: nr[0], max: nr[1], aria: NL_LABEL[k] }, (v) => pick(v == null ? null : nr[2] ? Math.round(v) : v));
}
function nlRender() {
  const body = $("#nlBody"); if (!body || !NL) return;
  const P = NL, W = P.W; body.innerHTML = "";
  const q0 = document.createElement("div"); q0.className = "wz-q";
  q0.innerHTML = `<h3>입력한 문장</h3><p class="wz-help" style="white-space:pre-wrap">${esc(P.text)}</p><p class="wz-def">해석 방식: ${esc(P.method)}${P.method === "규칙 기반" ? " (Claude를 쓸 수 없는 환경)" : ""}. 배지: 문장 = 문장에 적힌 값, 추론 = 문장에서 이끌어낸 값, 기본값 = 문장에 없어 앱 기본값 사용, 사용자 수정 = 이 화면에서 고친 값.</p>`;
  body.append(q0);
  if (P.out) { const o = document.createElement("div"); o.className = "wz-q warn"; o.innerHTML = `<h3>계산 대상이 아닙니다</h3><p class="wz-def">${esc(P.out)} 이 도구는 신약 후보의 적응증별 가치(rNPV)를 계산합니다.</p>`; body.append(o); nlNav([]); return; }
  if (P.unknown && !W.indication) { const o = document.createElement("div"); o.className = "wz-q warn"; o.innerHTML = `<h3>목록에 없는 질환: ${esc(P.unknown)}</h3><p class="wz-def">환자 수를 문장에서 추정하지 않습니다. '단계형 입력으로 이어서'를 누르면 목록에 없는 질환 입력 화면이 열립니다.</p>`; body.append(o); }
  const need = nlNeeds(P);
  const keys = ["name", "indication", "ta", "modality", "stage", "progress", "biomarker", "bioSel", "line", "entryOrder", "nComp", "diff", "classShare", "usPrice", "dur", "patentExpiry", "orphan"].concat(NL_HASPOS ? ["posSrc"] : [], ["discOv", "academic"], NL_LO_KEYS);
  const shown = keys.filter((k) => need.includes(k) || P.src[k] || P.asks.some((a) => a.key === k) || ["indication", "ta", "modality", "stage", "biomarker", "line", "dur", "patentExpiry"].includes(k) || (k === "loTarget" && WZ_LO));
  const asksFirst = shown.filter((k) => need.includes(k) || (P.asks.some((a) => a.key === k) && !P.src[k]));
  if (asksFirst.length) { const h = document.createElement("h3"); h.textContent = "확인이 필요한 항목"; h.className = "nl-h"; body.append(h); }
  const rowEl = (k) => {
    const s = P.src[k], kind = s ? s.kind : has(nlGet(W, k)) ? "기본값" : "", ask = P.asks.find((a) => a.key === k && !P.src[k]);
    const q = document.createElement("div"); q.className = "wz-q nl-row" + (need.includes(k) || ask ? " need" : "");
    q.innerHTML = `<h3>${esc(NL_LABEL[k])} ${kind ? `<span class="badge ${NL_BADGE[kind] || ""}">${esc(kind)}</span>` : need.includes(k) ? '<span class="badge bad">필수</span>' : ""}</h3>`;
    q.append(nlRowCtrl(k));
    const why = ask ? ask.why : s ? [s.quote ? "“" + s.quote + "”" : "", s.note].filter(Boolean).join(". ") : kind === "기본값" ? "문장에 없어 단계형 입력 기본값" : need.includes(k) ? nlNeedWhy(k) : "";
    if (why) { const p = document.createElement("p"); p.className = "wz-def"; p.textContent = why; q.append(p); }
    return q;
  };
  for (const k of asksFirst) body.append(rowEl(k));
  if (need.includes("__setting")) { const o = document.createElement("div"); o.className = "wz-q need"; o.innerHTML = `<h3>유병 환자 중 치료 대상 비율</h3><p class="wz-def">신경퇴행 유병 기준 질환은 적격성 비율이 필요합니다. '단계형 입력으로 이어서'에서 넣어 주세요.</p>`; body.append(o); }
  const h2 = document.createElement("h3"); h2.textContent = "해석한 입력값"; h2.className = "nl-h"; body.append(h2);
  for (const k of shown.filter((k) => !asksFirst.includes(k))) body.append(rowEl(k));
  if (W.addInd.length) {
    const q = document.createElement("div"); q.className = "wz-q";
    q.innerHTML = `<h3>추가 적응증 <span class="badge info">문장</span></h3>` + W.addInd.map((a, i) => `<p class="wz-def">${i + 1}. ${esc(a.indication)}, ${esc(a.line)}${a.biomarker !== "없음" ? ", " + esc(a.biomarker) : ""}, ${esc(a.stage || "주 적응증과 같은 단계")}${a.lag ? ", " + a.lag + "년 뒤 시작" : ""}${a.quote ? " (“" + esc(a.quote) + "”)" : ""} <button type="button" class="btn small" data-del="${i}">빼기</button></p>`).join("");
    q.querySelectorAll("[data-del]").forEach((x) => x.onclick = () => { W.addInd.splice(+x.dataset.del, 1); nlRender(); });
    body.append(q);
  }
  if (P.unused.length) { const q = document.createElement("div"); q.className = "wz-q"; q.innerHTML = `<h3>반영하지 않은 내용</h3>` + P.unused.map((u) => `<p class="wz-def">${esc(u)}</p>`).join("") + `<p class="wz-def">약가 세부, 비용, 매출원가 등은 문장에서 바로 반영하지 않습니다. 필요하면 단계형 입력이나 입력 화면에서 넣어 주세요.</p>`; body.append(q); }
  nlNav(need);
}
function nlNeedWhy(k) {
  return { indication: "세부 질환을 골라 주세요.", stage: "현재 개발 단계를 골라 주세요.", dur: "임상 결과의 치료 기간 중앙값을 근거로 고르세요.", patentExpiry: "물질특허 만료연도를 넣어 주세요.",
    classShare: "유병 환자 기준 질환은 계열 점유율을 넣어야 매출이 과대 계산되지 않습니다.", usPrice: "비항암 질환은 미국 연간 약가를 넣어야 매출이 계산됩니다.", loTarget: "기술이전이 일어날 개발 단계를 골라 주세요.", academic: "원개발자, 공동개발사 배분이 있는지 골라 주세요." }[k] || "";
}
function nlNav(need) {
  const P = NL, ok = !P.out && !need.length && !P.asks.some((a) => !P.src[a.key] && !has(nlGet(P.W, a.key)));
  const why = $("#nlWhy"), btn = $("#nlOk"), live = $("#nlLive"); if (!btn) return;
  btn.disabled = !ok;
  why.textContent = P.out ? "" : need.length ? "필수 항목을 채워 주세요: " + need.filter((k) => k !== "__setting").map((k) => NL_LABEL[k]).concat(need.includes("__setting") ? ["치료 대상 비율"] : []).join(", ") : ok ? "" : "확인이 필요한 항목을 골라 주세요.";
  if (live) { const r = ok ? nlCalc(P.W) : null; live.innerHTML = r ? `<span>rNPV${r.multi ? " 합산" : ""} <b>$${fmt.usd(r.multi ? r.multi.total : r.rnpv)}mm</b></span><span>피크매출 <b>$${fmt.usd(r.peakTotal)}mm</b></span>` : ""; }
}
function nlCalc(W) { try { const X = clone(W); if (WZ_LO && !X.lo.targetStage) return null; return wzCalc(X); } catch (e) { return null; } }
function nlStamp(P) {
  const src = {};
  const all = Object.keys(NL_LABEL).filter((k) => !k.startsWith("lo") || WZ_LO);
  for (const k of all) {
    const v = nlGet(P.W, k); if (!has(v) && !P.src[k]) continue;
    const s = P.src[k] || { kind: "기본값", note: "문장에 없어 단계형 입력 기본값" };
    src[k] = { kind: s.kind, quote: s.quote || "", note: s.note || "", val: v };
  }
  return { text: P.text, method: P.method, at: new Date().toISOString(), unused: P.unused.slice(), addInd: P.W.addInd.map((a) => a.indication + (a.quote ? " (“" + a.quote + "”)" : "")), src };
}
function nlFinish() {
  const P = NL; if (!P || nlNeeds(P).length) return;
  const W = clone(P.W); for (const a of W.addInd) delete a.quote;
  W.nl = nlStamp(P); W.nl.confirmedAt = new Date().toISOString();
  S = mergeDefaults(W); customSync(S); syncForm(); runNow(); persistDraft();
  try { localStorage.setItem(WZ_SEEN, "1"); } catch (e) {}
  closePopup(); toast("문장 해석 값으로 계산했습니다. 결과는 요약 탭에 있습니다.");
}
function nlToWizard() {
  const P = NL; if (!P) return;
  const W = clone(P.W); for (const a of W.addInd) delete a.quote;
  W.nl = nlStamp(P);
  if (P.src.posSrc && NL_HASPOS && !WZ_LO) S.posSrc = W.posSrc; // wzApply가 S.posSrc를 유지하므로 미리 맞춤
  WZ = { step: 0, W, fresh: true, poolAsked: true, acadAns: P.acad };
  if (!W.indication && P.unknown) { WZ.grp = WZ_GRP_CUST; W.custom = { name: P.unknown, ta: null, basis: null, pool: { US: null, EU: null, KR: null }, seg: null, elig: null, treat: null, src: "" }; }
  else { const e0 = W.indication && D.epi.find((r) => r[0] === W.indication); WZ.grp = e0 ? e0[1] : null; }
  const mg = WZ_MODG.find((g) => g[1].includes(W.modality)); WZ.modG = mg ? mg[0] : null;
  // 비어 있는 첫 화면부터
  let st = 0; for (; st < WZ_STEPS.length - 1; st++) if (wzBlock(st, W)) break;
  WZ.step = st === WZ_STEPS.length - 1 ? 0 : st; // 빈 항목이 없으면 처음부터 다듬기
  try { localStorage.setItem(WZ_SEEN, "1"); } catch (e) {}
  openPopup("순서대로 입력", `<div class="wz"><div class="wz-top" id="wzTop"></div><div class="wz-body" id="wzBody"></div><div class="wz-foot"><div class="wz-live" id="wzLive"></div><div class="wz-nav"><span class="wz-why" id="wzWhy"></span><button class="btn" type="button" id="wzPrev">이전</button><button class="btn primary" type="button" id="wzNext">다음</button></div></div></div>`,
    (b) => { b.querySelector("#wzPrev").onclick = () => wzGo(WZ.step - 1); b.querySelector("#wzNext").onclick = () => (WZ.step === WZ_STEPS.length - 1 ? wzFinish() : wzGo(WZ.step + 1)); wzRender(); }, "pop-wiz");
}
// 엑셀: 확인 뒤 앱에서 바꾼 값을 '현재 값'으로 함께 기록(rnpv_xlsx가 S.nl.rows를 읽음)
function nlRows(X) {
  const n = X && X.nl; if (!n || !n.src) return null;
  return Object.keys(n.src).map((k) => {
    const s = n.src[k], now = nlGet(X, k), changed = JSON.stringify(now ?? null) !== JSON.stringify(s.val ?? null);
    return { k, ik: NL_IK[k] || null, label: NL_LABEL[k] || k, val: nlFmt(k, s.val), now: nlFmt(k, now), kind: changed ? "확인 후 변경" : s.kind, note: [s.quote ? "“" + s.quote + "”" : "", s.note].filter(Boolean).join(" ") };
  });
}
// 기술이전 앱은 체결 시점으로 옮긴 자산(X)으로 엑셀을 만든다: 입력 경로는 사용자가 확인한 S 기준으로 적고, X에서 값이 바뀐 항목은 따로 표시
if (window.RNPV_XLSX && !RNPV_XLSX.__nl) { const b0 = RNPV_XLSX.build; RNPV_XLSX.build = function (X, DD, RR, meta) {
  const base = WZ_LO && typeof S !== "undefined" && S && S.nl ? S : X;
  if (X && base && base.nl) { const rows = nlRows(base); if (rows && base !== X) for (const r of rows) if (JSON.stringify(nlGet(X, r.k) ?? null) !== JSON.stringify(nlGet(base, r.k) ?? null)) { r.kind += ", 체결 시점 기준 변환"; r.note = [r.note, "엑셀에는 기술이전 체결 시점 기준 값 " + nlFmt(r.k, nlGet(X, r.k)) + " 반영"].filter(Boolean).join(". "); }
    X = Object.assign({}, X, { nl: Object.assign({}, base.nl, { rows }) }); }
  return b0.call(this, X, DD, RR, meta); }; RNPV_XLSX.__nl = true; }
