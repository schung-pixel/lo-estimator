// ---------------------------------------------------------------- 단계형 입력 (질문에 순서대로 답하기)
const WZ_LO = typeof window.LO_XLSX !== "undefined"; // 기술이전 추정 앱이면 기술이전 조건 화면을 더함
const WZ_STEPS = ["대상 질환", "약의 종류", "개발 단계", "치료 대상", "경쟁", "가격과 투여", "독점과 허가", "재무 가정"].concat(WZ_LO ? ["기술이전 조건", "결과"] : ["결과"]);
const WZ_SEEN = WZ_LO ? "lo_wiz_seen" : "rnpv_wiz_seen";
const WZ_MOD = { "미적용": "모르거나 분류가 애매하면 이것을 고르세요. PoS 보정 없음", "저분자(Small molecule)": "화학 합성으로 만든 작은 분자 약. 먹는 약이 많음", "펩타이드": "아미노산 수십 개 이하의 짧은 사슬", "단백질": "효소, 호르몬 등 재조합 단백질(항체 제외)", "단일클론항체(mAb)": "특정 표적에 붙는 항체 의약품", "ADC": "항체에 독성 약물을 붙인 항체약물접합체", "백신": "예방 또는 치료 백신", "siRNA/RNAi": "유전자 발현을 끄는 짧은 RNA", "안티센스": "RNA에 결합하는 단일가닥 핵산", "유전자치료": "유전자를 전달해 치료(AAV 등)", "CAR-T": "환자 T세포를 개조한 세포치료" };
const WZ_STAGE = { "전임상": "사람 대상 시험 전(동물, 세포 실험)", "임상 1상": "소수 환자 또는 건강인 대상 안전성 시험", "임상 2상": "환자 대상 효과와 용량 확인", "임상 3상": "대규모 확증 시험", "허가심사(NDA/BLA)": "시험을 마치고 허가 신청 후 심사 중" };
const WZ_LINE = { "해당 없음": "치료 차수 구분이 없는 질환(예: 신경퇴행)", "1차": "진단 후 처음 받는 치료", "2차": "1차 치료 후 진행되거나 듣지 않을 때", "3차 이상": "2차 이후 치료" };
// 질환군(상위) → 세부 질환(하위). 목록에 없는 질환은 사용자가 넣은 값으로 역학 행을 만들어 내장 데이터에 덧붙임(엔진 수정 없음)
const WZ_CG = "직접 입력", WZ_CP = "직접 입력: ", WZ_GRP_CUST = "목록에 없는 질환";
const WZ_GROUPS = ["고형암", "혈액암", "신경퇴행"];
const WZ_IO = "항암-면역항암(IO)";
const WZ_MODG = [["잘 모름", ["미적용"]], ["저분자 화합물", ["저분자(Small molecule)"]], ["단백질과 항체", ["펩타이드", "단백질", "단일클론항체(mAb)", "ADC"]], ["핵산", ["siRNA/RNAi", "안티센스"]], ["세포와 유전자", ["유전자치료", "CAR-T"]], ["백신", ["백신"]]];
const WZ_TAG = [["항암", ["항암-고형암", "항암-혈액암", "항암-면역항암(IO)", "항암-전체"]], ["비항암 주요 영역", ["신경질환", "정신질환", "대사질환", "내분비", "심혈관", "자가면역", "알레르기", "호흡기", "소화기(비IBD)", "감염질환", "안과", "혈액질환", "비뇨기"]], ["특수 범주", ["희귀질환(비항암)", "만성 고유병률 질환", "기타"]]];
function isCustomInd(ind) { return String(ind || "").startsWith(WZ_CP); }
function customRow(c) {
  const p = c.pool || {}, v = [p.US ?? null, p.EU ?? null, p.KR ?? null], z = [null, null, null], prev = c.basis === "유병";
  const e = has(c.elig) ? c.elig : 1, t = has(c.treat) ? c.treat : 1;
  const seg = String(c.ta).startsWith("항암") ? "항암" : (c.seg || "일반");
  return [WZ_CP + c.name, WZ_CG, prev ? "유병" : "발생", ...(prev ? z : v), ...(prev ? v : z), "사용자 입력 대상 비율", e, e, e, seg, null, null, t, t, t, c.ta,
    "사용자 직접 입력(목록에 없는 질환)" + (c.src ? ". 근거: " + c.src : ". 근거 미기재"), null, null, null, null, ""];
}
// S.custom을 D.epi와 적응증 목록에 반영(같은 배열을 제자리 수정). 저장 시나리오를 불러올 때와 위저드 계산 때 호출
function customSync(X) {
  for (let i = D.epi.length - 1; i >= 0; i--) if (D.epi[i][1] === WZ_CG) D.epi.splice(i, 1);
  const li = D.lists["적응증"]; for (let i = li.length - 1; i >= 0; i--) if (isCustomInd(li[i])) li.splice(i, 1);
  const c = X && X.custom; if (!c || !c.name || !c.ta) return;
  const row = customRow(c); D.epi.push(row); li.push(row[0]);
  if (isCustomInd(X.indication)) X.indication = row[0];
}
// 엔진 계산 직전에 그 시나리오의 직접 입력 질환 행을 보장(행 추가만, 삭제는 시나리오를 불러올 때 customSync가 함)
(function () { const R0 = window.RNPV; if (!R0 || R0.__cust) return; const c0 = R0.compute; R0.compute = function (X, D2, o) { if (X && X.custom && X.custom.name && X.custom.ta) customSync(X); return c0.call(this, X, D2, o); }; R0.__cust = true; })();
function fillIndOptions() {
  const sel = document.getElementById("s_indication"); if (!sel || !S) return;
  const li = D.lists["적응증"]; if (sel.options.length === li.length && [...sel.options].every((o, i) => o.value === li[i])) return;
  sel.innerHTML = ""; for (const n of li) { const op = document.createElement("option"); op.value = n; op.textContent = n; sel.append(op); }
  sel.value = S.indication; if (typeof ddSync === "function") ddSync(sel);
}
function wzCustomOk(c) { return !!(c && c.name && c.ta && (c.basis === "발생" || c.basis === "유병") && c.pool && c.pool.US > 0 && (String(c.ta).startsWith("항암") || c.seg)); }
let WZ = null; // { step, W, fresh, grp, modG }

function wzBlank() {
  const W = E.defaults(D);
  Object.assign(W, { name: "", indication: null, ta: D.lists["치료영역"][0], modality: "미적용", bioSel: "아니오", biomarker: "없음", stage: null, progress: 0,
    line: "1차", entryOrder: 2, nComp: 3, diff: "동등", classShare: null, patentExpiry: null, orphan: "아니오", comparator: "", regRisk: "", p3: null, custom: null, addInd: [] });
  for (const g of E.REGIONS) W.reg[g].dur = null;
  if (WZ_LO) W.lo = clone(LO_DEF);
  return W;
}
function wzReady(W) { return !!(W.indication && W.stage); }
function wzCalc(W) {
  if (!wzReady(W)) return null;
  const X = clone(W); if (!has(X.patentExpiry)) X.patentExpiry = E.defaults(D).patentExpiry; if (!X.poolBasis) X.poolBasis = "자동(적응증 기본)";
  try { const r = E.compute(X, D); if (WZ_LO) { try { const w = withLit(X), o = loOpts(X); r.lo = LO.run(w.S, D, LO_DEALS.deals, o); } catch (e) { r.lo = null; r.loErr = e.message; } } return r; } catch (e) { return null; }
}
function wzPrev(W) { const ep = W.indication && D.epi.find((r) => r[0] === W.indication); return !!(ep && ep[2] === "유병"); }
function wzBasis(W) { const ep = W.indication && D.epi.find((r) => r[0] === W.indication); if (!ep) return null; return (W.poolBasis || "").startsWith("자동") ? (ep[2] === "유병" ? "5년 유병/유병" : "연간 발생") : W.poolBasis; }
function wzPrevNonOnc(W) { const ep = W.indication && D.epi.find((r) => r[0] === W.indication); return !!(ep && wzBasis(W) === "5년 유병/유병" && ep[1] === "신경퇴행"); }
function wzText(cur, ph, aria, pick, area) { const el = document.createElement(area ? "textarea" : "input"); if (!area) el.type = "text"; el.className = "wz-text"; el.placeholder = ph; el.value = cur || ""; el.setAttribute("aria-label", aria); if (area) el.rows = 3; el.addEventListener("input", () => pick(el.value)); return el; }
const WZ_P3 = 0.093145 * 1.3; // ASPE 종양 3상 환자당 비용 $93,145 × 물가 보정 1.3, $mm
function wzNeedPrice(W) { const ep = W.indication && D.epi.find((r) => r[0] === W.indication); if (!ep) return false; const seg = W.priceSeg.startsWith("자동") ? ep[13] : W.priceSeg; return seg !== "항암"; }
function wzBlock(step, W) {
  if (step === 0 && WZ && WZ.grp === WZ_GRP_CUST && !wzCustomOk(W.custom)) return "아직 비어 있는 항목: " + [["질환 이름", W.custom && W.custom.name], ["PoS 범주", W.custom && W.custom.ta], ["환자 수 기준", W.custom && W.custom.basis], ["미국 환자 수", W.custom && W.custom.pool && W.custom.pool.US > 0], ["약가 수준", !W.custom || !W.custom.ta || String(W.custom.ta).startsWith("항암") || W.custom.seg]].filter((x) => !x[1]).map((x) => x[0]).join(", ");
  if (step === 0 && !W.indication) return "질환군과 세부 질환을 골라 주세요.";
  if (step === 2 && !W.stage) return "현재 개발 단계를 골라 주세요.";
  if (step === 2 && W.p3 && !(W.p3.n > 0)) return "3상 계획 환자 수를 넣거나 설계를 '모름'으로 두세요.";
  if (step === 3 && isCustomInd(W.indication) && !has(W.custom.elig)) return "환자 중 이 약을 쓸 수 있는 비율을 넣어 주세요.";
  if (step === 3 && isCustomInd(W.indication) && !has(W.custom.treat)) return "약물 치료를 받는 환자 비율을 골라 주세요.";
  if (step === 3 && WZ && WZ.fresh && !WZ.poolAsked && !isCustomInd(W.indication)) return "환자 수 기준(연간 신규 또는 유병)을 골라 주세요.";
  if (step === 3 && wzPrevNonOnc(W) && !has(W.reg.US.setting)) return "유병 환자 중 치료 대상이 되는 비율(적격성)을 넣어 주세요.";
  if (step === 3 && (W.addInd || []).some((a) => !a.indication)) return "추가 적응증의 질환을 고르거나 그 줄을 지워 주세요.";
  if (step === 4 && wzPrev(W) && !has(W.classShare)) return "유병 환자 기준 질환은 계열 점유율을 넣어야 매출이 과대 계산되지 않습니다.";
  if (step === 5 && wzNeedPrice(W) && !has(W.reg.US.price)) return "비항암 질환은 미국 연간 약가를 넣어야 매출이 계산됩니다.";
  if (step === 5 && !has(W.reg.US.dur)) return "환자 한 명의 연간 투여 기간을 골라 주세요.";
  if (step === 6 && !has(W.patentExpiry)) return "물질특허 만료연도를 넣어 주세요.";
  if (WZ_LO && step === 8 && WZ && WZ.acadAns == null) return "원개발자, 공동개발사 배분이 있는지 골라 주세요.";
  if (WZ_LO && step === 8 && WZ && WZ.acadAns === "있음" && !(W.lo.academic > 0)) return "원개발자 등 배분 비율을 넣어 주세요.";
  return "";
}
function openWizard(mode) {
  if (mode !== "fresh" && mode !== "edit") {
    openPopup("순서대로 입력", `<p style="margin:0 0 14px">질문에 차례로 답하면 ${WZ_LO ? "자산 rNPV와 기술이전 조건이" : "rNPV와 매출추정이"} 계산됩니다. 모르는 항목은 '모르겠음'을 고르면 벤치마크 값을 씁니다.</p>
      <div class="wz-start"><button class="btn primary" type="button" id="wzFresh">새로 시작</button><button class="btn" type="button" id="wzEdit">지금 값으로 시작</button></div>
      <p class="note" style="margin-top:12px">새로 시작하면 지금 화면의 값은 마지막에 덮어씁니다. 저장이 필요하면 먼저 저장하세요.</p>`,
      (b) => { b.querySelector("#wzFresh").onclick = () => openWizard("fresh"); b.querySelector("#wzEdit").onclick = () => openWizard("edit"); }, "pop-sm");
    return;
  }
  WZ = { step: 0, W: mode === "fresh" ? wzBlank() : clone(S), fresh: mode === "fresh" };
  { const e0 = WZ.W.indication && D.epi.find((r) => r[0] === WZ.W.indication); WZ.grp = isCustomInd(WZ.W.indication) ? WZ_GRP_CUST : e0 ? e0[1] : null;
    const mg = WZ_MODG.find((g) => g[1].includes(WZ.W.modality)); WZ.modG = mg ? mg[0] : null; }
  try { localStorage.setItem(WZ_SEEN, "1"); } catch (e) {}
  openPopup("순서대로 입력", `<div class="wz"><div class="wz-top" id="wzTop"></div><div class="wz-body" id="wzBody"></div><div class="wz-foot"><div class="wz-live" id="wzLive"></div><div class="wz-nav"><span class="wz-why" id="wzWhy"></span><button class="btn" type="button" id="wzPrev">이전</button><button class="btn primary" type="button" id="wzNext">다음</button></div></div></div>`,
    (b) => { b.querySelector("#wzPrev").onclick = () => wzGo(WZ.step - 1); b.querySelector("#wzNext").onclick = () => (WZ.step === WZ_STEPS.length - 1 ? wzFinish() : wzGo(WZ.step + 1)); wzRender(); }, "pop-wiz");
}
function wzApply() {
  if (!WZ || !wzReady(WZ.W)) return false;
  const keepPatent = has(WZ.W.patentExpiry) ? WZ.W.patentExpiry : S.patentExpiry;
  S = mergeDefaults(Object.assign(clone(WZ.W), { patentExpiry: keepPatent }, S.posSrc ? { posSrc: S.posSrc } : {}));
  customSync(S); syncForm(); runNow(); persistDraft();
  return true;
}
function wzGo(i) {
  if (!WZ) return;
  if (i > WZ.step) { for (let s = WZ.step; s < i; s++) { const m = wzBlock(s, WZ.W); if (m) { WZ.step = s; wzRender(); return; } } }
  WZ.step = Math.max(0, Math.min(WZ_STEPS.length - 1, i));
  wzApply(); wzRender();
  const b = $("#wzBody"); if (b) b.scrollTop = 0;
}
function wzFinish() { wzApply(); closePopup(); toast("입력을 마쳤습니다. 결과는 요약 탭에 있습니다."); }
function wzChips(opts, cur, pick, cls) {
  const g = document.createElement("div"); g.className = "wz-chips" + (cls ? " " + cls : ""); g.setAttribute("role", "radiogroup");
  for (const o of opts) {
    const b = document.createElement("button"); b.type = "button"; b.className = "wz-opt"; b.setAttribute("role", "radio");
    const on = o.v === cur; b.setAttribute("aria-checked", on ? "true" : "false");
    b.innerHTML = `<span class="t">${esc(o.label ?? o.v)}</span>${o.sub ? `<span class="s">${esc(o.sub)}</span>` : ""}`;
    b.onclick = () => { pick(o.v); wzRender(); };
    g.append(b);
  }
  return g;
}
function wzSelect(options, cur, pick, placeholder) {
  const wrap = document.createElement("div"); wrap.className = "f wz-sel";
  const sel = document.createElement("select"); sel.id = "wz_s_" + Math.random().toString(36).slice(2, 8);
  if (placeholder) { const op = document.createElement("option"); op.value = ""; op.textContent = placeholder; sel.append(op); }
  for (const o of options) { const op = document.createElement("option"); op.value = String(o); op.textContent = String(o); sel.append(op); }
  sel.value = cur == null ? "" : String(cur);
  sel.addEventListener("change", () => { pick(sel.value); wzRender(); });
  wrap.append(sel); makeDropdown(sel);
  return wrap;
}
function wzNum(cur, opt, pick) {
  const wrap = document.createElement("div"); wrap.className = "wz-num";
  const inp = document.createElement("input"); inp.type = "text"; inp.inputMode = "decimal"; inp.autocomplete = "off";
  inp.placeholder = opt.ph || ""; if (opt.aria) inp.setAttribute("aria-label", opt.aria);
  const show = (v) => (v == null || v === "" ? "" : opt.pct ? trim((v * 100).toFixed(2)) : opt.int ? Math.round(v).toLocaleString("en-US") : String(v));
  inp.value = show(cur);
  inp.addEventListener("change", () => {
    const v = parseNum(inp.value);
    if (v === "") { pick(null); wzRender(); return; }
    if (!isFinite(v)) { inp.setAttribute("aria-invalid", "true"); return; }
    let x = opt.pct ? v / 100 : v;
    if (opt.min != null && x < opt.min) x = opt.min; if (opt.max != null && x > opt.max) x = opt.max;
    pick(x); wzRender();
  });
  wrap.append(inp); if (opt.unit) { const u = document.createElement("span"); u.className = "u"; u.textContent = opt.unit; wrap.append(u); }
  return wrap;
}
function wzQ(body, title, help, ctrl, foot) {
  const q = document.createElement("div"); q.className = "wz-q";
  q.innerHTML = `<h3>${esc(title)}</h3>${help ? `<p class="wz-help">${esc(help)}</p>` : ""}`;
  if (ctrl) q.append(ctrl);
  if (foot) { const f = document.createElement("p"); f.className = "wz-def"; f.textContent = foot; q.append(f); }
  body.append(q); return q;
}
// 다적응증(설계안 권장안): 같은 물질로 함께 개발하는 다른 적응증. 적응증마다 엔진을 따로 돌려 합산(lib/multi.js)
function wzAddInd(body, W) {
  if (!Array.isArray(W.addInd)) W.addInd = [];
  const L = W.addInd, MAXA = (window.RNPV_MULTI && RNPV_MULTI.MAX_ADD) || 3;
  wzQ(body, "같은 약으로 다른 적응증도 개발하나요?", "예를 들어 바스켓 시험이나 확장 코호트로 여러 암종을 함께 보는 경우입니다. 적응증마다 따로 계산해 rNPV를 더합니다. 성공 확률은 적응증마다 같은 단계 기준값을 독립으로 쓰고, 지금 단계를 같은 시험에서 함께 보면 그 단계 비용은 한 번만 셉니다.",
    wzChips([{ v: "아니오" }, { v: "예", sub: "최대 " + MAXA + "개 추가" }], L.length ? "예" : "아니오", (v) => { if (v === "예" && !L.length) L.push({ indication: null, line: "2차", biomarker: "없음", stage: null, lag: 0 }); if (v === "아니오") L.length = 0; }));
  if (!L.length) return;
  const used = [W.indication].concat(L.map((a) => a.indication));
  L.forEach((a, i) => {
    const box = document.createElement("div"); box.className = "wz-grid wz-add";
    const opts = D.epi.filter((x) => x[1] !== WZ_CG && (x[0] === a.indication || !used.includes(x[0]))).map((x) => x[0]);
    const lb = (t) => { const l = document.createElement("label"); l.textContent = t; return l; };
    box.append(lb("질환"), wzSelect(opts, a.indication, (v) => { a.indication = v || null; if (!biomAllowed(a.indication).includes(a.biomarker)) a.biomarker = "없음";
      const e2 = D.epi.find((x) => x[0] === a.indication); if (e2 && e2[1] === "신경퇴행") a.line = "해당 없음"; else if (a.line === "해당 없음") a.line = "2차"; }, "질환을 고르세요"));
    box.append(lb("치료 차수"), wzChips(D.lists["치료 차수"].map((v) => ({ v })), a.line, (v) => { a.line = v; }));
    const bl = a.indication ? biomAllowed(a.indication) : ["없음"];
    if (bl.length > 1) box.append(lb("바이오마커"), wzChips(bl.map((v) => ({ v, label: v === "없음" ? "없음(전체 환자)" : v })), a.biomarker, (v) => { a.biomarker = v; }, "wrap"));
    box.append(lb("개발 단계"), wzChips([{ v: null, label: "주 적응증과 같음" }].concat(E.PHASES.map((v) => ({ v }))), a.stage || null, (v) => { a.stage = v; }, "wrap"));
    box.append(lb("시작 시차"), wzNum(a.lag || 0, { unit: "년 뒤 시작(0이면 지금)", min: 0, max: 15, aria: "추가 적응증 " + (i + 1) + " 시작 시차" }, (v) => { a.lag = v || 0; }));
    const del = document.createElement("button"); del.type = "button"; del.className = "btn"; del.textContent = "이 적응증 빼기"; del.onclick = () => { L.splice(i, 1); wzRender(); };
    box.append(lb(""), del);
    const same = !a.stage || a.stage === W.stage;
    wzQ(body, "추가 적응증 " + (i + 1), "", box, same && !(a.lag > 0) ? "주 적응증과 같은 단계에서 동시에 시작: 지금 단계의 남은 비용은 주 적응증에만 셉니다." : "따로 진행하는 시험으로 보고 모든 단계 비용을 셉니다.");
  });
  if (L.length < MAXA) { const add = document.createElement("button"); add.type = "button"; add.className = "btn"; add.textContent = "적응증 하나 더 추가";
    add.onclick = () => { L.push({ indication: null, line: "2차", biomarker: "없음", stage: null, lag: 0 }); wzRender(); }; wzQ(body, "", "", add); }
}
function wzMultiHtml(r) {
  const m = r && r.multi; if (!m) return "";
  const row = (nm, x) => `<tr><td>${esc(nm)}</td><td>${fmt.usd(x.rnpv)}</td><td>${x.LOA == null ? "–" : fmt.pct(x.LOA)}</td><td>${x.apprYear == null ? "–" : fmt.yr(x.apprYear)}</td><td>${fmt.usd(x.peak)}</td></tr>`;
  return `<div class="tbl-wrap"><table class="grid"><thead><tr><th>적응증</th><th>rNPV ($mm)</th><th>누적 승인확률</th><th>미국 승인</th><th>피크매출 ($mm)</th></tr></thead><tbody>`
    + row("주: " + (r.__ind || ""), { rnpv: r.rnpv, LOA: r.LOA, apprYear: r.apprYear, peak: r.peakTotal })
    + m.items.map((x) => x.err ? `<tr><td>${esc(x.a.indication)}</td><td colspan="4">계산 오류: ${esc(x.err)}</td></tr>` : row(x.a.indication + (x.lag ? ` (${x.lag}년 뒤)` : ""), x)).join("")
    + `<tr><td><b>합계</b></td><td><b>${fmt.usd(m.total)}</b></td><td></td><td></td><td>${fmt.usd(m.peak)}</td></tr></tbody></table></div><p class="wz-def">${esc(m.note)}</p>`;
}
function wzRender() {
  if (!WZ) return;
  const top = $("#wzTop"), body = $("#wzBody"); if (!top || !body) return;
  const W = WZ.W, st = WZ.step, n = WZ_STEPS.length;
  top.innerHTML = `<div class="wz-pos"><b>${st + 1} / ${n}</b> ${esc(WZ_STEPS[st])}</div><div class="wz-bar" aria-hidden="true"><i style="width:${((st + 1) / n) * 100}%"></i></div>
    <div class="wz-steps">${WZ_STEPS.map((s, i) => `<button type="button" data-i="${i}" class="${i === st ? "cur" : i < st ? "done" : ""}" ${i > st ? "disabled" : ""}>${i + 1}. ${esc(s)}</button>`).join("")}</div>`;
  top.querySelectorAll("[data-i]").forEach((b) => b.onclick = () => wzGo(+b.dataset.i));
  body.innerHTML = "";
  if (W.custom && W.custom.name && W.custom.ta) customSync(W);
  const ep = W.indication ? D.epi.find((r) => r[0] === W.indication) : null;
  const r = wzCalc(W);
  if (st === 0) {
    const nm = document.createElement("input"); nm.type = "text"; nm.className = "wz-text"; nm.placeholder = "예: ABC-101 유방암"; nm.value = W.name || ""; nm.setAttribute("aria-label", "자산 이름");
    nm.addEventListener("input", () => { W.name = nm.value; });
    wzQ(body, "자산 이름", "보고서와 엑셀 파일 이름에 쓰입니다. 비워도 됩니다.", nm);
    const cnt = (g) => D.epi.filter((x) => x[1] === g).length;
    const ex = (g) => D.epi.filter((x) => x[1] === g).slice(0, 3).map((x) => String(x[0]).replace(/\(.*\)$/, "")).join(", ");
    wzQ(body, "어떤 계열의 병인가요?", "먼저 큰 질환군을 고르고, 다음에서 세부 질환을 고릅니다.", wzChips(WZ_GROUPS.map((g) => ({ v: g, sub: `${ex(g)} 등 ${cnt(g)}개` })).concat([{ v: WZ_GRP_CUST, sub: "대사질환, 자가면역 등. 환자 수를 직접 입력" }]), WZ.grp, (v) => {
      if (v === WZ.grp) return;
      WZ.grp = v; W.indication = null; WZ.poolAsked = false;
      if (v === WZ_GRP_CUST) W.custom = W.custom || { name: "", ta: null, basis: null, pool: { US: null, EU: null, KR: null }, seg: null, elig: null, treat: null, src: "" };
      else W.custom = null;
    }, "col"));
    const pickInd = (v) => {
      W.indication = v || null; if (!W.indication) return;
      const e2 = D.epi.find((x) => x[0] === W.indication); W.ta = taRec(W.indication) || W.ta;
      if (!biomAllowed(W.indication).includes(W.biomarker)) W.biomarker = "없음";
      if (WZ.fresh || !WZ.lineSet) W.line = e2 && (e2[1] === "신경퇴행" || (e2[1] === WZ_CG && !String(e2[19]).startsWith("항암"))) ? "해당 없음" : (W.line === "해당 없음" ? "1차" : W.line);
      W.poolBasis = "자동(적응증 기본)"; W.priceSeg = "자동(적응증 기본)"; WZ.poolAsked = false;
      if (e2 && e2[1] === WZ_CG) W.setting = "표 정의 세팅";
    };
    if (WZ.grp && WZ.grp !== WZ_GRP_CUST) {
      const opts = D.epi.filter((x) => x[1] === WZ.grp).map((x) => x[0]);
      wzQ(body, "세부 질환은 무엇인가요?", "환자 수, 성공 확률, 약가 기준이 이 선택으로 정해집니다.", wzSelect(opts, opts.includes(W.indication) ? W.indication : null, pickInd, "질환을 고르세요"),
        ep ? `자동 지정: 성공 확률 범주 ${W.ta}, 환자 수 기준 ${ep[2] === "유병" ? "유병 환자" : "연간 신규 환자"}, 약가 기준 ${ep[13]}` : "");
      if (ep && String(taRec(W.indication)).startsWith("항암")) {
        const rec = taRec(W.indication);
        wzQ(body, "면역항암제인가요?", "면역관문억제제처럼 면역을 이용해 암을 공격하는 약이면 면역항암제 성공 확률(BIO 2011–2020)을 씁니다.",
          wzChips([{ v: "아니오", sub: rec }, { v: "예", sub: WZ_IO }], W.ta === WZ_IO ? "예" : "아니오", (v) => { W.ta = v === "예" ? WZ_IO : rec; }));
      }
    } else if (WZ.grp === WZ_GRP_CUST) {
      const c = W.custom, sync = () => { if (wzCustomOk(c)) { W.custom = c; customSync(W); pickInd(WZ_CP + c.name); } else W.indication = null; wzNav(); };
      wzQ(body, "질환 이름", "엑셀과 보고서에 '직접 입력: 질환 이름'으로 표시됩니다.", wzText(c.name, "예: 제2형 당뇨병", "질환 이름", (v) => { c.name = v.trim(); sync(); }));
      const taBox = document.createElement("div");
      for (const [g, arr] of WZ_TAG) { const h = document.createElement("p"); h.className = "wz-def"; h.textContent = g; taBox.append(h, wzChips(arr.map((v) => ({ v })), c.ta, (v) => { c.ta = v; if (v.startsWith("항암")) c.seg = "항암"; else if (c.seg === "항암") c.seg = null; if (v === "희귀질환(비항암)" && !c.seg) c.seg = "희귀"; sync(); }, "wrap")); }
      wzQ(body, "단계별 성공 확률은 어느 치료영역 값을 쓸까요?", "BIO/Informa 2011–2020 치료영역별 임상 단계 성공 확률입니다. 맞는 영역이 없으면 '기타'를 고르세요.", taBox);
      wzQ(body, "환자 수를 어떤 기준으로 셀까요?", "급성 질환이나 새로 진단받은 환자에게 쓰는 약은 연간 신규, 꾸준히 먹는 만성 질환 약은 유병 환자가 맞습니다.",
        wzChips([{ v: "발생", label: "연간 신규 환자", sub: "그해 새로 진단받은 환자" }, { v: "유병", label: "유병 환자", sub: "지금 병을 앓는 전체 환자" }], c.basis, (v) => { c.basis = v; sync(); }, "col"));
      const g = document.createElement("div"); g.className = "wz-grid";
      for (const [rg, lb] of [["US", "미국"], ["EU", "EU4+UK"], ["KR", "한국"]]) { const l = document.createElement("label"); l.textContent = lb + (rg === "US" ? " (필수)" : " (모르면 비움)"); g.append(l, wzNum(c.pool[rg], { int: true, unit: "명", min: 0, ph: rg === "US" ? "필수" : "비우면 0", aria: lb + " 환자 수" }, (v) => { c.pool[rg] = v; sync(); })); }
      wzQ(body, "지역별 환자 수는 몇 명인가요?", "진단받은 환자 수입니다. 대상 비율과 치료율은 4번 화면에서 따로 묻습니다. 비운 지역은 매출 0으로 계산합니다.", g);
      wzQ(body, "환자 수의 근거", "선택 항목입니다. 엑셀 출처 칸에 남습니다.", wzText(c.src, "예: CDC National Diabetes Statistics Report 2024", "환자 수 근거", (v) => { c.src = v; sync(); }));
      if (c.ta && !String(c.ta).startsWith("항암")) wzQ(body, "약가 수준은 어느 쪽인가요?", "할인율, 지역 가격비, 보험 등재율 벤치마크가 갈립니다. 미국 약가는 6번 화면에서 직접 넣습니다.",
        wzChips([{ v: "희귀", label: "희귀질환 약", sub: "환자 수가 적고 고가" }, { v: "일반", label: "일반 질환 약", sub: "환자 수가 많고 가격 경쟁" }], c.seg, (v) => { c.seg = v; sync(); }));
      if (wzCustomOk(c)) wzQ(body, "PoS 연동", "", null, `성공 확률 범주 ${c.ta}, 약가 기준 ${String(c.ta).startsWith("항암") ? "항암" : c.seg}으로 계산합니다.`);
    }
  } else if (st === 1) {
    const mg = WZ_MODG.find((g) => g[0] === WZ.modG);
    wzQ(body, "어떤 방식의 약인가요?", "모달리티에 따라 단계별 성공 확률과 독점 기간 규칙(저분자, 바이오의약품)이 달라집니다.", wzChips(WZ_MODG.map((g) => ({ v: g[0], sub: g[1].length > 1 ? g[1].join(", ") : (g[0] === "잘 모름" ? "PoS 보정 없음" : WZ_MOD[g[1][0]] || "") })), WZ.modG, (v) => {
      WZ.modG = v; const g = WZ_MODG.find((x) => x[0] === v); if (!g[1].includes(W.modality)) W.modality = g[1][0];
    }, "col"));
    if (mg && mg[1].length > 1) wzQ(body, "그중 어느 것인가요?", "", wzChips(mg[1].map((v) => ({ v, sub: WZ_MOD[v] })), W.modality, (v) => { W.modality = v; }, "col"));
  } else if (st === 2) {
    wzQ(body, "지금 어느 단계에 있나요?", "진행 중인 단계를 고르세요. 1상을 마치고 2상 시작 전이면 '임상 2상'에 진행 0%입니다.", wzChips(E.PHASES.map((v) => ({ v, sub: WZ_STAGE[v] })), W.stage, (v) => { W.stage = v; }, "col"));
    wzQ(body, "그 단계는 얼마나 진행됐나요?", "남은 기간과 비용에만 반영되고 성공 확률은 바뀌지 않습니다.", wzChips([{ v: 0, label: "막 시작", sub: "0%" }, { v: 0.25, label: "초반", sub: "25%" }, { v: 0.5, label: "절반", sub: "50%" }, { v: 0.8, label: "거의 끝", sub: "80%" }], W.progress, (v) => { W.progress = v; }));
    wzQ(body, "임상에서 바이오마커로 환자를 골라 시험하나요?", "선별 임상은 2상과 3상 성공 확률이 높게 나타납니다(BIO 2011–2020). 대상 환자 수를 줄이는 바이오마커는 4번 화면에서 묻습니다.", wzChips([{ v: "예" }, { v: "아니오" }], W.bioSel, (v) => { W.bioSel = v; }));
    if (W.stage && E.PHASES.indexOf(W.stage) <= 3 && String(W.ta).startsWith("항암")) {
      const cur = W.p3 ? W.p3.design : "모름", box = document.createElement("div");
      box.append(wzChips([{ v: "단일군", sub: "대조군 없음" }, { v: "위약대조", sub: "위약 또는 표준치료+위약" }, { v: "활성대조", sub: "표준치료 대비" }, { v: "모름", sub: "치료영역 평균 비용" }], cur, (v) => {
        if (v === "모름") { W.p3 = null; W.costOv = W.costOv.slice(); W.costOv[3] = null; } else { W.p3 = Object.assign({ n: null, trials: 1 }, W.p3 || {}, { design: v }); }
      }, "col"));
      if (W.p3) {
        const g = document.createElement("div"); g.className = "wz-grid"; g.style.marginTop = "8px";
        const set = () => { W.costOv = W.costOv.slice(); W.costOv[3] = W.p3.n > 0 ? Math.round(WZ_P3 * W.p3.n * (W.p3.trials || 1) * 10) / 10 : null; };
        const l1 = document.createElement("label"); l1.textContent = "계획 환자 수(시험 1건당)"; g.append(l1, wzNum(W.p3.n, { int: true, unit: "명", min: 1, ph: "필수, 예: 550", aria: "3상 환자 수" }, (v) => { W.p3.n = v; set(); }));
        const l2 = document.createElement("label"); l2.textContent = "3상 시험 수"; g.append(l2, wzNum(W.p3.trials, { int: true, unit: "건", min: 1, max: 5, aria: "3상 시험 수" }, (v) => { W.p3.trials = v || 1; set(); }));
        box.append(g);
      }
      wzQ(body, "3상은 어떤 설계로 할 계획인가요?", "기본 3상 비용 $49M은 치료영역 평균(시험 1건 평균 약 293명)이라 무작위 확증 시험에는 낮을 수 있습니다. 설계를 알면 환자 수로 다시 계산합니다.", box,
        W.p3 && W.p3.n > 0 ? `3상 비용 = 환자당 $93,145(ASPE 종양 3상) × ${W.p3.n}명 × ${W.p3.trials || 1}건 × 물가 보정 1.3 = $${W.costOv[3]}M` : W.p3 ? "환자 수를 넣으면 비용을 계산합니다." : "모름이면 치료영역 평균 비용(모델 파라미터, 시험 설계 미반영)을 씁니다.");
    }
  } else if (st === 3) {
    const cust = isCustomInd(W.indication), c = W.custom;
    // 엔진의 환자 깔때기 순서: 환자 풀 × 대상 세팅(적격성) × 바이오마커 × 치료 차수 × 치료율
    if (cust) {
      wzQ(body, "환자 수 기준", "", null, `1번 화면에서 넣은 ${c.basis === "유병" ? "유병 환자" : "연간 신규 환자"} 수(미국 ${fmt.int(c.pool.US)}명)를 씁니다.`);
      const g = document.createElement("div");
      g.append(wzChips([0.1, 0.2, 0.3, 0.5, 1].map((v) => ({ v, label: Math.round(v * 100) + "%" })), c.elig, (v) => { c.elig = v; }));
      const n2 = wzNum(c.elig, { pct: true, unit: "% 직접 입력", min: 0, max: 1, ph: "필수", aria: "대상 비율" }, (v) => { c.elig = v; wzRender(); }); n2.style.marginTop = "8px"; g.append(n2);
      const q = wzQ(body, "그 환자 중 이 약을 쓸 수 있는 환자 비율은?", "병기, 중증도, 진단 확인, 금기를 반영한 비율입니다. 예: 제2형 당뇨병 중 인슐린 치료가 필요한 환자만 대상이면 그 비율.", g,
        has(c.elig) ? "" : "필수 항목입니다. 전체 환자가 대상이면 100%를 고르세요.");
      q.classList.toggle("warn", !has(c.elig));
    } else {
      const bs = wzBasis(W);
      wzQ(body, "환자 수를 어떤 기준으로 셀까요?", "연간 신규 환자는 그해 진단받은 환자, 유병 환자는 지금 병을 앓는 전체 환자입니다. 만성 질환은 유병, 급성이나 수술 후 보조요법은 신규가 맞습니다.",
        wzChips([{ v: "연간 발생", label: "연간 신규 환자", sub: ep && ep[2] !== "유병" ? "이 적응증 기본값" : "" }, { v: "5년 유병/유병", label: "유병 환자", sub: ep && ep[2] === "유병" ? "이 적응증 기본값" : "암은 5년 유병" }], WZ.poolAsked || !WZ.fresh ? bs : null, (v) => { W.poolBasis = v; WZ.poolAsked = true; }, "col"),
        bs === "5년 유병/유병" && ep && ep[1] !== "신경퇴행" ? "암을 유병 기준으로 세면 세팅과 치료기간 정의가 맞지 않아 과대평가될 수 있습니다." : "");
      if (wzPrevNonOnc(W)) {
        const g = document.createElement("div");
        g.append(wzChips([0.1, 0.2, 0.3, 0.5].map((v) => ({ v, label: Math.round(v * 100) + "%" })), W.reg.US.setting, (v) => { for (const rg of E.REGIONS) W.reg[rg].setting = v; }));
        const n2 = wzNum(W.reg.US.setting, { pct: true, unit: "% 직접 입력", min: 0, max: 1, ph: "필수", aria: "적격성 비율" }, (v) => { for (const rg of E.REGIONS) W.reg[rg].setting = v; }); n2.style.marginTop = "8px"; g.append(n2);
        const q = wzQ(body, "유병 환자 중 이 약을 쓸 수 있는 환자 비율은?", "예: 알츠하이머 항아밀로이드 항체는 경도인지장애와 경증 치매, 아밀로이드 양성 환자만 대상입니다. 병기, 진단 확인, 금기를 반영한 비율을 넣으세요.", g,
          has(W.reg.US.setting) ? "" : "필수 항목입니다. 비우면 유병 환자 전체를 대상으로 계산해 크게 과대평가됩니다.");
        q.classList.toggle("warn", !has(W.reg.US.setting));
      } else {
        wzQ(body, "어떤 환자 집단을 대상으로 하나요?", "", wzChips([{ v: "표 정의 세팅", label: "표준 세팅", sub: ep && ep[9] ? ep[9] : "적응증 자료의 정의" }, { v: "전체 환자", label: "전체 환자", sub: "병기 구분 없이 모두" }], W.setting, (v) => { W.setting = v; }, "col"), "잘 모르면 표준 세팅을 고르세요.");
      }
    }
    const bl = biomAllowed(W.indication);
    if (bl.length > 1) wzQ(body, "특정 바이오마커가 있는 환자만 대상인가요?", "예: HER2 양성, EGFR 변이. 대상 환자 수에 양성률이 곱해집니다.", wzChips(bl.map((v) => ({ v, label: v === "없음" ? "없음(전체 환자)" : v })), W.biomarker, (v) => { W.biomarker = v; if (v !== "없음") W.bioSel = "예"; }, "wrap"));
    else wzQ(body, "바이오마커", "", null, cust ? "목록에 없는 질환은 바이오마커 양성률 자료가 없습니다. 특정 환자만 대상이면 위 비율에 반영하세요." : "이 적응증에는 등록된 바이오마커가 없어 전체 환자를 대상으로 계산합니다.");
    wzQ(body, "몇 번째 치료로 쓰나요?", "뒤 차수일수록 그 단계까지 오는 환자가 줄어듭니다.", wzChips(D.lists["치료 차수"].map((v) => ({ v, sub: WZ_LINE[v] })), W.line, (v) => { W.line = v; WZ.lineSet = true; }, "col"),
      cust && W.line !== "해당 없음" && W.line !== "1차" ? "목록에 없는 질환은 차수 전환율 자료가 없어 모델 기본 전환율을 씁니다." : "");
    if (cust) {
      wzQ(body, "대상 환자 중 실제로 약물 치료를 받는 비율은?", "진단받고도 치료를 받지 않는 환자를 빼는 비율입니다. 목록 질환은 문헌값(항암 70%대, 신경퇴행 80% 안팎)을 씁니다.",
        wzChips([0.5, 0.7, 0.8, 1].map((v) => ({ v, label: Math.round(v * 100) + "%" })), c.treat, (v) => { c.treat = v; }), has(c.treat) ? "" : "필수 항목입니다.");
    }
    wzAddInd(body, W);
  } else if (st === 4) {
    // 넓은 것부터: 계열 비중 → 계열 안 경쟁 수 → 진입 순서 → 차별화
    const prev = wzPrev(W), cs = document.createElement("div");
    cs.append(wzChips([0.1, 0.2, 0.3, 0.5].map((v) => ({ v, label: Math.round(v * 100) + "%" })).concat(prev ? [] : [{ v: null, label: "모름(100%)" }]), W.classShare, (v) => { W.classShare = v; }));
    const cn = wzNum(W.classShare, { pct: true, unit: "% 직접 입력", min: 0, max: 1, ph: prev ? "필수" : "모르면 비움", aria: "계열 점유율" }, (v) => { W.classShare = v; }); cn.style.marginTop = "8px"; cs.append(cn);
    const q = wzQ(body, "대상 환자 중 이 계열(같은 표적, 기전) 약을 쓰는 비율은?", prev ? "유병 환자 전체가 풀이라 이 비율이 없으면 매출이 수십억 달러로 과대 계산됩니다. 같은 기전 계열 약이 실제로 쓰일 환자 비중을 넣으세요." : "예: 2차 치료 환자의 40%가 이 기전 계열 약을 씀. 다른 기전 약과의 경쟁은 이 비율에 반영됩니다.", cs,
      has(W.classShare) ? "" : prev ? "필수 항목입니다. 같은 기전 약의 처방 비중 자료(시장조사, 청구 자료 등)를 근거로 넣으세요." : "비워 두면 100%로 계산해 매출이 크게 나올 수 있습니다.");
    q.classList.toggle("warn", !has(W.classShare));
    const k = document.createElement("button"); k.type = "button"; k.className = "btn small"; k.textContent = "아래 세 질문을 모르겠음: 3개 중 2번째, 동등으로 두기";
    k.onclick = () => { W.entryOrder = 2; W.nComp = 3; W.diff = "동등"; wzRender(); }; body.append(k);
    wzQ(body, "피크 시점에 그 계열 안에서 몇 개가 경쟁하나요?", "자사 제품을 포함한, 같은 표적이나 기전의 제품 수입니다.", wzChips([1, 2, 3, 4, 5, 6, 7, 8].map((v) => ({ v, label: v + "개" })), W.nComp, (v) => { W.nComp = v; if (W.entryOrder > v) W.entryOrder = v; }));
    wzQ(body, "그 계열에서 몇 번째로 나오나요?", "늦게 나올수록 점유율이 낮아집니다(후발주자 점유율 ≈ 1/√순서, 출처 5).", wzChips([1, 2, 3, 4, 5, 6].map((v) => ({ v, label: v + "번째" })), W.entryOrder, (v) => { W.entryOrder = v; if (W.nComp < v) W.nComp = v; }));
    wzQ(body, "같은 계열 약과 비교하면 어떤가요?", "점유율에 곱하는 계수입니다: 열위 0.7, 동등 1.0, 우위 1.3(모델 가정치).", wzChips([{ v: "열위", sub: "효과나 편의성이 떨어짐" }, { v: "동등", sub: "비슷함" }, { v: "우위", sub: "분명히 나음" }], W.diff, (v) => { W.diff = v; }));
  } else if (st === 5) {
    const need = wzNeedPrice(W), med = D.seg.find((x) => x[0] === "항암")[10];
    wzQ(body, "가격의 기준이 되는 비슷한 약은 무엇인가요?", "같은 질환, 같은 차수에 쓰이는 약을 고르면 그 약의 정가를 아래에 넣기 쉽습니다. 엑셀 입력 시트와 공시 핵심 가정 표에 근거로 남습니다.", wzText(W.comparator, "예: 엔허투(trastuzumab deruxtecan) 미국 정가", "비교 약물", (v) => { W.comparator = v; }));
    wzQ(body, "그 약의 미국 1년 약값은 얼마인가요?", need ? "비항암 질환은 약가 벤치마크가 없어 반드시 넣어야 합니다. 비교 약물의 미국 정가(연간)를 넣으세요." : "비교 약물의 미국 연간 정가를 넣으세요. EU와 한국 약가는 지역 가격비로 자동 계산합니다.",
      wzNum(W.reg.US.price, { int: true, unit: "USD/년", min: 0, ph: need ? "필수" : "모르면 비움", aria: "미국 연간 약가" }, (v) => { W.reg.US.price = v; }),
      need ? "" : `비워 두면 미국 항암 신약 출시가 중앙값 $${Math.round(med).toLocaleString("en-US")}을 씁니다(ICER 2025 보고서, 2024년 출시 16개 품목의 한 해 정가. 2022년 $357,623, 2023년 $346,980). 해마다 차이가 크므로 비교 약물 정가를 넣는 것을 권합니다.`);
    const durNow = W.reg.US.dur;
    wzQ(body, "환자 한 명이 1년에 얼마 동안 약을 쓰나요?", ep && ep[2] === "유병" ? "유병 환자 기준이라 1년 이하(연간 지속률)로 고르세요." : "평균 투여 기간입니다. 1년 내내 쓰면 1.0입니다.",
      wzChips([{ v: 1, label: "1년 내내", sub: "1.0" }, { v: 0.75, label: "9개월", sub: "0.75" }, { v: 0.5, label: "6개월", sub: "0.5" }, { v: 0.25, label: "3개월", sub: "0.25" }], durNow, (v) => { for (const g of E.REGIONS) W.reg[g].dur = v; }),
      !has(durNow) ? "필수 항목입니다. 임상 결과의 치료 기간 중앙값(무진행 생존기간 등)을 근거로 고르세요." : [1, 0.75, 0.5, 0.25].includes(durNow) ? "" : `지금 값 ${trim(Number(durNow).toFixed(2))}년.`);
  } else if (st === 6) {
    wzQ(body, "물질특허는 언제 만료되나요?", "독점 종료(LOE) 연도는 특허 연장과 자료보호 기간을 법정 규칙(미국, EU, 한국)으로 계산해 자동으로 정합니다.",
      wzNum(W.patentExpiry, { int: false, unit: "년", min: 2000, max: 2100, ph: "예: 2041", aria: "물질특허 만료연도" }, (v) => { W.patentExpiry = v == null ? null : Math.round(v); }),
      r && has(W.patentExpiry) ? `계산된 독점 종료: 미국 ${fmt.yr(r.reg.US.loe)}, EU ${fmt.yr(r.reg.EU.loe)}, 한국 ${fmt.yr(r.reg.KR.loe)}` : "");
    wzQ(body, "희귀의약품 지정을 받았거나 받을 예정인가요?", "지정되면 희귀의약품 독점 기간(미국 7년, EU 10년 등)이 독점 종료 계산에 들어갑니다.", wzChips([{ v: "예" }, { v: "아니오" }], W.orphan, (v) => { W.orphan = v; }));
    wzQ(body, "허가 위험을 한두 문장으로 적어 주세요(선택)", "증권신고서 공모가 핵심 가정의 '허가 위험' 칸에 들어갑니다. 예: 단일군 2상 결과로 가속승인 신청 예정, 확증 3상 실패 시 허가 철회 가능.", wzText(W.regRisk, "예: 가속승인 후 확증시험 요구", "허가 위험", (v) => { W.regRisk = v; }, true));
  } else if (st === 7) {
    const dflt = E.defaults(D), k = document.createElement("button"); k.type = "button"; k.className = "btn small"; k.textContent = "모두 기본값으로 두고 다음으로";
    k.onclick = () => { for (const f of ["discBasis", "tax", "cogs", "sga", "launchCost", "nolOn"]) W[f] = dflt[f]; wzGo(WZ.step + 1); }; body.append(k);
    const dr = D.disc.find((x) => x[0] === W.discBasis) || D.disc[0], [use, warn] = dgSplit(dr[3]);
    wzQ(body, "할인율 기준", "PoS로 임상 위험을 이미 반영하므로 VC식 고할인율은 쓰지 않습니다.", wzSelect(D.lists["할인율 기준"], W.discBasis, (v) => { W.discBasis = v; }), use + (warn ? " 주의: " + warn : ""));
    const g = document.createElement("div"); g.className = "wz-grid";
    const row = (label, cur, opt, pick) => { const l = document.createElement("label"); l.textContent = label; g.append(l, wzNum(cur, opt, pick)); };
    row("법인세율(지방세 포함)", W.tax, { pct: true, unit: "%", min: 0, max: 0.6 }, (v) => { W.tax = v ?? dflt.tax; });
    row("매출원가율", W.cogs, { pct: true, unit: "%", min: 0, max: 1 }, (v) => { W.cogs = v ?? dflt.cogs; });
    row("판관비율", W.sga, { pct: true, unit: "%", min: 0, max: 1 }, (v) => { W.sga = v ?? dflt.sga; });
    row("출시 전 상업화 비용", W.launchCost, { unit: "$mm", min: 0 }, (v) => { W.launchCost = v ?? dflt.launchCost; });
    wzQ(body, "나머지 재무 가정", "업계 일반값입니다. 모르면 그대로 두고 다음을 누르세요.", g);
    wzQ(body, "개발비를 이후 이익과 상계(이월결손금)할까요?", "성공 경로에서 개발비와 출시비를 결손금으로 쌓아 세금을 줄입니다.", wzChips([{ v: "예" }, { v: "아니오" }], W.nolOn, (v) => { W.nolOn = v; }));
  } else if (WZ_LO && st === 8) {
    // 거래 맥락(언제, 누구와) → 배분(원개발자) → 판단 값(유사 거래 수준)
    const s0 = E.PHASES.indexOf(W.stage), lo = W.lo;
    const opts = E.PHASES.map((v, i) => ({ v, i })).filter((x) => x.i >= s0);
    if (E.PHASES.indexOf(lo.targetStage) < s0) lo.targetStage = E.PHASES[Math.min(4, s0 + 1)];
    wzQ(body, "어느 단계에서 기술이전할 계획인가요?", "지금 단계 또는 그 뒤 단계만 고를 수 있습니다. 늦게 넘길수록 조건은 커지지만 도달 확률과 시간가치가 줄어듭니다.", wzChips(opts.map((x) => ({ v: x.v, sub: x.i === s0 ? "지금 단계" : WZ_STAGE[x.v] })), lo.targetStage, (v) => { lo.targetStage = v; if (v === E.PHASES[4]) lo.type = "단계 진행 중"; }, "col"));
    const last = lo.targetStage === E.PHASES[4];
    wzQ(body, "그 단계의 언제 계약하나요?", "결과 확인 후는 그 단계 성공 확률까지 반영합니다. 허가심사는 진행 중만 고를 수 있습니다.", wzChips([{ v: "단계 진행 중", sub: "단계 도중 계약" }].concat(last ? [] : [{ v: "단계 결과 확인 후", sub: "단계 종료 후 계약" }]), lo.type, (v) => { lo.type = v; }));
    if (lo.type === "단계 진행 중") wzQ(body, "단계 안에서 어느 지점인가요?", "", wzChips([{ v: 0, label: "진입 직후", sub: "0%" }, { v: 0.25, label: "초반", sub: "25%" }, { v: 0.5, label: "중간", sub: "50%" }, { v: 0.8, label: "종료 직전", sub: "80%" }], lo.alpha, (v) => { lo.alpha = v; }), lo.targetStage === W.stage && lo.alpha < W.progress ? "현재 진행률보다 앞이라 현재 진행률로 계산합니다." : "");
    if (typeof LO_LISTS !== "undefined") wzQ(body, "예상 도입사는 어떤 유형인가요?", "백테스트에서 유사 거래 예측 오차를 가장 많이 줄인 조건입니다. 모르면 '적용 안 함'을 두세요. 표본이 부족하면 필터를 푼 결과를 함께 보여 줍니다.", wzChips(LO_LISTS.leType.map((v) => ({ v })), lo.leType || "적용 안 함", (v) => { lo.leType = v; }));
    // 증권신고서 21건 중 6건이 원개발자, 공동개발사 배분을 반영(카나프 10~50%, 아이엠 9.22%, 아델 오스코텍 47% 등). 빠뜨리면 매출이 과대해 필수 질문으로 둠
    if (WZ.acadAns === undefined) WZ.acadAns = WZ.fresh ? null : (lo.academic > 0 ? "있음" : "없음");
    const ac = document.createElement("div");
    ac.append(wzChips([{ v: "없음", sub: "0%로 계산" }, { v: "있음", sub: "비율 입력" }], WZ.acadAns, (v) => { WZ.acadAns = v; if (v === "없음") lo.academic = 0; }));
    if (WZ.acadAns === "있음") { const n = wzNum(lo.academic || null, { pct: true, unit: "%", min: 0, max: 1, ph: "필수", aria: "원개발자 등 배분 비율" }, (v) => { lo.academic = v || 0; wzRender(); }); n.style.marginTop = "8px"; ac.append(n); }
    wzQ(body, "원개발자(대학, 연구소)나 공동개발사에게 나눠 줄 몫이 있나요?", "필수 질문입니다. 기술료 수입 중 원개발자, 공동개발사, 재실시권 배분 몫으로, 증권신고서 21건 중 6건이 반영했습니다(예: 원개발사 47%, 대학 10%). 세후 수취액과 손익에 반영됩니다.", ac,
      WZ.acadAns == null ? "필수 항목입니다. 계약서나 공동개발 약정을 확인해 고르세요." : "");
    wzQ(body, "유사 거래의 어느 수준으로 볼까요?", "딜북에서 같은 단계, 모달리티 거래의 선급금과 총액 분포 중 고릅니다. 결과 화면의 보수, 낙관 시나리오가 1사분위와 3사분위를 따로 보여 주므로 보통은 중앙값을 둡니다. 증권신고서는 대부분 유사 거래 평균을 인용하지만 평균은 고액 거래에 끌려 올라갑니다.", wzChips([{ v: "중앙값", sub: "기본" }, { v: "1사분위", sub: "보수적" }, { v: "3사분위", sub: "낙관적" }, { v: "평균", sub: "신고서 관행" }], lo.level, (v) => { lo.level = v; }));
  } else {
    if (r && WZ_LO) {
      const L = r.lo;
      if (!L) { body.innerHTML = `<p>${esc(r.loErr || "계산할 수 없습니다.")}</p>`; }
      else {
        const t = L.market.terms, v = L.value, pc = (x) => (x == null || !isFinite(x) ? "–" : fmt.pct(x, 0));
        const AD = L.add, JD = L.judge && L.judge.text ? L.judge.text : L.verdict.text;
        body.innerHTML = `<div class="wz-res"><div class="k">라이선서 배분율 (세전, 시장 사례 조건${AD ? ", 추가 적응증 포함" : ""})</div><div class="v">${pc(AD ? AD.theta : L.theta)}</div><div class="s">${AD ? `주 적응증만 ${pc(L.theta)}. ` : ""}${esc(JD)}. 체결 ${esc(L.timing.label)}, 도달 확률 ${fmt.pct(L.timing.P)}, 오늘 기준 기대가치 $${fmt.usd(L.DV0)}mm</div></div>
          <div class="tbl-wrap"><table class="grid"><thead><tr><th></th><th>시장 사례 기준</th><th>가치 기준</th></tr></thead><tbody>
          <tr><td>선급금 ($mm)</td><td>${fmt.usd(t.up)}</td><td>${v ? fmt.usd(v.terms.up) : "–"}</td></tr>
          <tr><td>총액 ($mm)</td><td>${fmt.usd(t.tot)}</td><td>${v ? fmt.usd(v.terms.tot) : "–"}</td></tr>
          <tr><td>로열티</td><td colspan="2">${t.tiers.map((x) => fmt.pct(x[0])).join(" / ")}</td></tr>
          <tr><td>배분율</td><td>${pc(L.theta)}</td><td>${pc(L.thetaTarget)}</td></tr></tbody></table></div>
          ${v ? "" : `<p class="wz-def">${L.vNonPos ? "체결 시점 자산 rNPV가 0 이하라 가치 기준 조건을 만들 수 없습니다." : "로열티만으로 목표 배분율을 넘어 가치 기준 조건을 만들 수 없습니다. 선급금과 마일스톤을 0으로 줄여도 배분율이 목표보다 높다는 뜻입니다."}</p>`}
          <p class="wz-def">자산 rNPV(현재 시점) $${fmt.usd(r.rnpv)}mm, 체결 시점 세전 $${fmt.usd(L.V)}mm. 유사 거래 ${L.comps.sample.length}건 기준이며, 가치 기준은 목표 배분율 ${pc(L.thetaTarget)}에 맞춘 조건입니다.</p>
          ${has(W.patentExpiry) ? "" : `<p class="wz-def">특허 만료연도를 넣지 않아 예시값 ${E.defaults(D).patentExpiry}년으로 계산했습니다.</p>`}
          <div class="wz-start"><button class="btn primary" type="button" id="wzX">제출용 엑셀 내보내기</button><button class="btn" type="button" id="wzD">세부 가정 보기</button></div>`;
        body.querySelector("#wzX").onclick = () => { wzApply(); exportXlsx(); };
        body.querySelector("#wzD").onclick = () => { wzApply(); closePopup(); setView("in"); };
      }
    } else if (!r) { body.innerHTML = `<p>${esc(wzBlock(0, W) || wzBlock(2, W) || "계산할 수 없습니다.")}</p>`; }
    else {
      const warns = r.warnings.filter((w) => w.startsWith("⚠"));
      r.__ind = W.indication;
      body.innerHTML = (r.multi ? `<div class="wz-res"><div class="k">rNPV 합산 (적응증 ${r.multi.n}개)</div><div class="v">$${fmt.usd(r.multi.total)}mm</div><div class="s">${fmt.krw(r.multi.krw)}억 원, 할인율 ${fmt.pct(r.disc)}. 아래 표는 주 적응증만의 값</div></div>${wzMultiHtml(r)}<h3 class="wz-sub">주 적응증</h3>` : "")
        + `<div class="wz-res${r.multi ? " sub" : ""}"><div class="k">rNPV (위험조정)${r.multi ? ", 주 적응증" : ""}</div><div class="v">$${fmt.usd(r.rnpv)}mm</div><div class="s">${fmt.krw(r.rnpvKRW)}억 원, 할인율 ${fmt.pct(r.disc)}, 누적 승인확률 ${fmt.pct(r.LOA)}, 미국 승인 ${fmt.yr(r.apprYear)}</div></div>
        <div class="tbl-wrap"><table class="grid"><thead><tr><th></th><th>미국</th><th>EU4+UK</th><th>한국</th></tr></thead><tbody>
        <tr><td>대상 환자 수</td>${E.REGIONS.map((g) => `<td>${fmt.int(r.reg[g].target)}</td>`).join("")}</tr>
        <tr><td>피크매출 ($mm)</td>${E.REGIONS.map((g) => `<td>${fmt.usd(r.reg[g].peak)}</td>`).join("")}</tr>
        <tr><td>독점 종료</td>${E.REGIONS.map((g) => `<td>${fmt.yr(r.reg[g].loe)}</td>`).join("")}</tr></tbody></table></div>
        ${warns.length ? `<div class="wz-warn"><b>확인할 점</b>${warns.map((w) => `<div>${esc(w)}</div>`).join("")}</div>` : ""}
        ${has(W.patentExpiry) ? "" : `<p class="wz-def">특허 만료연도를 넣지 않아 예시값 ${E.defaults(D).patentExpiry}년으로 계산했습니다.</p>`}
        <div class="wz-start"><button class="btn primary" type="button" id="wzX">제출용 엑셀 내보내기</button><button class="btn" type="button" id="wzD">세부 가정 보기</button></div>`;
      body.querySelector("#wzX").onclick = () => { wzApply(); exportXlsx(); };
      body.querySelector("#wzD").onclick = () => { wzApply(); closePopup(); setView("in"); };
    }
  }
  wzNav(r);
}
function wzNav(r) {
  if (!WZ) return; const W = WZ.W, st = WZ.step, n = WZ_STEPS.length; if (r === undefined) r = wzCalc(W);
  const live = $("#wzLive"); if (!live) return;
  live.innerHTML = r ? (r.multi ? `<span>rNPV 합산 <b>$${fmt.usd(r.multi.total)}mm</b></span>` : "") + `<span>${r.multi ? "주 적응증" : "rNPV"} <b>$${fmt.usd(r.rnpv)}mm</b></span><span>피크매출 <b>$${fmt.usd(r.peakTotal)}mm</b></span>` + (WZ_LO && r.lo && st >= 8 ? `<span>배분율 <b>${r.lo.theta == null ? "–" : fmt.pct(r.lo.theta, 0)}</b></span>` : "") : `<span class="muted">적응증과 개발 단계를 고르면 계산됩니다</span>`;
  const why = wzBlock(st, W), nx = $("#wzNext");
  nx.textContent = st === n - 1 ? "마침" : "다음"; nx.disabled = !!why; $("#wzPrev").disabled = st === 0;
  $("#wzWhy").textContent = why;
}
