import { useState, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

// ── 색상/테마 ──────────────────────────────────────────────────────────────
const C = {
  bg: "#0d1117",
  surface: "#161b22",
  card: "#1c2128",
  border: "#30363d",
  borderLight: "#21262d",
  green: "#3fb950",
  greenDim: "#1a3a22",
  greenBright: "#56d364",
  blue: "#58a6ff",
  blueDim: "#1a2e47",
  orange: "#f0883e",
  orangeDim: "#3d2000",
  red: "#f85149",
  redDim: "#3d0c0a",
  yellow: "#e3b341",
  yellowDim: "#332600",
  text: "#e6edf3",
  textMuted: "#7d8590",
  textDim: "#484f58",
};

// ── 유틸 ──────────────────────────────────────────────────────────────────
const fmt = (n) =>
  n == null ? "-" : Number(n).toLocaleString("ko-KR");

const parseExcel = (file) =>
  new Promise((res, rej) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json(ws, { defval: "" });
        res(raw);
      } catch (err) {
        rej(err);
      }
    };
    reader.onerror = rej;
    reader.readAsArrayBuffer(file);
  });

// ── 컬럼 탐색 헬퍼 ─────────────────────────────────────────────────────────
const findCol = (row, candidates) => {
  if (!row) return null;
  const keys = Object.keys(row);
  for (const c of candidates) {
    const found = keys.find(
      (k) => k.replace(/\s/g, "").includes(c.replace(/\s/g, ""))
    );
    if (found) return found;
  }
  return null;
};

// ── 메인 컴포넌트 ─────────────────────────────────────────────────────────
export default function App() {
  const [naverRows, setNaverRows] = useState(null);
  const [erpRows, setErpRows] = useState(null);
  const [naverCols, setNaverCols] = useState({});
  const [erpCols, setErpCols] = useState({});
  const [colModal, setColModal] = useState(null); // {type:'naver'|'erp', field, options}
  const [matched, setMatched] = useState(null);
  const [reasons, setReasons] = useState([]); // [{id,label}]
  const [newReason, setNewReason] = useState("");
  const [mismatchNote, setMismatchNote] = useState({}); // {rowKey: {reason, memo}}
  const [step, setStep] = useState(1);
  const [activeTab, setActiveTab] = useState("all");
  const [detailPanel, setDetailPanel] = useState(null); // orderNo of selected row
  const naverRef = useRef();
  const erpRef = useRef();

  // ── 파일 업로드 처리 ──────────────────────────────────────────────────
  const handleFile = async (file, type) => {
    try {
      const rows = await parseExcel(file);
      if (!rows.length) return alert("데이터가 없습니다.");
      const sample = rows[0];
      const keys = Object.keys(sample);

      if (type === "naver") {
        setNaverRows(rows);
        // 자동 컬럼 매핑
        setNaverCols({
          orderNo: findCol(sample, ["주문번호", "쇼핑몰주문번호", "상품주문번호"]) || keys[0],
          payAmt: findCol(sample, ["결제금액", "실결제금액", "결제액"]) || keys[1],
          buyerName: findCol(sample, ["구매자명", "구매자", "주문자명", "주문자"]) || "",
          gubun: findCol(sample, ["구분"]) || (keys.length > 3 ? keys[3] : ""),
          productName: findCol(sample, ["상품명"]) || "",
        });
      } else {
        setErpRows(rows);
        setErpCols({
          orderNo: findCol(sample, ["쇼핑몰주문번호", "주문번호"]) || keys[0],
          orderName: findCol(sample, ["수주건명", "건명", "주문건명"]) || keys[1],
          saleAmt: findCol(sample, ["매출금액", "공급가액", "금액"]) || keys[2],
          invoiceNo: findCol(sample, ["매출전표번호", "전표번호"]) || "",
        });
      }
    } catch {
      alert("파일을 읽는 중 오류가 발생했습니다.");
    }
  };

  // ── 매칭 실행 ─────────────────────────────────────────────────────────
  const runMatch = useCallback(() => {
    if (!naverRows || !erpRows) return;
    const nc = naverCols;
    const ec = erpCols;

    // Step1: 수주건명으로 주문번호 채우기
    // erp에서 주문번호 있는 행들의 수주건명→주문번호 매핑 구축
    const nameToOrder = {};
    erpRows.forEach((r) => {
      const oNo = String(r[ec.orderNo] || "").trim();
      const name = String(r[ec.orderName] || "").trim();
      if (oNo && name) nameToOrder[name] = oNo;
    });

    const enrichedErp = erpRows.map((r) => {
      const oNo = String(r[ec.orderNo] || "").trim();
      const name = String(r[ec.orderName] || "").trim();
      const filled = !oNo && name && nameToOrder[name] ? nameToOrder[name] : oNo;
      return { ...r, _orderNo: filled, _filled: !oNo && !!filled };
    });

    // Step2: 네이버 주문번호 Set
    const naverOrderSet = new Set(
      naverRows.map((r) => String(r[nc.orderNo] || "").trim())
    );

    // Step3: ERP 필터 (네이버에 있는 것만)
    const filteredErp = enrichedErp.filter(
      (r) => r._orderNo && naverOrderSet.has(r._orderNo)
    );

    // Step4: 네이버 행에 ERP 출고 건들 매핑
    const erpByOrder = {};
    filteredErp.forEach((r) => {
      if (!erpByOrder[r._orderNo]) erpByOrder[r._orderNo] = [];
      erpByOrder[r._orderNo].push(r);
    });

    // 주문번호 단위로 네이버 정산자료 집계
    const naverOrderMap = {};
    naverRows.forEach((nr) => {
      const oNo = String(nr[nc.orderNo] || "").trim();
      if (!oNo) return;
      const isFirst = !naverOrderMap[oNo];
      if (isFirst) {
        naverOrderMap[oNo] = {
          payAmt: 0,
          buyerName: String(nr[nc.buyerName] || "").trim(),
          gubunVals: [],
          productName: String(nr[nc.productName] || "").trim(),
          productNames: [],
          naverRowsForOrder: [],
        };
      }
      const g = naverOrderMap[oNo];
      g.payAmt += parseFloat(String(nr[nc.payAmt] || "0").replace(/,/g, "")) || 0;
      const gv = String(nr[nc.gubun] || "").trim();
      if (gv && !g.gubunVals.includes(gv)) g.gubunVals.push(gv);
      const pn = String(nr[nc.productName] || "").trim();
      if (pn && !g.productNames.includes(pn)) g.productNames.push(pn);
      g.naverRowsForOrder.push(nr);
    });

    // 주문번호 순서 유지 (최초 등장 순)
    const orderNos = [];
    naverRows.forEach((nr) => {
      const oNo = String(nr[nc.orderNo] || "").trim();
      if (oNo && !orderNos.includes(oNo)) orderNos.push(oNo);
    });

    const result = orderNos.map((oNo) => {
      const g = naverOrderMap[oNo];
      const payAmt = g.payAmt;
      const erps = erpByOrder[oNo] || [];
      const erpTotal = erps.reduce((s, r) => {
        const v = parseFloat(String(r[ec.saleAmt] || "0").replace(/,/g, "")) || 0;
        return s + v;
      }, 0);
      const erpVat = Math.round(erpTotal * 1.1);
      const diff = payAmt - erpVat;
      const isRounding = erps.length > 0 && diff !== 0 && diff > -100 && diff < 100;
      const isShippingFee = g.gubunVals.includes("배송비");
      const isNaverDiscount = erps.length > 0 && diff >= 100;

      // 2차 검증: 불일치 건 중 diff > -99인 것
      const needsSecondary = erps.length > 0 && !isRounding && !isShippingFee && diff > -99;
      let secondaryMismatch = false;
      let invoiceDetail = [];
      if (needsSecondary) {
        const invoiceMap = {};
        erps.forEach((r) => {
          const inv = String(r[ec.invoiceNo] || "").trim();
          const amt = parseFloat(String(r[ec.saleAmt] || "0").replace(/,/g, "")) || 0;
          if (!invoiceMap[inv]) invoiceMap[inv] = 0;
          invoiceMap[inv] += amt;
        });
        invoiceDetail = Object.entries(invoiceMap).map(([inv, amt]) => ({ inv, amt }));
        const invoiceTotal = invoiceDetail.reduce((s, x) => s + x.amt, 0);
        secondaryMismatch = Math.abs(payAmt - invoiceTotal) > 2;
      }

      const firstStatus = erps.length === 0 ? "미매칭" : (diff === 0 || isRounding || isShippingFee || isNaverDiscount) ? "일치" : "불일치";
      const status = firstStatus === "불일치" && needsSecondary
        ? secondaryMismatch ? "미매칭" : "일치"
        : firstStatus;
      const autoReason = isShippingFee ? "제주 배송비" : isRounding ? "단수차이" : isNaverDiscount ? "네이버 부담 할인액 보정" : "";
      return {
        _orderNo: oNo,
        _buyerName: g.buyerName,
        _orderName: erps.length > 0 ? String(erps[0][ec.orderName] || "") : "",
        _payAmt: payAmt,
        _erpSaleAmt: erpTotal,
        _erpVat: erpVat,
        _diff: diff,
        _status: status,
        _autoReason: autoReason,
        _productNames: g.productNames,
        _invoiceDetail: invoiceDetail,
        _erpRows: erps,
        _naverRows: g.naverRowsForOrder,
      };
    });

    setMatched(result);
    setStep(3);
  }, [naverRows, erpRows, naverCols, erpCols]);

  // ── 엑셀 내보내기 ─────────────────────────────────────────────────────
  const exportExcel = () => {
    if (!matched) return;
    const wb = XLSX.utils.book_new();

    // 요약 시트
    const totalPay = matched.reduce((s, r) => s + r._payAmt, 0);
    const totalErpVat = matched.reduce((s, r) => s + r._erpVat, 0);
    const summaryData = [
      ["구분", "금액"],
      ["네이버 결제금액 합계", totalPay],
      ["ERP 매출금액×1.1 합계", totalErpVat],
      ["차이", totalPay - totalErpVat],
      [],
      ["상태", "건수"],
      ["일치", matched.filter((r) => r._status === "일치").length],
      ["불일치", matched.filter((r) => r._status === "불일치").length],
      ["미매칭", matched.filter((r) => r._status === "미매칭").length],
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(summaryData), "요약");

    // 전체 대조 시트
    const nc = naverCols;
    const ec = erpCols;
    const rows = matched.map((r) => ({
      쇼핑몰주문번호: r._orderNo,
      구매자명: r._buyerName,
      상품명: (r._productNames || []).join(" / "),
      수주건명: r._orderName,
      네이버결제금액: r._payAmt,
      매출전표검증: r._invoiceDetail && r._invoiceDetail.length > 0
        ? r._invoiceDetail.map(x => `${x.inv || "(없음)"}:${x.amt}`).join(" / ")
        : "",
      ERP매출금액합계: r._erpSaleAmt,
      "ERP매출금액×1.1": r._erpVat,
      차이: r._diff,
      상태: r._status,
      불일치사유: r._autoReason || mismatchNote[r._orderNo]?.reason || "",
      메모: mismatchNote[r._orderNo]?.memo || "",
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), "정산대조표");

    // 불일치 시트
    const mismatch = matched
      .filter((r) => r._status !== "일치")
      .map((r) => ({
        쇼핑몰주문번호: r._orderNo,
        구매자명: r._buyerName,
        상품명: (r._productNames || []).join(" / "),
        수주건명: r._orderName,
        네이버결제금액: r._payAmt,
        매출전표검증: r._invoiceDetail && r._invoiceDetail.length > 0
          ? r._invoiceDetail.map(x => `${x.inv || "(없음)"}:${x.amt}`).join(" / ")
          : "",
        "ERP매출금액×1.1": r._erpVat,
        차이: r._diff,
        상태: r._status,
        불일치사유: r._autoReason || mismatchNote[r._orderNo]?.reason || "",
        메모: mismatchNote[r._orderNo]?.memo || "",
      }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(mismatch), "불일치목록");

    XLSX.writeFile(wb, `정산대조_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // ── 컬럼 선택 모달 ────────────────────────────────────────────────────
  const openColModal = (type, field) => {
    const rows = type === "naver" ? naverRows : erpRows;
    if (!rows) return;
    setColModal({ type, field, options: Object.keys(rows[0]) });
  };

  const confirmCol = (val) => {
    if (!colModal) return;
    if (colModal.type === "naver") setNaverCols((p) => ({ ...p, [colModal.field]: val }));
    else setErpCols((p) => ({ ...p, [colModal.field]: val }));
    setColModal(null);
  };

  // ── 통계 ──────────────────────────────────────────────────────────────
  const stats = matched
    ? {
        total: matched.length,
        match: matched.filter((r) => r._status === "일치").length,
        mismatch: matched.filter((r) => r._status === "불일치").length,
        unmatch: matched.filter((r) => r._status === "미매칭").length,
        totalPay: matched.reduce((s, r) => s + r._payAmt, 0),
        totalErpVat: matched.reduce((s, r) => s + r._erpVat, 0),
        matchPay: matched.filter((r) => r._status === "일치").reduce((s, r) => s + r._payAmt, 0),
        mismatchPay: matched.filter((r) => r._status === "불일치").reduce((s, r) => s + r._payAmt, 0),
        unmatchPay: matched.filter((r) => r._status === "미매칭").reduce((s, r) => s + r._payAmt, 0),
      }
    : null;

  const displayRows = matched
    ? matched.filter((r) =>
        activeTab === "all"
          ? true
          : activeTab === "ok"
          ? r._status === "일치"
          : activeTab === "diff"
          ? r._status === "불일치"
          : r._status === "미매칭"
      )
    : [];

  // ── 스타일 헬퍼 ───────────────────────────────────────────────────────
  const statusBadge = (s) => {
    const map = {
      일치: { bg: C.greenDim, color: C.green, border: C.green },
      불일치: { bg: C.orangeDim, color: C.orange, border: C.orange },
      미매칭: { bg: C.redDim, color: C.red, border: C.red },
    };
    const st = map[s] || {};
    return (
      <span
        style={{
          background: st.bg,
          color: st.color,
          border: `1px solid ${st.border}`,
          borderRadius: 4,
          padding: "2px 8px",
          fontSize: 11,
          fontWeight: 700,
          letterSpacing: 0.5,
        }}
      >
        {s}
      </span>
    );
  };

  // ── 렌더링 ────────────────────────────────────────────────────────────
  return (
    <div
      style={{
        minHeight: "100vh",
        background: C.bg,
        color: C.text,
        fontFamily: "'Pretendard', 'Apple SD Gothic Neo', 'Noto Sans KR', sans-serif",
        padding: "32px 24px",
        boxSizing: "border-box",
      }}
    >
      {/* 헤더 */}
      <div style={{ maxWidth: 1200, margin: "0 auto" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 14, marginBottom: 8 }}>
          <div
            style={{
              width: 36,
              height: 36,
              borderRadius: 10,
              background: "linear-gradient(135deg, #03c75a, #00a847)",
              display: "flex",
              alignItems: "center",
              justifyContent: "center",
              fontSize: 18,
            }}
          >
            🧾
          </div>
          <div>
            <h1
              style={{
                margin: 0,
                fontSize: 20,
                fontWeight: 800,
                letterSpacing: -0.5,
                color: C.text,
              }}
            >
              스마트스토어 정산 대조기
            </h1>
            <p style={{ margin: 0, fontSize: 12, color: C.textMuted }}>
              네이버 정산자료 × ERP 출고자료 자동 매칭
            </p>
          </div>
        </div>

        {/* 스텝 표시 */}
        <div
          style={{
            display: "flex",
            gap: 0,
            marginBottom: 28,
            marginTop: 20,
            background: C.surface,
            borderRadius: 10,
            border: `1px solid ${C.border}`,
            overflow: "hidden",
          }}
        >
          {[
            { n: 1, label: "파일 업로드" },
            { n: 2, label: "컬럼 확인" },
            { n: 3, label: "대조 결과" },
          ].map(({ n, label }, i) => (
            <div
              key={n}
              style={{
                flex: 1,
                padding: "10px 16px",
                display: "flex",
                alignItems: "center",
                gap: 8,
                background: step === n ? C.blueDim : "transparent",
                borderRight: i < 2 ? `1px solid ${C.border}` : "none",
                cursor: step >= n ? "pointer" : "default",
                transition: "background 0.2s",
              }}
              onClick={() => step >= n && setStep(n)}
            >
              <div
                style={{
                  width: 22,
                  height: 22,
                  borderRadius: "50%",
                  background: step > n ? C.green : step === n ? C.blue : C.borderLight,
                  color: step >= n ? "#fff" : C.textDim,
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "center",
                  fontSize: 11,
                  fontWeight: 700,
                  flexShrink: 0,
                }}
              >
                {step > n ? "✓" : n}
              </div>
              <span
                style={{
                  fontSize: 13,
                  fontWeight: step === n ? 700 : 400,
                  color: step === n ? C.text : C.textMuted,
                }}
              >
                {label}
              </span>
            </div>
          ))}
        </div>

        {/* ── STEP 1: 파일 업로드 ─────────────────────────────── */}
        {step === 1 && (
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
            {[
              {
                key: "naver",
                title: "네이버 정산자료",
                icon: "🟢",
                accent: C.green,
                ref: naverRef,
                rows: naverRows,
              },
              {
                key: "erp",
                title: "ERP 출고자료",
                icon: "🔵",
                accent: C.blue,
                ref: erpRef,
                rows: erpRows,
              },
            ].map(({ key, title, icon, accent, ref, rows }) => (
              <div
                key={key}
                style={{
                  background: C.card,
                  border: `2px dashed ${rows ? accent : C.border}`,
                  borderRadius: 12,
                  padding: 32,
                  display: "flex",
                  flexDirection: "column",
                  alignItems: "center",
                  justifyContent: "center",
                  gap: 12,
                  cursor: "pointer",
                  transition: "border-color 0.2s, background 0.2s",
                  minHeight: 200,
                }}
                onClick={() => ref.current?.click()}
                onDragOver={(e) => e.preventDefault()}
                onDrop={(e) => {
                  e.preventDefault();
                  const f = e.dataTransfer.files[0];
                  if (f) handleFile(f, key);
                }}
              >
                <input
                  ref={ref}
                  type="file"
                  accept=".xlsx,.xls,.csv"
                  style={{ display: "none" }}
                  onChange={(e) => e.target.files[0] && handleFile(e.target.files[0], key)}
                />
                <div style={{ fontSize: 32 }}>{icon}</div>
                <div style={{ fontWeight: 700, fontSize: 15, color: C.text }}>
                  {title}
                </div>
                {rows ? (
                  <div
                    style={{
                      background: accent + "22",
                      border: `1px solid ${accent}`,
                      borderRadius: 6,
                      padding: "6px 14px",
                      fontSize: 13,
                      color: accent,
                      fontWeight: 600,
                    }}
                  >
                    ✓ {rows.length.toLocaleString()}건 로드됨
                  </div>
                ) : (
                  <div style={{ fontSize: 13, color: C.textMuted }}>
                    클릭하거나 파일을 드래그하세요
                    <br />
                    <span style={{ fontSize: 11 }}>(.xlsx, .xls, .csv)</span>
                  </div>
                )}
              </div>
            ))}
          </div>
        )}

        {step === 1 && naverRows && erpRows && (
          <div style={{ marginTop: 20, display: "flex", justifyContent: "flex-end" }}>
            <button
              onClick={() => setStep(2)}
              style={{
                background: C.blue,
                color: "#fff",
                border: "none",
                borderRadius: 8,
                padding: "10px 28px",
                fontWeight: 700,
                fontSize: 14,
                cursor: "pointer",
              }}
            >
              다음: 컬럼 확인 →
            </button>
          </div>
        )}

        {/* ── STEP 2: 컬럼 확인 ─────────────────────────────────── */}
        {step === 2 && (
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
            {[
              {
                key: "naver",
                title: "네이버 정산자료 컬럼 매핑",
                accent: C.green,
                fields: [
                  { key: "orderNo", label: "쇼핑몰 주문번호" },
                  { key: "payAmt", label: "결제금액" },
                  { key: "buyerName", label: "구매자명" },
                  { key: "gubun", label: "구분 (배송비 판별용)" },
                  { key: "productName", label: "상품명" },
                ],
                cols: naverCols,
              },
              {
                key: "erp",
                title: "ERP 출고자료 컬럼 매핑",
                accent: C.blue,
                fields: [
                  { key: "orderNo", label: "쇼핑몰 주문번호" },
                  { key: "orderName", label: "수주건명 (주문번호 없을 때)" },
                  { key: "saleAmt", label: "매출금액" },
                  { key: "invoiceNo", label: "매출전표번호" },
                ],
                cols: erpCols,
              },
            ].map(({ key, title, accent, fields, cols }) => (
              <div
                key={key}
                style={{
                  background: C.card,
                  border: `1px solid ${C.border}`,
                  borderRadius: 12,
                  padding: 24,
                }}
              >
                <h3 style={{ margin: "0 0 16px", fontSize: 14, color: accent }}>
                  {title}
                </h3>
                <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
                  {fields.map(({ key: fk, label }) => (
                    <div key={fk}>
                      <div
                        style={{ fontSize: 11, color: C.textMuted, marginBottom: 4 }}
                      >
                        {label}
                      </div>
                      <div
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: 8,
                          background: C.surface,
                          border: `1px solid ${C.border}`,
                          borderRadius: 7,
                          padding: "8px 12px",
                          cursor: "pointer",
                        }}
                        onClick={() => openColModal(key, fk)}
                      >
                        <span
                          style={{
                            flex: 1,
                            fontSize: 13,
                            color: cols[fk] ? C.text : C.textMuted,
                          }}
                        >
                          {cols[fk] || "컬럼을 선택하세요"}
                        </span>
                        <span style={{ color: C.textDim, fontSize: 11 }}>▼</span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            ))}
          </div>
        )}

        {step === 2 && (
          <div style={{ marginTop: 20, display: "flex", justifyContent: "space-between" }}>
            <button
              onClick={() => setStep(1)}
              style={{
                background: "transparent",
                color: C.textMuted,
                border: `1px solid ${C.border}`,
                borderRadius: 8,
                padding: "10px 20px",
                cursor: "pointer",
                fontSize: 13,
              }}
            >
              ← 이전
            </button>
            <button
              onClick={runMatch}
              style={{
                background: "linear-gradient(135deg, #03c75a, #00a847)",
                color: "#fff",
                border: "none",
                borderRadius: 8,
                padding: "10px 28px",
                fontWeight: 700,
                fontSize: 14,
                cursor: "pointer",
              }}
            >
              🔍 대조 실행
            </button>
          </div>
        )}

        {/* ── STEP 3: 결과 ─────────────────────────────────────── */}
        {step === 3 && stats && (
          <>
            {/* 요약 카드 */}
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(3, 1fr)",
                gap: 12,
                marginBottom: 20,
              }}
            >
              {[
                {
                  label: "네이버 결제금액 합계",
                  value: fmt(stats.totalPay) + "원",
                  color: C.text,
                  bg: C.card,
                },
                {
                  label: "ERP 매출×1.1 합계",
                  value: fmt(stats.totalErpVat) + "원",
                  color: C.text,
                  bg: C.card,
                },
                {
                  label: "차이",
                  value:
                    (stats.totalPay - stats.totalErpVat === 0 ? "✓ " : "⚠ ") +
                    fmt(stats.totalPay - stats.totalErpVat) +
                    "원",
                  color:
                    stats.totalPay - stats.totalErpVat === 0 ? C.green : C.orange,
                  bg:
                    stats.totalPay - stats.totalErpVat === 0
                      ? C.greenDim
                      : C.orangeDim,
                },
              ].map(({ label, value, color, bg }) => (
                <div
                  key={label}
                  style={{
                    background: bg,
                    border: `1px solid ${C.border}`,
                    borderRadius: 10,
                    padding: "16px 20px",
                  }}
                >
                  <div style={{ fontSize: 11, color: C.textMuted, marginBottom: 6 }}>
                    {label}
                  </div>
                  <div style={{ fontSize: 20, fontWeight: 800, color }}>{value}</div>
                </div>
              ))}
            </div>

            {/* 상태별 건수 */}
            <div
              style={{
                display: "grid",
                gridTemplateColumns: "repeat(4, 1fr)",
                gap: 10,
                marginBottom: 20,
              }}
            >
              {[
                { label: "전체", count: stats.total, amt: stats.totalPay, color: C.text, tab: "all" },
                { label: "일치", count: stats.match, amt: stats.matchPay, color: C.green, tab: "ok" },
                { label: "불일치", count: stats.mismatch, amt: stats.mismatchPay, color: C.orange, tab: "diff" },
                { label: "미매칭", count: stats.unmatch, amt: stats.unmatchPay, color: C.red, tab: "none" },
              ].map(({ label, count, amt, color, tab }) => (
                <div
                  key={tab}
                  style={{
                    background: activeTab === tab ? color + "22" : C.surface,
                    border: `1px solid ${activeTab === tab ? color : C.border}`,
                    borderRadius: 8,
                    padding: "12px 16px",
                    cursor: "pointer",
                    textAlign: "center",
                    transition: "all 0.15s",
                  }}
                  onClick={() => setActiveTab(tab)}
                >
                  <div style={{ fontSize: 22, fontWeight: 800, color }}>{count}</div>
                  <div style={{ fontSize: 12, color: C.textMuted, marginBottom: 4 }}>{label}</div>
                  <div style={{
                    fontSize: 11,
                    color,
                    background: color + "18",
                    borderRadius: 4,
                    padding: "2px 6px",
                    marginTop: 4,
                  }}>{fmt(amt)}원</div>
                </div>
              ))}
            </div>

            {/* 사유 관리 */}
            {stats.mismatch + stats.unmatch > 0 && (
              <div
                style={{
                  background: C.card,
                  border: `1px solid ${C.border}`,
                  borderRadius: 10,
                  padding: 16,
                  marginBottom: 16,
                }}
              >
                <div
                  style={{
                    fontSize: 13,
                    fontWeight: 700,
                    color: C.orange,
                    marginBottom: 10,
                  }}
                >
                  ⚙ 불일치 사유 유형 관리
                </div>
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 10 }}>
                  {reasons.map((r) => (
                    <span
                      key={r.id}
                      style={{
                        background: C.orangeDim,
                        border: `1px solid ${C.orange}`,
                        borderRadius: 20,
                        padding: "3px 10px",
                        fontSize: 12,
                        color: C.orange,
                        display: "flex",
                        alignItems: "center",
                        gap: 6,
                      }}
                    >
                      {r.label}
                      <span
                        style={{ cursor: "pointer", opacity: 0.6 }}
                        onClick={() =>
                          setReasons((prev) => prev.filter((x) => x.id !== r.id))
                        }
                      >
                        ✕
                      </span>
                    </span>
                  ))}
                  <div style={{ display: "flex", gap: 6 }}>
                    <input
                      value={newReason}
                      onChange={(e) => setNewReason(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === "Enter" && newReason.trim()) {
                          setReasons((p) => [
                            ...p,
                            { id: Date.now(), label: newReason.trim() },
                          ]);
                          setNewReason("");
                        }
                      }}
                      placeholder="+ 사유 추가 후 Enter"
                      style={{
                        background: C.surface,
                        border: `1px solid ${C.border}`,
                        borderRadius: 20,
                        padding: "4px 12px",
                        color: C.text,
                        fontSize: 12,
                        outline: "none",
                        width: 160,
                      }}
                    />
                  </div>
                </div>
              </div>
            )}

            {/* 테이블 */}
            <div
              style={{
                background: C.card,
                border: `1px solid ${C.border}`,
                borderRadius: 10,
                overflow: "hidden",
                marginBottom: 16,
              }}
            >
              <div
                style={{
                  overflowX: "auto",
                  maxHeight: 440,
                  overflowY: "auto",
                }}
              >
                <table
                  style={{
                    width: "100%",
                    borderCollapse: "collapse",
                    fontSize: 12,
                  }}
                >
                  <thead>
                    <tr
                      style={{
                        background: C.surface,
                        position: "sticky",
                        top: 0,
                        zIndex: 2,
                      }}
                    >
                      {[
                        "주문번호",
                        "구매자명",
                        "수주건명",
                        "결제금액",
                        "ERP매출×1.1",
                        "매출전표 검증",
                        "차이",
                        "상태",
                        "사유",
                        "메모",
                      ].map((h) => (
                        <th
                          key={h}
                          style={{
                            padding: "10px 14px",
                            textAlign: "left",
                            color: C.textMuted,
                            fontWeight: 600,
                            borderBottom: `1px solid ${C.border}`,
                            whiteSpace: "nowrap",
                          }}
                        >
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {displayRows.map((r, i) => (
                      <tr
                        key={r._orderNo + i}
                        onClick={() => r._status !== "일치" && setDetailPanel(detailPanel === r._orderNo ? null : r._orderNo)}
                        style={{
                          borderBottom: `1px solid ${C.borderLight}`,
                          background: detailPanel === r._orderNo
                            ? C.orangeDim
                            : i % 2 === 0 ? "transparent" : C.surface + "80",
                          cursor: r._status !== "일치" ? "pointer" : "default",
                          transition: "background 0.15s",
                        }}
                      >
                        <td
                          style={{
                            padding: "8px 14px",
                            color: C.textMuted,
                            fontFamily: "monospace",
                            fontSize: 11,
                          }}
                        >
                          {r._orderNo}
                        </td>
                        <td style={{ padding: "8px 14px" }}>{r._buyerName}</td>
                        <td style={{ padding: "8px 14px", color: C.textMuted, fontSize: 11 }}>{r._orderName}</td>
                        <td style={{ padding: "8px 14px", textAlign: "right" }}>
                          {fmt(r._payAmt)}
                        </td>
                        <td style={{ padding: "8px 14px", textAlign: "right" }}>
                          {fmt(r._erpVat)}
                        </td>
                        <td style={{ padding: "8px 8px", fontSize: 11 }}>
                          {r._invoiceDetail && r._invoiceDetail.length > 0 ? (
                            <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                              {r._invoiceDetail.map(({ inv, amt }) => (
                                <span key={inv} style={{ color: C.textMuted, whiteSpace: "nowrap" }}>
                                  {inv || "(없음)"}: {fmt(amt)}
                                </span>
                              ))}
                            </div>
                          ) : "-"}
                        </td>
                        <td
                          style={{
                            padding: "8px 14px",
                            textAlign: "right",
                            color:
                              r._diff === 0
                                ? C.textMuted
                                : r._diff > 0
                                ? C.orange
                                : C.red,
                          }}
                        >
                          {r._diff === 0 ? "-" : fmt(r._diff)}
                        </td>
                        <td style={{ padding: "8px 14px" }}>{statusBadge(r._status)}</td>
                        <td style={{ padding: "6px 10px" }}>
                          {r._autoReason ? (
                            <span style={{
                              background: C.yellowDim,
                              border: `1px solid ${C.yellow}`,
                              borderRadius: 4,
                              padding: "2px 8px",
                              fontSize: 11,
                              color: C.yellow,
                              fontWeight: 600,
                            }}>{r._autoReason}</span>
                          ) : r._status !== "일치" ? (
                            <select
                              value={mismatchNote[r._orderNo]?.reason || ""}
                              onChange={(e) =>
                                setMismatchNote((p) => ({
                                  ...p,
                                  [r._orderNo]: {
                                    ...p[r._orderNo],
                                    reason: e.target.value,
                                  },
                                }))
                              }
                              style={{
                                background: C.surface,
                                border: `1px solid ${C.border}`,
                                borderRadius: 5,
                                color: C.text,
                                fontSize: 11,
                                padding: "3px 6px",
                                maxWidth: 140,
                              }}
                            >
                              <option value="">선택</option>
                              {reasons.map((rs) => (
                                <option key={rs.id} value={rs.label}>
                                  {rs.label}
                                </option>
                              ))}
                            </select>
                          ) : null}
                        </td>
                        <td style={{ padding: "6px 10px" }}>
                          {r._status !== "일치" && (
                            <input
                              value={mismatchNote[r._orderNo]?.memo || ""}
                              onChange={(e) =>
                                setMismatchNote((p) => ({
                                  ...p,
                                  [r._orderNo]: {
                                    ...p[r._orderNo],
                                    memo: e.target.value,
                                  },
                                }))
                              }
                              placeholder="메모"
                              style={{
                                background: C.surface,
                                border: `1px solid ${C.border}`,
                                borderRadius: 5,
                                color: C.text,
                                fontSize: 11,
                                padding: "3px 8px",
                                width: 120,
                                outline: "none",
                              }}
                            />
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>

            {/* 불일치/미매칭 상세 패널 */}
            {detailPanel && (() => {
              const row = matched.find((r) => r._orderNo === detailPanel);
              if (!row) return null;
              const ec = erpCols;
              // 주문번호 단위로 ERP 행 묶기 → 매출전표번호 단위로 재묶기
              const invoiceGroups = {};
              row._erpRows.forEach((r) => {
                const inv = String(r[ec.invoiceNo] || "").trim() || "(전표없음)";
                if (!invoiceGroups[inv]) invoiceGroups[inv] = [];
                invoiceGroups[inv].push(r);
              });
              const nc = naverCols;
              return (
                <div style={{
                  background: C.card,
                  border: `1px solid ${C.orange}`,
                  borderRadius: 10,
                  marginBottom: 16,
                  overflow: "hidden",
                }}>
                  {/* 패널 헤더 */}
                  <div style={{
                    background: C.orangeDim,
                    borderBottom: `1px solid ${C.orange}`,
                    padding: "12px 18px",
                    display: "flex",
                    alignItems: "center",
                    justifyContent: "space-between",
                  }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
                      <span style={{ fontWeight: 700, fontSize: 13, color: C.orange }}>
                        🔍 상세 대조
                      </span>
                      <span style={{ fontFamily: "monospace", fontSize: 12, color: C.textMuted }}>
                        {row._orderNo}
                      </span>
                      {row._status === "미매칭"
                        ? <span style={{ background: C.redDim, border: `1px solid ${C.red}`, borderRadius: 4, padding: "1px 8px", fontSize: 11, color: C.red, fontWeight: 700 }}>미매칭</span>
                        : <span style={{ background: C.orangeDim, border: `1px solid ${C.orange}`, borderRadius: 4, padding: "1px 8px", fontSize: 11, color: C.orange, fontWeight: 700 }}>불일치</span>
                      }
                    </div>
                    <span style={{ cursor: "pointer", color: C.textMuted, fontSize: 18, lineHeight: 1 }}
                      onClick={() => setDetailPanel(null)}>✕</span>
                  </div>

                  <div style={{ padding: "16px 18px", display: "flex", flexDirection: "column", gap: 14 }}>
                    {/* 상품명 목록 */}
                    {row._productNames && row._productNames.length > 0 && (
                      <div style={{
                        background: C.surface,
                        border: `1px solid ${C.border}`,
                        borderRadius: 7,
                        padding: "10px 14px",
                        display: "flex",
                        flexWrap: "wrap",
                        gap: 6,
                        alignItems: "center",
                      }}>
                        <span style={{ fontSize: 11, color: C.textMuted, marginRight: 4, whiteSpace: "nowrap" }}>상품명</span>
                        {row._productNames.map((name, i) => (
                          <span key={i} style={{
                            background: C.card,
                            border: `1px solid ${C.border}`,
                            borderRadius: 4,
                            padding: "3px 10px",
                            fontSize: 12,
                            color: C.text,
                          }}>{name}</span>
                        ))}
                      </div>
                    )}

                    {/* 정산자료 정보 */}
                    <div>
                      <div style={{ fontSize: 11, color: C.green, fontWeight: 700, marginBottom: 8, letterSpacing: 1 }}>
                        ▸ 정산자료 (네이버)
                      </div>
                      <div style={{
                        background: C.surface,
                        border: `1px solid ${C.border}`,
                        borderRadius: 7,
                        overflow: "hidden",
                      }}>
                        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                          <thead>
                            <tr style={{ background: C.greenDim }}>
                              {["쇼핑몰주문번호", "구매자명", "결제금액"].map(h => (
                                <th key={h} style={{ padding: "7px 12px", textAlign: "left", color: C.green, fontWeight: 600, whiteSpace: "nowrap" }}>{h}</th>
                              ))}
                            </tr>
                          </thead>
                          <tbody>
                            {row._naverRows.map((nr, idx) => {
                              const nc = naverCols;
                              const amt = parseFloat(String(nr[nc.payAmt] || "0").replace(/,/g, "")) || 0;
                              return (
                                <tr key={idx} style={{ borderTop: idx > 0 ? `1px solid ${C.borderLight}` : "none" }}>
                                  <td style={{ padding: "8px 12px", fontFamily: "monospace", fontSize: 11, color: C.textMuted }}>
                                    {idx === 0 ? row._orderNo : ""}
                                  </td>
                                  <td style={{ padding: "8px 12px" }}>{String(nr[nc.buyerName] || "")}</td>
                                  <td style={{ padding: "8px 12px", textAlign: "right", fontWeight: idx === row._naverRows.length - 1 ? 700 : 400 }}>
                                    {fmt(amt)}
                                  </td>
                                </tr>
                              );
                            })}
                            {row._naverRows.length > 1 && (
                              <tr style={{ borderTop: `1px solid ${C.border}`, background: C.greenDim }}>
                                <td style={{ padding: "7px 12px", fontSize: 11, color: C.green, fontWeight: 700 }} colSpan={2}>합계</td>
                                <td style={{ padding: "7px 12px", textAlign: "right", fontWeight: 800, color: C.green }}>{fmt(row._payAmt)}</td>
                              </tr>
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>

                    {/* 출고자료 정보 - 주문번호로 묶고, 매출전표번호 단위로 재묶기 */}
                    <div>
                      <div style={{ fontSize: 11, color: C.blue, fontWeight: 700, marginBottom: 8, letterSpacing: 1 }}>
                        ▸ 출고자료 (ERP) — 매출전표번호 단위
                      </div>
                      {row._erpRows.length === 0 ? (
                        <div style={{ background: C.redDim, border: `1px solid ${C.red}`, borderRadius: 7, padding: "12px 16px", fontSize: 13, color: C.red }}>
                          매칭된 출고 건이 없습니다.
                        </div>
                      ) : (
                        <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                          {Object.entries(invoiceGroups).map(([inv, rows]) => {
                            const invTotal = rows.reduce((s, r) => {
                              return s + (parseFloat(String(r[ec.saleAmt] || "0").replace(/,/g, "")) || 0);
                            }, 0);
                            return (
                              <div key={inv} style={{
                                background: C.surface,
                                border: `1px solid ${C.border}`,
                                borderRadius: 7,
                                overflow: "hidden",
                              }}>
                                {/* 전표 헤더 */}
                                <div style={{
                                  background: C.blueDim,
                                  borderBottom: `1px solid ${C.border}`,
                                  padding: "6px 12px",
                                  display: "flex",
                                  justifyContent: "space-between",
                                  alignItems: "center",
                                }}>
                                  <span style={{ fontSize: 11, color: C.blue, fontWeight: 700 }}>
                                    전표번호: {inv}
                                  </span>
                                  <span style={{ fontSize: 12, color: C.blue, fontWeight: 700 }}>
                                    소계: {fmt(invTotal)}
                                  </span>
                                </div>
                                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
                                  <thead>
                                    <tr style={{ background: C.borderLight }}>
                                      {["수주건명", "매출전표번호", "매출금액"].map(h => (
                                        <th key={h} style={{ padding: "6px 12px", textAlign: "left", color: C.textMuted, fontWeight: 600, whiteSpace: "nowrap" }}>{h}</th>
                                      ))}
                                    </tr>
                                  </thead>
                                  <tbody>
                                    {rows.map((er, idx) => (
                                      <tr key={idx} style={{ borderTop: `1px solid ${C.borderLight}` }}>
                                        <td style={{ padding: "7px 12px", fontSize: 11, color: C.textMuted }}>{String(er[ec.orderName] || "")}</td>
                                        <td style={{ padding: "7px 12px", fontFamily: "monospace", fontSize: 11 }}>{String(er[ec.invoiceNo] || "")}</td>
                                        <td style={{ padding: "7px 12px", textAlign: "right", fontWeight: 600 }}>{fmt(parseFloat(String(er[ec.saleAmt] || "0").replace(/,/g, "")) || 0)}</td>
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            );
                          })}
                          {/* 합계 */}
                          <div style={{
                            display: "flex",
                            justifyContent: "flex-end",
                            gap: 24,
                            padding: "8px 12px",
                            background: C.surface,
                            borderRadius: 7,
                            border: `1px solid ${C.border}`,
                            fontSize: 12,
                          }}>
                            <span style={{ color: C.textMuted }}>ERP 매출금액 합계</span>
                            <span style={{ fontWeight: 700 }}>{fmt(row._erpSaleAmt)}</span>
                            <span style={{ color: C.textMuted }}>× 1.1 =</span>
                            <span style={{ fontWeight: 700, color: row._diff === 0 ? C.green : C.orange }}>{fmt(row._erpVat)}</span>
                            <span style={{ color: C.textMuted }}>차이</span>
                            <span style={{ fontWeight: 700, color: row._diff === 0 ? C.textMuted : row._diff > 0 ? C.orange : C.red }}>
                              {row._diff === 0 ? "-" : fmt(row._diff)}
                            </span>
                          </div>
                        </div>
                      )}
                    </div>
                  </div>
                </div>
              );
            })()}

            {/* 하단 액션 */}
            <div style={{ display: "flex", justifyContent: "space-between", gap: 12 }}>
              <button
                onClick={() => {
                  setStep(1);
                  setMatched(null);
                  setNaverRows(null);
                  setErpRows(null);
                  setMismatchNote({});
                }}
                style={{
                  background: "transparent",
                  color: C.textMuted,
                  border: `1px solid ${C.border}`,
                  borderRadius: 8,
                  padding: "10px 20px",
                  cursor: "pointer",
                  fontSize: 13,
                }}
              >
                ← 처음으로
              </button>
              <button
                onClick={exportExcel}
                style={{
                  background: "linear-gradient(135deg, #03c75a, #00a847)",
                  color: "#fff",
                  border: "none",
                  borderRadius: 8,
                  padding: "10px 28px",
                  fontWeight: 700,
                  fontSize: 14,
                  cursor: "pointer",
                  display: "flex",
                  alignItems: "center",
                  gap: 8,
                }}
              >
                📥 엑셀 다운로드
              </button>
            </div>
          </>
        )}
      </div>

      {/* 컬럼 선택 모달 */}
      {colModal && (
        <div
          style={{
            position: "fixed",
            inset: 0,
            background: "#000a",
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            zIndex: 999,
          }}
          onClick={() => setColModal(null)}
        >
          <div
            style={{
              background: C.card,
              border: `1px solid ${C.border}`,
              borderRadius: 12,
              padding: 20,
              minWidth: 280,
              maxHeight: 400,
              overflowY: "auto",
            }}
            onClick={(e) => e.stopPropagation()}
          >
            <div style={{ fontWeight: 700, marginBottom: 12, fontSize: 14 }}>
              컬럼 선택
            </div>
            {colModal.options.map((opt) => (
              <div
                key={opt}
                style={{
                  padding: "8px 12px",
                  borderRadius: 6,
                  cursor: "pointer",
                  fontSize: 13,
                  color: C.text,
                  background:
                    (colModal.type === "naver"
                      ? naverCols[colModal.field]
                      : erpCols[colModal.field]) === opt
                      ? C.blueDim
                      : "transparent",
                }}
                onMouseEnter={(e) =>
                  (e.currentTarget.style.background = C.borderLight)
                }
                onMouseLeave={(e) =>
                  (e.currentTarget.style.background =
                    (colModal.type === "naver"
                      ? naverCols[colModal.field]
                      : erpCols[colModal.field]) === opt
                      ? C.blueDim
                      : "transparent")
                }
                onClick={() => confirmCol(opt)}
              >
                {opt}
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}
