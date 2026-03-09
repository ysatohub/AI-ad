import { useState, useCallback, useRef, useEffect } from "react";

const MODEL = "claude-sonnet-4-20250514";

// ── utils ──────────────────────────────────────────────────────────────────
// Resize + compress image to max 1200px, JPEG quality 0.85 before API call
function compressImage(file) {
  return new Promise((res, rej) => {
    const reader = new FileReader();
    reader.onerror = rej;
    reader.onload = (e) => {
      const img = new Image();
      img.onerror = rej;
      img.onload = () => {
        const MAX = 1200;
        let w = img.width, h = img.height;
        if (w > MAX || h > MAX) {
          if (w > h) { h = Math.round(h * MAX / w); w = MAX; }
          else { w = Math.round(w * MAX / h); h = MAX; }
        }
        const canvas = document.createElement("canvas");
        canvas.width = w; canvas.height = h;
        canvas.getContext("2d").drawImage(img, 0, 0, w, h);
        const dataUrl = canvas.toDataURL("image/jpeg", 0.85);
        res({ base64: dataUrl.split(",")[1], mimeType: "image/jpeg", preview: dataUrl });
      };
      img.src = e.target.result;
    };
    reader.readAsDataURL(file);
  });
}

function fmt(v, type = "num") {
  if (v == null || v === "" || v === "-" || (typeof v === "number" && isNaN(v))) return "—";
  if (type === "pct") return (parseFloat(v) * 100).toFixed(2) + "%";
  if (type === "yen") return "¥" + Number(v).toLocaleString();
  if (type === "num") return Number(v).toLocaleString();
  return v;
}

function gradeColor(val, col) {
  if (val == null || val === "" || val === "-") return "#94a3b8";
  const n = parseFloat(val);
  if (isNaN(n)) return "#94a3b8";
  if (col === "ctr") return n >= 0.03 ? "#22c55e" : n >= 0.015 ? "#f59e0b" : "#ef4444";
  if (col === "cvr") return n >= 0.02 ? "#22c55e" : n >= 0.01 ? "#f59e0b" : "#ef4444";
  return "#94a3b8";
}

function extractGrade(analysisText) {
  const m = analysisText.match(/総合評価[：:]\s*([SABCD])/);
  return m ? m[1] : null;
}

const GRADE_COLOR = { S: "#a855f7", A: "#22c55e", B: "#3b82f6", C: "#f59e0b", D: "#ef4444" };

// ── xlsx helpers ──────────────────────────────────────────────────────────
function parseXLSX(buffer) {
  const wb = window.XLSX.read(buffer, { type: "array" });
  const results = {};
  for (const name of wb.SheetNames) {
    results[name] = window.XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: "" });
  }
  return results;
}

function extractCRData(sheets) {
  const raw = sheets["CRデータ"] || sheets[Object.keys(sheets)[0]];
  let hi = raw.findIndex(r => r.some(c => String(c).includes("CR名") || String(c).includes("imp")));
  if (hi === -1) hi = 0;
  const headers = raw[hi].map(h => String(h).trim());
  const rows = [];
  for (let i = hi + 1; i < raw.length; i++) {
    const obj = {};
    headers.forEach((h, j) => { obj[h] = raw[i][j] ?? ""; });
    const crName = String(obj["CR名"]).trim();
    if (crName && crName.toLowerCase().startsWith("meta") && obj["imp"]) rows.push(obj);
  }
  return rows;
}

// ── components ────────────────────────────────────────────────────────────
function Pill({ label, value, type, col }) {
  const display = fmt(value, type);
  if (display === "—") return null;
  const color = col ? gradeColor(value, col) : "#64748b";
  return (
    <span style={{
      display: "inline-flex", gap: 3, alignItems: "center",
      padding: "1px 7px", borderRadius: 12, fontSize: 10, fontWeight: 700,
      background: color + "18", color, border: `1px solid ${color}40`,
      marginRight: 3, marginBottom: 2, whiteSpace: "nowrap",
    }}>
      <span style={{ opacity: 0.65, fontWeight: 400 }}>{label}</span>{display}
    </span>
  );
}

function Spinner({ small }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 6, color: "#94a3b8", fontSize: small ? 11 : 13 }}>
      <div style={{
        width: small ? 12 : 16, height: small ? 12 : 16,
        border: "2px solid #1e293b", borderTopColor: "#6366f1",
        borderRadius: "50%", animation: "spin 0.7s linear infinite", flexShrink: 0,
      }} />
      {small ? "分析中" : "AI分析中..."}
    </div>
  );
}

function AnalysisText({ text }) {
  const parts = text.split(/(\*\*[^*]+\*\*)/g);
  return (
    <div style={{ fontSize: 12, lineHeight: 1.8, color: "#cbd5e1", whiteSpace: "pre-wrap" }}>
      {parts.map((p, i) =>
        p.startsWith("**")
          ? <strong key={i} style={{ color: "#e2e8f0", fontWeight: 700 }}>{p.slice(2, -2)}</strong>
          : p
      )}
    </div>
  );
}


// ── main app ──────────────────────────────────────────────────────────────
export default function App() {
  const [crRows, setCrRows] = useState([]);
  const [banners, setBanners] = useState([]);
  const [globalAnalysis, setGlobalAnalysis] = useState("");
  const [globalLoading, setGlobalLoading] = useState(false);
  const [xlsxLoaded, setXlsxLoaded] = useState(false);
  const [dragImg, setDragImg] = useState(false);
  const [dragXlsx, setDragXlsx] = useState(false);
  const [activeTab, setActiveTab] = useState("table");
  const [expandedIdx, setExpandedIdx] = useState(null);
  const [htmlOutput, setHtmlOutput] = useState("");
  const [apiKey, setApiKey] = useState(localStorage.getItem("anthropic_key") || "");
  const [libsReady, setLibsReady] = useState({ xlsx: !!window.XLSX, pdf: true });
  const fileInputRef = useRef();

  useEffect(() => {
    const load = (src, key) => new Promise(res => {
      if (key === "xlsx" && window.XLSX) { res(); return; }
      if (key === "pdf" && window.jspdf) { res(); return; }
      const s = document.createElement("script");
      s.src = src;
      s.onload = res;
      document.head.appendChild(s);
    });
    load("https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js", "xlsx")
      .then(() => setLibsReady({ xlsx: true, pdf: true }));
  }, []);

  const handleXLSX = async (file) => {
    if (!libsReady.xlsx) return;
    const buf = await file.arrayBuffer();
    const rows = extractCRData(parseXLSX(new Uint8Array(buf)));
    setCrRows(rows);
    setXlsxLoaded(true);
  };

  const addImages = useCallback(async (files) => {
    const newBanners = await Promise.all(Array.from(files).map(async (file) => {
      const { base64, mimeType, preview } = await compressImage(file);
      const name = file.name;
      const metrics = crRows.find(r => {
        const link = String(r["CRリンク"] || "").toLowerCase().trim();
        const fn = name.toLowerCase().trim();
        // Strict: only match if CRリンク exactly equals the filename
        return link === fn;
      }) || null;
      return { name, preview, base64, mimeType, metrics, analysis: "", loading: false };
    }));
    setBanners(prev => [...prev, ...newBanners]);
    setActiveTab("table");
  }, [crRows]);

  const analyzeSingle = async (idx) => {
    setBanners(prev => prev.map((x, i) => i === idx ? { ...x, loading: true, analysis: "" } : x));
    const b = banners[idx];
    const m = b.metrics;
    const metricsText = m
      ? `広告パフォーマンスデータ:\n  配信状態: ${String(m["配信"] || "").toUpperCase() === "ON" ? "配信中(ON)" : "停止中(OFF)"}\n  IMP: ${fmt(m.imp)} / クリック: ${fmt(m.click)} / CTR: ${fmt(m.ctr, "pct")}\n  コスト: ${fmt(m.cost, "yen")} / CPC: ${fmt(m.cpc, "yen")} / CPM: ${fmt(m.cpm, "yen")}\n  CV(広告): ${fmt(m["cv(広告)"])} / CV(実数): ${fmt(m["cv(実数)"])} / CVR: ${fmt(m.cvr, "pct")}\n  有効リード: ${fmt(m["有効リード"])} / アポ: ${fmt(m["アポ"])} / 受注: ${fmt(m["受注"])}\n  広告メモ: ${m["広告メモ（アドケイト記載）仮説など"] || "なし"}`
      : "（XLSXデータとのマッチングなし）";
    const isOn = m && String(m["配信"] || "").toUpperCase() === "ON";
    const prompt = `あなたはウェブ広告の専門家です。この広告バナー画像を分析してください。\n${metricsText}\n\n【背景】現在はさまざまなバナーを試験的に配信し、どのようなデザイン・訴求が効果的かを実験している段階です。\n\n以下の観点で日本語で分析してください：\n1. **ビジュアル要素の評価**（色彩、レイアウト、テキスト量、視線誘導、訴求内容）\n2. **パフォーマンスの考察**（${isOn ? "現在配信中。" : "現在停止中。"}数値をもとに、このバナーが効果的/非効果的だった理由の仮説）\n3. **次のバナーへの提案**（このバナーの結果を踏まえて、今後試すべきデザイン・コピー・訴求の方向性を具体的に3点）\n4. **総合評価**: S/A/B/C/D で評価し一言で理由を述べる\n\n簡潔・実用的に答えてください。`;
    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST", headers: { "Content-Type": "application/json", "x-api-key": apiKey, "anthropic-version": "2023-06-01" },
        body: JSON.stringify({ model: MODEL, max_tokens: 2000, messages: [{ role: "user", content: [
          { type: "image", source: { type: "base64", media_type: b.mimeType, data: b.base64 } },
          { type: "text", text: prompt },
        ]}] }),
      });
      const data = await res.json();
      if (data.error) throw new Error(data.error.message || JSON.stringify(data.error));
      if (!data.content || !data.content.length) throw new Error("APIからの応答が空です: " + JSON.stringify(data));
      const text = data.content.map(c => c.text || "").join("");
      setBanners(prev => prev.map((x, i) => i === idx ? { ...x, loading: false, analysis: text } : x));
    } catch (err) {
      const msg = "⚠️ 分析エラー: " + (err.message || String(err));
      setBanners(prev => prev.map((x, i) => i === idx ? { ...x, loading: false, analysis: msg } : x));
    }
  };

  const analyzeAll = async () => {
    for (let i = 0; i < banners.length; i++) await analyzeSingle(i);
    setGlobalLoading(true);
    setGlobalAnalysis("");
    setActiveTab("global");
    const summaries = banners.map(b => {
      const m = b.metrics;
      return m
        ? `【${b.name}】IMP:${fmt(m.imp)} CTR:${fmt(m.ctr,"pct")} Cost:${fmt(m.cost,"yen")} CV:${fmt(m["cv(実数)"])} 有効L:${fmt(m["有効リード"])} アポ:${fmt(m["アポ"])} 受注:${fmt(m["受注"])}`
        : `【${b.name}】データなし`;
    }).join("\n");
    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST", headers: { "Content-Type": "application/json", "x-api-key": apiKey, "anthropic-version": "2023-06-01" },
        body: JSON.stringify({ model: MODEL, max_tokens: 2000, messages: [{ role: "user", content: `以下は試験配信中の広告バナー群のパフォーマンスデータです。現在はどのようなデザイン・訴求が効果的かを実験している段階です。\n\n${summaries}\n\n以下の観点で分析してください：\n1. **効果が高かったバナーの特徴**（デザイン・訴求・数値の観点から）\n2. **効果が低かったバナーから学べること**\n3. **バナー全体から見えてきたパターン・仮説**\n4. **今後制作すべきバナーの方向性**（具体的なデザイン案・コピー案・訴求軸を3〜5つ提案）\n5. **次に優先して試すべきA/Bテスト案**\n\n日本語で簡潔にまとめてください。` }] }),
      });
      const data = await res.json();
      setGlobalAnalysis(data.content?.map(c => c.text || "").join("") || "");
    } catch { setGlobalAnalysis("比較分析に失敗しました"); }
    setGlobalLoading(false);
  };

  const generateHTML = () => {
    const GRADE_HEX = { S: "#a855f7", A: "#22c55e", B: "#3b82f6", C: "#f59e0b", D: "#ef4444" };
    const fmtH = (v, type = "num") => {
      if (v == null || v === "" || v === "-" || (typeof v === "number" && isNaN(v))) return "—";
      if (type === "pct") return (parseFloat(v) * 100).toFixed(2) + "%";
      if (type === "yen") return "¥" + Number(v).toLocaleString();
      return Number(v).toLocaleString();
    };
    const boldify = (t) => t.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>").replace(/\n/g, "<br>");
    const cards = banners.map(b => {
      const m = b.metrics;
      const grade = b.analysis ? (b.analysis.match(/総合評価[：:]\s*([SABCD])/) || [])[1] : null;
      const gc = GRADE_HEX[grade] || "#94a3b8";
      const isOn = m && String(m["配信"] || "").toUpperCase() === "ON";
      const pills = m ? [
        fmtH(m.imp)+" IMP", fmtH(m.click)+" クリック", fmtH(m.ctr,"pct")+" CTR",
        fmtH(m.cost,"yen")+" コスト", fmtH(m["cv(実数)"])+" CV",
        fmtH(m["有効リード"])+" 有効L", fmtH(m["アポ"])+" アポ", fmtH(m["受注"])+" 受注",
        isOn ? "● 配信中" : "○ 停止中"
      ].map(p => `<span class="pill">${p}</span>`).join("") : "<em>データなし</em>";
      return `<div class="card">
        <div class="card-head">
          <img src="${b.preview}" class="bimg"/>
          <div>
            <div class="crname">${m ? String(m["CR名"]||b.name) : b.name}</div>
            <div class="fname">${b.name}</div>
            ${grade ? `<span class="grade" style="color:${gc};border-color:${gc}55;background:${gc}18">${grade}</span>` : ""}
            <div class="pills">${pills}</div>
          </div>
        </div>
        ${b.analysis ? `<div class="analysis">${boldify(b.analysis)}</div>` : "<p style='color:#94a3b8'>未分析</p>"}
      </div>`;
    }).join("");
    const globalSec = globalAnalysis
      ? `<h2>📈 全体比較・総合分析</h2><div class="analysis">${boldify(globalAnalysis)}</div>` : "";
    return `<!DOCTYPE html><html lang="ja"><head><meta charset="UTF-8">
<title>広告バナー AI分析レポート</title>
<style>
body{font-family:"Hiragino Kaku Gothic ProN","Noto Sans JP",sans-serif;background:#f8fafc;color:#1e293b;margin:0;padding:24px}
h1{font-size:22px;margin:0 0 4px}h2{font-size:16px;border-left:4px solid #6366f1;padding-left:10px}
.card{background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:20px;margin-bottom:20px;box-shadow:0 1px 4px rgba(0,0,0,.06)}
.card-head{display:flex;gap:16px;margin-bottom:14px}.bimg{width:150px;height:90px;object-fit:contain;background:#f1f5f9;border-radius:8px;border:1px solid #e2e8f0;flex-shrink:0}
.crname{font-size:15px;font-weight:700;margin-bottom:2px}.fname{font-size:11px;color:#94a3b8;margin-bottom:6px}
.grade{display:inline-block;padding:2px 10px;border-radius:20px;font-weight:800;font-size:13px;border:1px solid;margin-bottom:6px}
.pills{display:flex;flex-wrap:wrap;gap:4px}.pill{padding:2px 8px;border-radius:12px;font-size:11px;background:#f1f5f9;border:1px solid #e2e8f0;color:#475569}
.analysis{font-size:13px;line-height:1.85;background:#f8fafc;border-radius:8px;padding:14px;border:1px solid #e2e8f0;white-space:pre-wrap}
</style></head><body>
<h1>広告バナー AI分析レポート</h1>
<p style="color:#64748b;font-size:13px;margin-bottom:24px">生成日時: ${now} ｜ バナー数: ${banners.length}件</p>
${cards}${globalSec}
</body></html>`;
  };

  const hasImages = banners.length > 0;
  const now = new Date().toLocaleString("ja-JP");

  return (
    <div style={{ minHeight: "100vh", background: "#070b14", fontFamily: "'Hiragino Kaku Gothic ProN','Noto Sans JP',sans-serif", color: "#e2e8f0" }}>
      <style>{`
        @keyframes spin { to { transform: rotate(360deg); } }
        * { box-sizing: border-box; }
        ::-webkit-scrollbar { width: 5px; height: 5px; }
        ::-webkit-scrollbar-track { background: #0f1629; }
        ::-webkit-scrollbar-thumb { background: #334155; border-radius: 3px; }
        @media print {
          body { background: #fff !important; color: #000 !important; }
          .no-print { display: none !important; }
          table { border-collapse: collapse; width: 100%; }
          td, th { border: 1px solid #ccc; padding: 6px 8px; font-size: 11px; color: #000 !important; background: #fff !important; }
          img { max-width: 120px; max-height: 80px; object-fit: contain; }
          div, span { color: #000 !important; background: transparent !important; border-color: #ccc !important; box-shadow: none !important; }
          h1, h2, h3 { color: #000 !important; }
          [style*="background"] { background: transparent !important; }
        }
      `}</style>

      {/* ── Header ── */}
      <div style={{ padding: "16px 28px", borderBottom: "1px solid #1e293b", background: "#0a0f1e", display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 12, className: "no-print" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{ width: 38, height: 38, borderRadius: 10, background: "linear-gradient(135deg,#6366f1,#8b5cf6)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18, boxShadow: "0 0 16px #6366f166" }}>📊</div>
          <div>
            <h1 style={{ margin: 0, fontSize: 18, fontWeight: 800 }}>広告バナー AI分析ツール</h1>
            <p style={{ margin: 0, fontSize: 11, color: "#64748b" }}>デイリーレポート(.xlsx) × バナー画像 → AI分析 → HTMLで保存</p>
          </div>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <input
            type="password"
            placeholder="Anthropic APIキーを入力..."
            value={apiKey}
            onChange={e => { setApiKey(e.target.value); localStorage.setItem("anthropic_key", e.target.value); }}
            style={{ padding: "8px 12px", background: "#0f1629", border: "1px solid #334155", borderRadius: 8, color: "#e2e8f0", fontSize: 12, width: 240, outline: "none" }}
          />
          {apiKey && <span style={{ color: "#22c55e", fontSize: 11 }}>✓ キー設定済み</span>}
        </div>
        {hasImages && (
          <button
            onClick={() => setHtmlOutput(h => h ? "" : generateHTML())}
            style={{ display: "flex", alignItems: "center", gap: 7, padding: "9px 18px", background: "#1e293b", border: "1px solid #334155", borderRadius: 10, color: "#e2e8f0", fontSize: 13, fontWeight: 600, cursor: "pointer" }}
          >
            <span style={{ fontSize: 16 }}>📋</span> HTMLをコピー
          </button>
        )}
      </div>

      <div style={{ maxWidth: 1280, margin: "0 auto", padding: "22px 22px 60px" }}>

        {/* ── Upload row ── */}
        <div style={{ display: "flex", gap: 12, marginBottom: 22, flexWrap: "wrap" }}>
          <label
            onDragOver={e => { e.preventDefault(); setDragXlsx(true); }}
            onDragLeave={() => setDragXlsx(false)}
            onDrop={e => { e.preventDefault(); setDragXlsx(false); e.dataTransfer.files[0] && handleXLSX(e.dataTransfer.files[0]); }}
            style={{
              flex: "1 1 220px", minHeight: 88, border: `2px dashed ${xlsxLoaded ? "#22c55e55" : dragXlsx ? "#6366f1" : "#1e293b"}`,
              borderRadius: 12, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
              gap: 4, cursor: "pointer", background: xlsxLoaded ? "#052e1618" : dragXlsx ? "#6366f10e" : "#0b1120", transition: "all 0.2s",
            }}>
            <div style={{ fontSize: 22 }}>{xlsxLoaded ? "✅" : "📋"}</div>
            <div style={{ fontSize: 12, fontWeight: 600, color: xlsxLoaded ? "#86efac" : dragXlsx ? "#a5b4fc" : "#64748b" }}>
              {xlsxLoaded ? `${crRows.length}件のCRデータ読み込み済み` : dragXlsx ? "ここにドロップ！" : "デイリーレポート(.xlsx)をアップロード"}
            </div>
            {!xlsxLoaded && <div style={{ fontSize: 10, color: "#334155" }}>クリックまたはドラッグ＆ドロップ</div>}
            <input type="file" accept=".xlsx,.xls" onChange={e => e.target.files[0] && handleXLSX(e.target.files[0])} style={{ display: "none" }} />
          </label>

          <label
            onDragOver={e => { e.preventDefault(); setDragImg(true); }}
            onDragLeave={() => setDragImg(false)}
            onDrop={e => { e.preventDefault(); setDragImg(false); addImages(e.dataTransfer.files); }}
            style={{
              flex: "1 1 220px", minHeight: 88, border: `2px dashed ${dragImg ? "#6366f1" : "#1e293b"}`,
              borderRadius: 12, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
              gap: 4, cursor: "pointer", background: dragImg ? "#6366f10e" : "#0b1120", transition: "all 0.2s",
            }}>
            <div style={{ fontSize: 22 }}>🖼️</div>
            <div style={{ fontSize: 12, fontWeight: 600, color: dragImg ? "#a5b4fc" : "#64748b" }}>{dragImg ? "ここにドロップ！" : "バナー画像をアップロード（複数可）"}</div>
            {!hasImages && <div style={{ fontSize: 10, color: "#334155" }}>クリックまたはドラッグ＆ドロップ</div>}
            {hasImages && <div style={{ fontSize: 11, color: "#a5b4fc" }}>{banners.length}枚追加済み</div>}
            <input ref={fileInputRef} type="file" accept="image/*" multiple onChange={e => addImages(e.target.files)} style={{ display: "none" }} />
          </label>

          {hasImages && (
            <button onClick={analyzeAll} disabled={globalLoading} style={{
              flex: "0 0 auto", alignSelf: "center",
              padding: "12px 24px", background: "linear-gradient(135deg,#6366f1,#8b5cf6)",
              border: "none", borderRadius: 10, color: "#fff", fontSize: 13, fontWeight: 700,
              cursor: globalLoading ? "not-allowed" : "pointer", boxShadow: "0 0 18px #6366f144",
            }}>
              {globalLoading ? "⏳ 分析中..." : "🚀 全バナーを分析"}
            </button>
          )}
        </div>

        {/* ── Tabs ── */}
        {hasImages && (
          <div style={{ display: "flex", gap: 2, marginBottom: 16, borderBottom: "1px solid #1e293b" }}>
            {[["table","📊 一覧 + 画像"], ["global","🌐 総合分析"]].map(([id, label]) => (
              <button key={id} onClick={() => setActiveTab(id)} style={{
                padding: "7px 16px", background: "none", border: "none", cursor: "pointer",
                fontSize: 12, fontWeight: activeTab === id ? 700 : 400,
                color: activeTab === id ? "#a5b4fc" : "#64748b",
                borderBottom: activeTab === id ? "2px solid #6366f1" : "2px solid transparent",
              }}>{label}</button>
            ))}
          </div>
        )}

        {/* ── Table + Image view ── */}
        {activeTab === "table" && hasImages && (
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
              <thead>
                <tr style={{ background: "#0b1120", borderBottom: "1px solid #1e293b" }}>
                  {["バナー画像", "CR名 / ファイル", "パフォーマンス指標", "AI分析 / アクション"].map(h => (
                    <th key={h} style={{ padding: "10px 14px", textAlign: "left", color: "#64748b", fontWeight: 600, fontSize: 11, whiteSpace: "nowrap" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {banners.map((b, idx) => {
                  const m = b.metrics;
                  const grade = b.analysis ? extractGrade(b.analysis) : null;
                  const isExpanded = expandedIdx === idx;
                  return [
                    <tr key={`row-${idx}`} style={{ borderBottom: "1px solid #0f1629", background: idx % 2 === 0 ? "#090e1c" : "#0b1224", verticalAlign: "top" }}>
                      {/* image */}
                      <td style={{ padding: "10px 12px", width: 130 }}>
                        <img
                          src={b.preview}
                          alt={b.name}
                          style={{ width: 120, height: 72, objectFit: "contain", background: "#070b14", borderRadius: 6, display: "block", border: "1px solid #1e293b" }}
                        />
                      </td>
                      {/* name */}
                      <td style={{ padding: "10px 12px", width: 150, verticalAlign: "middle" }}>
                        <div style={{ fontWeight: 600, color: "#e2e8f0", marginBottom: 4, wordBreak: "break-all", fontSize: 12 }}>
                          {m ? String(m["CR名"] || b.name) : b.name}
                        </div>
                        <div style={{ fontSize: 10, color: "#475569", marginBottom: 4 }}>{b.name}</div>
                        <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                          {m
                            ? <span style={{ fontSize: 10, color: "#22c55e", background: "#22c55e18", padding: "1px 6px", borderRadius: 10, border: "1px solid #22c55e30" }}>✓ マッチ</span>
                            : <span style={{ fontSize: 10, color: "#f59e0b", background: "#f59e0b18", padding: "1px 6px", borderRadius: 10, border: "1px solid #f59e0b30" }}>未マッチ</span>}
                          {m && (
                            String(m["配信"] || "").toUpperCase() === "ON"
                              ? <span style={{ fontSize: 10, color: "#38bdf8", background: "#38bdf818", padding: "1px 6px", borderRadius: 10, border: "1px solid #38bdf830", fontWeight: 700 }}>● 配信中</span>
                              : <span style={{ fontSize: 10, color: "#475569", background: "#47556918", padding: "1px 6px", borderRadius: 10, border: "1px solid #47556930" }}>○ 停止中</span>
                          )}
                        </div>
                      </td>
                      {/* metrics */}
                      <td style={{ padding: "10px 12px", verticalAlign: "middle" }}>
                        {m ? (
                          <div>
                            <Pill label="IMP " value={m.imp} />
                            <Pill label="クリック " value={m.click} />
                            <Pill label="CTR " value={m.ctr} type="pct" col="ctr" />
                            <Pill label="コスト " value={m.cost} type="yen" />
                            <Pill label="CPC " value={m.cpc} type="yen" />
                            <Pill label="CV " value={m["cv(実数)"]} />
                            <Pill label="有効L " value={m["有効リード"]} />
                            <Pill label="アポ " value={m["アポ"]} />
                            <Pill label="受注 " value={m["受注"]} />
                          </div>
                        ) : <span style={{ color: "#334155", fontSize: 11 }}>データなし</span>}
                      </td>
                      {/* analysis col */}
                      <td style={{ padding: "10px 12px", verticalAlign: "middle", minWidth: 200 }}>
                        <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                          {grade && (
                            <span style={{
                              width: 28, height: 28, borderRadius: "50%", display: "inline-flex", alignItems: "center", justifyContent: "center",
                              background: (GRADE_COLOR[grade] || "#64748b") + "22", color: GRADE_COLOR[grade] || "#64748b",
                              border: `2px solid ${(GRADE_COLOR[grade] || "#64748b")}55`, fontWeight: 800, fontSize: 13,
                            }}>{grade}</span>
                          )}
                          {b.loading
                            ? <Spinner small />
                            : b.analysis
                              ? <button onClick={() => setExpandedIdx(isExpanded ? null : idx)} style={{ background: "#6366f122", border: "1px solid #6366f144", borderRadius: 6, color: "#a5b4fc", fontSize: 11, padding: "4px 10px", cursor: "pointer", fontWeight: 600 }}>
                                  {isExpanded ? "▲ 閉じる" : "▼ 分析を見る"}
                                </button>
                              : <button onClick={() => analyzeSingle(idx)} style={{ background: "#6366f122", border: "1px solid #6366f144", borderRadius: 6, color: "#a5b4fc", fontSize: 11, padding: "4px 10px", cursor: "pointer", fontWeight: 600 }}>
                                  🔍 分析
                                </button>}
                          <button onClick={() => setBanners(p => p.filter((_,i) => i !== idx))} style={{ background: "none", border: "none", color: "#334155", cursor: "pointer", fontSize: 14, padding: 2 }}>✕</button>
                        </div>
                      </td>
                    </tr>,
                    isExpanded && b.analysis && (
                      <tr key={`exp-${idx}`} style={{ background: "#060a14", borderBottom: "1px solid #0f1629" }}>
                        <td colSpan={4} style={{ padding: "14px 16px 16px 16px" }}>
                          <div style={{ display: "flex", gap: 16, alignItems: "flex-start" }}>
                            <img src={b.preview} alt="" style={{ width: 160, height: 100, objectFit: "contain", background: "#070b14", borderRadius: 8, border: "1px solid #1e293b", flexShrink: 0 }} />
                            <div style={{ flex: 1, background: "#0b1224", borderRadius: 10, padding: "12px 14px", border: "1px solid #1e293b" }}>
                              <AnalysisText text={b.analysis} />
                            </div>
                          </div>
                        </td>
                      </tr>
                    ),
                  ];
                })}
              </tbody>
            </table>
          </div>
        )}

        {/* ── Global analysis ── */}
        {activeTab === "global" && (
          <div style={{ background: "#0b1224", border: "1px solid #6366f133", borderRadius: 14, padding: 24 }}>
            <h3 style={{ margin: "0 0 14px", fontSize: 15, color: "#a5b4fc" }}>📈 全体比較・総合分析</h3>
            {globalLoading && <Spinner />}
            {globalAnalysis
              ? <AnalysisText text={globalAnalysis} />
              : !globalLoading && <div style={{ color: "#334155", fontSize: 13 }}>「全バナーを分析」ボタンを押すと、ここに総合分析が表示されます。</div>}
          </div>
        )}

        {/* ── Export panel ── */}
        {htmlOutput && (
          <div style={{ marginTop: 24, background: "#0b1224", border: "1px solid #6366f133", borderRadius: 14, padding: 20 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
              <div>
                <div style={{ fontSize: 14, fontWeight: 700, color: "#a5b4fc", marginBottom: 4 }}>📋 HTMLレポートをコピーして保存</div>
                <div style={{ fontSize: 12, color: "#64748b" }}>下のテキストを全選択（Ctrl+A / Cmd+A）→ コピー → メモ帳に貼り付けて <strong style={{color:"#e2e8f0"}}>report.html</strong> で保存 → ブラウザで開く</div>
              </div>
              <button onClick={() => setHtmlOutput("")} style={{ background: "none", border: "none", color: "#475569", cursor: "pointer", fontSize: 18, padding: 4 }}>✕</button>
            </div>
            <textarea
              readOnly
              value={htmlOutput}
              onClick={e => e.target.select()}
              style={{
                width: "100%", height: 200, background: "#060a14", border: "1px solid #1e293b",
                borderRadius: 8, color: "#94a3b8", fontSize: 11, fontFamily: "monospace",
                padding: 12, resize: "vertical", boxSizing: "border-box", lineHeight: 1.5,
              }}
            />
            <div style={{ marginTop: 8, fontSize: 11, color: "#475569" }}>
              💡 テキストエリアをクリックすると全選択されます
            </div>
          </div>
        )}

        {/* ── Empty state ── */}
        {!hasImages && (
          <div style={{ textAlign: "center", padding: "80px 0", color: "#1e293b" }}>
            <div style={{ fontSize: 52, marginBottom: 14 }}>🖼️</div>
            <div style={{ fontSize: 15, color: "#334155" }}>XLSXとバナー画像をアップロードして分析をはじめましょう</div>
            <div style={{ fontSize: 11, marginTop: 6, color: "#1e293b" }}>CRリンク列のファイル名と画像ファイル名が一致すると自動マッチングされます</div>
          </div>
        )}
      </div>
    </div>
  );
}
