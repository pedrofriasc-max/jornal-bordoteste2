import { useState, useRef } from "react";
import * as XLSX from "xlsx";
import mammoth from "mammoth";

const COLUMNS = [
  "Utilizador", "Data de inicio", "Hora inicio", "Data de fim",
  "Hora fim", "Equipa", "Produto", "Lote", "Ordem",
  "GTC", "GEA", "OEE", "TD (min)", "TD (%)", "Avarias"
];

const STATUS = { IDLE: "idle", READING: "reading", EXTRACTING: "extracting", DONE: "done", ERROR: "error" };

function Badge({ children, color = "#6366f1" }) {
  return (
    <span style={{
      background: `${color}22`, border: `1px solid ${color}55`,
      borderRadius: "4px", padding: "2px 8px", fontSize: "11px",
      color: color, fontFamily: "monospace", letterSpacing: "0.05em"
    }}>{children}</span>
  );
}

export default function App() {
  const [status, setStatus] = useState(STATUS.IDLE);
  const [rows, setRows] = useState([]);
  const [error, setError] = useState("");
  const [dragOver, setDragOver] = useState(false);
  const [currentFile, setCurrentFile] = useState(null);
  const [rawText, setRawText] = useState("");
  const fileRef = useRef();

  const processFile = async (file) => {
    if (!file || !file.name.endsWith(".docx")) {
      setError("Por favor carrega um ficheiro .docx");
      setStatus(STATUS.ERROR);
      return;
    }
    setCurrentFile(file.name);
    setStatus(STATUS.READING);
    setError("");

    try {
      // Read docx as text using mammoth
      const arrayBuffer = await file.arrayBuffer();
      const result = await mammoth.extractRawText({ arrayBuffer });
      const text = result.value;
      setRawText(text);

      setStatus(STATUS.EXTRACTING);

      // Call Claude to extract fields
      const response = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 1000,
          messages: [{
            role: "user",
            content: `Extrai os campos do seguinte texto de um Jornal de Bordo e devolve APENAS um objeto JSON válido, sem markdown nem texto extra.

Campos a extrair:
- Utilizador: nome do utilizador que inseriu o jornal (após "pelo utilizador")
- Data de inicio: só a data de início (formato DD/MM/AAAA)
- Hora inicio: só a hora de início (formato HH:MM)
- Data de fim: só a data de fim (formato DD/MM/AAAA)
- Hora fim: só a hora de fim (formato HH:MM)
- Equipa: valor após "Equipa:"
- Produto: valor após "Produto:" (código e nome completo)
- Lote: valor após "Lote:"
- Ordem: valor após "Ordem:" (só o número, sem o texto entre parênteses)
- GTC: valor numérico após "GTC:"
- GEA: valor numérico após "GEA:"
- OEE: valor após "OEE:" (com %)
- TD (min): valor numérico dos minutos após "TD:"
- TD (%): valor percentual após "TD:" entre parênteses (sem %)
- Avarias: texto completo de todas as avarias listadas

Texto:
${text}

Devolve APENAS o JSON, sem mais nada.`
          }]
        })
      });

      const data = await response.json();
      const txt = data.content?.[0]?.text || "";
      const clean = txt.replace(/```json|```/g, "").trim();
      const parsed = JSON.parse(clean);

      setRows(prev => [...prev, parsed]);
      setStatus(STATUS.DONE);
    } catch (e) {
      setError("Erro ao processar o ficheiro: " + e.message);
      setStatus(STATUS.ERROR);
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    setDragOver(false);
    const file = e.dataTransfer.files[0];
    if (file) processFile(file);
  };

  const handleFileInput = (e) => {
    const file = e.target.files[0];
    if (file) processFile(file);
    e.target.value = "";
  };

  const downloadExcel = () => {
    const wsData = [COLUMNS, ...rows.map(row => COLUMNS.map(col => row[col] ?? ""))];
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // Column widths
    ws["!cols"] = [
      { wch: 18 }, { wch: 14 }, { wch: 10 }, { wch: 14 }, { wch: 10 },
      { wch: 8 }, { wch: 40 }, { wch: 12 }, { wch: 16 },
      { wch: 8 }, { wch: 8 }, { wch: 8 }, { wch: 10 }, { wch: 8 }, { wch: 60 }
    ];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Jornal de Bordo");
    XLSX.writeFile(wb, "jornal_de_bordo.xlsx");
  };

  const removeRow = (idx) => setRows(prev => prev.filter((_, i) => i !== idx));
  const clearAll = () => { setRows([]); setStatus(STATUS.IDLE); setRawText(""); setCurrentFile(null); };

  const isProcessing = status === STATUS.READING || status === STATUS.EXTRACTING;

  return (
    <div style={{
      minHeight: "100vh",
      background: "linear-gradient(135deg, #0a0e1a 0%, #0d1224 60%, #0a1628 100%)",
      fontFamily: "'Segoe UI', system-ui, sans-serif",
      color: "#e2e8f0",
      padding: "28px 16px",
    }}>
      {/* Header */}
      <div style={{ maxWidth: "900px", margin: "0 auto 28px" }}>
        <div style={{ fontSize: "11px", letterSpacing: "0.4em", color: "#6366f1", textTransform: "uppercase", marginBottom: "6px" }}>
          Automação de Dados
        </div>
        <h1 style={{
          margin: 0, fontSize: "clamp(1.6rem, 4vw, 2.4rem)", fontWeight: "700",
          background: "linear-gradient(135deg, #818cf8 0%, #6366f1 50%, #34d399 100%)",
          WebkitBackgroundClip: "text", WebkitTextFillColor: "transparent",
          letterSpacing: "-0.03em", lineHeight: 1.1
        }}>
          Jornal de Bordo → Excel
        </h1>
        <p style={{ color: "#475569", fontSize: "14px", marginTop: "8px" }}>
          Carrega ficheiros Word e a IA extrai automaticamente os dados para Excel
        </p>
      </div>

      <div style={{ maxWidth: "900px", margin: "0 auto", display: "flex", flexDirection: "column", gap: "20px" }}>

        {/* Upload Zone */}
        <div
          onDragOver={e => { e.preventDefault(); setDragOver(true); }}
          onDragLeave={() => setDragOver(false)}
          onDrop={handleDrop}
          onClick={() => !isProcessing && fileRef.current?.click()}
          style={{
            border: `2px dashed ${dragOver ? "#6366f1" : isProcessing ? "#334155" : "rgba(99,102,241,0.35)"}`,
            borderRadius: "14px",
            padding: "36px 24px",
            textAlign: "center",
            cursor: isProcessing ? "default" : "pointer",
            background: dragOver ? "rgba(99,102,241,0.08)" : "rgba(255,255,255,0.02)",
            transition: "all 0.2s",
          }}
        >
          <input ref={fileRef} type="file" accept=".docx" onChange={handleFileInput} style={{ display: "none" }} />

          {isProcessing ? (
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: "14px" }}>
              <div style={{
                width: "44px", height: "44px", borderRadius: "50%",
                border: "3px solid rgba(99,102,241,0.2)",
                borderTop: "3px solid #6366f1",
                animation: "spin 0.8s linear infinite"
              }} />
              <div>
                <div style={{ fontSize: "15px", color: "#a5b4fc", fontWeight: "600" }}>
                  {status === STATUS.READING ? "A ler o documento..." : "IA a extrair os dados..."}
                </div>
                <div style={{ fontSize: "12px", color: "#475569", marginTop: "4px" }}>{currentFile}</div>
              </div>
            </div>
          ) : (
            <>
              <div style={{ fontSize: "40px", marginBottom: "12px" }}>📄</div>
              <div style={{ fontSize: "16px", fontWeight: "600", color: "#c7d2fe", marginBottom: "6px" }}>
                Arrasta o ficheiro Word aqui
              </div>
              <div style={{ fontSize: "13px", color: "#475569" }}>
                ou clica para selecionar · apenas <Badge>.docx</Badge>
              </div>
              {rows.length > 0 && (
                <div style={{ marginTop: "12px", fontSize: "12px", color: "#34d399" }}>
                  ✓ {rows.length} {rows.length === 1 ? "registo carregado" : "registos carregados"} · podes adicionar mais
                </div>
              )}
            </>
          )}
        </div>

        <style>{`@keyframes spin { to { transform: rotate(360deg); } }`}</style>

        {/* Error */}
        {status === STATUS.ERROR && (
          <div style={{
            background: "rgba(239,68,68,0.1)", border: "1px solid rgba(239,68,68,0.3)",
            borderRadius: "10px", padding: "14px 18px", color: "#fca5a5", fontSize: "14px"
          }}>
            ⚠️ {error}
          </div>
        )}

        {/* Results Table */}
        {rows.length > 0 && (
          <div style={{
            background: "rgba(255,255,255,0.02)",
            border: "1px solid rgba(255,255,255,0.07)",
            borderRadius: "14px", overflow: "hidden"
          }}>
            <div style={{
              padding: "16px 20px", borderBottom: "1px solid rgba(255,255,255,0.06)",
              display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: "10px"
            }}>
              <div>
                <span style={{ fontSize: "14px", fontWeight: "600", color: "#c7d2fe" }}>
                  Dados extraídos
                </span>
                <span style={{ marginLeft: "10px" }}>
                  <Badge color="#34d399">{rows.length} {rows.length === 1 ? "registo" : "registos"}</Badge>
                </span>
              </div>
              <div style={{ display: "flex", gap: "8px" }}>
                <button onClick={clearAll} style={{
                  background: "transparent", border: "1px solid rgba(255,255,255,0.1)",
                  borderRadius: "6px", padding: "6px 14px", color: "#64748b",
                  cursor: "pointer", fontSize: "12px"
                }}>Limpar tudo</button>
                <button onClick={downloadExcel} style={{
                  background: "linear-gradient(135deg, #059669, #047857)",
                  border: "none", borderRadius: "6px", padding: "8px 18px",
                  color: "white", cursor: "pointer", fontSize: "13px", fontWeight: "600",
                  display: "flex", alignItems: "center", gap: "6px"
                }}>
                  <span>⬇</span> Download Excel
                </button>
              </div>
            </div>

            {/* Cards per row */}
            <div style={{ padding: "16px", display: "flex", flexDirection: "column", gap: "12px" }}>
              {rows.map((row, idx) => (
                <div key={idx} style={{
                  background: "rgba(99,102,241,0.05)",
                  border: "1px solid rgba(99,102,241,0.15)",
                  borderRadius: "10px", padding: "16px",
                  position: "relative"
                }}>
                  <button onClick={() => removeRow(idx)} style={{
                    position: "absolute", top: "12px", right: "12px",
                    background: "transparent", border: "1px solid rgba(239,68,68,0.3)",
                    borderRadius: "4px", color: "#f87171", cursor: "pointer",
                    fontSize: "11px", padding: "2px 8px"
                  }}>remover</button>

                  <div style={{ fontSize: "13px", fontWeight: "700", color: "#a5b4fc", marginBottom: "12px" }}>
                    #{idx + 1} · {row["Utilizador"] || "—"} · {row["Data de inicio"] || "—"}
                  </div>

                  <div style={{
                    display: "grid",
                    gridTemplateColumns: "repeat(auto-fill, minmax(200px, 1fr))",
                    gap: "8px"
                  }}>
                    {COLUMNS.filter(c => c !== "Avarias").map(col => (
                      <div key={col} style={{
                        background: "rgba(0,0,0,0.2)", borderRadius: "6px", padding: "8px 10px"
                      }}>
                        <div style={{ fontSize: "10px", color: "#475569", letterSpacing: "0.08em", textTransform: "uppercase", marginBottom: "2px" }}>
                          {col}
                        </div>
                        <div style={{ fontSize: "13px", color: "#e2e8f0", fontWeight: "500", wordBreak: "break-word" }}>
                          {row[col] || <span style={{ color: "#334155" }}>—</span>}
                        </div>
                      </div>
                    ))}
                  </div>

                  {row["Avarias"] && (
                    <div style={{
                      marginTop: "10px", background: "rgba(251,191,36,0.05)",
                      border: "1px solid rgba(251,191,36,0.2)", borderRadius: "6px", padding: "10px 12px"
                    }}>
                      <div style={{ fontSize: "10px", color: "#92400e", letterSpacing: "0.08em", textTransform: "uppercase", marginBottom: "4px" }}>
                        Avarias
                      </div>
                      <div style={{ fontSize: "13px", color: "#fde68a", lineHeight: "1.5" }}>
                        {row["Avarias"]}
                      </div>
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>
        )}

        {/* How it works */}
        {rows.length === 0 && status === STATUS.IDLE && (
          <div style={{
            background: "rgba(255,255,255,0.02)", border: "1px solid rgba(255,255,255,0.06)",
            borderRadius: "12px", padding: "20px 24px"
          }}>
            <div style={{ fontSize: "11px", color: "#475569", letterSpacing: "0.2em", textTransform: "uppercase", marginBottom: "14px" }}>
              Como funciona
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: "10px" }}>
              {[
                ["1", "#6366f1", "Carrega o ficheiro .docx do Jornal de Bordo"],
                ["2", "#8b5cf6", "A IA lê o documento e identifica todos os campos automaticamente"],
                ["3", "#34d399", "Os dados aparecem numa tabela para revisão"],
                ["4", "#059669", "Clica em Download Excel para guardar o ficheiro .xlsx"],
              ].map(([n, color, text]) => (
                <div key={n} style={{ display: "flex", alignItems: "center", gap: "12px" }}>
                  <div style={{
                    width: "24px", height: "24px", borderRadius: "50%", flexShrink: 0,
                    background: `${color}22`, border: `1px solid ${color}55`,
                    display: "flex", alignItems: "center", justifyContent: "center",
                    fontSize: "11px", color, fontWeight: "700"
                  }}>{n}</div>
                  <div style={{ fontSize: "13px", color: "#94a3b8" }}>{text}</div>
                </div>
              ))}
            </div>
            <div style={{ marginTop: "16px", padding: "10px 14px", background: "rgba(99,102,241,0.08)", borderRadius: "8px", fontSize: "12px", color: "#6366f1" }}>
              💡 Podes carregar vários ficheiros seguidos — cada um adiciona uma linha ao Excel final
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
