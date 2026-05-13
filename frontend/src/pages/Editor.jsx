import { useEffect, useMemo, useRef, useState } from "react";
import { Link, useLocation, useParams } from "react-router-dom";

const apiBase =
  (import.meta.env.VITE_API_URL || "").replace(/\/$/, "") || "";

function absPreview(path) {
  if (!path.startsWith("/")) return `${apiBase}/${path}`;
  return `${apiBase}${path}`;
}

export default function Editor() {
  const { sessionId } = useParams();
  const location = useLocation();
  const bottomRef = useRef(null);

  const initialPreviews = location.state?.previews ?? [];

  const [messages, setMessages] = useState(() => [
    {
      role: "assistant",
      text: "你好，我可以帮你修改文字内容、字体颜色和幻灯片背景色。直接告诉我你想怎么改。",
    },
  ]);
  const [input, setInput] = useState("");
  const [previews, setPreviews] = useState(initialPreviews);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages, loading]);

  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const res = await fetch(`${apiBase}/preview-index/${sessionId}`);
        if (!res.ok) return;
        const data = await res.json();
        if (!cancelled && Array.isArray(data.previews) && data.previews.length) {
          setPreviews(data.previews);
        }
      } catch {
        /* ignore */
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [sessionId]);

  const downloadHref = useMemo(
    () => `${apiBase}/download/${sessionId}`,
    [sessionId]
  );

  async function send() {
    const text = input.trim();
    if (!text || loading) return;
    setInput("");
    setError("");
    setMessages((m) => [...m, { role: "user", text }]);
    setLoading(true);
    try {
      const res = await fetch(`${apiBase}/chat`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ session_id: sessionId, message: text }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(
          typeof data.detail === "string"
            ? data.detail
            : JSON.stringify(data.detail) || res.statusText
        );
      }
      setMessages((m) => [
        ...m,
        { role: "assistant", text: data.reply || "（空回复）" },
      ]);
      if (Array.isArray(data.previews)) {
        setPreviews(data.previews);
      }
    } catch (e) {
      setError(e.message || String(e));
      setMessages((m) => [
        ...m,
        {
          role: "assistant",
          text: `请求失败：${e.message || e}`,
        },
      ]);
    } finally {
      setLoading(false);
    }
  }

  return (
    <div style={{ height: "100vh", display: "flex", flexDirection: "column" }}>
      <header
        style={{
          display: "flex",
          alignItems: "center",
          justifyContent: "space-between",
          padding: "10px 16px",
          background: "#fff",
          borderBottom: "1px solid #e5e7eb",
          gap: 12,
        }}
      >
        <Link
          to="/"
          style={{
            color: "#2563eb",
            textDecoration: "none",
            fontSize: 14,
          }}
        >
          ← 重新上传
        </Link>
        <span style={{ fontWeight: 600, flex: 1, textAlign: "center" }}>
          编辑会话
        </span>
        <a
          href={downloadHref}
          download
          style={{
            padding: "8px 14px",
            background: "#111827",
            color: "#fff",
            borderRadius: 8,
            textDecoration: "none",
            fontSize: 14,
          }}
        >
          下载 PPTX
        </a>
      </header>

      <div style={{ flex: 1, display: "flex", minHeight: 0 }}>
        <aside
          style={{
            width: 280,
            borderRight: "1px solid #e5e7eb",
            background: "#fff",
            overflowY: "auto",
            padding: 12,
          }}
        >
          <div style={{ fontSize: 13, color: "#64748b", marginBottom: 10 }}>
            幻灯片预览
          </div>
          {previews.length === 0 ? (
            <p style={{ fontSize: 13, color: "#94a3b8" }}>
              暂无预览图（请确认后端已安装 LibreOffice 与 poppler）。
            </p>
          ) : (
            previews.map((p, i) => (
              <figure
                key={`${p}-${i}`}
                style={{
                  margin: "0 0 12px",
                  borderRadius: 8,
                  overflow: "hidden",
                  border: "1px solid #e5e7eb",
                  background: "#f8fafc",
                }}
              >
                <img
                  src={absPreview(p)}
                  alt={`Slide ${i + 1}`}
                  style={{ width: "100%", display: "block" }}
                />
                <figcaption
                  style={{
                    padding: "6px 8px",
                    fontSize: 12,
                    color: "#64748b",
                  }}
                >
                  第 {i + 1} 页
                </figcaption>
              </figure>
            ))
          )}
        </aside>

        <main
          style={{
            flex: 1,
            display: "flex",
            flexDirection: "column",
            background: "#f3f4f6",
            minWidth: 0,
          }}
        >
          <div
            style={{
              flex: 1,
              overflowY: "auto",
              padding: 16,
              display: "flex",
              flexDirection: "column",
              gap: 10,
            }}
          >
            {messages.map((m, idx) => (
              <div
                key={idx}
                style={{
                  alignSelf: m.role === "user" ? "flex-end" : "flex-start",
                  maxWidth: "min(720px, 92%)",
                  padding: "10px 14px",
                  borderRadius: 12,
                  fontSize: 14,
                  whiteSpace: "pre-wrap",
                  background: m.role === "user" ? "#2563eb" : "#fff",
                  color: m.role === "user" ? "#fff" : "#111827",
                  boxShadow: "0 1px 2px rgb(15 23 42 / 6%)",
                }}
              >
                {m.text}
              </div>
            ))}
            {loading ? (
              <div style={{ fontSize: 13, color: "#64748b" }}>思考中…</div>
            ) : null}
            <div ref={bottomRef} />
          </div>

          <div
            style={{
              padding: 12,
              borderTop: "1px solid #e5e7eb",
              background: "#fff",
              display: "flex",
              gap: 8,
            }}
          >
            <textarea
              rows={2}
              value={input}
              onChange={(e) => setInput(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === "Enter" && !e.shiftKey) {
                  e.preventDefault();
                  send();
                }
              }}
              placeholder="例如：把第一页标题改成红色"
              disabled={loading}
              style={{
                flex: 1,
                resize: "none",
                borderRadius: 8,
                border: "1px solid #e5e7eb",
                padding: "10px 12px",
                fontFamily: "inherit",
                fontSize: 14,
              }}
            />
            <button
              type="button"
              onClick={send}
              disabled={loading || !input.trim()}
              style={{
                alignSelf: "flex-end",
                padding: "10px 18px",
                border: "none",
                borderRadius: 8,
                background: loading ? "#9ca3af" : "#111827",
                color: "#fff",
              }}
            >
              发送
            </button>
          </div>
          {error ? (
            <div
              style={{
                padding: "0 12px 10px",
                fontSize: 13,
                color: "#b91c1c",
              }}
            >
              {error}
            </div>
          ) : null}
        </main>
      </div>
    </div>
  );
}
