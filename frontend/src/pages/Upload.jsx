import { useCallback, useRef, useState } from "react";
import { useNavigate } from "react-router-dom";

const apiBase =
  (import.meta.env.VITE_API_URL || "").replace(/\/$/, "") || "";

export default function Upload() {
  const navigate = useNavigate();
  const inputRef = useRef(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");

  const uploadFile = useCallback(
    async (file) => {
      if (!file || !file.name.toLowerCase().endsWith(".pptx")) {
        setError("请选择 .pptx 文件");
        return;
      }
      setError("");
      setBusy(true);
      try {
        const fd = new FormData();
        fd.append("file", file);
        const res = await fetch(`${apiBase}/upload`, {
          method: "POST",
          body: fd,
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) {
          throw new Error(data.detail || res.statusText || "上传失败");
        }
        navigate(`/editor/${data.session_id}`, {
          replace: true,
          state: { previews: data.previews || [] },
        });
      } catch (e) {
        setError(e.message || String(e));
      } finally {
        setBusy(false);
      }
    },
    [navigate]
  );

  const onDrop = useCallback(
    (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      const f = ev.dataTransfer.files?.[0];
      uploadFile(f);
    },
    [uploadFile]
  );

  const onDragOver = (ev) => {
    ev.preventDefault();
    ev.stopPropagation();
  };

  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        padding: 24,
      }}
    >
      <div
        style={{
          width: "min(520px, 100%)",
          background: "#fff",
          borderRadius: 12,
          boxShadow: "0 8px 30px rgb(15 23 42 / 8%)",
          padding: "32px 28px",
        }}
      >
        <h1 style={{ margin: "0 0 8px", fontSize: "1.35rem" }}>
          PPTX 对话编辑器
        </h1>
        <p style={{ margin: "0 0 20px", color: "#6b7280", fontSize: 15 }}>
          上传演示文稿后，用中文描述要改的文字或颜色。
        </p>

        <div
          onClick={() => inputRef.current?.click()}
          onDrop={onDrop}
          onDragOver={onDragOver}
          style={{
            border: "2px dashed #cbd5e1",
            borderRadius: 10,
            padding: "36px 20px",
            textAlign: "center",
            cursor: busy ? "wait" : "pointer",
            background: busy ? "#f9fafb" : "#fafafa",
          }}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation"
            style={{ display: "none" }}
            onChange={(ev) => uploadFile(ev.target.files?.[0])}
          />
          <div style={{ fontWeight: 600, marginBottom: 8 }}>
            {busy ? "上传中…" : "拖拽 .pptx 到此处，或点击选择"}
          </div>
          <div style={{ fontSize: 13, color: "#64748b" }}>
            本地会话，刷新后不可恢复（需重新上传）
          </div>
        </div>

        {error ? (
          <p style={{ color: "#b91c1c", marginTop: 16, fontSize: 14 }}>
            {error}
          </p>
        ) : null}
      </div>
    </div>
  );
}
