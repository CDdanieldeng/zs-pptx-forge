import { Navigate, Route, Routes } from "react-router-dom";
import Upload from "./pages/Upload.jsx";
import Editor from "./pages/Editor.jsx";

export default function App() {
  return (
    <Routes>
      <Route path="/" element={<Upload />} />
      <Route path="/editor/:sessionId" element={<Editor />} />
      <Route path="*" element={<Navigate to="/" replace />} />
    </Routes>
  );
}
