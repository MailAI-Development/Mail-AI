import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import App from "./App";
import { initTheme } from "./theme";
import { initSmoothScroll } from "./smoothScroll";
import "./brand/tokens.css";
import "./styles.css";

initTheme();
initSmoothScroll();

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
