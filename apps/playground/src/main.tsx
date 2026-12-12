import * as React from "react";
import { Analytics } from "@vercel/analytics/react";
import { setWasmSource } from "@extend-ai/react-xlsx";
import { ThemeProvider } from "next-themes";
import { createRoot } from "react-dom/client";
import { TooltipProvider } from "@/components/ui/tooltip";
import { App } from "./App";
import "./index.css";
import { Skin, initialSkin, type SkinName } from "./skins/skin";

setWasmSource("/duke_sheets_wasm_bg.wasm");

function Playground() {
  const [name, setName] = React.useState(initialSkin);
  function changeSkin(next: SkinName) {
    const url = new URL(window.location.href);
    if (next === "default") url.searchParams.delete("skin");
    else url.searchParams.set("skin", next);
    window.history.replaceState(window.history.state, "", url);
    setName(next);
  }

  return (
    <ThemeProvider
      attribute="class"
      defaultTheme="light"
      forcedTheme={name === "default" ? undefined : "light"}
      disableTransitionOnChange
      enableSystem={false}
    >
      <TooltipProvider delay={400}>
        <Skin name={name} onNameChange={changeSkin}>
          <App />
        </Skin>
      </TooltipProvider>
      <Analytics />
    </ThemeProvider>
  );
}

createRoot(document.getElementById("root")!).render(
  <React.StrictMode>
    <Playground />
  </React.StrictMode>
);
