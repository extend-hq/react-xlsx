import { clippyIdleSprite } from "./clippy-idle-plugin";
import path from "path";
import tailwindcss from "@tailwindcss/vite";
import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import tsconfigPaths from "vite-tsconfig-paths";

export default defineConfig({
  build: {
    rollupOptions: {
      input: {
        main: path.resolve(__dirname, "index.html"),
        vanilla: path.resolve(__dirname, "vanilla/index.html"),
        vanillaLegacy: path.resolve(__dirname, "vanilla.html"),
      },
    },
  },
  worker: {
    format: "es",
  },
  optimizeDeps: { include: [
      "ai",
      "langchain",
      "@langchain/core/messages",
      "@langchain/core/tools",
      "@langchain/openai",
      "@google/adk",
      "@ai-sdk/anthropic",
      "@ai-sdk/google",
      "@ai-sdk/openai",
      "@anthropic-ai/sdk",
      "clippyjs",
      "clippyjs/agents/clippy",
      "openai",
      "openai/lib/responses/ResponseInputItems",
    ] },
  plugins: [clippyIdleSprite(), react(), tsconfigPaths(), tailwindcss()],
  resolve: {
    dedupe: ["react", "react-dom"],
    alias: [
      { find: /^@extend-ai\/react-xlsx\/agent$/, replacement: path.resolve(__dirname, "../../packages/react-xlsx/src/agent/index.ts") },
      { find: /^@extend-ai\/react-xlsx\/vanilla$/, replacement: path.resolve(__dirname, "../../packages/react-xlsx/dist/vanilla.js") },
      { find: /^@extend-ai\/react-xlsx\/internal$/, replacement: path.resolve(__dirname, "../../packages/react-xlsx/dist/internal.js") },
      { find: /^@extend-ai\/react-xlsx$/, replacement: path.resolve(__dirname, "../../packages/react-xlsx/dist/index.js") },
      { find: "@", replacement: path.resolve(__dirname, "./src") },
    ],
  },
});
