import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { defineConfig, type Options } from "tsup";

const viewerRequire = createRequire(import.meta.url);
const runtime = dirname(viewerRequire.resolve("@extend-ai/xlsx-office-runtime/office_charts_bg.wasm"));
const officeModules: Record<string, string> = {
  "@extend-ai/office-fonts": join(runtime, "chunk-EH4RCEIS.js")
};
if (!("@extend-ai/duke-office-charts" in viewerRequire("./package.json").devDependencies)) {
  officeModules["@extend-ai/duke-office-charts"] = join(runtime, "browser-NA4MQWEC.js");
  officeModules["@extend-ai/duke-office-charts/full"] = join(runtime, "full-646FFXB3.js");
}

const useOfficeModules: NonNullable<Options["esbuildOptions"]> = (options) => {
  options.alias = { ...options.alias, ...officeModules };
};

const external = ["react", "react-dom"];
const officeCharts = ["@extend-ai/duke-office-charts", "@extend-ai/office-fonts"];
const virtualizer = ["@tanstack/react-virtual", "@tanstack/virtual-core"];

function sharedCorePlugin(): NonNullable<Options["esbuildPlugins"]>[number] {
  return {
    name: "shared-xlsx-core",
    setup(build) {
      build.onResolve({ filter: /^@extend-ai\/react-xlsx\/(?:internal|vanilla)$/ }, (args) => ({ path: args.path, external: true }));
      build.onResolve({ filter: /^\.\/(wasm|errors)$/ }, (args) => {
        if (/\/(controller\.tsx|worker-client\.ts|workbook-runtime\.ts)$/.test(args.importer)) {
          return { path: "@extend-ai/react-xlsx/internal", external: true };
        }
        return undefined;
      });
    }
  };
}

export default defineConfig([
  {
    clean: true,
    dts: true,
    entry: { vanilla: "src/vanilla-entry.ts", internal: "src/internal.ts" },
    format: ["esm", "cjs"],
    noExternal: [...officeCharts, ...virtualizer, "preact", "react", "react-dom"],
    loader: { ".woff2": "dataurl" },
    esbuildOptions(options) {
      options.alias = { ...options.alias, ...officeModules, react: "preact/compat", "react-dom": "preact/compat" };
    },
    shims: true,
    skipNodeModulesBundle: true,
    splitting: true,
    sourcemap: true
  },
  {
    clean: false,
    dts: true,
    entry: { index: "src/index.ts" },
    esbuildPlugins: [sharedCorePlugin()],
    esbuildOptions: useOfficeModules,
    external: [...external, "@extend-ai/react-xlsx/vanilla", "@extend-ai/react-xlsx/internal"],
    format: ["esm", "cjs"],
    noExternal: [...officeCharts, ...virtualizer],
    loader: { ".woff2": "dataurl" },
    shims: true,
    skipNodeModulesBundle: true,
    splitting: true,
    sourcemap: true
  },
  {
    clean: false,
    entry: ["src/xlsx-worker.ts"],
    external,
    format: ["esm"],
    noExternal: [...officeCharts, "fflate"],
    loader: { ".woff2": "dataurl" },
    outDir: "dist",
    platform: "browser",
    esbuildOptions: useOfficeModules,
    skipNodeModulesBundle: false,
    splitting: true,
    sourcemap: true
  }
]);
