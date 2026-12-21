declare module "@extend-ai/duke-office-charts" {
  export function loadOfficeCharts(url?: URL): Promise<import("./office-chart-types").OfficeCharts>;
}

declare module "@extend-ai/duke-office-charts/full" {
  export { loadOfficeCharts } from "@extend-ai/duke-office-charts";
}

declare module "@extend-ai/office-fonts" {
  export function loadOfficeFonts(target?: Document, families?: Iterable<string>): Promise<void>;
  export function officeFontFallback(family: string): string | undefined;
}
