# Office browser dependencies

The build currently uses the chart and font modules shipped in the public `@extend-ai/react-xlsx@0.26.1` package. The `@extend-ai/xlsx-office-runtime` alias is a pinned development dependency. The build imports just the two chart loaders and the font loader with their payloads. It copies their license notices and verifies both chart WASM files against the original 0.3.12 digests in the adjacent provenance record.

The module names in the bundler configuration belong to that exact release. Keep this version pinned until standalone Office Core downloads are public. Then switch back to direct dependencies and remove the aliases, temporary type declarations and archive-specific copy paths.

For a local chart build, run `node scripts/vendor-office-charts.mjs <renderer-checkout>`, refresh the lockfile and rebuild the viewer. This overrides both chart loaders, WASM files and chart notices together.
