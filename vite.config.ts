import react from "@vitejs/plugin-react";
import { defineConfig } from "vite";
import { viteSingleFile } from "vite-plugin-singlefile";

// The build is one self-contained dist/index.html (scripts, styles and fonts inlined),
// so the app opens with a double click: no server needed.
export default defineConfig({
  plugins: [react(), viteSingleFile()],
  server: { port: 5199, allowedHosts: true },
});
