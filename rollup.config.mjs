import typescript from "@rollup/plugin-typescript";
import resolve from "@rollup/plugin-node-resolve";
import copy from "rollup-plugin-copy";

function gasEntryPoint() {
  return {
    name: "gas-entry-point",
    resolveId(id, importer) {
      if (!importer) {
        return { id, moduleSideEffects: "no-treeshake" };
      }
      return null;
    },
  };
}

export default {
  input: "./src/index.ts",
  output: {
    file: "dist/index.js",
    format: "esm",
  },
  plugins: [
    gasEntryPoint(),
    resolve(),
    typescript(),
    copy({
      targets: [
        { src: "html/sidebar.html", dest: "dist" },
        { src: "appsscript.json", dest: "dist" },
      ],
    }),
  ],
};
