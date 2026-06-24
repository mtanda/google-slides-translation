// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

import typescript from "@rollup/plugin-typescript";
import resolve from "@rollup/plugin-node-resolve";
import copy from "rollup-plugin-copy";

function gasEntryPoint() {
  return {
    name: "gas-entry-point",
    async resolveId(id, importer, options) {
      if (!importer) {
        const resolved = await this.resolve(id, id, {
          skipSelf: true,
          ...options,
        });
        if (resolved) {
          return { ...resolved, moduleSideEffects: "no-treeshake" };
        }
      }
      return null;
    },
  };
}

export default {
  input: "./src/index.ts",
  treeshake: false,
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
