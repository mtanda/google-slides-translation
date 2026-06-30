{
  description = "Build environment for the Google Slides Translator Apps Script add-on";

  inputs = {
    nixpkgs.url = "github:nixos/nixpkgs/nixpkgs-unstable";
    flake-utils.url = "github:numtide/flake-utils";
  };

  outputs =
    { nixpkgs, flake-utils, ... }:
    flake-utils.lib.eachDefaultSystem (
      system:
      let
        pkgs = nixpkgs.legacyPackages.${system};
      in
      {
        devShells.default = pkgs.mkShell {
          packages = [
            pkgs.nodejs_24
          ];

          shellHook = ''
            echo "Google Slides Translator dev shell"
            echo "  node:    $(node --version)"
            echo "  npm:     $(npm --version)"
            echo ""
            echo "Run 'npm install' to fetch dependencies, then 'npm run build'."
          '';
        };
      }
    );
}
