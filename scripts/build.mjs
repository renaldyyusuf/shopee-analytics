import {build} from "esbuild";
import {execSync} from "node:child_process";
import {mkdirSync,rmSync,writeFileSync} from "node:fs";

rmSync("dist",{recursive:true,force:true});
mkdirSync("dist",{recursive:true});
await build({entryPoints:["src/features/analisa-iklan-shopee/App.tsx"],bundle:true,minify:true,jsx:"automatic",
  define:{"process.env.NODE_ENV":'"production"'},outfile:"dist/app.js",logLevel:"warning"});
execSync("npx tailwindcss -i src/ui/styles/app.css -o dist/app.css --minify",{stdio:"inherit"});
writeFileSync("dist/index.html",`<!doctype html>
<html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Melika Insight</title><link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=DM+Sans:opsz,wght@9..40,400;9..40,500;9..40,600;9..40,700&display=swap">
<link rel="stylesheet" href="/app.css">
<style>body{margin:0;background:var(--background);color:var(--foreground);font-family:var(--font-sans)}</style>
</head><body><div id="root"></div><script src="/app.js"></script></body></html>`);
