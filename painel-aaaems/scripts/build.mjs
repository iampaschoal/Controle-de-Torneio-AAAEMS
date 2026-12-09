import { mkdir, readFile, writeFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const pastaPainel = new URL("../", import.meta.url);
const pastaDist = new URL("dist/", pastaPainel);
const origem = new URL("Index.html", pastaPainel);
const destino = new URL("Index.html", pastaDist);

const htmlOrigem = await readFile(origem, "utf8");
const css = await readFile(new URL("src/estilos.css", pastaPainel), "utf8");
const linkEstilo = '<link rel="stylesheet" href="./src/estilos.css">';

if (!htmlOrigem.includes(linkEstilo)) {
  throw new Error("O link para src/estilos.css não foi encontrado no Index.html.");
}

const referenciaLogo = 'src="./src/logo-med-alfenas.png"';

if (!htmlOrigem.includes(referenciaLogo)) {
  throw new Error("A referência ao escudo não foi encontrada no Index.html.");
}

const logo = await readFile(new URL("src/logo-med-alfenas.png", pastaPainel));

const html = htmlOrigem
  .replace(linkEstilo, () => "<style>" + css + "</style>")
  .replaceAll(referenciaLogo, () => 'src="data:image/png;base64,' +
    logo.toString("base64") + '"');
const referenciaPainel = '<script src="./src/painel.js"></script>';

if (!html.includes(referenciaPainel)) {
  throw new Error("A referência a src/painel.js não foi encontrada.");
}

const painel = await readFile(new URL("src/painel.js", pastaPainel), "utf8");

const resultado = await build({
  absWorkingDir: fileURLToPath(pastaPainel),
  entryPoints: ["./src/entrada.ts"],
  bundle: true,
  platform: "browser",
  format: "iife",
  globalName: "AAAEMSApi",
  write: false
});

const codigo = (resultado.outputFiles[0].text + "\n" + painel)
  .replace(/<\/script/gi, "<\\/script");
const htmlTeste = html.replace(
  referenciaPainel,
  () => "<script>\n" + codigo + "\n</script>"
);

await mkdir(pastaDist, { recursive: true });
await writeFile(destino, htmlTeste, "utf8");

console.log("Gerado: dist/Index.html");
