import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import * as XLSX from "xlsx";
import type { Lang } from "../i18n/ui";
import { publicUrl } from "./publicUrl";

export interface ProjectCard {
  title: string;
  badge: string;
  image: string;
  href: string;
  categories: string;
  text: string;
}

const workbookPath = resolve(process.cwd(), "data/proyectos.xlsx");

function cell(value: unknown) {
  return String(value ?? "").trim();
}

function headerKey(value: string) {
  return value
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_|_$/g, "");
}

function categories(value: string) {
  const text = value.toLowerCase();
  const tags = [
    /ui\s*\/?\s*ux|uiux/.test(text) ? "uiux" : "",
    /web/.test(text) ? "web" : "",
    /graphic|grafico/.test(text) ? "graphic" : "",
  ].filter(Boolean);
  return tags.join(" ");
}

function imageSrc(value: string) {
  if (/^https?:\/\//i.test(value)) return value;
  const filename = value.replace(/^\/?proyectos\//, "").replace(/^\//, "");
  return publicUrl(`/proyectos/${filename}`);
}

export function loadProjects(lang: Lang): ProjectCard[] {
  const workbook = XLSX.read(readFileSync(workbookPath), { type: "buffer" });
  const sheet = workbook.Sheets.Proyectos ?? workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: "" });

  return rows.flatMap((row) => {
    const data = Object.fromEntries(Object.entries(row).map(([key, value]) => [headerKey(key), cell(value)]));
    const title = data[lang === "en" ? "titulo_en" : "titulo_es"] || data.titulo_en || data.titulo_es;
    const text = data[lang === "en" ? "texto_en" : "texto_es"] || data.texto_en || data.texto_es;
    if (!title || !data.imagen) return [];

    return [
      {
        title,
        badge: data.etiqueta,
        image: imageSrc(data.imagen),
        href: data.enlace || "#proyectos",
        categories: categories(data.categorias),
        text,
      },
    ];
  });
}
