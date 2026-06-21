"use client";

import { useCallback, useRef, useState } from "react";

interface ConvertResponse {
  spip?: string;
  imageCount?: number;
  warnings?: string[];
  fileName?: string;
  error?: string;
}

export default function Home() {
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<ConvertResponse | null>(null);
  const [fileName, setFileName] = useState<string | null>(null);
  const [numeroter, setNumeroter] = useState(false);
  const [copied, setCopied] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  const convert = useCallback(
    async (file: File) => {
      setCopied(false);
      setFileName(file.name);

      // Les anciens .doc (Word 97-2003) ne sont pas pris en charge :
      // alerte immediate, sans envoi au serveur.
      const lower = file.name.toLowerCase();
      if (lower.endsWith(".doc") && !lower.endsWith(".docx")) {
        setLoading(false);
        setResult({
          error:
            "Les fichiers .doc (ancien format Word) ne sont pas pris en charge. " +
            "Ouvrez le document dans Word, faites « Fichier ▸ Enregistrer sous » et " +
            "choisissez le format « Document Word (.docx) », puis redéposez le fichier .docx ici.",
        });
        return;
      }

      setLoading(true);
      setResult(null);
      try {
        const fd = new FormData();
        fd.append("file", file);
        fd.append("numeroter", String(numeroter));
        const res = await fetch("/api/convert", { method: "POST", body: fd });
        const data: ConvertResponse = await res.json();
        setResult(data);
      } catch {
        setResult({ error: "Impossible de contacter le serveur de conversion." });
      } finally {
        setLoading(false);
      }
    },
    [numeroter]
  );

  const onDrop = useCallback(
    (e: React.DragEvent) => {
      e.preventDefault();
      setDragging(false);
      const file = e.dataTransfer.files?.[0];
      if (file) convert(file);
    },
    [convert]
  );

  const copy = useCallback(async () => {
    if (!result?.spip) return;
    await navigator.clipboard.writeText(result.spip);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  }, [result]);

  const download = useCallback(() => {
    if (!result?.spip) return;
    const blob = new Blob([result.spip], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = (result.fileName?.replace(/\.[^.]+$/, "") ?? "article") + "-spip.txt";
    a.click();
    URL.revokeObjectURL(url);
  }, [result]);

  return (
    <main className="min-h-screen bg-neutral-50 text-neutral-900 dark:bg-neutral-950 dark:text-neutral-100">
      <div className="mx-auto max-w-3xl px-6 py-12">
        <header className="mb-8">
          <h1 className="text-3xl font-bold tracking-tight">Word → SPIP</h1>
          <p className="mt-2 text-neutral-600 dark:text-neutral-400">
            Déposez un document Word (.docx) : il est converti aux normes SPIP
            (raccourcis typographiques, intertitres, notes, tableaux, liens…) selon
            la macro <em>Word2spip</em>. Copiez-collez le résultat dans SPIP.
          </p>
        </header>

        {/* Zone de dépôt */}
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={onDrop}
          onClick={() => inputRef.current?.click()}
          className={`flex cursor-pointer flex-col items-center justify-center rounded-2xl border-2 border-dashed p-10 text-center transition-colors ${
            dragging
              ? "border-blue-500 bg-blue-50 dark:bg-blue-950/30"
              : "border-neutral-300 bg-white hover:border-neutral-400 dark:border-neutral-700 dark:bg-neutral-900"
          }`}
        >
          <svg
            className="mb-3 h-10 w-10 text-neutral-400"
            fill="none"
            viewBox="0 0 24 24"
            strokeWidth={1.5}
            stroke="currentColor"
          >
            <path
              strokeLinecap="round"
              strokeLinejoin="round"
              d="M3 16.5v2.25A2.25 2.25 0 0 0 5.25 21h13.5A2.25 2.25 0 0 0 21 18.75V16.5M16.5 12 12 16.5m0 0L7.5 12m4.5 4.5V3"
            />
          </svg>
          <p className="font-medium">
            Glissez un fichier <span className="font-mono">.docx</span> ici
          </p>
          <p className="mt-1 text-sm text-neutral-500">
            ou cliquez pour le sélectionner
          </p>
          <input
            ref={inputRef}
            type="file"
            accept=".docx,.docm"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) convert(f);
              e.target.value = "";
            }}
          />
        </div>

        {/* Note format .doc */}
        <p className="mt-3 flex items-start gap-2 text-sm text-neutral-500">
          <span aria-hidden>ℹ️</span>
          <span>
            Seul le format <span className="font-mono">.docx</span> est accepté. Pour un
            ancien fichier <span className="font-mono">.doc</span>, ouvrez-le dans Word et
            enregistrez-le d&apos;abord en <span className="font-mono">.docx</span>{" "}
            (Fichier ▸ Enregistrer sous ▸ « Document Word (.docx) »).
          </span>
        </p>

        {/* Options */}
        <label className="mt-4 flex items-start gap-3 text-sm text-neutral-700 dark:text-neutral-300">
          <input
            type="checkbox"
            checked={numeroter}
            onChange={(e) => setNumeroter(e.target.checked)}
            className="mt-0.5 h-4 w-4 rounded border-neutral-300"
          />
          <span>
            <span className="font-medium">Numéroter automatiquement les paragraphes</span>
            <span className="mt-0.5 block text-neutral-500">
              Ajoute « 1. », « 2. », « 3. »… devant chaque paragraphe de texte d&apos;au
              moins 6 mots (utile pour pouvoir citer un passage par son numéro). À
              laisser décoché dans le doute.
            </span>
          </span>
        </label>

        {/* État */}
        {loading && (
          <p className="mt-6 animate-pulse text-sm text-neutral-500">
            Conversion de « {fileName} » en cours…
          </p>
        )}

        {result?.error && (
          <div className="mt-6 rounded-xl border border-red-300 bg-red-50 p-4 text-sm text-red-800 dark:border-red-900 dark:bg-red-950/40 dark:text-red-300">
            {result.error}
          </div>
        )}

        {result?.spip !== undefined && !result.error && (
          <section className="mt-8">
            <div className="mb-2 flex items-center justify-between gap-3">
              <h2 className="text-lg font-semibold">Résultat SPIP</h2>
              <div className="flex gap-2">
                <button
                  onClick={copy}
                  className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-medium text-white transition-colors hover:bg-blue-700"
                >
                  {copied ? "✓ Copié !" : "Copier"}
                </button>
                <button
                  onClick={download}
                  className="rounded-lg border border-neutral-300 px-4 py-2 text-sm font-medium transition-colors hover:bg-neutral-100 dark:border-neutral-700 dark:hover:bg-neutral-800"
                >
                  Télécharger .txt
                </button>
              </div>
            </div>

            {result.warnings?.map((w, i) => (
              <div
                key={i}
                className="mb-3 rounded-lg border border-amber-300 bg-amber-50 p-3 text-sm text-amber-800 dark:border-amber-900 dark:bg-amber-950/40 dark:text-amber-300"
              >
                ⚠️ {w}
              </div>
            ))}

            <textarea
              readOnly
              value={result.spip}
              className="h-96 w-full resize-y rounded-xl border border-neutral-300 bg-white p-4 font-mono text-sm leading-relaxed text-neutral-900 focus:outline-none focus:ring-2 focus:ring-blue-500 dark:border-neutral-700 dark:bg-neutral-900 dark:text-neutral-100"
            />
          </section>
        )}

        <footer className="mt-12 border-t border-neutral-200 pt-6 text-xs text-neutral-500 dark:border-neutral-800">
          Reproduction de la macro VBA « Word2spip v3 » (A. Dupont-Roc / T.
          Gheeraert). Conversion 100 % côté serveur, aucun fichier conservé.
        </footer>
      </div>
    </main>
  );
}
