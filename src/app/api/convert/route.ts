import { NextRequest, NextResponse } from "next/server";
import { convertDocxToSpip } from "@/lib/spip-converter";

export const runtime = "nodejs";
export const maxDuration = 60;

export async function POST(req: NextRequest) {
  try {
    const form = await req.formData();
    const file = form.get("file");
    const numeroter = form.get("numeroter") === "true";

    if (!file || typeof file === "string") {
      return NextResponse.json(
        { error: "Aucun fichier reçu." },
        { status: 400 }
      );
    }

    const name = file.name?.toLowerCase() ?? "";
    if (name.endsWith(".doc") && !name.endsWith(".docx")) {
      return NextResponse.json(
        {
          error:
            "Les anciens fichiers .doc ne sont pas pris en charge directement. Ouvrez le document dans Word et enregistrez-le au format .docx, puis réessayez.",
        },
        { status: 415 }
      );
    }
    if (!name.endsWith(".docx") && !name.endsWith(".docm")) {
      return NextResponse.json(
        { error: "Format non supporté. Déposez un fichier .docx (ou .docm)." },
        { status: 415 }
      );
    }

    const buffer = await file.arrayBuffer();
    const result = await convertDocxToSpip(buffer, {
      numeroterParagraphes: numeroter,
    });

    return NextResponse.json({
      spip: result.spip,
      imageCount: result.imageCount,
      warnings: result.warnings,
      fileName: file.name,
    });
  } catch (err) {
    const message =
      err instanceof Error ? err.message : "Erreur inconnue lors de la conversion.";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
