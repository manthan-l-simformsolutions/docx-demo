import { NextRequest } from "next/server";
import { buildExample, DocExampleId } from "@/lib/docxExamples";
import { readFile } from "node:fs/promises";
import { join } from "node:path";

export const dynamic = "force-dynamic";

export async function GET(
  req: NextRequest,
  { params }: { params: { example: DocExampleId } }
) {
  try {
    const id = params.example;

    let imageBuffer: ArrayBuffer | undefined;
    if (id === "images") {
      const filePath = join(process.cwd(), "public", "images", "sample.jpg");
      const buffer = await readFile(filePath);
      const built = await buildExample(id, buffer);
      return new Response(built.buffer, {
        headers: {
          "Content-Type": built.mimeType,
          "Content-Disposition": `attachment; filename=\"${built.fileName}\"`,
          "Cache-Control": "no-store",
        },
      });
    }

    const built = await buildExample(id);
    return new Response(built.buffer, {
      headers: {
        "Content-Type": built.mimeType,
        "Content-Disposition": `attachment; filename=\"${built.fileName}\"`,
        "Cache-Control": "no-store",
      },
    });
  } catch (err: any) {
    return new Response(JSON.stringify({ error: err?.message ?? "Unknown error" }), {
      status: 500,
      headers: { "Content-Type": "application/json" },
    });
  }
}


