import { NextRequest } from "next/server";
import { buildExample, DocExampleId } from "@/lib/docxExamples";
import { readFile } from "node:fs/promises";
import { join } from "node:path";

export const dynamic = "force-dynamic";

export async function GET(
  req: NextRequest,
  { params }: { params: Promise<{ example: string }> }
) {
  try {
    const { example } = await params;
    const id = example as DocExampleId;

    if (id === "images") {
      const filePath = join(process.cwd(), "public", "images", "sample.jpg");
      const buffer = await readFile(filePath);
      const built = await buildExample(id, buffer);
      return new Response(built.buffer, {
        headers: {
          "Content-Type": built.mimeType,
          "Content-Disposition": `attachment; filename="${built.fileName}"`,
          "Cache-Control": "no-store",
        },
      });
    }

    const built = await buildExample(id);
    return new Response(built.buffer, {
      headers: {
        "Content-Type": built.mimeType,
        "Content-Disposition": `attachment; filename="${built.fileName}"`,
        "Cache-Control": "no-store",
      },
    });
  } catch (err: unknown) {
    let errorMessage = "Unknown error";
    if (err instanceof Error && typeof err.message === "string") {
      errorMessage = err.message;
    }
    return new Response(JSON.stringify({ error: errorMessage }), {
      status: 500,
      headers: { "Content-Type": "application/json" },
    });
  }
}
