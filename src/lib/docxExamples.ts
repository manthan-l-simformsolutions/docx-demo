import {
  Document,
  Packer,
  Paragraph,
  HeadingLevel,
  TextRun,
  AlignmentType,
  ImageRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  PageNumber,
  Footer,
  Header,
  PageOrientation,
  TableOfContents,
  ExternalHyperlink,
  SectionType,
  convertInchesToTwip,
  ShadingType,
  UnderlineType,
  LevelFormat,
  PageBreak,
} from "docx";
import { format } from "date-fns";

export type DocExampleId =
  | "basic"
  | "styles"
  | "headersFooters"
  | "lists"
  | "table"
  | "images"
  | "hyperlinks"
  | "toc"
  | "pageSetup"
  | "sections";

export interface BuiltDoc {
  fileName: string;
  buffer: ArrayBuffer;
  mimeType: string;
}

async function packToArrayBuffer(doc: Document): Promise<ArrayBuffer> {
  const blob = await Packer.toBlob(doc);
  return blob.arrayBuffer();
}

function buildHeader(brand: string) {
  return new Header({
    children: [
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        children: [
          new TextRun({ text: brand, bold: true }),
          new TextRun({ text: "  |  " }),
          new TextRun({ text: format(new Date(), "PPpp") }),
        ],
      }),
    ],
  });
}

function buildFooter() {
  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [
          new TextRun({
            children: [
              "Page ",
              PageNumber.CURRENT,
              " of ",
              PageNumber.TOTAL_PAGES,
            ],
          }),
        ],
      }),
    ],
  });
}

export async function buildBasic(): Promise<BuiltDoc> {
  const doc = new Document({
    sections: [
      {
        headers: { default: buildHeader("docx POC") },
        footers: { default: buildFooter() },
        children: [
          new Paragraph({
            text: "Basic Document",
            heading: HeadingLevel.TITLE,
          }),
          new Paragraph({
            spacing: { after: 200 },
            children: [
              new TextRun(
                "This is a basic paragraph generated with the npm docx library."
              ),
            ],
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "Bold text ", bold: true }),
              new TextRun({ text: "and ", italics: false }),
              new TextRun({ text: "italic text", italics: true }),
              new TextRun({
                text: " with underline",
                underline: { type: UnderlineType.SINGLE },
              }),
            ],
          }),
          new Paragraph({ children: [new PageBreak()] }),
          ...Array.from({ length: 40 }).map(
            (_, i) =>
              new Paragraph({
                text: `Filler paragraph ${
                  i + 1
                } to demonstrate second page content.`,
              })
          ),
        ],
      },
    ],
  });

  return {
    fileName: `basic-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildStyles(): Promise<BuiltDoc> {
  const doc = new Document({
    styles: {
      paragraphStyles: [
        {
          id: "MyHeading",
          name: "My Heading",
          basedOn: "Heading1",
          next: "Normal",
          quickFormat: true,
          run: { color: "1d4ed8", bold: true, size: 40 },
          paragraph: { spacing: { after: 240 } },
        },
        {
          id: "Callout",
          name: "Callout",
          basedOn: "Normal",
          run: { color: "064e3b", italics: true },
          paragraph: {
            shading: { type: ShadingType.CLEAR, color: "auto", fill: "d1fae5" },
            spacing: { before: 120, after: 120 },
          },
        },
      ],
    },
    sections: [
      {
        headers: { default: buildHeader("Styles Demo") },
        footers: { default: buildFooter() },
        children: [
          new Paragraph({
            text: "Custom Paragraph Styles",
            style: "MyHeading",
          }),
          new Paragraph({
            text: "This paragraph uses a custom callout style.",
            style: "Callout",
          }),
          new Paragraph({ children: [new PageBreak()] }),
          ...Array.from({ length: 24 }).map(
            (_, i) =>
              new Paragraph({
                text: `Styled paragraph sample ${i + 1}.`,
                style: "Callout",
              })
          ),
        ],
      },
    ],
  });

  return {
    fileName: `styles-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildHeadersFooters(): Promise<BuiltDoc> {
  const doc = new Document({
    sections: [
      {
        headers: { default: buildHeader("Header & Footer Demo") },
        footers: { default: buildFooter() },
        children: [
          new Paragraph({
            text: "Headers and Footers",
            heading: HeadingLevel.HEADING_1,
          }),
          new Paragraph({
            text: "This page has header and footer with page numbers.",
          }),
        ],
      },
    ],
  });
  return {
    fileName: `headers-footers-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildLists(): Promise<BuiltDoc> {
  const doc = new Document({
    numbering: {
      config: [
        {
          reference: "my-bullets",
          levels: [
            {
              level: 0,
              format: LevelFormat.BULLET,
              text: "•",
              alignment: AlignmentType.LEFT,
            },
            {
              level: 1,
              format: LevelFormat.BULLET,
              text: "◦",
              alignment: AlignmentType.LEFT,
            },
          ],
        },
        {
          reference: "my-nums",
          levels: [
            {
              level: 0,
              format: LevelFormat.DECIMAL,
              text: "%1.",
              alignment: AlignmentType.LEFT,
            },
            {
              level: 1,
              format: LevelFormat.LOWER_LETTER,
              text: "%2)",
              alignment: AlignmentType.LEFT,
            },
          ],
        },
      ],
    },
    sections: [
      {
        children: [
          new Paragraph({
            text: "Bullet List",
            heading: HeadingLevel.HEADING_1,
          }),
          new Paragraph({
            text: "First",
            numbering: { reference: "my-bullets", level: 0 },
          }),
          new Paragraph({
            text: "Second",
            numbering: { reference: "my-bullets", level: 0 },
          }),
          new Paragraph({
            text: "Second - child",
            numbering: { reference: "my-bullets", level: 1 },
          }),
          new Paragraph({
            text: "Third",
            numbering: { reference: "my-bullets", level: 0 },
          }),

          new Paragraph({
            text: "Numbered List",
            heading: HeadingLevel.HEADING_1,
          }),
          new Paragraph({
            text: "Step 1",
            numbering: { reference: "my-nums", level: 0 },
          }),
          new Paragraph({
            text: "Step 2",
            numbering: { reference: "my-nums", level: 0 },
          }),
          new Paragraph({
            text: "Step 2.a",
            numbering: { reference: "my-nums", level: 1 },
          }),
          new Paragraph({ children: [new PageBreak()] }),
          ...Array.from({ length: 20 }).map(
            (_, i) =>
              new Paragraph({ text: `More list content paragraph ${i + 1}.` })
          ),
        ],
      },
    ],
  });
  return {
    fileName: `lists-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildTable(): Promise<BuiltDoc> {
  const table = new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({
            children: [
              new Paragraph({
                children: [new TextRun({ text: "ID", bold: true })],
              }),
            ],
          }),
          new TableCell({
            children: [
              new Paragraph({
                children: [new TextRun({ text: "Name", bold: true })],
              }),
            ],
          }),
          new TableCell({
            children: [
              new Paragraph({
                children: [new TextRun({ text: "Score", bold: true })],
              }),
            ],
          }),
        ],
      }),
      ...[1, 2, 3, 4, 5].map(
        (i) =>
          new TableRow({
            children: [
              new TableCell({ children: [new Paragraph(String(i))] }),
              new TableCell({
                children: [new Paragraph({ text: `User ${i}` })],
              }),
              new TableCell({ children: [new Paragraph(String(60 + i * 5))] }),
            ],
          })
      ),
    ],
  });

  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({
            text: "Table Demo",
            heading: HeadingLevel.HEADING_1,
          }),
          table,
          new Paragraph({ children: [new PageBreak()] }),
          ...Array.from({ length: 30 }).map(
            (_, i) =>
              new Paragraph({ text: `Additional table notes line ${i + 1}.` })
          ),
        ],
      },
    ],
  });
  return {
    fileName: `table-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildImages(imageData: Buffer): Promise<BuiltDoc> {
  try {
    const img = new ImageRun({
      type: "jpg",
      data: imageData,
      transformation: {
        width: 320,
        height: 240,
      },
    });

    const doc = new Document({
      sections: [
        {
          headers: { default: buildHeader("Image Demo") },
          footers: { default: buildFooter() },
          children: [
            new Paragraph({
              text: "Image Embedding Demo",
              heading: HeadingLevel.TITLE,
              spacing: { after: 300 },
            }),
            new Paragraph({
              children: [
                new TextRun(
                  "This document demonstrates how to embed images in a .docx file using the "
                ),
                new TextRun({ text: "docx", bold: true }),
                new TextRun(" library's "),
                new TextRun({ text: "ImageRun", italics: true }),
                new TextRun(" component."),
              ],
              spacing: { after: 200 },
            }),
            new Paragraph({
              text: "Sample Image:",
              spacing: { before: 200, after: 100 },
            }),
            new Paragraph({
              children: [img],
              alignment: AlignmentType.CENTER,
              spacing: { after: 200 },
            }),
            new Paragraph({
              children: [
                new TextRun("The image above was embedded from "),
                new TextRun({
                  text: "public/images/sample.jpg",
                  italics: true,
                }),
                new TextRun(
                  " and resized to 320x240 pixels using the transformation property."
                ),
              ],
            }),
            new Paragraph({ children: [new PageBreak()] }),
            new Paragraph({
              text: "Technical Details",
              heading: HeadingLevel.HEADING_1,
              spacing: { before: 200, after: 200 },
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "• Image Type: ", bold: true }),
                new TextRun("JPEG"),
              ],
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "• Dimensions: ", bold: true }),
                new TextRun("320x240 pixels (resized from original)"),
              ],
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "• Alignment: ", bold: true }),
                new TextRun("Center"),
              ],
            }),
            new Paragraph({
              children: [
                new TextRun({ text: "• Loading Method: ", bold: true }),
                new TextRun("Server-side file reading via Node.js fs module"),
              ],
            }),
            ...Array.from({ length: 15 }).map(
              (_, i) =>
                new Paragraph({
                  text: `Additional content line ${
                    i + 1
                  } to demonstrate document flow with embedded images.`,
                  spacing: { after: 100 },
                })
            ),
          ],
        },
      ],
    });

    return {
      fileName: `images-demo-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
      buffer: await packToArrayBuffer(doc),
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    };
  } catch (error) {
    throw new Error(
      `Failed to create image document: ${
        error instanceof Error ? error.message : "Unknown error"
      }`
    );
  }
}

export async function buildHyperlinks(): Promise<BuiltDoc> {
  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({
            text: "Hyperlinks",
            heading: HeadingLevel.HEADING_1,
          }),
          new Paragraph({
            children: [
              new TextRun("Visit "),
              new ExternalHyperlink({
                link: "https://github.com/dolanmiu/docx",
                children: [
                  new TextRun({ text: "docx on GitHub", style: "Hyperlink" }),
                ],
              }),
            ],
          }),
        ],
      },
    ],
  });
  return {
    fileName: `hyperlinks-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildToc(): Promise<BuiltDoc> {
  const doc = new Document({
    sections: [
      {
        children: [
          new Paragraph({
            text: "Table of Contents",
            heading: HeadingLevel.TITLE,
          }),
          new TableOfContents("Summary", {
            hyperlink: true,
            headingStyleRange: "1-3",
          }),
          new Paragraph({ text: "Chapter 1", heading: HeadingLevel.HEADING_1 }),
          new Paragraph({
            text: "Section 1.1",
            heading: HeadingLevel.HEADING_2,
          }),
          new Paragraph({
            text: "Section 1.2",
            heading: HeadingLevel.HEADING_2,
          }),
          new Paragraph({ text: "Chapter 2", heading: HeadingLevel.HEADING_1 }),
          new Paragraph({
            text: "Section 2.1",
            heading: HeadingLevel.HEADING_2,
          }),
          new Paragraph({ children: [new PageBreak()] }),
          ...Array.from({ length: 28 }).map(
            (_, i) =>
              new Paragraph({ text: `Body paragraph ${i + 1} after TOC.` })
          ),
        ],
      },
    ],
  });
  return {
    fileName: `toc-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildPageSetup(): Promise<BuiltDoc> {
  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: { orientation: PageOrientation.LANDSCAPE },
            margin: {
              top: convertInchesToTwip(0.5),
              right: convertInchesToTwip(0.5),
              bottom: convertInchesToTwip(0.5),
              left: convertInchesToTwip(0.5),
            },
          },
        },
        children: [
          new Paragraph({
            text: "Landscape Page",
            heading: HeadingLevel.HEADING_1,
          }),
          new Paragraph({ text: "Margins set to 0.5 inches on all sides." }),
          new Paragraph({ children: [new PageBreak()] }),
          ...Array.from({ length: 26 }).map(
            (_, i) =>
              new Paragraph({ text: `Landscape content paragraph ${i + 1}.` })
          ),
        ],
      },
    ],
  });
  return {
    fileName: `page-setup-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildSections(): Promise<BuiltDoc> {
  const doc = new Document({
    sections: [
      {
        properties: { type: SectionType.CONTINUOUS },
        children: [
          new Paragraph({ text: "Section 1", heading: HeadingLevel.HEADING_1 }),
          new Paragraph({
            text: "This is the first section with portrait orientation.",
          }),
        ],
      },
      {
        properties: {
          page: { size: { orientation: PageOrientation.LANDSCAPE } },
        },
        children: [
          new Paragraph({
            text: "Section 2 (Landscape)",
            heading: HeadingLevel.HEADING_1,
          }),
          new Paragraph({
            text: "This section demonstrates different page setup in another section.",
          }),
        ],
      },
    ],
  });
  return {
    fileName: `sections-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
    buffer: await packToArrayBuffer(doc),
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  };
}

export async function buildExample(
  id: DocExampleId,
  imageData?: Buffer
): Promise<BuiltDoc> {
  switch (id) {
    case "basic":
      return buildBasic();
    case "styles":
      return buildStyles();
    case "headersFooters":
      return buildHeadersFooters();
    case "lists":
      return buildLists();
    case "table":
      return buildTable();
    case "images":
      if (!imageData)
        throw new Error("imageData is required for images example");
      return buildImages(imageData);
    case "hyperlinks":
      return buildHyperlinks();
    case "toc":
      return buildToc();
    case "pageSetup":
      return buildPageSetup();
    case "sections":
      return buildSections();
    default:
      return buildBasic();
  }
}
