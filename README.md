## Next.js + Tailwind CSS + docx POC

This project demonstrates comprehensive usage of the npm `docx` library inside a Next.js (App Router) application with Tailwind CSS. It showcases server-side generation of `.docx` files covering paragraphs, styles, headers/footers, lists, tables, images, hyperlinks, table of contents, page setup, and multiple sections.

### Getting Started

1. Install dependencies:
```bash
npm install
```
2. Run the dev server:
```bash
npm run dev
```
3. Open `http://localhost:3000` and click any card to download the corresponding `.docx` example.

### Project Structure

- `src/lib/docxExamples.ts`: Central place with functions that build each example document using `docx`.
- `src/app/api/docx/[example]/route.ts`: API route that generates and streams the file for download.
- `src/app/page.tsx`: Minimal UI listing all examples.
- `public/images/sample.jpg`: Sample image used by the images example.

### Covered docx Features

- **Basic paragraphs and text runs**: Bold, italics, underline, spacing
- **Custom styles**: Define custom paragraph styles and apply them
- **Headers & Footers**: Branded header and page-numbered footer
- **Lists**: Bullet and numbered with multiple levels (custom numbering)
- **Tables**: Auto-sized simple table with header row
- **Images**: Embedding images using `ImageRun`
- **Hyperlinks**: External link with `HyperlinkRef`
- **Table of Contents**: TOC generation referencing heading levels
- **Page Setup**: Orientation and margins using `PageOrientation`, `convertInchesToTwip`
- **Sections**: Multiple sections with different page properties

### API Usage

Download endpoints:

- `/api/docx/basic`
- `/api/docx/styles`
- `/api/docx/headersFooters`
- `/api/docx/lists`
- `/api/docx/table`
- `/api/docx/images`
- `/api/docx/hyperlinks`
- `/api/docx/toc`
- `/api/docx/pageSetup`
- `/api/docx/sections`

All endpoints return `application/vnd.openxmlformats-officedocument.wordprocessingml.document` with a unique filename.

### Implementation Notes

- The documents are created on the server (API route) and returned as streamed responses. This avoids large client bundles and keeps secret or heavy operations server-side.
- `Packer.toBlob` is used then converted to `ArrayBuffer` for the response body.
- The images example reads `public/images/sample.jpg` and embeds it via `ImageRun`.

### Extending

- Add new builders in `src/lib/docxExamples.ts` and expose them through the API route by adding an id to the union type `DocExampleId` and handling it in `buildExample`.
- Add a corresponding card in `src/app/page.tsx`.

### References

- docx GitHub: `https://github.com/dolanmiu/docx`
- docx docs: `https://docx.js.org/`

This is a [Next.js](https://nextjs.org) project bootstrapped with [`create-next-app`](https://nextjs.org/docs/app/api-reference/cli/create-next-app).

## Getting Started

First, run the development server:

```bash
npm run dev
# or
yarn dev
# or
pnpm dev
# or
bun dev
```

Open [http://localhost:3000](http://localhost:3000) with your browser to see the result.

You can start editing the page by modifying `app/page.tsx`. The page auto-updates as you edit the file.

This project uses [`next/font`](https://nextjs.org/docs/app/building-your-application/optimizing/fonts) to automatically optimize and load [Geist](https://vercel.com/font), a new font family for Vercel.

## Learn More

To learn more about Next.js, take a look at the following resources:

- [Next.js Documentation](https://nextjs.org/docs) - learn about Next.js features and API.
- [Learn Next.js](https://nextjs.org/learn) - an interactive Next.js tutorial.

You can check out [the Next.js GitHub repository](https://github.com/vercel/next.js) - your feedback and contributions are welcome!

## Deploy on Vercel

The easiest way to deploy your Next.js app is to use the [Vercel Platform](https://vercel.com/new?utm_medium=default-template&filter=next.js&utm_source=create-next-app&utm_campaign=create-next-app-readme) from the creators of Next.js.

Check out our [Next.js deployment documentation](https://nextjs.org/docs/app/building-your-application/deploying) for more details.
