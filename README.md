# Next.js + Tailwind CSS + docx POC

A comprehensive demonstration of server-side `.docx` document generation using the `docx` npm library in a Next.js application. This project showcases 10 different document generation examples, from basic text formatting to advanced features like tables of contents and multi-section documents.

![Demo Screenshot](https://img.shields.io/badge/Next.js-15.5.4-blue) ![TypeScript](https://img.shields.io/badge/TypeScript-5.x-blue) ![Tailwind CSS](https://img.shields.io/badge/Tailwind-4.x-blue) ![docx](https://img.shields.io/badge/docx-9.5.1-green)

## 🚀 Quick Start

### Prerequisites

- Node.js 18+
- npm, yarn, pnpm, or bun

### Installation & Setup

1. **Clone and install dependencies:**

   ```bash
   git clone <repository-url>
   cd docx-poc
   npm install
   ```

2. **Start the development server:**

   ```bash
   npm run dev
   ```

3. **View the demo:**
   Open [http://localhost:3000](http://localhost:3000) and click any example card to download the corresponding `.docx` file.

## 📁 Project Architecture

```
src/
├── app/
│   ├── page.tsx                     # Main demo interface
│   ├── layout.tsx                   # Root layout with Tailwind CSS
│   └── api/docx/[example]/route.ts  # Dynamic API endpoint for document generation
├── lib/
│   └── docxExamples.ts              # Document builders and business logic
public/
└── images/
    └── sample.jpg                   # Sample image for image embedding demo
```

### Key Components

- **`src/lib/docxExamples.ts`**: Core document generation logic with 10 example builders
- **`src/app/api/docx/[example]/route.ts`**: Next.js API route handling dynamic document requests
- **`src/app/page.tsx`**: Clean UI showcasing all available examples

## 🎯 Featured Examples

| Example               | Description                  | Key Features                                       |
| --------------------- | ---------------------------- | -------------------------------------------------- |
| **Basic**             | Text formatting fundamentals | Bold, italic, underline, paragraph spacing         |
| **Styles**            | Custom paragraph styles      | Style definitions, application, hierarchy          |
| **Headers & Footers** | Document branding            | Dynamic headers, page numbers, date formatting     |
| **Lists**             | Structured content           | Bullet points, numbered lists, multi-level nesting |
| **Tables**            | Tabular data                 | Auto-sizing, header rows, cell formatting          |
| **Images**            | Media embedding              | Image insertion, sizing, positioning               |
| **Hyperlinks**        | External references          | URL linking, link styling                          |
| **Table of Contents** | Document navigation          | Automatic TOC generation, heading references       |
| **Page Setup**        | Document layout              | Margins, orientation, page dimensions              |
| **Sections**          | Multi-layout documents       | Different page setups per section                  |

## 🛠 Technical Implementation

### Server-Side Document Generation

All documents are generated server-side using Next.js API routes, providing several advantages:

- **Performance**: Keeps the client bundle lightweight
- **Security**: Sensitive operations remain server-side
- **Scalability**: Server resources handle document processing

### Document Creation Flow

```typescript
// 1. Client requests document via GET /api/docx/[example]
// 2. API route calls appropriate builder function
// 3. docx library generates document structure
// 4. Document is packed to ArrayBuffer
// 5. Response streams file with proper MIME type
```

### File Handling

```typescript
// Special handling for image-based examples
if (id === "images") {
  const filePath = join(process.cwd(), "public", "images", "sample.jpg");
  const buffer = await readFile(filePath);
  const built = await buildExample(id, buffer);
}
```

## 🔧 Development Workflow

### Available Scripts

```bash
npm run dev      # Start development server with Turbopack
npm run build    # Build for production with Turbopack
npm run start    # Start production server
npm run lint     # Run ESLint
```

### Adding New Examples

1. **Define the example type:**

   ```typescript
   // In src/lib/docxExamples.ts
   export type DocExampleId =
     | "basic" | "styles" | /* existing types */
     | "newExample";  // Add your new type
   ```

2. **Create the builder function:**

   ```typescript
   export async function buildNewExample(): Promise<BuiltDoc> {
     const doc = new Document({
       sections: [
         {
           /* your document structure */
         },
       ],
     });

     return {
       fileName: `new-example-${format(new Date(), "yyyyMMdd-HHmmss")}.docx`,
       buffer: await packToArrayBuffer(doc),
       mimeType:
         "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
     };
   }
   ```

3. **Add to the builder switch:**

   ```typescript
   // Update buildExample function to handle your new type
   ```

4. **Update the UI:**
   ```typescript
   // Add to examples array in src/app/page.tsx
   { id: "newExample", title: "New Example", desc: "Description" }
   ```

## 📚 API Endpoints

All endpoints return `.docx` files with appropriate headers:

| Endpoint                   | Document Type     | Special Features       |
| -------------------------- | ----------------- | ---------------------- |
| `/api/docx/basic`          | Basic formatting  | Text runs, spacing     |
| `/api/docx/styles`         | Custom styles     | Style definitions      |
| `/api/docx/headersFooters` | Headers/footers   | Page numbers, branding |
| `/api/docx/lists`          | Lists             | Multi-level numbering  |
| `/api/docx/table`          | Tables            | Auto-sizing, headers   |
| `/api/docx/images`         | Images            | File embedding         |
| `/api/docx/hyperlinks`     | Hyperlinks        | External references    |
| `/api/docx/toc`            | Table of Contents | Auto-generation        |
| `/api/docx/pageSetup`      | Page layout       | Margins, orientation   |
| `/api/docx/sections`       | Multi-section     | Different layouts      |

### Response Format

```
Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document
Content-Disposition: attachment; filename="example-20241003-143022.docx"
Cache-Control: no-store
```

## 📦 Dependencies

### Core Dependencies

- **Next.js 15.5.4**: React framework with App Router
- **React 19.1.0**: UI library
- **docx 9.5.1**: Document generation library
- **date-fns 4.1.0**: Date formatting utilities
- **Tailwind CSS 4.x**: Utility-first CSS framework

### Development Tools

- **TypeScript 5.x**: Type safety
- **ESLint 9.x**: Code linting
- **Turbopack**: Fast bundler for dev and build

## 🔗 Resources

- [docx Library Documentation](https://docx.js.org/)
- [docx GitHub Repository](https://github.com/dolanmiu/docx)
- [Next.js Documentation](https://nextjs.org/docs)
- [Tailwind CSS Documentation](https://tailwindcss.com/docs)

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Add your document example following the established patterns
4. Test your changes
5. Submit a pull request

## 📄 License

This project is a proof of concept for educational and demonstration purposes.

## Deploy on Vercel

The easiest way to deploy your Next.js app is to use the [Vercel Platform](https://vercel.com/new?utm_medium=default-template&filter=next.js&utm_source=create-next-app&utm_campaign=create-next-app-readme) from the creators of Next.js.

Check out our [Next.js deployment documentation](https://nextjs.org/docs/app/building-your-application/deploying) for more details.
