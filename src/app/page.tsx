import Image from "next/image";

const examples: { id: string; title: string; desc: string }[] = [
  { id: "basic", title: "Basic", desc: "Paragraphs, bold/italic/underline" },
  { id: "styles", title: "Styles", desc: "Custom paragraph styles" },
  { id: "headersFooters", title: "Headers & Footers", desc: "Header, footer, page numbers" },
  { id: "lists", title: "Lists", desc: "Bullet and numbered lists" },
  { id: "table", title: "Table", desc: "Simple table with rows" },
  { id: "images", title: "Images", desc: "Embed images" },
  { id: "hyperlinks", title: "Hyperlinks", desc: "External links" },
  { id: "toc", title: "TOC", desc: "Table of contents" },
  { id: "pageSetup", title: "Page Setup", desc: "Margins, orientation" },
  { id: "sections", title: "Sections", desc: "Multiple sections & layouts" },
];

export default function Home() {
  return (
    <div className="min-h-screen bg-white">
      <header className="border-b">
        <div className="mx-auto max-w-6xl px-6 py-6 flex items-center justify-between">
          <h1 className="text-2xl font-bold">docx POC Demo</h1>
          <a className="text-blue-600 hover:underline" href="https://github.com/dolanmiu/docx" target="_blank" rel="noreferrer">docx library</a>
        </div>
      </header>
      <main className="mx-auto max-w-6xl px-6 py-10">
        <p className="text-gray-700 mb-6">Generate .docx examples server-side using Next.js API routes. Click any card to download.</p>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6">
          {examples.map((e) => (
            <a key={e.id} href={`/api/docx/${e.id}`} className="block rounded-lg border hover:shadow-md transition bg-white">
              <div className="p-5">
                <h2 className="text-lg font-semibold">{e.title}</h2>
                <p className="text-gray-600 text-sm">{e.desc}</p>
              </div>
            </a>
          ))}
        </div>
      </main>
      <footer className="border-t">
        <div className="mx-auto max-w-6xl px-6 py-6 text-sm text-gray-500">Built with Next.js, Tailwind CSS, and npm docx</div>
      </footer>
    </div>
  );
}
