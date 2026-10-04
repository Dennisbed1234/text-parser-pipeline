import './globals.css';

export const metadata = {
  title: 'URL intelligence extractor',
  description:
    'Extract emails and rows from PDF, HTML, JS, CSV, JSON, Excel and webpages. Bulk export TXT CSV XLS XLSX PDF JSON.',
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
