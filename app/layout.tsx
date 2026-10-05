import './globals.css';

export const metadata = {
  title: 'Text Parser · Extract & Export',
  description:
    'Futuristic URL intelligence extractor — emails & rows from PDF, HTML, JS, CSV, JSON, Excel, web. Bulk export TXT CSV XLS XLSX PDF JSON.',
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
