import './globals.css';

export const metadata = {
  title: 'Nexus Parser | Multi-format extraction',
  description: 'Extract emails and structured data from PDF, HTML, JS, CSV, JSON, Excel, and webpages',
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
