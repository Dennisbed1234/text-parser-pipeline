import './globals.css';

export const metadata = {
  title: 'Parser & Admin Dashboard',
  description: 'Text parser pipeline and admin auditing dashboard',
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
