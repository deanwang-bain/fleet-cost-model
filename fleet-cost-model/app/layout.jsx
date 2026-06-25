export const metadata = {
  title: 'Fleet O&O Cost Model + News Simulation',
  description: 'Mining fleet owning & operating cost model with a live News -> Impact -> Scenario layer.',
};

export default function RootLayout({ children }) {
  return (
    <html lang="en">
      <body style={{ margin: 0, background: '#16130d' }}>{children}</body>
    </html>
  );
}
