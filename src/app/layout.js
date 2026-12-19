import "./globals.css";

export const metadata = {
  title: "Controllo Ore Excel",
  description: "Utility di verifica quadrature ore lavorabili vs giustificate",
};

export default function RootLayout({ children }) {
  return (
    <html lang="it">
      <body className="bg-slate-50 text-slate-900 antialiased">{children}</body>
    </html>
  );
}
