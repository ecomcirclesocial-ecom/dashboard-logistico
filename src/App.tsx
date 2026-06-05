import { LogisticaDashboard } from "./logistica-dashboard";

export default function App() {
  return (
    <div className="min-h-[100dvh] bg-[#0A0A0A] text-white pt-12 pb-20 px-4 md:px-6">
      <div className="max-w-7xl mx-auto">
        <header className="mb-8">
          <p className="text-xs tracking-widest uppercase text-[#FF5911] mb-3">
            Herramienta gratuita · Ecom Circle
          </p>
          <h1 className="font-extrabold text-4xl md:text-5xl mb-2">
            Dashboard Logístico
          </h1>
          <p className="text-white/40 text-sm max-w-md">
            Sube tu reporte diario de Dropi (.xlsx) y visualiza el estado de tus
            órdenes: despacho por departamento y ciudad, métricas, productos,
            transportadoras y novedades. Todo corre en tu navegador — tus datos
            nunca salen de tu computador.
          </p>
        </header>

        <LogisticaDashboard />

        <footer className="mt-16 text-center text-xs text-white/25">
          Hecho con ♥ por la comunidad Ecom Circle · Es tuyo: modifícalo a tu gusto
        </footer>
      </div>
    </div>
  );
}
