# Dashboard Logístico — Ecom Circle

Visualiza tu reporte diario de **Dropi** en segundos: despacho por departamento y
ciudad, mapa de Colombia, métricas, productos, transportadoras y novedades.

**Todo corre en tu navegador.** Tus datos nunca salen de tu computador — el Excel
se procesa localmente, no se sube a ningún servidor.

Este es un regalo para la comunidad Ecom Circle. Es tuyo: ábrelo, juega y mejóralo.

---

## Cómo correrlo

Necesitas [Node.js](https://nodejs.org) 18 o superior.

```bash
npm install
npm run dev
```

Abre el enlace que aparece (normalmente http://localhost:5173) y **arrastra tu
reporte `.xlsx` de Dropi** a la zona de carga.

---

## Cómo está hecho

| Archivo | Qué hace |
|---------|----------|
| `src/logistica-dashboard.tsx` | Todo el dashboard: lee el Excel, calcula métricas, dibuja el mapa y las tablas |
| `src/colombia-paths.json` | Los trazos SVG de cada departamento del mapa |
| `src/App.tsx` | El contenedor y el encabezado |
| `src/index.css` | Estilos base (Tailwind) |

Está construido con **Vite + React + Tailwind**. Si quieres cambiar colores,
agregar columnas, o inventar una nueva sección, todo está en
`src/logistica-dashboard.tsx`.

---

## Para publicar tu versión

```bash
npm run build
```

El sitio listo queda en la carpeta `dist/` — súbelo a Vercel, Netlify, o donde
quieras.

---

## Columnas que espera del reporte de Dropi

El Excel debe tener (entre otras): `ID`, `FECHA`, `ESTATUS`, `CIUDAD DESTINO`,
`DEPARTAMENTO DESTINO`, `TRANSPORTADORA`, `TOTAL DE LA ORDEN`, `GANANCIA`,
`PRODUCTO`, `CANTIDAD`, `NOVEDAD`. Es el reporte estándar que exporta Dropi.
