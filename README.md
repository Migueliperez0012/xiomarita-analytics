# Xiomarita Analytics PRO

Sistema de gestión comercial con inteligencia de negocio para un negocio de alimentos, carnes, huevos y accesorios para mascotas y animales de granja. Controla ventas, inventario, clientes y caja, y genera reportes y alertas automáticas.

![Panel de control](https://migueliperez0012.github.io/Miguellperez0012/assets/imagenes/xiomarita-dashboard-control.webp)

## Funcionalidades

- **Ventas** con distintos métodos de pago, ventas al contado y **fiadas** (cuentas por cobrar y abonos).
- **Inventario** con movimientos de stock.
- **Clientes**, **gastos** y **caja por método de pago**.
- **Devoluciones y anulaciones**: devoluciones parciales con validación de cantidades, reembolso por método y reposición opcional del inventario.
- **Dashboard** con gráficos interactivos (ECharts).
- **Xiomarita Intelligence**: alertas y recomendaciones basadas en reglas sobre stock, ventas, márgenes, devoluciones y deudas. No depende de servicios de IA externos.
- **Reportes**: PDF ejecutivo con gráficos y libro de Excel con varias hojas y fórmulas.

## Seguridad y datos

- Cuenta única de propietario con contraseña protegida con **hash scrypt** (mínimo 10 caracteres).
- Sesión con cookie `HttpOnly` y `SameSite`, comparación en tiempo constante, revocación de sesiones y **límite de intentos** de login.
- Cabeceras de seguridad con `helmet`.
- Base de datos **SQLite** central en el servidor, con **copia automática diaria** (se conservan hasta 30), copias manuales y respaldo/restauración en JSON validado.

## Tecnologías

Node.js 20+ · Express 5 · SQLite (sql.js) · Vite · ECharts · jsPDF · SheetJS · helmet · express-rate-limit

## Instalación

```bash
git clone https://github.com/MiguelIperez0012/xiomarita-analytics.git
cd xiomarita-analytics
npm install
npm run dev
```

Abre la URL que muestra Vite. En el primer inicio se crea el usuario propietario.

Versión de producción (puerto 3001):

```bash
npm run build
npm start
```

La carpeta `data/` (base de datos, copias y clave de sesión) se crea sola y **no se sube al repositorio**.

## Consideraciones

- Pensado para uso en una red local. Para exponerlo a Internet se recomienda HTTPS, copias externas y migrar a una base como PostgreSQL.
- La lógica del cliente está concentrada en `src/main.js`; dividirla en módulos es una mejora planificada.

## Historial de versiones

Ver [CHANGELOG_2.1.md](CHANGELOG_2.1.md) y [CHANGELOG_2.2.md](CHANGELOG_2.2.md).

## Autor

**Miguel Ángel Pérez Castrejón** · [Portafolio](https://migueliperez0012.github.io/Miguellperez0012/) · [LinkedIn](https://www.linkedin.com/in/miguel-angel-perez-castrejon-9434a5310/)
