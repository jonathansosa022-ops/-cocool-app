import React, { createContext, useContext, useState, useEffect, useMemo, useRef } from 'react';
import {
  LayoutDashboard, ShoppingCart, Package, Wallet, Settings, Plus, X, Check,
  Clock, ArrowUpRight, ArrowDownRight, TrendingUp, Minus, Trash2, Download,
  Upload, CreditCard, Users, Thermometer, Percent, Banknote, BarChart3, CalendarRange,
  Truck, PackagePlus,
} from 'lucide-react';
import {
  ResponsiveContainer, BarChart, Bar, LineChart, Line, AreaChart, Area, ComposedChart,
  XAxis, YAxis, CartesianGrid, Tooltip, Legend,
} from 'recharts';
import { doc, onSnapshot, setDoc } from 'firebase/firestore';
import { db as firestore } from './firebase';
import * as XLSX from 'xlsx';

/* ============================================================
   NOTA TÉCNICA: el estado se sincroniza en tiempo real con Cloud
   Firestore (Firebase) en vez de localStorage, así el celular y la
   PC comparten los mismos datos automáticamente — cualquier cambio
   en un dispositivo aparece solo en los demás en segundos. Ver
   src/firebase.js para la configuración del proyecto de Firebase.
   Dentro del sandbox de Artifacts de Claude, Firestore no puede
   conectarse (no hay red de salida a Google), así que la app queda
   funcionando solo en memoria con los datos de ejemplo mientras la
   probás acá. Una vez desplegada como proyecto propio, sincroniza
   normalmente. El módulo de Ajustes además sigue incluyendo
   Exportar/Importar JSON, útil como respaldo manual adicional.
   ============================================================ */

/* ------------------------------------------------------------
   1. HELPERS
   ------------------------------------------------------------ */
const formatGs = (n) =>
  new Intl.NumberFormat('es-PY', { style: 'currency', currency: 'PYG', maximumFractionDigits: 0 }).format(n || 0);

const formatGsCompact = (n) => {
  const abs = Math.abs(n || 0);
  if (abs >= 1000000) return `${(n / 1000000).toFixed(1)}M`;
  if (abs >= 1000) return `${(n / 1000).toFixed(0)}K`;
  return `${n || 0}`;
};

const todayISO = () => new Date().toISOString().slice(0, 10);
const monthKey = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
const daysInMonth = (d = new Date()) => new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
const nextId = (arr) => (arr.length ? Math.max(...arr.map((x) => x.id)) + 1 : 1);
const clampPct = (n) => Math.min(100, Math.max(0, n));
const mesLabelCorto = (mk) => new Date(`${mk}-02`).toLocaleDateString('es-PY', { month: 'short', year: '2-digit' });

// --- Helpers de rangos de fecha (todo en formato ISO 'YYYY-MM-DD', en hora local) ---
const toISO = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const addDays = (iso, n) => { const d = new Date(`${iso}T00:00:00`); d.setDate(d.getDate() + n); return toISO(d); };
const enRango = (fecha, desde, hasta) => (!desde || fecha >= desde) && (!hasta || fecha <= hasta);
const diaSemanaLabel = (iso) => {
  const label = new Date(`${iso}T00:00:00`).toLocaleDateString('es-PY', { weekday: 'short', day: 'numeric', month: 'short' });
  return label.charAt(0).toUpperCase() + label.slice(1);
};
const fechaLarga = (iso) => new Date(`${iso}T00:00:00`).toLocaleDateString('es-PY', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
const DIAS_SEMANA = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];

// Calcula el rango (desde, hasta) para cada preset del selector de fechas.
// La semana arranca el lunes, como se usa en Paraguay.
const rangoPreset = (preset, base = new Date()) => {
  const hoy = toISO(base);
  const y = base.getFullYear();
  const m = String(base.getMonth() + 1).padStart(2, '0');
  switch (preset) {
    case 'hoy': return { desde: hoy, hasta: hoy };
    case 'ayer': { const a = addDays(hoy, -1); return { desde: a, hasta: a }; }
    case 'semana': {
      const dow = (base.getDay() + 6) % 7; // 0 = lunes
      const lunes = addDays(hoy, -dow);
      return { desde: lunes, hasta: addDays(lunes, 6) };
    }
    case 'semana_pasada': {
      const dow = (base.getDay() + 6) % 7;
      const lunes = addDays(hoy, -dow - 7);
      return { desde: lunes, hasta: addDays(lunes, 6) };
    }
    case 'mes': return { desde: `${y}-${m}-01`, hasta: `${y}-${m}-${String(daysInMonth(base)).padStart(2, '0')}` };
    case 'mes_pasado': {
      const d = new Date(y, base.getMonth() - 1, 1);
      const mm = String(d.getMonth() + 1).padStart(2, '0');
      return { desde: `${d.getFullYear()}-${mm}-01`, hasta: `${d.getFullYear()}-${mm}-${String(daysInMonth(d)).padStart(2, '0')}` };
    }
    case 'anio': return { desde: `${y}-01-01`, hasta: `${y}-12-31` };
    case 'todo': return { desde: '', hasta: '' };
    default: return { desde: hoy, hasta: hoy };
  }
};

const PRESETS_FECHA = [
  { id: 'hoy', label: 'Hoy' },
  { id: 'ayer', label: 'Ayer' },
  { id: 'semana', label: 'Esta semana' },
  { id: 'semana_pasada', label: 'Semana pasada' },
  { id: 'mes', label: 'Este mes' },
  { id: 'mes_pasado', label: 'Mes pasado' },
  { id: 'anio', label: 'Este año' },
  { id: 'todo', label: 'Todo' },
  { id: 'custom', label: 'Personalizado' },
];

// Hook que mantiene el estado de un rango de fechas (preset + desde/hasta).
function useRangoFechas(presetInicial = 'mes') {
  const [preset, setPreset] = useState(presetInicial);
  const [custom, setCustom] = useState(() => rangoPreset('mes'));
  const rango = preset === 'custom' ? custom : rangoPreset(preset);
  const label = (() => {
    if (preset === 'todo') return 'Todo el historial';
    if (preset === 'custom') return `${custom.desde || '…'} → ${custom.hasta || '…'}`;
    const p = PRESETS_FECHA.find((x) => x.id === preset);
    return rango.desde === rango.hasta ? `${p.label} · ${diaSemanaLabel(rango.desde)}` : `${p.label} · ${rango.desde} → ${rango.hasta}`;
  })();
  return { preset, setPreset, custom, setCustom, desde: rango.desde, hasta: rango.hasta, label };
}

/* ------------------------------------------------------------
   2. DATOS MOCK INICIALES (editables desde la UI)
   ------------------------------------------------------------ */
const MOCK_PRODUCTOS = [
  { id: 1, nombre: 'Coco Entero B2C', categoria: 'Coco Fresco', canal_objetivo: 'B2C', costo_variable: 8000, precio_b2c: 15000, precio_b2b: 11000, stock: 40 },
  { id: 2, nombre: 'Helado de Coco', categoria: 'Helados', canal_objetivo: 'B2C', costo_variable: 4500, precio_b2c: 12000, precio_b2b: 9000, stock: 50 },
  { id: 3, nombre: 'Coco Personalizado Eventos', categoria: 'Personalizados', canal_objetivo: 'Evento', costo_variable: 9500, precio_b2c: 18000, precio_b2b: 18000, stock: 30 },
  { id: 4, nombre: 'Smoothie de Coco', categoria: 'Bebidas', canal_objetivo: 'B2C', costo_variable: 6000, precio_b2c: 15000, precio_b2b: 11500, stock: 35 },
];

const MOCK_CONTACTOS = [
  { id: 1, tipo: 'Cliente', nombre: 'Hotel Guaraní' },
  { id: 2, tipo: 'Cliente', nombre: 'Resort Yguazú' },
  { id: 3, tipo: 'Cliente', nombre: 'Eventos del Sur SRL' },
  { id: 4, tipo: 'Proveedor', nombre: 'Abasto Central' },
];

// Punto de partida: solo el mes actual tiene transacciones de ejemplo (editables).
// Los meses y años anteriores/posteriores quedan vacíos a propósito: cargalos vos
// desde Ventas (POS) eligiendo la fecha que corresponda, o desde Caja y Cuentas,
// y van a aparecer automáticamente en el Dashboard y en Reportes.
const VENTAS_MES_ACTUAL = [
  { id: 1, fecha: '2026-08-02', canal: 'B2C', producto_id: 1, cantidad: 20, precio_unitario: 15000, total: 300000, costo_total: 160000, margen: 140000, metodo_pago: 'Efectivo', contacto_id: null, estado_cobro: 'Cobrado' },
  { id: 2, fecha: '2026-08-05', canal: 'B2B', producto_id: 3, cantidad: 10, precio_unitario: 18000, total: 180000, costo_total: 95000, margen: 85000, metodo_pago: 'Crédito', contacto_id: 1, estado_cobro: 'Pendiente' },
  { id: 3, fecha: '2026-08-10', canal: 'Evento', producto_id: 3, cantidad: 25, precio_unitario: 18000, total: 450000, costo_total: 237500, margen: 212500, metodo_pago: 'Transferencia', contacto_id: null, estado_cobro: 'Cobrado' },
  { id: 4, fecha: '2026-08-15', canal: 'B2C', producto_id: 2, cantidad: 15, precio_unitario: 12000, total: 180000, costo_total: 67500, margen: 112500, metodo_pago: 'Efectivo', contacto_id: null, estado_cobro: 'Cobrado' },
  { id: 5, fecha: '2026-08-18', canal: 'B2B', producto_id: 4, cantidad: 20, precio_unitario: 11500, total: 230000, costo_total: 120000, margen: 110000, metodo_pago: 'Transferencia', contacto_id: null, estado_cobro: 'Cobrado' },
];
const MOVIMIENTOS_MES_ACTUAL = [
  { id: 1, fecha: '2026-08-02', tipo: 'Ingreso', categoria: 'Venta', monto: 300000, descripcion: 'Venta B2C - 1 producto(s) (Efectivo)' },
  { id: 2, fecha: '2026-08-04', tipo: 'Egreso', categoria: 'Compra Mercadería', monto: 280000, descripcion: 'Compra a Abasto Central', compra_id: 1 },
  { id: 3, fecha: '2026-08-10', tipo: 'Ingreso', categoria: 'Venta', monto: 450000, descripcion: 'Venta Evento - 1 producto(s) (Transferencia)' },
  { id: 4, fecha: '2026-08-15', tipo: 'Ingreso', categoria: 'Venta', monto: 180000, descripcion: 'Venta B2C - 1 producto(s) (Efectivo)' },
  { id: 5, fecha: '2026-08-15', tipo: 'Egreso', categoria: 'Sueldos', monto: 550000, descripcion: 'Sueldo quincena' },
  { id: 6, fecha: '2026-08-16', tipo: 'Egreso', categoria: 'Flete', monto: 40000, descripcion: 'Transporte pedido evento' },
  { id: 7, fecha: '2026-08-17', tipo: 'Egreso', categoria: 'Servicios', monto: 95000, descripcion: 'Luz y agua del local' },
  { id: 8, fecha: '2026-08-18', tipo: 'Ingreso', categoria: 'Venta', monto: 230000, descripcion: 'Venta B2B - 1 producto(s) (Transferencia)' },
];

const MOCK_VENTAS = VENTAS_MES_ACTUAL;
const MOCK_MOVIMIENTOS = MOVIMIENTOS_MES_ACTUAL;

const MOCK_CUENTAS_COBRAR = [
  { id: 1, contacto_id: 1, monto_total: 180000, monto_pagado: 0, estado: 'Pendiente', fecha_vencimiento: '2026-09-04', canal: 'B2B' },
];

const MOCK_CUENTAS_PAGAR = [
  { id: 1, acreedor: 'Abasto Central', tipo: 'Proveedor', monto_total: 150000, monto_pagado: 0, estado: 'Pendiente', fecha_vencimiento: '2026-08-28' },
  { id: 2, acreedor: 'Banco Familiar', tipo: 'Préstamo', monto_total: 400000, monto_pagado: 0, estado: 'Pendiente', fecha_vencimiento: '2026-08-30' },
];

// Registro estructurado de compras de stock (proveedor + insumo/producto comprado,
// como texto libre, + cantidad + costo). Esta entrada es la misma compra que ya
// generó el egreso de caja "Compra Mercadería" del 2026-08-04, con el detalle completo.
const MOCK_COMPRAS = [
  { id: 1, fecha: '2026-08-04', proveedor_id: 4, insumo: 'Cocos frescos', cantidad: 35, costo_unitario: 8000, costo_total: 280000 },
];

const MOCK_CONFIG = {
  metaPE: 6000000,
  costosFijos: 3216000,
  cajaInicial: 300000,
  costoInsumoBase: 8000, // ej: costo por coco en Abasto
  // Comisión (%) que cobra cada medio de pago. Se registra como egreso
  // "Comisión Medio de Pago" al confirmar la venta, así el flujo de caja
  // refleja lo que realmente entra. Editable desde Ajustes.
  comisiones: { Efectivo: 0, Transferencia: 0, POS: 4, 'QR / Billetera': 1.5, Crédito: 0 },
  // Interruptor general: mientras esté apagado no se descuenta ninguna comisión.
  comisionesActivas: false,
};

// Métodos de pago del POS. "POS" = tarjeta débito/crédito por posnet;
// "QR / Billetera" = Tigo Money, Personal Pay, Zimple, QR bancario.
const METODOS_PAGO = ['Efectivo', 'Transferencia', 'POS', 'QR / Billetera', 'Crédito'];
const METODO_TONE = { Efectivo: 'emerald', Transferencia: 'slate', POS: 'amber', 'QR / Billetera': 'amber', Crédito: 'rose' };

const CATEGORIAS_INGRESO = ['Venta', 'Cobro CxC', 'Otro Ingreso'];
const CATEGORIAS_EGRESO = [
  'Compra Mercadería', 'Sueldos', 'Alquiler', 'Servicios', 'Flete', 'Marketing',
  'Comisión Medio de Pago', 'Impuestos', 'Mantenimiento', 'Pago CxP', 'Otro Egreso',
];

// Empleados (módulo Sueldos). Los pagos siguen viviendo en "pagosPersonal".
const MOCK_EMPLEADOS = [];
const FRECUENCIAS_SUELDO = ['Semanal', 'Quincenal', 'Mensual'];
const CANALES = ['B2C', 'B2B', 'Evento'];
const CANALES_PRODUCTO = ['B2C', 'B2B', 'Evento', 'Todos'];
const CANAL_TONE = { B2C: 'emerald', B2B: 'slate', Evento: 'amber' };

/* ------------------------------------------------------------
   3. CONTEXTO DE DATOS
   ------------------------------------------------------------ */
const DataContext = createContext(null);
const useData = () => useContext(DataContext);

// Hook que reemplaza a useState pero guarda y escucha los cambios en un
// documento de Firestore (colección "cocool_data"). Cualquier dispositivo que
// abra la app queda suscripto en tiempo real: si otro dispositivo cambia algo,
// este recibe la actualización sola, sin recargar la página.
//
// REGLA DE SEGURIDAD: al abrir la app NUNCA se escribe en Firestore. Sin
// conexión, Firestore avisa "el documento no existe" (exists() = false con
// fromCache = true) aunque en el servidor sí exista. Antes eso hacía que se
// guardaran los datos de ejemplo encima de los reales. Ahora:
//  - solo se confía en "no existe" si lo confirma el servidor, y aun así se
//    arranca con "vacio" sin guardar nada;
//  - hasta tener los datos reales no se permite guardar.
// Estados: 'cargando' | 'sin-conexion' | 'error' | 'listo'
function useSyncedState(key, vacio) {
  const [value, setValue] = useState(vacio);
  const [estado, setEstado] = useState('cargando');
  const puedeGuardar = useRef(false);

  useEffect(() => {
    const ref = doc(firestore, 'cocool_data', key);
    const unsubscribe = onSnapshot(
      ref,
      { includeMetadataChanges: true },
      (snap) => {
        if (snap.exists()) {
          setValue(snap.data().value);
        } else if (snap.metadata.fromCache) {
          // Sin respuesta del servidor: no sabemos qué hay guardado.
          if (!puedeGuardar.current) setEstado('sin-conexion');
          return;
        }
        puedeGuardar.current = true;
        setEstado('listo');
      },
      (error) => {
        console.error(`No se pudo sincronizar "${key}" con Firestore:`, error);
        puedeGuardar.current = false;
        setEstado('error');
      }
    );
    return unsubscribe;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key]);

  const updateValue = (updater) => {
    if (!puedeGuardar.current) {
      console.error(`Guardado bloqueado: "${key}" todavía no se leyó de Firestore.`);
      return;
    }
    setValue((prev) => {
      const next = typeof updater === 'function' ? updater(prev) : updater;
      setDoc(doc(firestore, 'cocool_data', key), { value: next }).catch((err) =>
        console.error(`No se pudo guardar "${key}" en Firestore:`, err)
      );
      return next;
    });
  };

  return [value, updateValue, estado];
}

function DataProvider({ children }) {
  const [productos, setProductos, l1] = useSyncedState('productos', []);
  const [contactos, setContactos, l2] = useSyncedState('contactos', []);
  const [ventas, setVentas, l3] = useSyncedState('ventas', []);
  const [compras, setCompras, l4] = useSyncedState('compras', []);
  const [movimientos, setMovimientos, l5] = useSyncedState('movimientos', []);
  const [cuentasCobrar, setCuentasCobrar, l6] = useSyncedState('cuentasCobrar', []);
  const [cuentasPagar, setCuentasPagar, l7] = useSyncedState('cuentasPagar', []);
  const [configRaw, setConfig, l8] = useSyncedState('config', MOCK_CONFIG);
  const [pagosPersonal, setPagosPersonal, l9] = useSyncedState('pagosPersonal', []);
  const [empleados, setEmpleados, l10] = useSyncedState('empleados', []);

  // Config con valores por defecto para claves nuevas (ej. comisiones), así el
  // documento ya guardado en Firestore sigue funcionando sin migración.
  const config = useMemo(
    () => ({ ...MOCK_CONFIG, ...configRaw, comisiones: { ...MOCK_CONFIG.comisiones, ...(configRaw?.comisiones || {}) } }),
    [configRaw]
  );
  const comisionDe = (metodo) => (config.comisionesActivas ? Number(config.comisiones?.[metodo] || 0) : 0);

  // Borra los egresos de comisión que se generaron automáticamente en ventas.
  const borrarComisionesRegistradas = () => {
    const n = movimientos.filter((m) => m.comision_venta).length;
    setMovimientos((prev) => prev.filter((m) => !m.comision_venta));
    return n;
  };

  const estados = [l1, l2, l3, l4, l5, l6, l7, l8, l9, l10];
  const listo = estados.every((e) => e === 'listo');
  const problema = estados.includes('error') ? 'error' : estados.includes('sin-conexion') ? 'sin-conexion' : null;

  const nombreContacto = (id) => contactos.find((c) => c.id === id)?.nombre || 'Consumidor final';

  const addContacto = (c) => setContactos((prev) => [...prev, { ...c, id: nextId(prev) }]);
  const updateContacto = (id, field, value) =>
    setContactos((prev) => prev.map((c) => (c.id === id ? { ...c, [field]: value } : c)));
  const deleteContacto = (id) => setContactos((prev) => prev.filter((c) => c.id !== id));

  const updateProducto = (id, field, value) =>
    setProductos((prev) => prev.map((p) => (p.id === id ? { ...p, [field]: value } : p)));

  const addProducto = (p) => setProductos((prev) => [...prev, { ...p, id: nextId(prev) }]);

  const deleteProducto = (id) => setProductos((prev) => prev.filter((p) => p.id !== id));

  // Suma/resta stock por id de producto: deltas = { [id]: +/-unidades }.
  const ajustarStock = (deltas) => {
    const ids = Object.keys(deltas).filter((k) => deltas[k]);
    if (!ids.length) return;
    setProductos((prev) =>
      prev.map((p) => (deltas[p.id] ? { ...p, stock: Math.max(0, (Number(p.stock) || 0) + deltas[p.id]) } : p))
    );
  };
  const sumarDelta = (deltas, id, n) => { if (id != null && n) deltas[id] = (deltas[id] || 0) + n; };

  // Une dos productos en uno: el stock del origen se suma al destino, su precio
  // queda como precio alternativo del destino, y las ventas y compras pasan al
  // destino conservando el precio con que se vendieron. Luego se borra el origen.
  const fusionarProductos = (destinoId, origenId) => {
    const destino = productos.find((p) => p.id === destinoId);
    const origen = productos.find((p) => p.id === origenId);
    if (!destino || !origen || destinoId === origenId) return;
    const stockOrigen = origen.stock_base_id ? 0 : Number(origen.stock) || 0;
    const extras = [...(destino.precios_extra || [])];
    [origen.precio_b2c, ...(origen.precios_extra || [])].forEach((pr) => {
      if (pr && pr !== destino.precio_b2c && !extras.includes(pr)) extras.push(pr);
    });
    setProductos((prev) =>
      prev
        .filter((p) => p.id !== origenId)
        .map((p) => {
          if (p.id === destinoId) return { ...p, stock: (Number(p.stock) || 0) + stockOrigen, precios_extra: extras.sort((a, b) => a - b) };
          if (p.stock_base_id === origenId) return { ...p, stock_base_id: destinoId };
          return p;
        })
    );
    setVentas((prev) =>
      prev.map((v) => {
        let nv = v;
        if (v.producto_id === origenId) nv = { ...nv, producto_id: destinoId, precio_fijo: true };
        if (consumoDeVenta(v).id === origenId) nv = { ...nv, stock_id: destinoId, unidades_stock: consumoDeVenta(v).unidades };
        return nv;
      })
    );
    setCompras((prev) => prev.map((c) => (c.producto_id === origenId ? { ...c, producto_id: destinoId } : c)));
  };

  // Vincula un producto al stock de otro (o lo desvincula con baseId = null).
  // Si traspasar es true, las unidades que tenía el producto pasan al stock base.
  const vincularStock = (id, baseId, unidades = 1, traspasar = false) => {
    setProductos((prev) => {
      const prod = prev.find((p) => p.id === id);
      const mover = traspasar && baseId ? Number(prod?.stock) || 0 : 0;
      return prev.map((p) => {
        if (p.id === id) return { ...p, stock_base_id: baseId || null, unidades_stock: Math.max(1, Number(unidades) || 1), stock: mover ? 0 : p.stock };
        if (mover && p.id === baseId) return { ...p, stock: (Number(p.stock) || 0) + mover };
        return p;
      });
    });
  };

  // Registra una compra a un proveedor: guarda el detalle (insumo como texto libre,
  // así podés anotar cualquier cosa: pajitas, hielo, decorativos, etc.) y genera el
  // egreso de caja correspondiente, vinculado a la compra (compra_id) para que
  // quede todo cruzado contablemente.
  const registrarCompra = ({ fecha, proveedorId, insumo, cantidad, costoUnitario, productoId = null }) => {
    const costoTotal = cantidad * costoUnitario;
    const compraId = nextId(compras);
    const movId = nextId(movimientos);
    // Si eligieron un producto que usa stock compartido, la compra va al stock base.
    if (productoId) productoId = fuenteStock(productos, productoId).id;

    setCompras((prev) => [
      ...prev,
      { id: compraId, fecha, proveedor_id: proveedorId, insumo, cantidad, costo_unitario: costoUnitario, costo_total: costoTotal, producto_id: productoId || null },
    ]);
    // Si la compra está asociada a un producto del catálogo, suma al stock real.
    if (productoId) {
      setProductos((prev) => prev.map((p) => (p.id === productoId ? { ...p, stock: (Number(p.stock) || 0) + cantidad } : p)));
    }
    setMovimientos((prev) => [
      ...prev,
      { id: movId, compra_id: compraId, fecha, tipo: 'Egreso', categoria: 'Compra Mercadería', monto: costoTotal, descripcion: `Compra de ${insumo} a ${nombreContacto(proveedorId)}` },
    ]);
    return costoTotal;
  };

  // Edita una compra ya cargada (insumo, proveedor, cantidad, costo o fecha) y
  // actualiza el egreso de caja vinculado para que Caja, Dashboard y Reportes
  // sigan cuadrando.
  const updateCompra = (id, patch) => {
    const old = compras.find((c) => c.id === id);
    if (!old) return;
    const merged = { ...old, ...patch };
    if (patch.producto_id) merged.producto_id = fuenteStock(productos, patch.producto_id).id;
    merged.costo_total = merged.cantidad * merged.costo_unitario;

    setCompras((prev) => prev.map((c) => (c.id === id ? merged : c)));

    // Ajusta el stock por la diferencia (maneja cambio de producto o de cantidad).
    const oldProd = old.producto_id || null;
    const newProd = merged.producto_id || null;
    if (oldProd !== newProd || old.cantidad !== merged.cantidad) {
      setProductos((prev) =>
        prev.map((p) => {
          let stock = Number(p.stock) || 0;
          if (oldProd && p.id === oldProd) stock -= old.cantidad;
          if (newProd && p.id === newProd) stock += merged.cantidad;
          return stock !== p.stock ? { ...p, stock: Math.max(0, stock) } : p;
        })
      );
    }

    setMovimientos((prev) =>
      prev.map((m) =>
        m.compra_id === id
          ? { ...m, fecha: merged.fecha, monto: merged.costo_total, descripcion: `Compra de ${merged.insumo} a ${nombreContacto(merged.proveedor_id)}` }
          : m
      )
    );
  };

  // Elimina una compra y borra el egreso de caja vinculado, para no dejar
  // números fantasma dando vueltas.
  const deleteCompra = (id) => {
    const old = compras.find((c) => c.id === id);
    if (old && old.producto_id) {
      setProductos((prev) =>
        prev.map((p) => (p.id === old.producto_id ? { ...p, stock: Math.max(0, (Number(p.stock) || 0) - old.cantidad) } : p))
      );
    }
    setCompras((prev) => prev.filter((c) => c.id !== id));
    setMovimientos((prev) => prev.filter((m) => m.compra_id !== id));
  };

  // Registra una venta (posiblemente con varios productos en el carrito).
  // Cada línea del carrito genera su propia venta Y su propio movimiento de
  // caja o cuenta por cobrar, vinculado por venta_id — así cada venta se puede
  // editar o eliminar de forma independiente sin desordenar la contabilidad.
  const registrarVentaCarrito = ({ canal, items, metodoPago, contactoId, fechaVencimiento, fecha }) => {
    const fechaVenta = fecha || todayISO();
    let totalVenta = 0;
    const lineas = [];

    items.forEach((item) => {
      const prod = productos.find((p) => p.id === item.producto_id);
      if (!prod) return;
      // item.precio = precio elegido en el POS (ej. Coco a 30.000); si no, el del canal.
      const precioUnit = item.precio != null ? Number(item.precio) : canal === 'B2B' ? prod.precio_b2b : prod.precio_b2c;
      const total = precioUnit * item.cantidad;
      const costo = prod.costo_variable * item.cantidad;
      totalVenta += total;
      const f = fuenteStock(productos, prod);
      lineas.push({
        producto_id: item.producto_id, nombreProd: prod.nombre, cantidad: item.cantidad,
        precio_unitario: precioUnit, total, costo_total: costo, margen: total - costo,
        stock_id: f.id, unidades_stock: item.cantidad * f.factor,
        precio_fijo: item.precio != null,
      });
    });

    // Descuenta del stock correspondiente (propio o compartido).
    const deltasVenta = {};
    lineas.forEach((l) => sumarDelta(deltasVenta, l.stock_id, -l.unidades_stock));
    ajustarStock(deltasVenta);

    let ventaId = nextId(ventas);
    let cxcId = nextId(cuentasCobrar);
    let movId = nextId(movimientos);
    const nuevasVentas = [];
    const nuevasCxc = [];
    const nuevosMov = [];

    lineas.forEach((l) => {
      const id = ventaId++;
      nuevasVentas.push({
        id, fecha: fechaVenta, canal, producto_id: l.producto_id, cantidad: l.cantidad,
        precio_unitario: l.precio_unitario, total: l.total, costo_total: l.costo_total, margen: l.margen,
        stock_id: l.stock_id, unidades_stock: l.unidades_stock,
        ...(l.precio_fijo ? { precio_fijo: true } : {}),
        metodo_pago: metodoPago, contacto_id: contactoId || null,
        estado_cobro: metodoPago === 'Crédito' ? 'Pendiente' : 'Cobrado',
      });
      if (metodoPago === 'Crédito') {
        nuevasCxc.push({
          id: cxcId++, venta_id: id, contacto_id: contactoId, monto_total: l.total, monto_pagado: 0,
          estado: 'Pendiente', fecha_vencimiento: fechaVencimiento, canal, fecha: fechaVenta,
        });
      } else {
        nuevosMov.push({
          id: movId++, venta_id: id, fecha: fechaVenta, tipo: 'Ingreso', categoria: 'Venta', metodo_pago: metodoPago, canal,
          monto: l.total, descripcion: `Venta ${canal} - ${l.nombreProd} x${l.cantidad} (${metodoPago})`,
        });
      }
    });

    // Comisión del medio de pago (POS, QR): un egreso vinculado a la venta,
    // para que el neto de caja sea lo que realmente entra.
    const pctComision = metodoPago === 'Crédito' ? 0 : comisionDe(metodoPago);
    if (pctComision > 0 && totalVenta > 0) {
      const comision = Math.round((totalVenta * pctComision) / 100);
      if (comision > 0) {
        nuevosMov.push({
          id: movId++, venta_id: nuevasVentas[0]?.id, comision_venta: true, fecha: fechaVenta, tipo: 'Egreso', categoria: 'Comisión Medio de Pago',
          metodo_pago: metodoPago, monto: comision, descripcion: `Comisión ${pctComision}% ${metodoPago} sobre ${formatGs(totalVenta)}`,
        });
      }
    }

    setVentas((prev) => [...prev, ...nuevasVentas]);
    if (nuevasCxc.length) setCuentasCobrar((prev) => [...prev, ...nuevasCxc]);
    if (nuevosMov.length) setMovimientos((prev) => [...prev, ...nuevosMov]);

    return totalVenta;
  };

  // Edita una venta ya cargada: fecha, canal, producto y cantidad recalculan
  // precio/total/margen y ajustan el stock por la diferencia. El método de
  // pago no se toca acá (ver nota en la UI) para no tener que migrar entre un
  // ingreso de caja y una cuenta por cobrar.
  const updateVenta = (id, patch) => {
    const old = ventas.find((v) => v.id === id);
    if (!old) return;
    const merged = { ...old, ...patch };
    const prod = productos.find((p) => p.id === merged.producto_id);
    // Precio elegido a mano (patch.precio_unitario) o venta hecha con un precio
    // alternativo: se respeta ese precio. Si cambia el producto, vuelve al del canal.
    if (patch.precio_unitario != null) merged.precio_fijo = true;
    if (patch.producto_id != null && patch.producto_id !== old.producto_id) merged.precio_fijo = false;
    if (prod) {
      merged.precio_unitario = merged.precio_fijo
        ? Number(merged.precio_unitario)
        : merged.canal === 'B2B' ? prod.precio_b2b : prod.precio_b2c;
      merged.total = merged.precio_unitario * merged.cantidad;
      merged.costo_total = prod.costo_variable * merged.cantidad;
      merged.margen = merged.total - merged.costo_total;
    }

    // Si cambió el producto o la cantidad, se recalcula de qué stock sale.
    if (merged.producto_id !== old.producto_id || merged.cantidad !== old.cantidad) {
      const f = fuenteStock(productos, merged.producto_id);
      merged.stock_id = f.id;
      merged.unidades_stock = merged.cantidad * f.factor;
    }

    setVentas((prev) => prev.map((v) => (v.id === id ? merged : v)));

    // Devuelve lo que consumía la venta original y descuenta lo nuevo.
    const cOld = consumoDeVenta(old);
    const cNew = consumoDeVenta(merged);
    if (cOld.id !== cNew.id || cOld.unidades !== cNew.unidades) {
      const d = {};
      sumarDelta(d, cOld.id, cOld.unidades);
      sumarDelta(d, cNew.id, -cNew.unidades);
      ajustarStock(d);
    }

    setMovimientos((prev) =>
      prev.map((m) => (m.venta_id === id ? { ...m, fecha: merged.fecha, monto: merged.total } : m))
    );
    setCuentasCobrar((prev) =>
      prev.map((c) => (c.venta_id === id ? { ...c, fecha: merged.fecha, canal: merged.canal, monto_total: merged.total } : c))
    );
  };

  // Elimina una venta: revierte el stock y borra el ingreso o la cuenta por
  // cobrar vinculada.
  const deleteVenta = (id) => {
    const old = ventas.find((v) => v.id === id);
    if (!old) return;
    setVentas((prev) => prev.filter((v) => v.id !== id));
    const c = consumoDeVenta(old);
    ajustarStock({ [c.id]: c.unidades });
    setMovimientos((prev) => prev.filter((m) => m.venta_id !== id));
    setCuentasCobrar((prev) => prev.filter((c) => c.venta_id !== id));
  };

  const addMovimiento = (m) => setMovimientos((prev) => [...prev, { ...m, id: nextId(prev) }]);

  // Solo se usan desde la UI para movimientos cargados a mano (sin venta_id
  // ni compra_id) — los generados automáticamente se editan desde su origen.
  const updateMovimiento = (id, patch) =>
    setMovimientos((prev) => prev.map((m) => (m.id === id ? { ...m, ...patch } : m)));
  const deleteMovimiento = (id) => setMovimientos((prev) => prev.filter((m) => m.id !== id));

  const marcarCobrado = (cxc) => {
    const saldo = cxc.monto_total - cxc.monto_pagado;
    setCuentasCobrar((prev) => prev.map((c) => (c.id === cxc.id ? { ...c, estado: 'Pagado', monto_pagado: c.monto_total } : c)));
    addMovimiento({ fecha: todayISO(), tipo: 'Ingreso', categoria: 'Cobro CxC', monto: saldo, descripcion: `Cobro de ${nombreContacto(cxc.contacto_id)}` });
  };

  const updateCuentaCobrar = (id, patch) =>
    setCuentasCobrar((prev) => prev.map((c) => (c.id === id ? { ...c, ...patch } : c)));
  const deleteCuentaCobrar = (id) => setCuentasCobrar((prev) => prev.filter((c) => c.id !== id));

  const marcarPagado = (cxp) => {
    const saldo = cxp.monto_total - cxp.monto_pagado;
    setCuentasPagar((prev) => prev.map((c) => (c.id === cxp.id ? { ...c, estado: 'Pagado', monto_pagado: c.monto_total } : c)));
    addMovimiento({ fecha: todayISO(), tipo: 'Egreso', categoria: 'Pago CxP', monto: saldo, descripcion: `Pago a ${cxp.acreedor}` });
  };

  const updateCuentaPagar = (id, patch) =>
    setCuentasPagar((prev) => prev.map((c) => (c.id === id ? { ...c, ...patch } : c)));
  const deleteCuentaPagar = (id) => setCuentasPagar((prev) => prev.filter((c) => c.id !== id));

  const addCuentaPagar = (c) => setCuentasPagar((prev) => [...prev, { ...c, id: nextId(prev), monto_pagado: 0, estado: 'Pendiente' }]);

  // Pagos de personal: cada pago genera un egreso de caja (categoría Sueldos)
  // vinculado por pago_personal_id, así se cruza con Caja, Dashboard y Reportes.
  const registrarPagoPersonal = ({ fecha, empleado, concepto, monto, nota, empleadoId = null, metodoPago = 'Efectivo', periodo = '' }) => {
    const id = nextId(pagosPersonal);
    const movId = nextId(movimientos);
    setPagosPersonal((prev) => [...prev, { id, fecha, empleado, concepto, monto, nota: nota || '', empleado_id: empleadoId, metodo_pago: metodoPago, periodo }]);
    setMovimientos((prev) => [
      ...prev,
      { id: movId, pago_personal_id: id, fecha, tipo: 'Egreso', categoria: 'Sueldos', monto, metodo_pago: metodoPago, descripcion: `${concepto} - ${empleado}${periodo ? ` · ${periodo}` : ''}` },
    ]);
  };
  const updatePagoPersonal = (id, patch) => {
    const old = pagosPersonal.find((p) => p.id === id);
    if (!old) return;
    const merged = { ...old, ...patch };
    setPagosPersonal((prev) => prev.map((p) => (p.id === id ? merged : p)));
    setMovimientos((prev) =>
      prev.map((m) =>
        m.pago_personal_id === id
          ? { ...m, fecha: merged.fecha, monto: merged.monto, metodo_pago: merged.metodo_pago || m.metodo_pago, descripcion: `${merged.concepto} - ${merged.empleado}${merged.periodo ? ` · ${merged.periodo}` : ''}` }
          : m
      )
    );
  };
  const deletePagoPersonal = (id) => {
    setPagosPersonal((prev) => prev.filter((p) => p.id !== id));
    setMovimientos((prev) => prev.filter((m) => m.pago_personal_id !== id));
  };

  const updateConfig = (patch) => setConfig((prev) => ({ ...prev, ...patch }));

  // ---- Empleados (módulo Sueldos) ----
  const addEmpleado = (e) => setEmpleados((prev) => [...prev, { ...e, id: nextId(prev), activo: true }]);
  const updateEmpleado = (id, patch) => setEmpleados((prev) => prev.map((e) => (e.id === id ? { ...e, ...patch } : e)));
  const deleteEmpleado = (id) => setEmpleados((prev) => prev.filter((e) => e.id !== id));

  const importState = (data) => {
    if (data.productos) setProductos(data.productos);
    if (data.contactos) setContactos(data.contactos);
    if (data.ventas) setVentas(data.ventas);
    if (data.compras) setCompras(data.compras);
    if (data.movimientos) setMovimientos(data.movimientos);
    if (data.cuentasCobrar) setCuentasCobrar(data.cuentasCobrar);
    if (data.cuentasPagar) setCuentasPagar(data.cuentasPagar);
    if (data.config) setConfig(data.config);
    if (data.pagosPersonal) setPagosPersonal(data.pagosPersonal);
    if (data.empleados) setEmpleados(data.empleados);
  };

  const value = {
    productos, contactos, ventas, compras, movimientos, cuentasCobrar, cuentasPagar, config, pagosPersonal, empleados,
    registrarPagoPersonal, updatePagoPersonal, deletePagoPersonal,
    addEmpleado, updateEmpleado, deleteEmpleado, comisionDe, vincularStock, borrarComisionesRegistradas, fusionarProductos,
    nombreContacto, updateProducto, addProducto, deleteProducto, registrarVentaCarrito, updateVenta, deleteVenta,
    addMovimiento, updateMovimiento, deleteMovimiento,
    addContacto, updateContacto, deleteContacto, registrarCompra, updateCompra, deleteCompra,
    marcarCobrado, updateCuentaCobrar, deleteCuentaCobrar,
    marcarPagado, addCuentaPagar, updateCuentaPagar, deleteCuentaPagar,
    updateConfig, importState,
  };

  if (problema) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
        <div className="max-w-sm text-center space-y-3">
          <h1 className="text-lg font-semibold text-slate-800">
            {problema === 'error' ? 'No se pudieron leer tus datos' : 'Sin conexión con la base de datos'}
          </h1>
          <p className="text-sm text-slate-600">
            {problema === 'error'
              ? 'Firebase rechazó la lectura. La app no guarda nada hasta poder leer tus datos. No cargues ventas y revisá la consola de Firebase.'
              : 'La app no guarda nada hasta poder leer tus datos. Revisá internet: cuando vuelva, se abre sola.'}
          </p>
          <button onClick={() => window.location.reload()} className="px-4 py-2 rounded-lg bg-emerald-700 text-white text-sm font-medium">
            Reintentar
          </button>
        </div>
      </div>
    );
  }

  if (!listo) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50">
        <p className="text-sm text-slate-400">Sincronizando datos...</p>
      </div>
    );
  }

  return <DataContext.Provider value={value}>{children}</DataContext.Provider>;
}

/* ------------------------------------------------------------
   4. PRIMITIVOS DE UI
   ------------------------------------------------------------ */
function Card({ children, className = '' }) {
  return <div className={`bg-white rounded-2xl border border-slate-200 shadow-sm ${className}`}>{children}</div>;
}

function Badge({ children, tone = 'slate' }) {
  const tones = {
    emerald: 'bg-emerald-50 text-emerald-700 border-emerald-200',
    rose: 'bg-rose-50 text-rose-700 border-rose-200',
    amber: 'bg-amber-50 text-amber-700 border-amber-200',
    slate: 'bg-slate-100 text-slate-600 border-slate-200',
  };
  return (
    <span className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-medium border ${tones[tone]}`}>
      {children}
    </span>
  );
}

function Button({ children, onClick, variant = 'primary', className = '', type = 'button', disabled }) {
  const variants = {
    primary: 'bg-emerald-700 text-white hover:bg-emerald-800 disabled:bg-slate-300 disabled:cursor-not-allowed',
    secondary: 'bg-slate-100 text-slate-700 hover:bg-slate-200',
    danger: 'bg-rose-600 text-white hover:bg-rose-700',
    ghost: 'text-slate-500 hover:bg-slate-100',
  };
  return (
    <button type={type} onClick={onClick} disabled={disabled}
      className={`inline-flex items-center justify-center gap-1.5 px-3.5 py-2 rounded-lg text-sm font-medium transition-colors ${variants[variant]} ${className}`}>
      {children}
    </button>
  );
}

function Field({ label, children, required }) {
  return (
    <label className="block">
      <span className="block text-xs font-medium text-slate-500 mb-1">
        {label} {required && <span className="text-rose-500">*</span>}
      </span>
      {children}
    </label>
  );
}

const inputCls = 'w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-emerald-600 focus:border-emerald-600';
const inputSm = 'w-24 rounded-md border border-slate-300 px-2 py-1 text-sm text-right focus:outline-none focus:ring-2 focus:ring-emerald-600';
const inputTableText = 'w-full min-w-[9rem] rounded-md border border-slate-300 px-2 py-1 text-sm focus:outline-none focus:ring-2 focus:ring-emerald-600';

function ProgressBar({ pct, tone = 'emerald', height = 'h-3' }) {
  const tones = { emerald: 'bg-emerald-600', amber: 'bg-amber-500', rose: 'bg-rose-600', slate: 'bg-slate-400' };
  return (
    <div className={`w-full ${height} rounded-full bg-slate-100 overflow-hidden relative`}>
      <div className={`h-full ${tones[tone]} transition-all duration-500 rounded-full`} style={{ width: `${clampPct(pct)}%` }} />
    </div>
  );
}

function Modal({ open, onClose, title, children, width = 'max-w-lg' }) {
  if (!open) return null;
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50">
      <div className={`w-full ${width} bg-white rounded-2xl shadow-xl max-h-[90vh] overflow-y-auto`}>
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200 sticky top-0 bg-white">
          <h3 className="font-semibold text-slate-800">{title}</h3>
          <button onClick={onClose} className="text-slate-400 hover:text-slate-700"><X size={18} /></button>
        </div>
        <div className="p-5">{children}</div>
      </div>
    </div>
  );
}

// Selector de rango de fechas reutilizable: presets (Hoy, Ayer, Esta semana, Este
// mes, Este año, Todo) + rango personalizado desde/hasta. Se usa con useRangoFechas.
function SelectorFechas({ rango, compacto = false }) {
  const { preset, setPreset, custom, setCustom, label } = rango;
  return (
    <div className="space-y-2">
      <div className="flex flex-wrap gap-1.5">
        {PRESETS_FECHA.map((p) => (
          <button key={p.id} onClick={() => setPreset(p.id)}
            className={`px-2.5 py-1.5 rounded-lg text-xs font-medium border transition-colors ${
              preset === p.id ? 'bg-emerald-700 text-white border-emerald-700' : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
            }`}>
            {p.label}
          </button>
        ))}
      </div>
      {preset === 'custom' && (
        <div className="flex flex-wrap items-center gap-2">
          <input type="date" className={`${inputCls} w-auto`} value={custom.desde} onChange={(e) => setCustom({ ...custom, desde: e.target.value })} />
          <span className="text-xs text-slate-400">hasta</span>
          <input type="date" className={`${inputCls} w-auto`} value={custom.hasta} onChange={(e) => setCustom({ ...custom, hasta: e.target.value })} />
        </div>
      )}
      {!compacto && (
        <p className="text-xs text-slate-500 flex items-center gap-1.5"><CalendarRange size={13} className="text-slate-400" /> {label}</p>
      )}
    </div>
  );
}
function ChartTooltip({ active, payload, label }) {
  if (!active || !payload || !payload.length) return null;
  return (
    <div className="bg-white border border-slate-200 rounded-lg shadow-lg px-3 py-2 text-xs">
      <div className="font-semibold text-slate-700 mb-1">{label}</div>
      {payload.map((p) => (
        <div key={p.dataKey} className="flex items-center justify-between gap-4">
          <span className="flex items-center gap-1.5 text-slate-500">
            <span className="w-2 h-2 rounded-full" style={{ background: p.color }} />
            {p.name}
          </span>
          <span className="font-medium tabular-nums text-slate-700">{formatGs(p.value)}</span>
        </div>
      ))}
    </div>
  );
}

/* ------------------------------------------------------------
   5. NAVEGACIÓN
   ------------------------------------------------------------ */
const NAV_ITEMS = [
  { id: 'dashboard', label: 'Panel Estratégico', icon: LayoutDashboard },
  { id: 'pos', label: 'Ventas (POS)', icon: ShoppingCart },
  { id: 'productos', label: 'Catálogo y Costeo', icon: Package },
  { id: 'compras', label: 'Compras y Proveedores', icon: Truck },
  { id: 'caja', label: 'Caja y Cuentas', icon: Wallet },
  { id: 'flujo', label: 'Flujo de Caja', icon: CalendarRange },
  { id: 'sueldos', label: 'Sueldos', icon: Users },
  { id: 'reportes', label: 'Reportes', icon: BarChart3 },
  { id: 'ajustes', label: 'Ajustes', icon: Settings },
];

function Sidebar({ active, setActive }) {
  return (
    <aside className="w-60 shrink-0 bg-slate-900 text-slate-300 min-h-screen flex flex-col">
      <div className="px-5 py-5 border-b border-slate-800">
        <div className="text-white font-bold text-lg tracking-tight">CoCool</div>
        <div className="text-xs text-slate-500">Panel estratégico y POS</div>
      </div>
      <nav className="flex-1 py-3">
        {NAV_ITEMS.map((item) => {
          const Icon = item.icon;
          const isActive = active === item.id;
          return (
            <button key={item.id} onClick={() => setActive(item.id)}
              className={`w-full flex items-center gap-3 px-5 py-2.5 text-sm font-medium transition-colors ${
                isActive ? 'bg-emerald-700 text-white' : 'text-slate-400 hover:bg-slate-800 hover:text-white'
              }`}>
              <Icon size={17} />
              {item.label}
            </button>
          );
        })}
      </nav>
    </aside>
  );
}

/* ------------------------------------------------------------
   6. DASHBOARD ESTRATÉGICO
   ------------------------------------------------------------ */
function Dashboard() {
  const { ventas, compras, movimientos, config } = useData();

  const now = new Date();
  const diaActual = now.getDate();
  const totalDias = daysInMonth(now);
  const mk = monthKey(now);

  const ventasMes = useMemo(() => ventas.filter((v) => v.fecha.slice(0, 7) === mk), [ventas, mk]);
  const comprasMes = useMemo(() => compras.filter((c) => c.fecha.slice(0, 7) === mk), [compras, mk]);
  const totalVentasMes = ventasMes.reduce((s, v) => s + v.total, 0);
  const totalComprasMes = comprasMes.reduce((s, c) => s + c.costo_total, 0);
  const proyeccion = diaActual > 0 ? (totalVentasMes / diaActual) * totalDias : 0;

  const pctMeta = clampPct((totalVentasMes / config.metaPE) * 100);
  const pctProyeccion = clampPct((proyeccion / config.metaPE) * 100);
  const pctCostos = clampPct((totalVentasMes / config.costosFijos) * 100);
  const costosCubiertos = totalVentasMes >= config.costosFijos;

  const ticketPromedio = ventasMes.length ? totalVentasMes / ventasMes.length : 0;
  const margenPonderado = totalVentasMes ? (ventasMes.reduce((s, v) => s + v.margen, 0) / totalVentasMes) * 100 : 0;

  const ingresosTotales = movimientos.filter((m) => m.tipo === 'Ingreso').reduce((s, m) => s + m.monto, 0);
  const egresosTotales = movimientos.filter((m) => m.tipo === 'Egreso').reduce((s, m) => s + m.monto, 0);
  const flujoCaja = config.cajaInicial + ingresosTotales - egresosTotales;

  const ventasPorCanal = CANALES.map((c) => ({
    canal: c,
    total: ventasMes.filter((v) => v.canal === c).reduce((s, v) => s + v.total, 0),
  }));
  const maxCanal = Math.max(1, ...ventasPorCanal.map((c) => c.total));

  // Pulso rápido: hoy, ayer y esta semana (ventas e ingresos reales de caja).
  const pulso = useMemo(() => {
    const calc = (preset) => {
      const { desde, hasta } = rangoPreset(preset, now);
      const vs = ventas.filter((v) => enRango(v.fecha, desde, hasta));
      const ms = movimientos.filter((m) => enRango(m.fecha, desde, hasta));
      return {
        vendido: vs.reduce((s, v) => s + v.total, 0),
        ingresos: ms.filter((m) => m.tipo === 'Ingreso').reduce((s, m) => s + m.monto, 0),
        egresos: ms.filter((m) => m.tipo === 'Egreso').reduce((s, m) => s + m.monto, 0),
      };
    };
    return [
      { label: 'Hoy', ...calc('hoy') },
      { label: 'Ayer', ...calc('ayer') },
      { label: 'Esta semana', ...calc('semana') },
      { label: 'Semana pasada', ...calc('semana_pasada') },
    ];
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ventas, movimientos]);

  const kpis = [
    { label: 'Ventas del Mes', value: formatGs(totalVentasMes), icon: TrendingUp },
    { label: 'Compras del Mes', value: formatGs(totalComprasMes), icon: Truck },
    { label: 'Ticket Promedio', value: formatGs(ticketPromedio), icon: ShoppingCart },
    { label: 'Margen Bruto Ponderado', value: `${margenPonderado.toFixed(1)}%`, icon: Percent },
    { label: 'Flujo de Caja Disponible', value: formatGs(flujoCaja), icon: Banknote, negativo: flujoCaja < 0 },
  ];

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-xl font-semibold text-slate-800">Panel Estratégico</h2>
        <p className="text-sm text-slate-500">Estado del negocio al {now.toLocaleDateString('es-PY', { day: 'numeric', month: 'long', year: 'numeric' })}</p>
      </div>

      {/* KPIs */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
        {kpis.map((k) => {
          const Icon = k.icon;
          return (
            <Card key={k.label} className="p-4">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-medium text-slate-500">{k.label}</span>
                <Icon size={16} className="text-slate-400" />
              </div>
              <div className={`text-xl font-bold tabular-nums ${k.negativo ? 'text-rose-600' : 'text-slate-800'}`}>{k.value}</div>
            </Card>
          );
        })}
      </div>

      {/* Pulso diario / semanal */}
      <Card className="p-5">
        <div className="flex items-center justify-between mb-3">
          <h3 className="text-sm font-semibold text-slate-700">Pulso de ventas</h3>
          <span className="text-xs text-slate-400">Detalle por día en "Flujo de Caja"</span>
        </div>
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          {pulso.map((p) => (
            <div key={p.label} className="bg-slate-50 rounded-lg p-3">
              <div className="text-xs text-slate-500 mb-1">{p.label}</div>
              <div className="font-bold text-slate-800 tabular-nums">{formatGs(p.vendido)}</div>
              <div className="text-xs mt-1 flex justify-between">
                <span className="text-emerald-700 tabular-nums">+{formatGsCompact(p.ingresos)}</span>
                <span className="text-rose-600 tabular-nums">-{formatGsCompact(p.egresos)}</span>
              </div>
            </div>
          ))}
        </div>
      </Card>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        {/* Termómetro Punto de Equilibrio */}
        <Card className="p-5">
          <div className="flex items-center gap-2 mb-1">
            <Thermometer size={16} className="text-emerald-700" />
            <h3 className="text-sm font-semibold text-slate-700">Termómetro del Punto de Equilibrio</h3>
          </div>
          <p className="text-xs text-slate-500 mb-4">Meta mensual: {formatGs(config.metaPE)}</p>

          <ProgressBar pct={pctMeta} tone={pctMeta >= 100 ? 'emerald' : 'amber'} height="h-4" />
          <div className="flex justify-between text-xs text-slate-500 mt-1.5 mb-4">
            <span>Gs. 0</span>
            <span className="font-semibold text-slate-700">{pctMeta.toFixed(1)}% de la meta</span>
            <span>{formatGs(config.metaPE)}</span>
          </div>

          <div className="grid grid-cols-2 gap-3 text-sm">
            <div className="bg-slate-50 rounded-lg p-3">
              <div className="text-xs text-slate-500 mb-0.5">Ventas acumuladas</div>
              <div className="font-bold text-slate-800 tabular-nums">{formatGs(totalVentasMes)}</div>
            </div>
            <div className="bg-slate-50 rounded-lg p-3">
              <div className="text-xs text-slate-500 mb-0.5">Proyección de cierre</div>
              <div className={`font-bold tabular-nums ${proyeccion >= config.metaPE ? 'text-emerald-700' : 'text-amber-600'}`}>
                {formatGs(proyeccion)}
              </div>
            </div>
          </div>
          <p className="text-xs text-slate-500 mt-3">
            Con el ritmo actual (día {diaActual} de {totalDias}), se proyecta {pctProyeccion >= 100 ? 'alcanzar' : 'cerrar por debajo de'} la meta mensual.
          </p>
        </Card>

        {/* Cobertura de Costos Fijos */}
        <Card className="p-5">
          <div className="flex items-center gap-2 mb-1">
            <Wallet size={16} className={costosCubiertos ? 'text-emerald-700' : 'text-rose-600'} />
            <h3 className="text-sm font-semibold text-slate-700">Cobertura de Costos Fijos</h3>
          </div>
          <p className="text-xs text-slate-500 mb-4">Costos fijos del mes: {formatGs(config.costosFijos)}</p>

          <ProgressBar pct={pctCostos} tone={costosCubiertos ? 'emerald' : 'rose'} height="h-4" />
          <div className="flex justify-between text-xs text-slate-500 mt-1.5 mb-4">
            <span>Gs. 0</span>
            <span className="font-semibold text-slate-700">{pctCostos.toFixed(1)}% cubierto</span>
            <span>{formatGs(config.costosFijos)}</span>
          </div>

          <Badge tone={costosCubiertos ? 'emerald' : 'rose'}>
            {costosCubiertos ? <Check size={12} /> : <Clock size={12} />}
            {costosCubiertos ? 'Costos fijos cubiertos' : 'Costos fijos aún no cubiertos'}
          </Badge>
          <p className="text-xs text-slate-500 mt-3">
            {costosCubiertos
              ? `Superávit sobre costos fijos: ${formatGs(totalVentasMes - config.costosFijos)}.`
              : `Faltan ${formatGs(config.costosFijos - totalVentasMes)} en ventas para cubrir los costos fijos del mes.`}
          </p>
        </Card>
      </div>

      {/* Ventas por canal */}
      <Card className="p-5">
        <h3 className="text-sm font-semibold text-slate-700 mb-4">Ventas por Canal (mes actual)</h3>
        <div className="space-y-3">
          {ventasPorCanal.map((c) => (
            <div key={c.canal}>
              <div className="flex justify-between text-xs mb-1">
                <span className="font-medium text-slate-600">{c.canal}</span>
                <span className="tabular-nums text-slate-500">{formatGs(c.total)}</span>
              </div>
              <ProgressBar pct={(c.total / maxCanal) * 100} tone={CANAL_TONE[c.canal]} height="h-3" />
            </div>
          ))}
        </div>
      </Card>

      {/* Cruce contable: ventas vs. compras del mes */}
      <Card className="p-5">
        <h3 className="text-sm font-semibold text-slate-700 mb-4">Ventas vs. Compras (mes actual)</h3>
        <div className="space-y-3">
          <div>
            <div className="flex justify-between text-xs mb-1">
              <span className="font-medium text-slate-600">Ventas</span>
              <span className="tabular-nums text-emerald-700">{formatGs(totalVentasMes)}</span>
            </div>
            <ProgressBar pct={(totalVentasMes / Math.max(1, totalVentasMes, totalComprasMes)) * 100} tone="emerald" height="h-3" />
          </div>
          <div>
            <div className="flex justify-between text-xs mb-1">
              <span className="font-medium text-slate-600">Compras de stock</span>
              <span className="tabular-nums text-rose-600">{formatGs(totalComprasMes)}</span>
            </div>
            <ProgressBar pct={(totalComprasMes / Math.max(1, totalVentasMes, totalComprasMes)) * 100} tone="rose" height="h-3" />
          </div>
        </div>
        <p className="text-xs text-slate-500 mt-3">
          {totalVentasMes >= totalComprasMes
            ? `Las ventas superan a las compras de stock por ${formatGs(totalVentasMes - totalComprasMes)} este mes.`
            : `Las compras de stock superan a las ventas por ${formatGs(totalComprasMes - totalVentasMes)} este mes.`}
        </p>
      </Card>
    </div>
  );
}

/* ------------------------------------------------------------
   7. PRODUCTOS Y COSTEO
   ------------------------------------------------------------ */
function margenPct(precio, costo) {
  if (!precio) return 0;
  return ((precio - costo) / precio) * 100;
}

// Une dos productos que en realidad son el mismo (ej. "Coco 25.000" y
// "Coco 30.000") en uno solo con un solo stock y dos precios.
function UnirProductosCard() {
  const { productos, fusionarProductos } = useData();
  const [destino, setDestino] = useState('');
  const [origen, setOrigen] = useState('');
  const [mensaje, setMensaje] = useState('');
  const pDestino = productos.find((p) => p.id === Number(destino));
  const pOrigen = productos.find((p) => p.id === Number(origen));

  const unir = () => {
    if (!pDestino || !pOrigen || pDestino.id === pOrigen.id) return;
    const ok = window.confirm(
      `Se va a unir "${pOrigen.nombre}" dentro de "${pDestino.nombre}":\n\n` +
      `• Stock: ${pDestino.stock} + ${pOrigen.stock} = ${(Number(pDestino.stock) || 0) + (Number(pOrigen.stock) || 0)}\n` +
      `• ${formatGs(pOrigen.precio_b2c)} queda como otro precio de "${pDestino.nombre}"\n` +
      `• Las ventas y compras de "${pOrigen.nombre}" pasan a "${pDestino.nombre}" con su mismo precio\n` +
      `• "${pOrigen.nombre}" se elimina del catálogo\n\n¿Continuar?`
    );
    if (!ok) return;
    fusionarProductos(pDestino.id, pOrigen.id);
    setMensaje(`Listo: "${pOrigen.nombre}" se unió a "${pDestino.nombre}".`);
    setOrigen('');
    setTimeout(() => setMensaje(''), 4000);
  };

  return (
    <Card className="p-5">
      <h3 className="text-sm font-semibold text-slate-700 mb-1 flex items-center gap-2"><Package size={16} className="text-emerald-700" /> Unir productos repetidos</h3>
      <p className="text-xs text-slate-400 mb-3">Si tenés el mismo producto cargado dos veces con distinto precio (ej. Coco 25.000 y Coco 30.000), unilos en uno: un solo stock y los dos precios disponibles en el POS.</p>
      {mensaje && <div className="bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm rounded-lg px-4 py-2 flex items-center gap-2 mb-3"><Check size={15} /> {mensaje}</div>}
      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 items-end">
        <Field label="Producto que queda">
          <select className={inputCls} value={destino} onChange={(e) => setDestino(e.target.value)}>
            <option value="">Seleccionar...</option>
            {productos.map((p) => <option key={p.id} value={p.id}>{p.nombre} ({formatGs(p.precio_b2c)} · stock {p.stock})</option>)}
          </select>
        </Field>
        <Field label="Producto que se une y desaparece">
          <select className={inputCls} value={origen} onChange={(e) => setOrigen(e.target.value)}>
            <option value="">Seleccionar...</option>
            {productos.filter((p) => String(p.id) !== String(destino)).map((p) => <option key={p.id} value={p.id}>{p.nombre} ({formatGs(p.precio_b2c)} · stock {p.stock})</option>)}
          </select>
        </Field>
        <Button onClick={unir} disabled={!pDestino || !pOrigen}>Unir productos</Button>
      </div>
    </Card>
  );
}

function NuevoProductoModal({ open, onClose }) {
  const { addProducto } = useData();
  const vacio = { nombre: '', precio_b2c: '', precio_b2b: '', costo_variable: '', stock: '', categoria: '', canal_objetivo: 'B2C', precio_extra: '' };
  const [form, setForm] = useState(vacio);

  const guardar = () => {
    if (!form.nombre || !form.precio_b2c || !form.costo_variable) return;
    addProducto({
      nombre: form.nombre,
      categoria: form.categoria || 'Sin categoría',
      canal_objetivo: form.canal_objetivo,
      precio_b2c: Number(form.precio_b2c),
      precio_b2b: Number(form.precio_b2b) || Number(form.precio_b2c),
      costo_variable: Number(form.costo_variable),
      stock: Number(form.stock) || 0,
      precios_extra: Number(form.precio_extra) && Number(form.precio_extra) !== Number(form.precio_b2c) ? [Number(form.precio_extra)] : [],
    });
    setForm(vacio);
    onClose();
  };

  return (
    <Modal open={open} onClose={onClose} title="Agregar nuevo producto">
      <div className="space-y-3">
        <Field label="Nombre del producto" required>
          <input className={inputCls} placeholder="Ej: Coco Personalizado Eventos" value={form.nombre} onChange={(e) => setForm({ ...form, nombre: e.target.value })} />
        </Field>
        <div className="grid grid-cols-2 gap-3">
          <Field label="Categoría">
            <input className={inputCls} value={form.categoria} onChange={(e) => setForm({ ...form, categoria: e.target.value })} />
          </Field>
          <Field label="Canal objetivo">
            <select className={inputCls} value={form.canal_objetivo} onChange={(e) => setForm({ ...form, canal_objetivo: e.target.value })}>
              {CANALES_PRODUCTO.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </Field>
        </div>
        <div className="grid grid-cols-2 gap-3">
          <Field label="Precio B2C" required>
            <input type="number" className={inputCls} value={form.precio_b2c} onChange={(e) => setForm({ ...form, precio_b2c: e.target.value })} />
          </Field>
          <Field label="Precio B2B">
            <input type="number" className={inputCls} value={form.precio_b2b} onChange={(e) => setForm({ ...form, precio_b2b: e.target.value })} />
          </Field>
        </div>
        <div className="grid grid-cols-2 gap-3">
          <Field label="Costo variable" required>
            <input type="number" className={inputCls} value={form.costo_variable} onChange={(e) => setForm({ ...form, costo_variable: e.target.value })} />
          </Field>
          <Field label="Stock inicial">
            <input type="number" className={inputCls} value={form.stock} onChange={(e) => setForm({ ...form, stock: e.target.value })} />
          </Field>
        </div>
        <Field label="Otro precio de venta (opcional)">
          <input type="number" className={inputCls} placeholder="Ej: 30000 — descuenta del mismo stock" value={form.precio_extra}
            onChange={(e) => setForm({ ...form, precio_extra: e.target.value })} />
        </Field>
        <Button className="w-full mt-2" onClick={guardar}>Guardar producto</Button>
      </div>
    </Modal>
  );
}

function CalculadoraMargen({ productos }) {
  const [productoId, setProductoId] = useState(productos[0]?.id || '');
  const [canal, setCanal] = useState('B2C');
  const [cantidad, setCantidad] = useState(1);

  const prod = productos.find((p) => String(p.id) === String(productoId));
  const precio = prod ? (canal === 'B2B' ? prod.precio_b2b : prod.precio_b2c) : 0;
  const costo = prod ? prod.costo_variable : 0;
  const margenUnit = precio - costo;
  const cant = Number(cantidad) || 0;

  return (
    <Card className="p-5">
      <h3 className="text-sm font-semibold text-slate-700 mb-4">Calculadora de Margen de Contribución</h3>
      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 mb-4">
        <Field label="Producto">
          <select className={inputCls} value={productoId} onChange={(e) => setProductoId(e.target.value)}>
            {productos.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
          </select>
        </Field>
        <Field label="Canal">
          <select className={inputCls} value={canal} onChange={(e) => setCanal(e.target.value)}>
            <option>B2C</option><option>B2B</option>
          </select>
        </Field>
        <Field label="Cantidad">
          <input type="number" min="1" className={inputCls} value={cantidad} onChange={(e) => setCantidad(e.target.value)} />
        </Field>
      </div>
      <div className="grid grid-cols-3 gap-3 text-center">
        <div className="bg-slate-50 rounded-lg p-3">
          <div className="text-xs text-slate-500 mb-0.5">Margen por unidad</div>
          <div className="font-bold text-slate-800 tabular-nums">{formatGs(margenUnit)}</div>
        </div>
        <div className="bg-slate-50 rounded-lg p-3">
          <div className="text-xs text-slate-500 mb-0.5">% de margen</div>
          <div className="font-bold text-emerald-700 tabular-nums">{margenPct(precio, costo).toFixed(1)}%</div>
        </div>
        <div className="bg-emerald-50 rounded-lg p-3">
          <div className="text-xs text-emerald-700 mb-0.5">Margen total ({cant} u.)</div>
          <div className="font-bold text-emerald-700 tabular-nums">{formatGs(margenUnit * cant)}</div>
        </div>
      </div>
    </Card>
  );
}

function ProductosPage() {
  const { productos, updateProducto, deleteProducto } = useData();
  const [open, setOpen] = useState(false);
  const [nuevoPrecio, setNuevoPrecio] = useState({}); // { [productoId]: '30000' }

  const agregarPrecio = (p) => {
    const valor = Number(nuevoPrecio[p.id]);
    if (!valor) return;
    const actuales = p.precios_extra || [];
    if (valor !== p.precio_b2c && !actuales.includes(valor)) {
      updateProducto(p.id, 'precios_extra', [...actuales, valor].sort((a, b) => a - b));
    }
    setNuevoPrecio({ ...nuevoPrecio, [p.id]: '' });
  };
  const quitarPrecio = (p, valor) => updateProducto(p.id, 'precios_extra', (p.precios_extra || []).filter((x) => x !== valor));

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-xl font-semibold text-slate-800">Catálogo y Costeo</h2>
          <p className="text-sm text-slate-500">Editá nombre, categoría, canal, costos y precios directamente en la tabla. En "Otros precios" agregás precios alternativos (ej. Coco a 25.000 y a 30.000) que descuentan del mismo stock.</p>
        </div>
        <Button onClick={() => setOpen(true)}><Plus size={16} /> Agregar Nuevo Producto</Button>
      </div>

      <Card className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Producto</th>
              <th className="text-left px-4 py-2.5">Categoría</th>
              <th className="text-left px-4 py-2.5">Canal objetivo</th>
              <th className="text-right px-4 py-2.5">Costo Variable</th>
              <th className="text-right px-4 py-2.5">Precio B2C</th>
              <th className="text-right px-4 py-2.5">Precio B2B</th>
              <th className="text-left px-4 py-2.5">Otros precios</th>
              <th className="text-right px-4 py-2.5">Stock</th>
              <th className="text-center px-4 py-2.5">Margen B2C</th>
              <th className="text-center px-4 py-2.5">Margen B2B</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {productos.map((p) => {
              const mB2c = margenPct(p.precio_b2c, p.costo_variable);
              const mB2b = margenPct(p.precio_b2b, p.costo_variable);
              return (
                <tr key={p.id} className="border-t border-slate-100">
                  <td className="px-4 py-2.5">
                    <input className={`${inputTableText} font-medium text-slate-700`} value={p.nombre}
                      onChange={(e) => updateProducto(p.id, 'nombre', e.target.value)} />
                  </td>
                  <td className="px-4 py-2.5">
                    <input className={inputTableText} value={p.categoria || ''}
                      onChange={(e) => updateProducto(p.id, 'categoria', e.target.value)} />
                  </td>
                  <td className="px-4 py-2.5">
                    <select className={`${inputTableText} min-w-[6.5rem]`} value={p.canal_objetivo || 'Todos'}
                      onChange={(e) => updateProducto(p.id, 'canal_objetivo', e.target.value)}>
                      {CANALES_PRODUCTO.map((c) => <option key={c} value={c}>{c}</option>)}
                    </select>
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    <input type="number" className={inputSm} value={p.costo_variable}
                      onChange={(e) => updateProducto(p.id, 'costo_variable', Number(e.target.value))} />
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    <input type="number" className={inputSm} value={p.precio_b2c}
                      onChange={(e) => updateProducto(p.id, 'precio_b2c', Number(e.target.value))} />
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    <input type="number" className={inputSm} value={p.precio_b2b}
                      onChange={(e) => updateProducto(p.id, 'precio_b2b', Number(e.target.value))} />
                  </td>
                  <td className="px-4 py-2.5">
                    <div className="flex flex-wrap items-center gap-1.5 min-w-[11rem]">
                      {(p.precios_extra || []).map((pr) => (
                        <span key={pr} className="inline-flex items-center gap-1 bg-emerald-50 text-emerald-800 text-xs font-medium rounded-full pl-2 pr-1 py-0.5 tabular-nums">
                          {formatGs(pr)}
                          <button onClick={() => quitarPrecio(p, pr)} title="Quitar precio" className="text-emerald-600 hover:text-rose-600"><X size={12} /></button>
                        </span>
                      ))}
                      <input type="number" placeholder="+ precio" className={`${inputSm} w-24`} value={nuevoPrecio[p.id] || ''}
                        onChange={(e) => setNuevoPrecio({ ...nuevoPrecio, [p.id]: e.target.value })}
                        onKeyDown={(e) => { if (e.key === 'Enter') agregarPrecio(p); }}
                        onBlur={() => agregarPrecio(p)} />
                    </div>
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    {p.stock_base_id && baseDeStock(productos, p) ? (
                      <span className="text-xs text-slate-500 tabular-nums" title={`Usa el stock de ${baseDeStock(productos, p).nombre}`}>
                        {stockDisponible(productos, p).disponible} venta(s)
                      </span>
                    ) : (
                      <input type="number" className={inputSm} value={p.stock}
                        onChange={(e) => updateProducto(p.id, 'stock', Number(e.target.value))} />
                    )}
                  </td>
                  <td className="px-4 py-2.5 text-center">
                    <Badge tone={mB2c >= 40 ? 'emerald' : mB2c >= 20 ? 'amber' : 'rose'}>{mB2c.toFixed(1)}%</Badge>
                  </td>
                  <td className="px-4 py-2.5 text-center">
                    <Badge tone={mB2b >= 40 ? 'emerald' : mB2b >= 20 ? 'amber' : 'rose'}>{mB2b.toFixed(1)}%</Badge>
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    <button onClick={() => deleteProducto(p.id)} title="Eliminar producto" className="text-slate-400 hover:text-rose-600">
                      <Trash2 size={15} />
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </Card>

      <UnirProductosCard />
      <CalculadoraMargen productos={productos} />
      <NuevoProductoModal open={open} onClose={() => setOpen(false)} />
    </div>
  );
}

/* ------------------------------------------------------------
   8. PUNTO DE VENTA (POS)
   ------------------------------------------------------------ */
function POSPage() {
  const { productos, contactos, registrarVentaCarrito, comisionDe } = useData();
  const [canal, setCanal] = useState('B2C');
  const [cart, setCart] = useState([]); // { clave, producto_id, cantidad, precio? }
  const [metodoPago, setMetodoPago] = useState('Efectivo');
  const [contactoId, setContactoId] = useState('');
  const [fecha, setFecha] = useState(todayISO());
  const [fechaVencimiento, setFechaVencimiento] = useState(() => {
    const d = new Date();
    d.setDate(d.getDate() + 30);
    return d.toISOString().slice(0, 10);
  });
  const [confirmacion, setConfirmacion] = useState('');

  const clientes = contactos.filter((c) => c.tipo === 'Cliente');
  const precioDe = (p) => (canal === 'B2B' ? p.precio_b2b : p.precio_b2c);

  // El catálogo visible se filtra por el canal objetivo del producto (o "Todos").
  const productosDelCanal = productos.filter((p) => (p.canal_objetivo || 'Todos') === canal || p.canal_objetivo === 'Todos');

  // ¿Alcanza el stock (propio o compartido) para sumar una unidad más de este
  // producto, teniendo en cuenta todo lo que ya está en el carrito?
  const hayStockPara = (producto, carrito) => {
    const f = fuenteStock(productos, producto);
    const stockBase = Number((f.base || producto).stock) || 0;
    const usado = carrito.reduce((s, i) => {
      const fi = fuenteStock(productos, i.producto_id);
      return fi.id === f.id ? s + i.cantidad * fi.factor : s;
    }, 0);
    return usado + f.factor <= stockBase;
  };

  // precio: precio alternativo elegido en el POS (null = precio normal del canal).
  // Cada combinación producto + precio es una línea distinta del carrito.
  const agregarAlCarrito = (producto, precio = null) => {
    const clave = `${producto.id}|${precio ?? ''}`;
    setCart((prev) => {
      if (!hayStockPara(producto, prev)) return prev;
      const existente = prev.find((i) => i.clave === clave);
      if (existente) return prev.map((i) => (i.clave === clave ? { ...i, cantidad: i.cantidad + 1 } : i));
      return [...prev, { clave, producto_id: producto.id, cantidad: 1, ...(precio != null ? { precio } : {}) }];
    });
  };

  const cambiarCantidad = (clave, delta) => {
    setCart((prev) => {
      const linea = prev.find((i) => i.clave === clave);
      if (delta > 0 && linea) {
        const prod = productos.find((p) => p.id === linea.producto_id);
        if (prod && !hayStockPara(prod, prev)) return prev;
      }
      return prev
        .map((i) => (i.clave === clave ? { ...i, cantidad: i.cantidad + delta } : i))
        .filter((i) => i.cantidad > 0);
    });
  };

  const items = cart.map((i) => {
    const p = productos.find((pr) => pr.id === i.producto_id);
    const precio = i.precio != null ? i.precio : precioDe(p);
    return { ...i, producto: p, precio, subtotal: precio * i.cantidad, costo: p.costo_variable * i.cantidad };
  });

  const totalCarrito = items.reduce((s, i) => s + i.subtotal, 0);
  const costoCarrito = items.reduce((s, i) => s + i.costo, 0);
  const margenCarrito = totalCarrito - costoCarrito;
  const pctComision = comisionDe(metodoPago);
  const comisionCarrito = metodoPago === 'Crédito' ? 0 : Math.round((totalCarrito * pctComision) / 100);

  const confirmarVenta = () => {
    if (items.length === 0) return;
    if (metodoPago === 'Crédito' && !contactoId) return;
    registrarVentaCarrito({
      canal, items: cart, metodoPago, fecha,
      contactoId: metodoPago === 'Crédito' ? Number(contactoId) : null,
      fechaVencimiento: metodoPago === 'Crédito' ? fechaVencimiento : null,
    });
    setConfirmacion(`Venta registrada: ${formatGs(totalCarrito)} (${canal} · ${metodoPago}) con fecha ${fecha}`);
    setCart([]);
    setContactoId('');
    setTimeout(() => setConfirmacion(''), 3500);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-xl font-semibold text-slate-800">Ventas (Punto de Venta)</h2>
          <p className="text-sm text-slate-500">El catálogo se carga dinámicamente desde "Catálogo y Costeo".</p>
        </div>
        <div className="flex gap-2">
          {CANALES.map((c) => (
            <button key={c} onClick={() => setCanal(c)}
              className={`px-3.5 py-2 rounded-lg text-sm font-medium border transition-colors ${
                canal === c ? 'bg-emerald-700 text-white border-emerald-700' : 'bg-white text-slate-600 border-slate-300 hover:bg-slate-50'
              }`}>
              {c}
            </button>
          ))}
        </div>
      </div>

      {confirmacion && (
        <div className="bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm rounded-lg px-4 py-2.5 flex items-center gap-2">
          <Check size={15} /> {confirmacion}
        </div>
      )}

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
        {/* Grilla de productos táctil */}
        <div className="lg:col-span-2 grid grid-cols-2 sm:grid-cols-3 gap-3">
          {productosDelCanal.map((p) => {
            const st = stockDisponible(productos, p);
            const sinStock = st.disponible <= 0;
            const extras = (p.precios_extra || []).filter((pr) => pr && pr !== precioDe(p));
            if (extras.length > 0) {
              // Producto con varios precios: un botón por precio, mismo stock.
              return (
                <div key={p.id} className={`p-4 rounded-xl border ${sinStock ? 'bg-slate-50 border-slate-200 opacity-50' : 'bg-white border-slate-200 shadow-sm'}`}>
                  <div className="font-medium text-slate-800 text-sm mb-2">{p.nombre}</div>
                  <div className="flex flex-wrap gap-1.5">
                    {[precioDe(p), ...extras].map((pr, idx) => (
                      <button key={pr} disabled={sinStock} onClick={() => agregarAlCarrito(p, idx === 0 ? null : pr)}
                        className="px-2.5 py-1.5 rounded-lg border border-emerald-300 bg-emerald-50 text-emerald-800 text-sm font-bold tabular-nums hover:bg-emerald-100 active:scale-[0.97] disabled:cursor-not-allowed">
                        {formatGs(pr)}
                      </button>
                    ))}
                  </div>
                  <div className="text-xs text-slate-400 mt-2">Stock: {st.stockBase}</div>
                </div>
              );
            }
            return (
              <button key={p.id} onClick={() => agregarAlCarrito(p)} disabled={sinStock}
                className={`text-left p-4 rounded-xl border transition-all ${
                  sinStock
                    ? 'bg-slate-50 border-slate-200 opacity-50 cursor-not-allowed'
                    : 'bg-white border-slate-200 shadow-sm hover:shadow-md hover:border-emerald-400 active:scale-[0.97]'
                }`}>
                <div className="font-medium text-slate-800 text-sm mb-2">{p.nombre}</div>
                <div className="text-lg font-bold text-emerald-700 tabular-nums">{formatGs(precioDe(p))}</div>
                <div className="text-xs text-slate-400 mt-1">
                  {st.base ? `Stock: ${st.stockBase} ${st.base.nombre}${st.factor > 1 ? ` (${st.disponible} venta/s)` : ''}` : `Stock: ${p.stock}`}
                </div>
              </button>
            );
          })}
          {productosDelCanal.length === 0 && (
            <p className="col-span-full text-sm text-slate-400 py-10 text-center">
              No hay productos con canal objetivo "{canal}" o "Todos". Agregá o editá productos en Catálogo y Costeo.
            </p>
          )}
        </div>

        {/* Carrito y pago */}
        <Card className="p-4 h-fit lg:sticky lg:top-4">
          <h3 className="text-sm font-semibold text-slate-700 mb-3">Carrito · {canal}</h3>
          <div className="space-y-2 mb-4 max-h-64 overflow-y-auto">
            {items.map((i) => (
              <div key={i.clave} className="flex items-center justify-between text-sm border-b border-slate-100 pb-2">
                <div>
                  <div className="font-medium text-slate-700">{i.producto.nombre}</div>
                  <div className="text-xs text-slate-400 tabular-nums">{formatGs(i.precio)} c/u</div>
                </div>
                <div className="flex items-center gap-2">
                  <button onClick={() => cambiarCantidad(i.clave, -1)} className="w-6 h-6 rounded-full bg-slate-100 flex items-center justify-center text-slate-600 hover:bg-slate-200"><Minus size={13} /></button>
                  <span className="w-5 text-center tabular-nums">{i.cantidad}</span>
                  <button onClick={() => cambiarCantidad(i.clave, 1)} className="w-6 h-6 rounded-full bg-slate-100 flex items-center justify-center text-slate-600 hover:bg-slate-200"><Plus size={13} /></button>
                </div>
              </div>
            ))}
            {items.length === 0 && <p className="text-sm text-slate-400 text-center py-6">Tocá un producto para agregarlo.</p>}
          </div>

          {items.length > 0 && (
            <>
              <div className="space-y-1 text-sm mb-4 border-t border-slate-200 pt-3">
                <div className="flex justify-between"><span className="text-slate-500">Total</span><span className="font-bold tabular-nums">{formatGs(totalCarrito)}</span></div>
                <div className="flex justify-between text-xs text-slate-400"><span>Margen estimado</span><span className="tabular-nums">{formatGs(margenCarrito)}</span></div>
                {comisionCarrito > 0 && (
                  <>
                    <div className="flex justify-between text-xs text-amber-600"><span>Comisión {metodoPago} ({pctComision}%)</span><span className="tabular-nums">-{formatGs(comisionCarrito)}</span></div>
                    <div className="flex justify-between text-xs text-slate-600 font-medium"><span>Neto a caja</span><span className="tabular-nums">{formatGs(totalCarrito - comisionCarrito)}</span></div>
                  </>
                )}
              </div>

              <div className="grid grid-cols-2 gap-3 mb-3">
                <Field label="Fecha de la venta">
                  <input type="date" className={inputCls} value={fecha} onChange={(e) => setFecha(e.target.value)} />
                </Field>
                <Field label="Forma de cobro">
                  <select className={inputCls} value={metodoPago} onChange={(e) => setMetodoPago(e.target.value)}>
                    {METODOS_PAGO.map((m) => <option key={m} value={m}>{m}</option>)}
                  </select>
                </Field>
              </div>

              {metodoPago === 'Crédito' && (
                <div className="mt-3 space-y-3 bg-amber-50 border border-amber-200 rounded-lg p-3">
                  <Field label="Cliente" required>
                    <select className={inputCls} value={contactoId} onChange={(e) => setContactoId(e.target.value)}>
                      <option value="">Seleccionar cliente...</option>
                      {clientes.map((c) => <option key={c.id} value={c.id}>{c.nombre}</option>)}
                    </select>
                  </Field>
                  <Field label="Vencimiento">
                    <input type="date" className={inputCls} value={fechaVencimiento} onChange={(e) => setFechaVencimiento(e.target.value)} />
                  </Field>
                </div>
              )}

              <Button className="w-full mt-4" onClick={confirmarVenta} disabled={metodoPago === 'Crédito' && !contactoId}>
                Confirmar venta · {formatGs(totalCarrito)}
              </Button>
            </>
          )}
        </Card>
      </div>

      <HistorialVentasTab />
    </div>
  );
}

function HistorialVentasTab() {
  const { ventas, productos, updateVenta, deleteVenta } = useData();

  const mesesDisponibles = useMemo(() => {
    const set = new Set(ventas.map((v) => v.fecha.slice(0, 7)));
    return Array.from(set).sort().reverse();
  }, [ventas]);

  const mesActual = monthKey(new Date());
  const [mesFiltro, setMesFiltro] = useState(mesesDisponibles.includes(mesActual) ? mesActual : 'Todos');

  const filtradas = ventas
    .filter((v) => mesFiltro === 'Todos' || v.fecha.slice(0, 7) === mesFiltro)
    .sort((a, b) => (a.fecha < b.fecha ? 1 : -1));

  const totalVentas = filtradas.reduce((s, v) => s + v.total, 0);

  return (
    <div className="space-y-3 pt-2">
      <h3 className="text-sm font-semibold text-slate-700">Historial de Ventas</h3>
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2">
          <CalendarRange size={15} className="text-slate-400" />
          <select className={inputCls} value={mesFiltro} onChange={(e) => setMesFiltro(e.target.value)}>
            <option value="Todos">Todos los meses</option>
            {mesesDisponibles.map((mk) => <option key={mk} value={mk}>{formatMesLabel(mk)}</option>)}
          </select>
        </div>
        <div className="flex gap-4 text-sm">
          <span className="text-slate-500">Ventas: <b className="text-slate-800 tabular-nums">{filtradas.length}</b></span>
          <span className="text-slate-500">Total: <b className="text-emerald-700 tabular-nums">{formatGs(totalVentas)}</b></span>
        </div>
      </div>
      <p className="text-xs text-slate-400">
        Editá fecha, canal, producto o cantidad directamente. El método de pago no se edita acá — si te equivocaste, eliminá la venta y cargala de nuevo.
      </p>
      <Card className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Fecha</th>
              <th className="text-left px-4 py-2.5">Canal</th>
              <th className="text-left px-4 py-2.5">Producto</th>
              <th className="text-right px-4 py-2.5">Cantidad</th>
              <th className="text-right px-4 py-2.5">Precio</th>
              <th className="text-right px-4 py-2.5">Total</th>
              <th className="text-left px-4 py-2.5">Pago</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {filtradas.map((v) => (
              <tr key={v.id} className="border-t border-slate-100">
                <td className="px-4 py-2.5">
                  <input type="date" className={inputTableText} value={v.fecha}
                    onChange={(e) => updateVenta(v.id, { fecha: e.target.value })} />
                </td>
                <td className="px-4 py-2.5">
                  <select className={`${inputTableText} min-w-[6.5rem]`} value={v.canal}
                    onChange={(e) => updateVenta(v.id, { canal: e.target.value })}>
                    {CANALES.map((c) => <option key={c} value={c}>{c}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5">
                  <select className={inputTableText} value={v.producto_id}
                    onChange={(e) => updateVenta(v.id, { producto_id: Number(e.target.value) })}>
                    {productos.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5 text-right">
                  <input type="number" min="1" className={inputSm} value={v.cantidad}
                    onChange={(e) => updateVenta(v.id, { cantidad: Number(e.target.value) })} />
                </td>
                <td className="px-4 py-2.5 text-right">
                  {(() => {
                    const prod = productos.find((p) => p.id === v.producto_id);
                    const opciones = prod ? [...new Set([prod.precio_b2c, prod.precio_b2b, ...(prod.precios_extra || []), v.precio_unitario])].filter(Boolean).sort((x, y) => x - y) : [];
                    return opciones.length > 1 ? (
                      <select className={`${inputTableText} text-right tabular-nums`} value={v.precio_unitario}
                        onChange={(e) => updateVenta(v.id, { precio_unitario: Number(e.target.value) })}>
                        {opciones.map((pr) => <option key={pr} value={pr}>{formatGs(pr)}</option>)}
                      </select>
                    ) : <span className="tabular-nums text-slate-500">{formatGs(v.precio_unitario)}</span>;
                  })()}
                </td>
                <td className="px-4 py-2.5 text-right tabular-nums font-semibold">{formatGs(v.total)}</td>
                <td className="px-4 py-2.5">
                  <Badge tone={v.metodo_pago === 'Crédito' ? 'amber' : 'slate'}>{v.metodo_pago}</Badge>
                </td>
                <td className="px-4 py-2.5 text-right">
                  <button onClick={() => deleteVenta(v.id)} title="Eliminar venta" className="text-slate-400 hover:text-rose-600">
                    <Trash2 size={15} />
                  </button>
                </td>
              </tr>
            ))}
            {filtradas.length === 0 && (
              <tr><td colSpan={8} className="px-4 py-8 text-center text-slate-400">No hay ventas registradas en este período.</td></tr>
            )}
          </tbody>
        </table>
      </Card>
    </div>
  );
}

/* ------------------------------------------------------------
   9. COMPRAS Y PROVEEDORES
   ------------------------------------------------------------ */
function formatMesLabel(mk) {
  const [y, m] = mk.split('-');
  const d = new Date(Number(y), Number(m) - 1, 1);
  const label = d.toLocaleDateString('es-PY', { month: 'long', year: 'numeric' });
  return label.charAt(0).toUpperCase() + label.slice(1);
}


// ---------- Stock compartido ----------
// Un producto puede vender desde el stock de OTRO producto (stock_base_id),
// consumiendo N unidades por cada venta (unidades_stock; ej. 2 en "2 por 50.000").
// Así "Coco 25.000", "2 por 50.000" y "Coco 30.000" descuentan de un único stock
// de cocos, que es el que se carga con las compras.
function baseDeStock(productos, prod) {
  if (!prod || !prod.stock_base_id || prod.stock_base_id === prod.id) return null;
  const base = productos.find((p) => p.id === prod.stock_base_id);
  return base && !base.stock_base_id ? base : null; // sin cadenas
}
// De dónde sale el stock de un producto y cuántas unidades consume por venta.
function fuenteStock(productos, prodOrId) {
  const prod = typeof prodOrId === 'object' ? prodOrId : productos.find((p) => p.id === prodOrId);
  if (!prod) return { id: prodOrId, factor: 1, base: null };
  const base = baseDeStock(productos, prod);
  return base
    ? { id: base.id, factor: Math.max(1, Number(prod.unidades_stock) || 1), base }
    : { id: prod.id, factor: 1, base: null };
}
// Unidades de stock que consumió una venta. Las ventas nuevas guardan
// stock_id/unidades_stock; las viejas descuentan de su propio producto.
function consumoDeVenta(v) {
  return v.stock_id != null
    ? { id: v.stock_id, unidades: Number(v.unidades_stock) || 0 }
    : { id: v.producto_id, unidades: Number(v.cantidad) || 0 };
}
// Cuántas ventas de este producto alcanzan con el stock disponible.
function stockDisponible(productos, prod) {
  const f = fuenteStock(productos, prod);
  const stockBase = Number((f.base || prod).stock) || 0;
  return { disponible: Math.floor(stockBase / f.factor), stockBase, factor: f.factor, base: f.base };
}

function resumenStock(productos, compras, ventas) {
  // Solo los productos que tienen stock propio. Los que "usan el stock de"
  // otro producto se muestran como parte de ese stock compartido.
  return productos.filter((p) => !baseDeStock(productos, p)).map((p) => {
    const vinculados = productos.filter((x) => baseDeStock(productos, x)?.id === p.id);
    return {
      id: p.id,
      nombre: p.nombre,
      categoria: p.categoria || '',
      stock: Number(p.stock) || 0,
      comprado: compras.filter((c) => c.producto_id === p.id).reduce((s, c) => s + c.cantidad, 0),
      vendido: ventas.filter((v) => consumoDeVenta(v).id === p.id).reduce((s, v) => s + consumoDeVenta(v).unidades, 0),
      vinculados: vinculados.map((x) => `${x.nombre}${(Number(x.unidades_stock) || 1) > 1 ? ` (×${x.unidades_stock})` : ''}`),
    };
  });
}

function RegistrarCompraForm() {
  const { contactos, registrarCompra, productos } = useData();
  const proveedores = contactos.filter((c) => c.tipo === 'Proveedor');
  const [form, setForm] = useState({
    fecha: todayISO(),
    proveedorId: '',
    insumo: '',
    cantidad: 1,
    costoUnitario: '',
    productoId: '',
  });
  const [confirmacion, setConfirmacion] = useState('');

  const costoTotal = (Number(form.cantidad) || 0) * (Number(form.costoUnitario) || 0);

  const guardar = () => {
    if (!form.proveedorId || !form.insumo.trim() || !form.cantidad || !form.costoUnitario) return;
    registrarCompra({
      fecha: form.fecha,
      proveedorId: Number(form.proveedorId),
      insumo: form.insumo.trim(),
      cantidad: Number(form.cantidad),
      costoUnitario: Number(form.costoUnitario),
      productoId: form.productoId ? Number(form.productoId) : null,
    });
    setConfirmacion(`Compra registrada: ${formatGs(costoTotal)}`);
    setForm({ fecha: todayISO(), proveedorId: '', insumo: '', cantidad: 1, costoUnitario: '', productoId: '' });
    setTimeout(() => setConfirmacion(''), 3000);
  };

  return (
    <Card className="p-5">
      <h3 className="text-sm font-semibold text-slate-700 mb-4 flex items-center gap-2">
        <PackagePlus size={16} className="text-emerald-700" /> Registrar Compra de Stock
      </h3>

      {confirmacion && (
        <div className="bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm rounded-lg px-4 py-2.5 flex items-center gap-2 mb-4">
          <Check size={15} /> {confirmacion}
        </div>
      )}

      {proveedores.length === 0 ? (
        <p className="text-sm text-slate-400">Agregá un proveedor más abajo antes de registrar una compra.</p>
      ) : (
        <div className="space-y-3">
          <div className="grid grid-cols-2 gap-3">
            <Field label="Proveedor" required>
              <select className={inputCls} value={form.proveedorId} onChange={(e) => setForm({ ...form, proveedorId: e.target.value })}>
                <option value="">Seleccionar proveedor...</option>
                {proveedores.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
              </select>
            </Field>
            <Field label="Producto o insumo comprado" required>
              <input className={inputCls} placeholder="Ej: pajitas, hielo, decorativos, cocos..."
                value={form.insumo} onChange={(e) => setForm({ ...form, insumo: e.target.value })} />
            </Field>
          </div>
          <div className="grid grid-cols-3 gap-3">
            <Field label="Cantidad" required>
              <input type="number" min="1" className={inputCls} value={form.cantidad} onChange={(e) => setForm({ ...form, cantidad: e.target.value })} />
            </Field>
            <Field label="Costo unitario (Gs.)" required>
              <input type="number" className={inputCls} value={form.costoUnitario} onChange={(e) => setForm({ ...form, costoUnitario: e.target.value })} />
            </Field>
            <Field label="Fecha de la compra" required>
              <input type="date" className={inputCls} value={form.fecha} onChange={(e) => setForm({ ...form, fecha: e.target.value })} />
            </Field>
          </div>
          <Field label="Suma al stock de (opcional)">
            <select className={inputCls} value={form.productoId} onChange={(e) => setForm({ ...form, productoId: e.target.value })}>
              <option value="">No afecta stock del catálogo (insumo suelto)</option>
              {productos.filter((p) => !baseDeStock(productos, p)).map((p) => <option key={p.id} value={p.id}>{p.nombre} (stock actual: {p.stock})</option>)}
            </select>
          </Field>
          <div className="flex items-center justify-between pt-2 border-t border-slate-200">
            <span className="text-sm text-slate-500">Costo total</span>
            <span className="text-lg font-bold text-slate-800 tabular-nums">{formatGs(costoTotal)}</span>
          </div>
          <Button className="w-full" onClick={guardar}>Registrar compra</Button>
        </div>
      )}
    </Card>
  );
}

function HistorialComprasTab() {
  const { compras, contactos, productos, updateCompra, deleteCompra } = useData();
  const proveedores = contactos.filter((c) => c.tipo === 'Proveedor');

  const mesesDisponibles = useMemo(() => {
    const set = new Set(compras.map((c) => c.fecha.slice(0, 7)));
    return Array.from(set).sort().reverse();
  }, [compras]);

  const mesActual = monthKey(new Date());
  const [mesFiltro, setMesFiltro] = useState(mesesDisponibles.includes(mesActual) ? mesActual : 'Todos');

  const filtradas = compras
    .filter((c) => mesFiltro === 'Todos' || c.fecha.slice(0, 7) === mesFiltro)
    .sort((a, b) => (a.fecha < b.fecha ? 1 : -1));

  const totalGastado = filtradas.reduce((s, c) => s + c.costo_total, 0);
  const totalUnidades = filtradas.reduce((s, c) => s + c.cantidad, 0);

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2">
          <CalendarRange size={15} className="text-slate-400" />
          <select className={inputCls} value={mesFiltro} onChange={(e) => setMesFiltro(e.target.value)}>
            <option value="Todos">Todos los meses</option>
            {mesesDisponibles.map((mk) => <option key={mk} value={mk}>{formatMesLabel(mk)}</option>)}
          </select>
        </div>
        <div className="flex gap-4 text-sm">
          <span className="text-slate-500">Compras: <b className="text-slate-800 tabular-nums">{filtradas.length}</b></span>
          <span className="text-slate-500">Unidades: <b className="text-slate-800 tabular-nums">{totalUnidades}</b></span>
          <span className="text-slate-500">Gastado: <b className="text-rose-600 tabular-nums">{formatGs(totalGastado)}</b></span>
        </div>
      </div>
      <p className="text-xs text-slate-400">Editá cualquier campo directamente en la tabla — el stock y el egreso de caja se actualizan solos.</p>

      <Card className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Fecha</th>
              <th className="text-left px-4 py-2.5">Proveedor</th>
              <th className="text-left px-4 py-2.5">Producto / insumo</th>
              <th className="text-left px-4 py-2.5">Stock del catálogo</th>
              <th className="text-right px-4 py-2.5">Cantidad</th>
              <th className="text-right px-4 py-2.5">Costo Unitario</th>
              <th className="text-right px-4 py-2.5">Costo Total</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {filtradas.map((c) => (
              <tr key={c.id} className="border-t border-slate-100">
                <td className="px-4 py-2.5">
                  <input type="date" className={inputTableText} value={c.fecha}
                    onChange={(e) => updateCompra(c.id, { fecha: e.target.value })} />
                </td>
                <td className="px-4 py-2.5">
                  <select className={inputTableText} value={c.proveedor_id}
                    onChange={(e) => updateCompra(c.id, { proveedor_id: Number(e.target.value) })}>
                    {proveedores.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5">
                  <input className={inputTableText} value={c.insumo}
                    onChange={(e) => updateCompra(c.id, { insumo: e.target.value })} />
                </td>
                <td className="px-4 py-2.5">
                  <select className={inputTableText} value={c.producto_id || ''}
                    onChange={(e) => updateCompra(c.id, { producto_id: e.target.value ? Number(e.target.value) : null })}>
                    <option value="">— sin stock —</option>
                    {productos.filter((p) => !baseDeStock(productos, p) || p.id === c.producto_id).map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5 text-right">
                  <input type="number" min="1" className={inputSm} value={c.cantidad}
                    onChange={(e) => updateCompra(c.id, { cantidad: Number(e.target.value) })} />
                </td>
                <td className="px-4 py-2.5 text-right">
                  <input type="number" className={inputSm} value={c.costo_unitario}
                    onChange={(e) => updateCompra(c.id, { costo_unitario: Number(e.target.value) })} />
                </td>
                <td className="px-4 py-2.5 text-right tabular-nums font-semibold">{formatGs(c.costo_total)}</td>
                <td className="px-4 py-2.5 text-right">
                  <button onClick={() => deleteCompra(c.id)} title="Eliminar registro" className="text-slate-400 hover:text-rose-600">
                    <Trash2 size={15} />
                  </button>
                </td>
              </tr>
            ))}
            {filtradas.length === 0 && (
              <tr><td colSpan={8} className="px-4 py-8 text-center text-slate-400">No hay compras registradas en este período.</td></tr>
            )}
          </tbody>
        </table>
      </Card>
    </div>
  );
}

function ControlStockCard() {
  const { productos, compras, ventas } = useData();
  const filas = resumenStock(productos, compras, ventas);
  return (
    <Card className="overflow-x-auto">
      <div className="px-5 pt-5 pb-2">
        <h3 className="text-sm font-semibold text-slate-700 flex items-center gap-2">
          <Package size={16} className="text-emerald-700" /> Control de Stock
        </h3>
        <p className="text-xs text-slate-400 mt-1">Stock actual = lo cargado a mano + compras asociadas − ventas. Las compras suman y las ventas descuentan automáticamente. Los productos que comparten stock aparecen debajo de su stock base.</p>
      </div>
      <table className="w-full text-sm">
        <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
          <tr>
            <th className="text-left px-4 py-2.5">Producto</th>
            <th className="text-right px-4 py-2.5">Comprado</th>
            <th className="text-right px-4 py-2.5">Vendido</th>
            <th className="text-right px-4 py-2.5">Stock actual</th>
            <th className="px-4 py-2.5"></th>
          </tr>
        </thead>
        <tbody>
          {filas.map((f) => (
            <tr key={f.id} className="border-t border-slate-100">
              <td className="px-4 py-2.5">
                {f.nombre}
                {f.vinculados.length > 0 && <div className="text-xs text-slate-400">También venden de acá: {f.vinculados.join(', ')}</div>}
              </td>
              <td className="px-4 py-2.5 text-right tabular-nums">{f.comprado}</td>
              <td className="px-4 py-2.5 text-right tabular-nums">{f.vendido}</td>
              <td className="px-4 py-2.5 text-right tabular-nums font-semibold">{f.stock}</td>
              <td className="px-4 py-2.5 text-right">
                {f.stock <= 0 ? <Badge tone="rose">Sin stock</Badge> : f.stock <= 5 ? <Badge tone="amber">Stock bajo</Badge> : null}
              </td>
            </tr>
          ))}
          {filas.length === 0 && <tr><td colSpan={5} className="px-4 py-6 text-center text-slate-400">No hay productos en el catálogo.</td></tr>}
        </tbody>
      </table>
    </Card>
  );
}

function ProveedoresTab() {
  const { contactos, addContacto, updateContacto, deleteContacto } = useData();
  const proveedores = contactos.filter((c) => c.tipo === 'Proveedor');
  const [nuevo, setNuevo] = useState('');

  const agregar = () => {
    if (!nuevo.trim()) return;
    addContacto({ tipo: 'Proveedor', nombre: nuevo.trim() });
    setNuevo('');
  };

  return (
    <Card className="p-5 space-y-4">
      <h3 className="text-sm font-semibold text-slate-700">Proveedores</h3>
      <div className="space-y-2">
        {proveedores.map((p) => (
          <div key={p.id} className="flex items-center gap-2">
            <input
              className={`${inputTableText} flex-1`}
              value={p.nombre}
              onChange={(e) => updateContacto(p.id, 'nombre', e.target.value)}
            />
            <button onClick={() => deleteContacto(p.id)} title="Eliminar proveedor" className="text-slate-400 hover:text-rose-600 shrink-0">
              <Trash2 size={16} />
            </button>
          </div>
        ))}
        {proveedores.length === 0 && <p className="text-sm text-slate-400">Todavía no cargaste proveedores.</p>}
      </div>
      <div className="flex gap-2 pt-2 border-t border-slate-200">
        <input
          className={`${inputCls} flex-1`}
          placeholder="Nombre del nuevo proveedor"
          value={nuevo}
          onChange={(e) => setNuevo(e.target.value)}
          onKeyDown={(e) => e.key === 'Enter' && agregar()}
        />
        <Button onClick={agregar}><Plus size={15} /> Agregar</Button>
      </div>
    </Card>
  );
}

function ComprasPage() {
  return (
    <div className="space-y-5">
      <div>
        <h2 className="text-xl font-semibold text-slate-800">Compras y Proveedores</h2>
        <p className="text-sm text-slate-500">Registrá cada compra de stock con su proveedor y consultá el historial filtrado por mes.</p>
      </div>
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
        <div className="lg:col-span-2 space-y-4">
          <RegistrarCompraForm />
          <HistorialComprasTab />
        </div>
        <ProveedoresTab />
      </div>
      <ControlStockCard />
    </div>
  );
}

/* ------------------------------------------------------------
   10. CAJA Y CUENTAS PENDIENTES
   ------------------------------------------------------------ */
function NuevoMovimientoModal({ open, onClose }) {
  const { addMovimiento } = useData();
  const [form, setForm] = useState({ tipo: 'Egreso', categoria: 'Compra Mercadería', monto: '', fecha: todayISO(), descripcion: '', metodo_pago: 'Efectivo' });

  const categorias = form.tipo === 'Ingreso' ? CATEGORIAS_INGRESO : CATEGORIAS_EGRESO;

  const guardar = () => {
    if (!form.monto) return;
    addMovimiento({ ...form, monto: Number(form.monto) });
    setForm({ tipo: 'Egreso', categoria: 'Compra Mercadería', monto: '', fecha: todayISO(), descripcion: '', metodo_pago: 'Efectivo' });
    onClose();
  };

  return (
    <Modal open={open} onClose={onClose} title="Nuevo movimiento de caja">
      <div className="space-y-3">
        <Field label="Tipo" required>
          <select className={inputCls} value={form.tipo}
            onChange={(e) => setForm({ ...form, tipo: e.target.value, categoria: e.target.value === 'Ingreso' ? CATEGORIAS_INGRESO[0] : CATEGORIAS_EGRESO[0] })}>
            <option>Ingreso</option><option>Egreso</option>
          </select>
        </Field>
        <Field label="Categoría" required>
          <select className={inputCls} value={form.categoria} onChange={(e) => setForm({ ...form, categoria: e.target.value })}>
            {categorias.map((c) => <option key={c} value={c}>{c}</option>)}
          </select>
        </Field>
        <div className="grid grid-cols-2 gap-3">
          <Field label="Monto" required>
            <input type="number" className={inputCls} value={form.monto} onChange={(e) => setForm({ ...form, monto: e.target.value })} />
          </Field>
          <Field label="Fecha" required>
            <input type="date" className={inputCls} value={form.fecha} onChange={(e) => setForm({ ...form, fecha: e.target.value })} />
          </Field>
        </div>
        <Field label="Descripción">
          <input className={inputCls} value={form.descripcion} onChange={(e) => setForm({ ...form, descripcion: e.target.value })} />
        </Field>
        <Field label="Medio de pago">
          <select className={inputCls} value={form.metodo_pago} onChange={(e) => setForm({ ...form, metodo_pago: e.target.value })}>
            {METODOS_PAGO.filter((m) => m !== 'Crédito').map((m) => <option key={m}>{m}</option>)}
          </select>
        </Field>
        <Button className="w-full mt-2" onClick={guardar}>Guardar movimiento</Button>
      </div>
    </Modal>
  );
}

function MovimientosTab() {
  const { movimientos, updateMovimiento, deleteMovimiento } = useData();
  const [open, setOpen] = useState(false);

  const mesesDisponibles = useMemo(() => {
    const set = new Set(movimientos.map((m) => m.fecha.slice(0, 7)));
    return Array.from(set).sort().reverse();
  }, [movimientos]);

  const mesActual = monthKey(new Date());
  const [mesFiltro, setMesFiltro] = useState(mesesDisponibles.includes(mesActual) ? mesActual : 'Todos');
  // Filtro por rango de fechas (día / semana / año / personalizado), además del mes.
  const rango = useRangoFechas('todo');
  const [tipoFiltro, setTipoFiltro] = useState('Todos');

  const filtrados = movimientos
    .filter((m) => mesFiltro === 'Todos' || m.fecha.slice(0, 7) === mesFiltro)
    .filter((m) => enRango(m.fecha, rango.desde, rango.hasta))
    .filter((m) => tipoFiltro === 'Todos' || m.tipo === tipoFiltro)
    .sort((a, b) => (a.fecha < b.fecha ? 1 : a.fecha > b.fecha ? -1 : b.id - a.id));

  const ingresos = filtrados.filter((m) => m.tipo === 'Ingreso').reduce((s, m) => s + m.monto, 0);
  const egresos = filtrados.filter((m) => m.tipo === 'Egreso').reduce((s, m) => s + m.monto, 0);
  const categoriasDe = (tipo) => (tipo === 'Ingreso' ? CATEGORIAS_INGRESO : CATEGORIAS_EGRESO);

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2">
          <CalendarRange size={15} className="text-slate-400" />
          <select className={inputCls} value={mesFiltro} onChange={(e) => setMesFiltro(e.target.value)}>
            <option value="Todos">Todos los meses</option>
            {mesesDisponibles.map((mk) => <option key={mk} value={mk}>{formatMesLabel(mk)}</option>)}
          </select>
        </div>
        <div className="flex gap-4 text-sm">
          <span className="text-slate-500">Ingresos: <b className="text-emerald-700 tabular-nums">{formatGs(ingresos)}</b></span>
          <span className="text-slate-500">Egresos: <b className="text-rose-600 tabular-nums">{formatGs(egresos)}</b></span>
          <span className="text-slate-500">Saldo: <b className="text-slate-800 tabular-nums">{formatGs(ingresos - egresos)}</b></span>
        </div>
        <Button onClick={() => setOpen(true)}><Plus size={16} /> Nuevo movimiento</Button>
      </div>
      <Card className="p-4 space-y-3">
        <SelectorFechas rango={rango} />
        <div className="flex gap-1.5">
          {['Todos', 'Ingreso', 'Egreso'].map((t) => (
            <button key={t} onClick={() => setTipoFiltro(t)}
              className={`px-2.5 py-1 rounded-md text-xs font-medium border ${tipoFiltro === t ? 'bg-slate-800 text-white border-slate-800' : 'bg-white text-slate-600 border-slate-300'}`}>
              {t === 'Todos' ? 'Ingresos y egresos' : `Solo ${t.toLowerCase()}s`}
            </button>
          ))}
        </div>
      </Card>
      <p className="text-xs text-slate-400">
        Los movimientos marcados "Vinculado" los generó una venta, compra o pago de personal — se editan desde ahí, para no desordenar la contabilidad. Si elegís un rango de fechas, se combina con el mes seleccionado (dejá "Todos los meses" para usar solo el rango).
      </p>
      <Card className="overflow-hidden">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Fecha</th>
              <th className="text-left px-4 py-2.5">Tipo</th>
              <th className="text-left px-4 py-2.5">Categoría</th>
              <th className="text-left px-4 py-2.5">Descripción</th>
              <th className="text-right px-4 py-2.5">Monto</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {filtrados.map((m) => {
              const vinculado = Boolean(m.venta_id || m.compra_id || m.pago_personal_id || m.comision_venta);
              return (
                <tr key={m.id} className="border-t border-slate-100">
                  <td className="px-4 py-2.5">
                    {vinculado ? (
                      <span className="text-slate-500">{m.fecha}</span>
                    ) : (
                      <input type="date" className={inputTableText} value={m.fecha}
                        onChange={(e) => updateMovimiento(m.id, { fecha: e.target.value })} />
                    )}
                  </td>
                  <td className="px-4 py-2.5">
                    <Badge tone={m.tipo === 'Ingreso' ? 'emerald' : 'rose'}>
                      {m.tipo === 'Ingreso' ? <ArrowDownRight size={12} /> : <ArrowUpRight size={12} />} {m.tipo}
                    </Badge>
                  </td>
                  <td className="px-4 py-2.5 text-slate-600">
                    {vinculado ? (
                      m.categoria
                    ) : (
                      <select className={inputTableText} value={m.categoria}
                        onChange={(e) => updateMovimiento(m.id, { categoria: e.target.value })}>
                        {categoriasDe(m.tipo).map((c) => <option key={c} value={c}>{c}</option>)}
                      </select>
                    )}
                  </td>
                  <td className="px-4 py-2.5 text-slate-500">
                    {vinculado ? (
                      <span className="flex items-center gap-2">{m.descripcion || '—'} <Badge tone="slate">Vinculado</Badge></span>
                    ) : (
                      <input className={inputTableText} value={m.descripcion || ''}
                        onChange={(e) => updateMovimiento(m.id, { descripcion: e.target.value })} />
                    )}
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    {vinculado ? (
                      <span className={`tabular-nums font-semibold ${m.tipo === 'Ingreso' ? 'text-emerald-700' : 'text-rose-600'}`}>
                        {m.tipo === 'Ingreso' ? '+' : '-'}{formatGs(m.monto)}
                      </span>
                    ) : (
                      <input type="number" className={inputSm} value={m.monto}
                        onChange={(e) => updateMovimiento(m.id, { monto: Number(e.target.value) })} />
                    )}
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    {!vinculado && (
                      <button onClick={() => deleteMovimiento(m.id)} title="Eliminar movimiento" className="text-slate-400 hover:text-rose-600">
                        <Trash2 size={15} />
                      </button>
                    )}
                  </td>
                </tr>
              );
            })}
            {filtrados.length === 0 && (
              <tr><td colSpan={6} className="px-4 py-8 text-center text-slate-400">No hay movimientos en este período.</td></tr>
            )}
          </tbody>
        </table>
      </Card>
      <NuevoMovimientoModal open={open} onClose={() => setOpen(false)} />
    </div>
  );
}

function CuentasCobrarTab() {
  const { cuentasCobrar, nombreContacto, marcarCobrado, updateCuentaCobrar, deleteCuentaCobrar } = useData();
  const ordenadas = [...cuentasCobrar].sort((a, b) => (a.fecha_vencimiento > b.fecha_vencimiento ? 1 : -1));
  return (
    <Card className="overflow-hidden">
      <table className="w-full text-sm">
        <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
          <tr>
            <th className="text-left px-4 py-2.5">Cliente</th>
            <th className="text-left px-4 py-2.5">Canal</th>
            <th className="text-left px-4 py-2.5">Vencimiento</th>
            <th className="text-right px-4 py-2.5">Monto</th>
            <th className="text-left px-4 py-2.5">Estado</th>
            <th className="px-4 py-2.5"></th>
          </tr>
        </thead>
        <tbody>
          {ordenadas.map((c) => {
            const vencida = c.estado === 'Pendiente' && c.fecha_vencimiento < todayISO();
            const bloqueada = c.estado === 'Pagado';
            return (
              <tr key={c.id} className="border-t border-slate-100">
                <td className="px-4 py-2.5 font-medium text-slate-700">{nombreContacto(c.contacto_id)}</td>
                <td className="px-4 py-2.5"><Badge tone={CANAL_TONE[c.canal] || 'slate'}>{c.canal}</Badge></td>
                <td className="px-4 py-2.5">
                  {bloqueada ? (
                    <span className="text-slate-500">{c.fecha_vencimiento}</span>
                  ) : (
                    <input type="date" className={`${inputTableText} ${vencida ? 'text-rose-600 font-medium' : ''}`}
                      value={c.fecha_vencimiento} onChange={(e) => updateCuentaCobrar(c.id, { fecha_vencimiento: e.target.value })} />
                  )}
                </td>
                <td className="px-4 py-2.5 text-right">
                  {bloqueada ? (
                    <span className="tabular-nums font-semibold">{formatGs(c.monto_total)}</span>
                  ) : (
                    <input type="number" className={inputSm} value={c.monto_total}
                      onChange={(e) => updateCuentaCobrar(c.id, { monto_total: Number(e.target.value) })} />
                  )}
                </td>
                <td className="px-4 py-2.5">
                  <Badge tone={c.estado === 'Pagado' ? 'emerald' : vencida ? 'rose' : 'amber'}>
                    {c.estado === 'Pagado' ? <Check size={12} /> : <Clock size={12} />} {vencida ? 'Vencida' : c.estado}
                  </Badge>
                </td>
                <td className="px-4 py-2.5 text-right">
                  <div className="flex items-center justify-end gap-2">
                    {c.estado !== 'Pagado' && (
                      <Button variant="secondary" onClick={() => marcarCobrado(c)}><CreditCard size={13} /> Marcar Cobrado</Button>
                    )}
                    <button onClick={() => deleteCuentaCobrar(c.id)} title="Eliminar" className="text-slate-400 hover:text-rose-600">
                      <Trash2 size={15} />
                    </button>
                  </div>
                </td>
              </tr>
            );
          })}
          {ordenadas.length === 0 && (
            <tr><td colSpan={6} className="px-4 py-6 text-center text-slate-400">No hay cuentas por cobrar.</td></tr>
          )}
        </tbody>
      </table>
    </Card>
  );
}

function NuevaCuentaPagarModal({ open, onClose }) {
  const { addCuentaPagar } = useData();
  const [form, setForm] = useState({ acreedor: '', tipo: 'Proveedor', monto_total: '', fecha_vencimiento: todayISO() });

  const guardar = () => {
    if (!form.acreedor || !form.monto_total) return;
    addCuentaPagar({ ...form, monto_total: Number(form.monto_total) });
    setForm({ acreedor: '', tipo: 'Proveedor', monto_total: '', fecha_vencimiento: todayISO() });
    onClose();
  };

  return (
    <Modal open={open} onClose={onClose} title="Nueva cuenta por pagar">
      <div className="space-y-3">
        <Field label="Acreedor" required>
          <input className={inputCls} value={form.acreedor} onChange={(e) => setForm({ ...form, acreedor: e.target.value })} />
        </Field>
        <Field label="Tipo" required>
          <select className={inputCls} value={form.tipo} onChange={(e) => setForm({ ...form, tipo: e.target.value })}>
            <option>Proveedor</option><option>Préstamo</option>
          </select>
        </Field>
        <div className="grid grid-cols-2 gap-3">
          <Field label="Monto" required>
            <input type="number" className={inputCls} value={form.monto_total} onChange={(e) => setForm({ ...form, monto_total: e.target.value })} />
          </Field>
          <Field label="Vencimiento" required>
            <input type="date" className={inputCls} value={form.fecha_vencimiento} onChange={(e) => setForm({ ...form, fecha_vencimiento: e.target.value })} />
          </Field>
        </div>
        <Button className="w-full mt-2" onClick={guardar}>Guardar</Button>
      </div>
    </Modal>
  );
}

function CuentasPagarTab() {
  const { cuentasPagar, marcarPagado, updateCuentaPagar, deleteCuentaPagar } = useData();
  const [open, setOpen] = useState(false);
  const ordenadas = [...cuentasPagar].sort((a, b) => (a.fecha_vencimiento > b.fecha_vencimiento ? 1 : -1));

  return (
    <div className="space-y-3">
      <div className="flex justify-end">
        <Button variant="secondary" onClick={() => setOpen(true)}><Plus size={15} /> Nueva cuenta por pagar</Button>
      </div>
      <Card className="overflow-hidden">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Acreedor</th>
              <th className="text-left px-4 py-2.5">Tipo</th>
              <th className="text-left px-4 py-2.5">Vencimiento</th>
              <th className="text-right px-4 py-2.5">Monto</th>
              <th className="text-left px-4 py-2.5">Estado</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {ordenadas.map((c) => {
              const vencida = c.estado === 'Pendiente' && c.fecha_vencimiento < todayISO();
              const bloqueada = c.estado === 'Pagado';
              return (
                <tr key={c.id} className="border-t border-slate-100">
                  <td className="px-4 py-2.5 font-medium text-slate-700">
                    {bloqueada ? c.acreedor : (
                      <input className={inputTableText} value={c.acreedor}
                        onChange={(e) => updateCuentaPagar(c.id, { acreedor: e.target.value })} />
                    )}
                  </td>
                  <td className="px-4 py-2.5">
                    {bloqueada ? (
                      <Badge tone={c.tipo === 'Préstamo' ? 'slate' : 'amber'}>{c.tipo}</Badge>
                    ) : (
                      <select className={`${inputTableText} min-w-[7rem]`} value={c.tipo}
                        onChange={(e) => updateCuentaPagar(c.id, { tipo: e.target.value })}>
                        <option>Proveedor</option><option>Préstamo</option>
                      </select>
                    )}
                  </td>
                  <td className="px-4 py-2.5">
                    {bloqueada ? (
                      <span className="text-slate-500">{c.fecha_vencimiento}</span>
                    ) : (
                      <input type="date" className={`${inputTableText} ${vencida ? 'text-rose-600 font-medium' : ''}`}
                        value={c.fecha_vencimiento} onChange={(e) => updateCuentaPagar(c.id, { fecha_vencimiento: e.target.value })} />
                    )}
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    {bloqueada ? (
                      <span className="tabular-nums font-semibold">{formatGs(c.monto_total)}</span>
                    ) : (
                      <input type="number" className={inputSm} value={c.monto_total}
                        onChange={(e) => updateCuentaPagar(c.id, { monto_total: Number(e.target.value) })} />
                    )}
                  </td>
                  <td className="px-4 py-2.5">
                    <Badge tone={c.estado === 'Pagado' ? 'emerald' : vencida ? 'rose' : 'amber'}>
                      {c.estado === 'Pagado' ? <Check size={12} /> : <Clock size={12} />} {vencida ? 'Vencida' : c.estado}
                    </Badge>
                  </td>
                  <td className="px-4 py-2.5 text-right">
                    <div className="flex items-center justify-end gap-2">
                      {c.estado !== 'Pagado' && (
                        <Button variant="secondary" onClick={() => marcarPagado(c)}><CreditCard size={13} /> Marcar Pagado</Button>
                      )}
                      <button onClick={() => deleteCuentaPagar(c.id)} title="Eliminar" className="text-slate-400 hover:text-rose-600">
                        <Trash2 size={15} />
                      </button>
                    </div>
                  </td>
                </tr>
              );
            })}
            {ordenadas.length === 0 && (
              <tr><td colSpan={6} className="px-4 py-6 text-center text-slate-400">No hay cuentas por pagar.</td></tr>
            )}
          </tbody>
        </table>
      </Card>
      <NuevaCuentaPagarModal open={open} onClose={() => setOpen(false)} />
    </div>
  );
}

const CONCEPTOS_PERSONAL = ['Sueldo mensual', 'Quincena', 'Adelanto', 'Aguinaldo', 'Comisión', 'Aporte IPS', 'Horas extra', 'Otro'];

function PagoPersonalTab() {
  const { pagosPersonal, registrarPagoPersonal, updatePagoPersonal, deletePagoPersonal } = useData();
  const [form, setForm] = useState({ fecha: todayISO(), empleado: '', concepto: CONCEPTOS_PERSONAL[0], monto: '', nota: '' });

  const empleados = useMemo(() => Array.from(new Set(pagosPersonal.map((p) => p.empleado))).sort(), [pagosPersonal]);
  const mesesDisponibles = useMemo(
    () => Array.from(new Set(pagosPersonal.map((p) => p.fecha.slice(0, 7)))).sort().reverse(),
    [pagosPersonal]
  );
  const mesActual = monthKey(new Date());
  const [mesFiltro, setMesFiltro] = useState(mesesDisponibles.includes(mesActual) ? mesActual : 'Todos');

  const filtrados = pagosPersonal
    .filter((p) => mesFiltro === 'Todos' || p.fecha.slice(0, 7) === mesFiltro)
    .sort((a, b) => (a.fecha < b.fecha ? 1 : -1));
  const total = filtrados.reduce((s, p) => s + p.monto, 0);
  const porEmpleado = {};
  filtrados.forEach((p) => { porEmpleado[p.empleado] = (porEmpleado[p.empleado] || 0) + p.monto; });

  const guardar = () => {
    if (!form.empleado.trim() || !Number(form.monto)) return;
    registrarPagoPersonal({
      fecha: form.fecha, empleado: form.empleado.trim(), concepto: form.concepto,
      monto: Number(form.monto), nota: form.nota.trim(),
    });
    setForm({ ...form, empleado: '', monto: '', nota: '' });
  };

  return (
    <div className="space-y-4">
      <Card className="p-5">
        <h3 className="text-sm font-semibold text-slate-700 mb-4 flex items-center gap-2">
          <Users size={16} className="text-emerald-700" /> Registrar pago de personal
        </h3>
        <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
          <Field label="Fecha" required>
            <input type="date" className={inputCls} value={form.fecha} onChange={(e) => setForm({ ...form, fecha: e.target.value })} />
          </Field>
          <Field label="Empleado" required>
            <input className={inputCls} list="lista-empleados" placeholder="Nombre" value={form.empleado}
              onChange={(e) => setForm({ ...form, empleado: e.target.value })} />
            <datalist id="lista-empleados">{empleados.map((e) => <option key={e} value={e} />)}</datalist>
          </Field>
          <Field label="Concepto" required>
            <select className={inputCls} value={form.concepto} onChange={(e) => setForm({ ...form, concepto: e.target.value })}>
              {CONCEPTOS_PERSONAL.map((c) => <option key={c}>{c}</option>)}
            </select>
          </Field>
          <Field label="Monto (Gs.)" required>
            <input type="number" className={inputCls} value={form.monto} onChange={(e) => setForm({ ...form, monto: e.target.value })} />
          </Field>
          <Field label="Nota">
            <input className={inputCls} value={form.nota} onChange={(e) => setForm({ ...form, nota: e.target.value })} />
          </Field>
        </div>
        <Button className="mt-4" onClick={guardar}><Plus size={15} /> Registrar pago</Button>
        <p className="text-xs text-slate-400 mt-2">Cada pago se registra solo como egreso en Caja (categoría Sueldos).</p>
      </Card>

      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2">
          <CalendarRange size={15} className="text-slate-400" />
          <select className={inputCls} value={mesFiltro} onChange={(e) => setMesFiltro(e.target.value)}>
            <option value="Todos">Todos los meses</option>
            {mesesDisponibles.map((mk) => <option key={mk} value={mk}>{formatMesLabel(mk)}</option>)}
          </select>
        </div>
        <span className="text-sm text-slate-500">Total pagado: <b className="text-rose-600 tabular-nums">{formatGs(total)}</b></span>
      </div>

      {Object.keys(porEmpleado).length > 0 && (
        <div className="flex flex-wrap gap-2">
          {Object.entries(porEmpleado).map(([e, m]) => (
            <span key={e} className="text-xs bg-slate-100 text-slate-600 rounded-full px-3 py-1">{e}: <b className="tabular-nums">{formatGs(m)}</b></span>
          ))}
        </div>
      )}

      <Card className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Fecha</th>
              <th className="text-left px-4 py-2.5">Empleado</th>
              <th className="text-left px-4 py-2.5">Concepto</th>
              <th className="text-right px-4 py-2.5">Monto</th>
              <th className="text-left px-4 py-2.5">Nota</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {filtrados.map((p) => (
              <tr key={p.id} className="border-t border-slate-100">
                <td className="px-4 py-2.5"><input type="date" className={inputTableText} value={p.fecha} onChange={(e) => updatePagoPersonal(p.id, { fecha: e.target.value })} /></td>
                <td className="px-4 py-2.5"><input className={inputTableText} value={p.empleado} onChange={(e) => updatePagoPersonal(p.id, { empleado: e.target.value })} /></td>
                <td className="px-4 py-2.5">
                  <select className={inputTableText} value={p.concepto} onChange={(e) => updatePagoPersonal(p.id, { concepto: e.target.value })}>
                    {CONCEPTOS_PERSONAL.map((c) => <option key={c}>{c}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5 text-right"><input type="number" className={inputSm} value={p.monto} onChange={(e) => updatePagoPersonal(p.id, { monto: Number(e.target.value) })} /></td>
                <td className="px-4 py-2.5"><input className={inputTableText} value={p.nota || ''} onChange={(e) => updatePagoPersonal(p.id, { nota: e.target.value })} /></td>
                <td className="px-4 py-2.5 text-right">
                  <button onClick={() => deletePagoPersonal(p.id)} title="Eliminar pago" className="text-slate-400 hover:text-rose-600"><Trash2 size={15} /></button>
                </td>
              </tr>
            ))}
            {filtrados.length === 0 && <tr><td colSpan={6} className="px-4 py-8 text-center text-slate-400">No hay pagos de personal en este período.</td></tr>}
          </tbody>
        </table>
      </Card>
    </div>
  );
}

function CajaPage() {
  const [tab, setTab] = useState('Movimientos');
  const tabs = [
    { id: 'Movimientos', label: 'Caja (Ingresos/Egresos)' },
    { id: 'Cobrar', label: 'Cuentas por Cobrar' },
    { id: 'Pagar', label: 'Cuentas por Pagar' },
    { id: 'Personal', label: 'Pago de Personal' },
  ];
  return (
    <div className="space-y-5">
      <h2 className="text-xl font-semibold text-slate-800">Caja y Cuentas Pendientes</h2>
      <div className="flex gap-2 border-b border-slate-200">
        {tabs.map((t) => (
          <button key={t.id} onClick={() => setTab(t.id)}
            className={`px-4 py-2 text-sm font-medium border-b-2 -mb-px transition-colors ${
              tab === t.id ? 'border-emerald-700 text-emerald-700' : 'border-transparent text-slate-500 hover:text-slate-700'
            }`}>
            {t.label}
          </button>
        ))}
      </div>
      {tab === 'Movimientos' && <MovimientosTab />}
      {tab === 'Cobrar' && <CuentasCobrarTab />}
      {tab === 'Pagar' && <CuentasPagarTab />}
      {tab === 'Personal' && <PagoPersonalTab />}
    </div>
  );
}

/* ------------------------------------------------------------
   10. REPORTES (ventas y gastos por mes / año / acumulados)
   ------------------------------------------------------------ */
function ReportesPage() {
  const { ventas, movimientos, compras, productos, contactos, nombreContacto, pagosPersonal, empleados, config } = useData();
  const [vista, setVista] = useState('mensual'); // 'mensual' | 'anual'
  const [anioFiltro, setAnioFiltro] = useState('Todos');

  const nombreProducto = (id) => productos.find((p) => p.id === id)?.nombre || '—';

  // Arma un libro de Excel real (.xlsx) con 4 hojas: resumen mensual, y el
  // detalle completo de ventas, compras y movimientos de caja.
  const descargarExcel = () => {
    const hojaResumen = dataMensual.map((r) => ({
      Mes: formatMesLabel(r.mes),
      Ventas: r.ventas,
      Gastos: r.gastos,
      'Margen Bruto': r.margen,
      'Neto del Mes': r.neto,
      'Ventas Acumuladas': r.accVentas,
      'Gastos Acumulados': r.accGastos,
      'Neto Acumulado': r.accNeto,
    }));

    const hojaVentas = [...ventas].sort((a, b) => (a.fecha < b.fecha ? -1 : 1)).map((v) => ({
      Fecha: v.fecha, Canal: v.canal, Producto: nombreProducto(v.producto_id), Cantidad: v.cantidad,
      'Precio Unitario': v.precio_unitario, Total: v.total, 'Costo Total': v.costo_total, Margen: v.margen,
      'Método de Pago': v.metodo_pago, 'Estado de Cobro': v.estado_cobro,
    }));

    const hojaCompras = [...compras].sort((a, b) => (a.fecha < b.fecha ? -1 : 1)).map((c) => ({
      Fecha: c.fecha, Proveedor: nombreContacto(c.proveedor_id), 'Insumo/Producto': c.insumo,
      Cantidad: c.cantidad, 'Costo Unitario': c.costo_unitario, 'Costo Total': c.costo_total,
    }));

    const hojaMovimientos = [...movimientos].sort((a, b) => (a.fecha < b.fecha ? -1 : 1)).map((m) => ({
      Fecha: m.fecha, Tipo: m.tipo, Categoría: m.categoria, Descripción: m.descripcion || '', 'Medio de Pago': m.metodo_pago || '', Monto: m.monto,
    }));

    // Flujo de caja día por día (todo el historial), con saldo acumulado.
    const diasMap = {};
    ventas.forEach((v) => { diasMap[v.fecha] = diasMap[v.fecha] || { vendido: 0, ingresos: 0, egresos: 0 }; diasMap[v.fecha].vendido += v.total; });
    movimientos.forEach((m) => { diasMap[m.fecha] = diasMap[m.fecha] || { vendido: 0, ingresos: 0, egresos: 0 }; diasMap[m.fecha][m.tipo === 'Ingreso' ? 'ingresos' : 'egresos'] += m.monto; });
    let saldoAcum = config.cajaInicial || 0;
    const hojaFlujo = Object.keys(diasMap).sort().map((f) => {
      const d = diasMap[f];
      saldoAcum += d.ingresos - d.egresos;
      return { Fecha: f, Día: DIAS_SEMANA[new Date(`${f}T00:00:00`).getDay()], Vendido: d.vendido, 'Ingresos Caja': d.ingresos, Egresos: d.egresos, 'Neto del Día': d.ingresos - d.egresos, 'Saldo Acumulado': saldoAcum };
    });

    const hojaStock = resumenStock(productos, compras, ventas).map((f) => ({
      Producto: f.nombre, Categoría: f.categoria, 'Stock Actual': f.stock, Comprado: f.comprado, Vendido: f.vendido, 'Comparten este stock': f.vinculados.join(', '),
    }));
    const hojaPersonal = [...pagosPersonal].sort((a, b) => (a.fecha < b.fecha ? -1 : 1)).map((p) => ({
      Fecha: p.fecha, Empleado: p.empleado, Concepto: p.concepto, Período: p.periodo || '', 'Medio de Pago': p.metodo_pago || '', Monto: p.monto, Nota: p.nota || '',
    }));
    const hojaEmpleados = empleados.map((e) => ({
      Nombre: e.nombre, Cargo: e.cargo || '', 'Sueldo Base': e.sueldo_base, Frecuencia: e.frecuencia, Activo: e.activo === false ? 'No' : 'Sí',
    }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaResumen), 'Resumen Mensual');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaVentas), 'Ventas');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaCompras), 'Compras');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaMovimientos), 'Movimientos de Caja');

    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaStock), 'Stock');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaPersonal), 'Pago de Personal');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaEmpleados), 'Empleados');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(hojaFlujo), 'Flujo Diario');

    XLSX.writeFile(wb, `CoCool_Reporte_${todayISO()}.xlsx`);
  };

  const aniosDisponibles = useMemo(() => {
    const set = new Set([
      ...ventas.map((v) => v.fecha.slice(0, 4)),
      ...movimientos.map((m) => m.fecha.slice(0, 4)),
    ]);
    return Array.from(set).sort();
  }, [ventas, movimientos]);

  // Serie mensual: ventas (base devengado) vs gastos (egresos de caja)
  const dataMensual = useMemo(() => {
    const map = {};
    const ensure = (mk) => {
      if (!map[mk]) map[mk] = { mes: mk, ventas: 0, margen: 0, gastos: 0, transacciones: 0 };
      return map[mk];
    };
    ventas.forEach((v) => {
      const r = ensure(v.fecha.slice(0, 7));
      r.ventas += v.total;
      r.margen += v.margen;
      r.transacciones += 1;
    });
    movimientos.filter((m) => m.tipo === 'Egreso').forEach((m) => {
      const r = ensure(m.fecha.slice(0, 7));
      r.gastos += m.monto;
    });

    let arr = Object.values(map).sort((a, b) => (a.mes < b.mes ? -1 : 1));
    if (anioFiltro !== 'Todos') arr = arr.filter((r) => r.mes.startsWith(anioFiltro));

    let accVentas = 0, accGastos = 0;
    arr = arr.map((r) => {
      accVentas += r.ventas;
      accGastos += r.gastos;
      return {
        ...r,
        neto: r.ventas - r.gastos,
        accVentas, accGastos, accNeto: accVentas - accGastos,
        mesLabel: mesLabelCorto(r.mes),
      };
    });
    return arr;
  }, [ventas, movimientos, anioFiltro]);

  // Serie anual
  const dataAnual = useMemo(() => {
    const map = {};
    const ensure = (y) => {
      if (!map[y]) map[y] = { anio: y, ventas: 0, margen: 0, gastos: 0 };
      return map[y];
    };
    ventas.forEach((v) => {
      const r = ensure(v.fecha.slice(0, 4));
      r.ventas += v.total;
      r.margen += v.margen;
    });
    movimientos.filter((m) => m.tipo === 'Egreso').forEach((m) => {
      const r = ensure(m.fecha.slice(0, 4));
      r.gastos += m.monto;
    });
    let accVentas = 0, accGastos = 0;
    return Object.values(map)
      .sort((a, b) => (a.anio < b.anio ? -1 : 1))
      .map((r) => {
        accVentas += r.ventas;
        accGastos += r.gastos;
        return { ...r, neto: r.ventas - r.gastos, accVentas, accGastos, accNeto: accVentas - accGastos };
      });
  }, [ventas, movimientos]);

  const totales = dataMensual.reduce(
    (acc, r) => ({ ventas: acc.ventas + r.ventas, gastos: acc.gastos + r.gastos, margen: acc.margen + r.margen }),
    { ventas: 0, gastos: 0, margen: 0 }
  );
  const promedioMensualVentas = dataMensual.length ? totales.ventas / dataMensual.length : 0;
  const promedioMensualGastos = dataMensual.length ? totales.gastos / dataMensual.length : 0;

  const kpis = [
    { label: anioFiltro === 'Todos' ? 'Ventas Acumuladas (histórico)' : `Ventas Acumuladas ${anioFiltro}`, value: formatGs(totales.ventas), icon: TrendingUp, tone: 'text-slate-800' },
    { label: anioFiltro === 'Todos' ? 'Gastos Acumulados (histórico)' : `Gastos Acumulados ${anioFiltro}`, value: formatGs(totales.gastos), icon: ArrowUpRight, tone: 'text-rose-600' },
    { label: 'Saldo Neto Acumulado', value: formatGs(totales.ventas - totales.gastos), icon: Banknote, tone: totales.ventas - totales.gastos >= 0 ? 'text-emerald-700' : 'text-rose-600' },
    { label: 'Promedio Mensual (Ventas / Gastos)', value: `${formatGsCompact(promedioMensualVentas)} / ${formatGsCompact(promedioMensualGastos)}`, icon: CalendarRange, tone: 'text-slate-800' },
  ];

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-semibold text-slate-800">Reportes</h2>
          <p className="text-sm text-slate-500">Ventas y gastos por mes y por año, con totales acumulados.</p>
        </div>
        <div className="flex items-center gap-2">
          <Button variant="secondary" onClick={descargarExcel}><Download size={15} /> Descargar Excel</Button>
          <div className="flex rounded-lg border border-slate-300 overflow-hidden">
            {['mensual', 'anual'].map((v) => (
              <button key={v} onClick={() => setVista(v)}
                className={`px-3.5 py-2 text-sm font-medium capitalize transition-colors ${
                  vista === v ? 'bg-emerald-700 text-white' : 'bg-white text-slate-600 hover:bg-slate-50'
                }`}>
                {v}
              </button>
            ))}
          </div>
          {vista === 'mensual' && (
            <select className="rounded-lg border border-slate-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-emerald-600"
              value={anioFiltro} onChange={(e) => setAnioFiltro(e.target.value)}>
              <option value="Todos">Todos los años</option>
              {aniosDisponibles.map((a) => <option key={a} value={a}>{a}</option>)}
            </select>
          )}
        </div>
      </div>

      {/* KPIs */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        {kpis.map((k) => {
          const Icon = k.icon;
          return (
            <Card key={k.label} className="p-4">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-medium text-slate-500">{k.label}</span>
                <Icon size={16} className="text-slate-400" />
              </div>
              <div className={`text-lg font-bold tabular-nums ${k.tone}`}>{k.value}</div>
            </Card>
          );
        })}
      </div>

      {vista === 'mensual' ? (
        <>
          {/* Ventas vs Gastos por mes */}
          <Card className="p-5">
            <h3 className="text-sm font-semibold text-slate-700 mb-4">Ventas vs. Gastos por Mes</h3>
            {dataMensual.length === 0 ? (
              <p className="text-sm text-slate-400 text-center py-10">No hay datos para el período seleccionado.</p>
            ) : (
              <div style={{ width: '100%', height: 280 }}>
                <ResponsiveContainer>
                  <BarChart data={dataMensual} margin={{ top: 5, right: 10, left: 0, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                    <XAxis dataKey="mesLabel" tick={{ fontSize: 12, fill: '#64748b' }} axisLine={{ stroke: '#e2e8f0' }} tickLine={false} />
                    <YAxis tickFormatter={formatGsCompact} tick={{ fontSize: 11, fill: '#94a3b8' }} axisLine={false} tickLine={false} width={50} />
                    <Tooltip content={<ChartTooltip />} cursor={{ fill: '#f1f5f9' }} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="ventas" name="Ventas" fill="#047857" radius={[4, 4, 0, 0]} />
                    <Bar dataKey="gastos" name="Gastos" fill="#e11d48" radius={[4, 4, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            )}
          </Card>

          {/* Acumulado mensual */}
          <Card className="p-5">
            <h3 className="text-sm font-semibold text-slate-700 mb-4">Acumulado {anioFiltro === 'Todos' ? '(histórico)' : `(${anioFiltro})`}</h3>
            {dataMensual.length === 0 ? (
              <p className="text-sm text-slate-400 text-center py-10">No hay datos para el período seleccionado.</p>
            ) : (
              <div style={{ width: '100%', height: 260 }}>
                <ResponsiveContainer>
                  <AreaChart data={dataMensual} margin={{ top: 5, right: 10, left: 0, bottom: 0 }}>
                    <defs>
                      <linearGradient id="gradVentas" x1="0" y1="0" x2="0" y2="1">
                        <stop offset="5%" stopColor="#047857" stopOpacity={0.25} />
                        <stop offset="95%" stopColor="#047857" stopOpacity={0} />
                      </linearGradient>
                    </defs>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                    <XAxis dataKey="mesLabel" tick={{ fontSize: 12, fill: '#64748b' }} axisLine={{ stroke: '#e2e8f0' }} tickLine={false} />
                    <YAxis tickFormatter={formatGsCompact} tick={{ fontSize: 11, fill: '#94a3b8' }} axisLine={false} tickLine={false} width={50} />
                    <Tooltip content={<ChartTooltip />} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Area type="monotone" dataKey="accVentas" name="Ventas acum." stroke="#047857" fill="url(#gradVentas)" strokeWidth={2} />
                    <Line type="monotone" dataKey="accGastos" name="Gastos acum." stroke="#e11d48" strokeWidth={2} dot={false} />
                    <Line type="monotone" dataKey="accNeto" name="Saldo neto acum." stroke="#0f172a" strokeWidth={2} strokeDasharray="4 3" dot={false} />
                  </AreaChart>
                </ResponsiveContainer>
              </div>
            )}
          </Card>

          {/* Tabla mensual */}
          <Card className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
                <tr>
                  <th className="text-left px-4 py-2.5">Mes</th>
                  <th className="text-right px-4 py-2.5">Ventas</th>
                  <th className="text-right px-4 py-2.5">Margen</th>
                  <th className="text-right px-4 py-2.5">Gastos</th>
                  <th className="text-right px-4 py-2.5">Saldo Neto</th>
                  <th className="text-right px-4 py-2.5">Ventas Acum.</th>
                  <th className="text-right px-4 py-2.5">Gastos Acum.</th>
                  <th className="text-right px-4 py-2.5">Neto Acum.</th>
                </tr>
              </thead>
              <tbody>
                {dataMensual.map((r) => (
                  <tr key={r.mes} className="border-t border-slate-100">
                    <td className="px-4 py-2.5 font-medium text-slate-700 capitalize">{r.mesLabel}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-emerald-700 font-medium">{formatGs(r.ventas)}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-slate-500">{formatGs(r.margen)}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-rose-600 font-medium">{formatGs(r.gastos)}</td>
                    <td className={`px-4 py-2.5 text-right tabular-nums font-semibold ${r.neto >= 0 ? 'text-slate-800' : 'text-rose-600'}`}>{formatGs(r.neto)}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-slate-500">{formatGs(r.accVentas)}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-slate-500">{formatGs(r.accGastos)}</td>
                    <td className={`px-4 py-2.5 text-right tabular-nums font-semibold ${r.accNeto >= 0 ? 'text-emerald-700' : 'text-rose-600'}`}>{formatGs(r.accNeto)}</td>
                  </tr>
                ))}
                {dataMensual.length === 0 && (
                  <tr><td colSpan={8} className="px-4 py-6 text-center text-slate-400">No hay datos para el período seleccionado.</td></tr>
                )}
              </tbody>
            </table>
          </Card>
        </>
      ) : (
        <>
          {/* Ventas vs Gastos por año */}
          <Card className="p-5">
            <h3 className="text-sm font-semibold text-slate-700 mb-4">Ventas vs. Gastos por Año</h3>
            {dataAnual.length === 0 ? (
              <p className="text-sm text-slate-400 text-center py-10">No hay datos disponibles.</p>
            ) : (
              <div style={{ width: '100%', height: 280 }}>
                <ResponsiveContainer>
                  <BarChart data={dataAnual} margin={{ top: 5, right: 10, left: 0, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                    <XAxis dataKey="anio" tick={{ fontSize: 12, fill: '#64748b' }} axisLine={{ stroke: '#e2e8f0' }} tickLine={false} />
                    <YAxis tickFormatter={formatGsCompact} tick={{ fontSize: 11, fill: '#94a3b8' }} axisLine={false} tickLine={false} width={50} />
                    <Tooltip content={<ChartTooltip />} cursor={{ fill: '#f1f5f9' }} />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar dataKey="ventas" name="Ventas" fill="#047857" radius={[4, 4, 0, 0]} />
                    <Bar dataKey="gastos" name="Gastos" fill="#e11d48" radius={[4, 4, 0, 0]} />
                  </BarChart>
                </ResponsiveContainer>
              </div>
            )}
          </Card>

          {/* Tabla anual */}
          <Card className="overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
                <tr>
                  <th className="text-left px-4 py-2.5">Año</th>
                  <th className="text-right px-4 py-2.5">Ventas</th>
                  <th className="text-right px-4 py-2.5">Margen</th>
                  <th className="text-right px-4 py-2.5">Gastos</th>
                  <th className="text-right px-4 py-2.5">Saldo Neto</th>
                  <th className="text-right px-4 py-2.5">Ventas Acum.</th>
                  <th className="text-right px-4 py-2.5">Neto Acum.</th>
                </tr>
              </thead>
              <tbody>
                {dataAnual.map((r) => (
                  <tr key={r.anio} className="border-t border-slate-100">
                    <td className="px-4 py-2.5 font-medium text-slate-700">{r.anio}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-emerald-700 font-medium">{formatGs(r.ventas)}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-slate-500">{formatGs(r.margen)}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-rose-600 font-medium">{formatGs(r.gastos)}</td>
                    <td className={`px-4 py-2.5 text-right tabular-nums font-semibold ${r.neto >= 0 ? 'text-slate-800' : 'text-rose-600'}`}>{formatGs(r.neto)}</td>
                    <td className="px-4 py-2.5 text-right tabular-nums text-slate-500">{formatGs(r.accVentas)}</td>
                    <td className={`px-4 py-2.5 text-right tabular-nums font-semibold ${r.accNeto >= 0 ? 'text-emerald-700' : 'text-rose-600'}`}>{formatGs(r.accNeto)}</td>
                  </tr>
                ))}
                {dataAnual.length === 0 && (
                  <tr><td colSpan={7} className="px-4 py-6 text-center text-slate-400">No hay datos disponibles.</td></tr>
                )}
              </tbody>
            </table>
          </Card>
        </>
      )}
    </div>
  );
}

/* ------------------------------------------------------------
   10a. FLUJO DE CAJA (por día / semana / mes / año / rango libre)
   ------------------------------------------------------------ */
function FlujoCajaPage() {
  const { ventas, movimientos, config } = useData();
  const rango = useRangoFechas('semana');
  const { desde, hasta } = rango;

  // Ventas (devengadas, incluye crédito) y movimientos de caja del período.
  const ventasPeriodo = useMemo(() => ventas.filter((v) => enRango(v.fecha, desde, hasta)), [ventas, desde, hasta]);
  const movsPeriodo = useMemo(() => movimientos.filter((m) => enRango(m.fecha, desde, hasta)), [movimientos, desde, hasta]);

  const ingresos = movsPeriodo.filter((m) => m.tipo === 'Ingreso').reduce((s, m) => s + m.monto, 0);
  const egresos = movsPeriodo.filter((m) => m.tipo === 'Egreso').reduce((s, m) => s + m.monto, 0);
  const totalVendido = ventasPeriodo.reduce((s, v) => s + v.total, 0);
  const margenPeriodo = ventasPeriodo.reduce((s, v) => s + v.margen, 0);
  const ventasCredito = ventasPeriodo.filter((v) => v.metodo_pago === 'Crédito').reduce((s, v) => s + v.total, 0);

  // Saldo de caja acumulado hasta el final del período (caja inicial + todo lo anterior).
  const saldoAlCierre = useMemo(() => {
    const hastaFecha = hasta || '9999-12-31';
    return movimientos.filter((m) => m.fecha <= hastaFecha).reduce((s, m) => s + (m.tipo === 'Ingreso' ? m.monto : -m.monto), config.cajaInicial);
  }, [movimientos, hasta, config.cajaInicial]);
  const saldoAlInicio = useMemo(() => {
    if (!desde) return config.cajaInicial;
    return movimientos.filter((m) => m.fecha < desde).reduce((s, m) => s + (m.tipo === 'Ingreso' ? m.monto : -m.monto), config.cajaInicial);
  }, [movimientos, desde, config.cajaInicial]);

  // Serie diaria: un punto por cada día con actividad (ventas o movimientos).
  const porDia = useMemo(() => {
    const map = {};
    const ensure = (f) => {
      if (!map[f]) map[f] = { fecha: f, vendido: 0, ingresos: 0, egresos: 0, transacciones: 0 };
      return map[f];
    };
    ventasPeriodo.forEach((v) => { const r = ensure(v.fecha); r.vendido += v.total; r.transacciones += 1; });
    movsPeriodo.forEach((m) => { const r = ensure(m.fecha); if (m.tipo === 'Ingreso') r.ingresos += m.monto; else r.egresos += m.monto; });
    let acc = saldoAlInicio;
    return Object.values(map)
      .sort((a, b) => (a.fecha < b.fecha ? -1 : 1))
      .map((r) => {
        acc += r.ingresos - r.egresos;
        return { ...r, neto: r.ingresos - r.egresos, saldo: acc, label: diaSemanaLabel(r.fecha) };
      });
  }, [ventasPeriodo, movsPeriodo, saldoAlInicio]);

  // Si el rango es largo (más de ~45 días) el gráfico se agrupa por mes para que se lea.
  const agruparPorMes = porDia.length > 45;
  const serieGrafico = useMemo(() => {
    if (!agruparPorMes) return porDia;
    const map = {};
    porDia.forEach((r) => {
      const mk = r.fecha.slice(0, 7);
      if (!map[mk]) map[mk] = { fecha: mk, label: mesLabelCorto(mk), vendido: 0, ingresos: 0, egresos: 0, neto: 0, saldo: 0 };
      map[mk].vendido += r.vendido; map[mk].ingresos += r.ingresos; map[mk].egresos += r.egresos; map[mk].neto += r.neto; map[mk].saldo = r.saldo;
    });
    return Object.values(map);
  }, [porDia, agruparPorMes]);

  // Desglose de ingresos por medio de pago (sobre ventas, que siempre tienen metodo_pago).
  const porMetodo = useMemo(() => {
    const map = {};
    ventasPeriodo.forEach((v) => { map[v.metodo_pago] = (map[v.metodo_pago] || 0) + v.total; });
    return Object.entries(map).map(([metodo, total]) => ({ metodo, total })).sort((a, b) => b.total - a.total);
  }, [ventasPeriodo]);
  const maxMetodo = Math.max(1, ...porMetodo.map((m) => m.total));

  // Desglose de egresos por categoría.
  const porCategoria = useMemo(() => {
    const map = {};
    movsPeriodo.filter((m) => m.tipo === 'Egreso').forEach((m) => { map[m.categoria] = (map[m.categoria] || 0) + m.monto; });
    return Object.entries(map).map(([categoria, total]) => ({ categoria, total })).sort((a, b) => b.total - a.total);
  }, [movsPeriodo]);
  const maxCategoria = Math.max(1, ...porCategoria.map((c) => c.total));

  // Ventas por día de la semana (promedio por día con actividad) — para ver qué días son fuertes.
  const porDiaSemana = useMemo(() => {
    const acc = DIAS_SEMANA.map((d) => ({ dia: d, total: 0, dias: 0 }));
    porDia.forEach((r) => {
      const idx = new Date(`${r.fecha}T00:00:00`).getDay();
      acc[idx].total += r.vendido;
      if (r.vendido > 0) acc[idx].dias += 1;
    });
    // Reordenar para que arranque el lunes
    return [...acc.slice(1), acc[0]].map((d) => ({ ...d, promedio: d.dias ? d.total / d.dias : 0 }));
  }, [porDia]);

  const kpis = [
    { label: 'Vendido', value: formatGs(totalVendido), sub: `${ventasPeriodo.length} línea(s) de venta`, tone: 'text-slate-800', icon: TrendingUp },
    { label: 'Ingresos de caja', value: formatGs(ingresos), sub: ventasCredito ? `+ ${formatGs(ventasCredito)} a crédito (pendiente)` : 'Cobrado efectivamente', tone: 'text-emerald-700', icon: ArrowDownRight },
    { label: 'Egresos', value: formatGs(egresos), sub: `${movsPeriodo.filter((m) => m.tipo === 'Egreso').length} gasto(s)`, tone: 'text-rose-600', icon: ArrowUpRight },
    { label: 'Flujo neto', value: formatGs(ingresos - egresos), sub: 'Ingresos − egresos del período', tone: ingresos - egresos >= 0 ? 'text-emerald-700' : 'text-rose-600', icon: Banknote },
    { label: 'Saldo de caja al cierre', value: formatGs(saldoAlCierre), sub: `Al inicio: ${formatGs(saldoAlInicio)}`, tone: saldoAlCierre >= 0 ? 'text-slate-800' : 'text-rose-600', icon: Wallet },
  ];

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-xl font-semibold text-slate-800">Flujo de Caja</h2>
        <p className="text-sm text-slate-500">Cuánto vendiste, cuánto entró y cuánto salió — por día, semana, mes, año o el rango que elijas.</p>
      </div>

      <Card className="p-4">
        <SelectorFechas rango={rango} />
      </Card>

      {/* KPIs */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
        {kpis.map((k) => {
          const Icon = k.icon;
          return (
            <Card key={k.label} className="p-4">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-medium text-slate-500">{k.label}</span>
                <Icon size={16} className="text-slate-400" />
              </div>
              <div className={`text-lg font-bold tabular-nums ${k.tone}`}>{k.value}</div>
              <div className="text-xs text-slate-400 mt-0.5">{k.sub}</div>
            </Card>
          );
        })}
      </div>

      {/* Gráfico diario */}
      <Card className="p-5">
        <h3 className="text-sm font-semibold text-slate-700 mb-1">Ingresos vs. Egresos {agruparPorMes ? 'por mes' : 'por día'}</h3>
        <p className="text-xs text-slate-500 mb-4">Margen bruto del período: <b className="text-slate-700">{formatGs(margenPeriodo)}</b>{totalVendido ? ` (${((margenPeriodo / totalVendido) * 100).toFixed(1)}%)` : ''}</p>
        {serieGrafico.length === 0 ? (
          <p className="text-sm text-slate-400 text-center py-10">No hay movimientos en el período seleccionado.</p>
        ) : (
          <div style={{ width: '100%', height: 280 }}>
            <ResponsiveContainer>
              <ComposedChart data={serieGrafico} margin={{ top: 5, right: 10, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" vertical={false} />
                <XAxis dataKey="label" tick={{ fontSize: 11, fill: '#64748b' }} axisLine={{ stroke: '#e2e8f0' }} tickLine={false} />
                <YAxis tickFormatter={formatGsCompact} tick={{ fontSize: 11, fill: '#94a3b8' }} axisLine={false} tickLine={false} width={50} />
                <Tooltip content={<ChartTooltip />} cursor={{ fill: '#f1f5f9' }} />
                <Legend wrapperStyle={{ fontSize: 12 }} />
                <Bar dataKey="ingresos" name="Ingresos" fill="#047857" radius={[4, 4, 0, 0]} />
                <Bar dataKey="egresos" name="Egresos" fill="#e11d48" radius={[4, 4, 0, 0]} />
                <Line type="monotone" dataKey="saldo" name="Saldo de caja" stroke="#0f172a" strokeWidth={2} dot={false} strokeDasharray="4 3" />
              </ComposedChart>
            </ResponsiveContainer>
          </div>
        )}
      </Card>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
        {/* Por medio de pago */}
        <Card className="p-5">
          <h3 className="text-sm font-semibold text-slate-700 mb-4">Ventas por medio de pago</h3>
          {porMetodo.length === 0 ? <p className="text-sm text-slate-400">Sin ventas en el período.</p> : (
            <div className="space-y-3">
              {porMetodo.map((m) => (
                <div key={m.metodo}>
                  <div className="flex justify-between text-xs mb-1">
                    <span className="font-medium text-slate-600">{m.metodo}</span>
                    <span className="tabular-nums text-slate-500">{formatGs(m.total)} · {((m.total / Math.max(1, totalVendido)) * 100).toFixed(0)}%</span>
                  </div>
                  <ProgressBar pct={(m.total / maxMetodo) * 100} tone={METODO_TONE[m.metodo] || 'slate'} height="h-2.5" />
                </div>
              ))}
            </div>
          )}
        </Card>

        {/* Por categoría de gasto */}
        <Card className="p-5">
          <h3 className="text-sm font-semibold text-slate-700 mb-4">¿A dónde se fue la plata?</h3>
          {porCategoria.length === 0 ? <p className="text-sm text-slate-400">Sin egresos en el período.</p> : (
            <div className="space-y-3">
              {porCategoria.map((c) => (
                <div key={c.categoria}>
                  <div className="flex justify-between text-xs mb-1">
                    <span className="font-medium text-slate-600">{c.categoria}</span>
                    <span className="tabular-nums text-slate-500">{formatGs(c.total)} · {((c.total / Math.max(1, egresos)) * 100).toFixed(0)}%</span>
                  </div>
                  <ProgressBar pct={(c.total / maxCategoria) * 100} tone="rose" height="h-2.5" />
                </div>
              ))}
            </div>
          )}
        </Card>

        {/* Por día de la semana */}
        <Card className="p-5">
          <h3 className="text-sm font-semibold text-slate-700 mb-1">Ventas por día de la semana</h3>
          <p className="text-xs text-slate-400 mb-4">Promedio por día con ventas, en el período.</p>
          {totalVendido === 0 ? <p className="text-sm text-slate-400">Sin ventas en el período.</p> : (
            <div className="space-y-2">
              {porDiaSemana.map((d) => {
                const maxProm = Math.max(1, ...porDiaSemana.map((x) => x.promedio));
                return (
                  <div key={d.dia} className="flex items-center gap-2 text-xs">
                    <span className="w-8 font-medium text-slate-600">{d.dia}</span>
                    <div className="flex-1"><ProgressBar pct={(d.promedio / maxProm) * 100} tone="emerald" height="h-2.5" /></div>
                    <span className="w-20 text-right tabular-nums text-slate-500">{formatGsCompact(d.promedio)}</span>
                  </div>
                );
              })}
            </div>
          )}
        </Card>
      </div>

      {/* Tabla por día */}
      <Card className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Día</th>
              <th className="text-right px-4 py-2.5">Vendido</th>
              <th className="text-right px-4 py-2.5">Ingresos caja</th>
              <th className="text-right px-4 py-2.5">Egresos</th>
              <th className="text-right px-4 py-2.5">Neto del día</th>
              <th className="text-right px-4 py-2.5">Saldo acumulado</th>
            </tr>
          </thead>
          <tbody>
            {[...porDia].reverse().map((r) => (
              <tr key={r.fecha} className="border-t border-slate-100">
                <td className="px-4 py-2.5 font-medium text-slate-700">{r.label} <span className="text-xs text-slate-400 font-normal">{r.fecha}</span></td>
                <td className="px-4 py-2.5 text-right tabular-nums text-slate-700">{formatGs(r.vendido)}</td>
                <td className="px-4 py-2.5 text-right tabular-nums text-emerald-700 font-medium">{formatGs(r.ingresos)}</td>
                <td className="px-4 py-2.5 text-right tabular-nums text-rose-600 font-medium">{formatGs(r.egresos)}</td>
                <td className={`px-4 py-2.5 text-right tabular-nums font-semibold ${r.neto >= 0 ? 'text-slate-800' : 'text-rose-600'}`}>{formatGs(r.neto)}</td>
                <td className={`px-4 py-2.5 text-right tabular-nums ${r.saldo >= 0 ? 'text-slate-500' : 'text-rose-600'}`}>{formatGs(r.saldo)}</td>
              </tr>
            ))}
            {porDia.length === 0 && (
              <tr><td colSpan={6} className="px-4 py-6 text-center text-slate-400">No hay actividad en el período seleccionado.</td></tr>
            )}
          </tbody>
          {porDia.length > 0 && (
            <tfoot className="bg-slate-50 font-semibold">
              <tr className="border-t border-slate-200">
                <td className="px-4 py-2.5 text-slate-700">Total del período</td>
                <td className="px-4 py-2.5 text-right tabular-nums text-slate-800">{formatGs(totalVendido)}</td>
                <td className="px-4 py-2.5 text-right tabular-nums text-emerald-700">{formatGs(ingresos)}</td>
                <td className="px-4 py-2.5 text-right tabular-nums text-rose-600">{formatGs(egresos)}</td>
                <td className={`px-4 py-2.5 text-right tabular-nums ${ingresos - egresos >= 0 ? 'text-slate-800' : 'text-rose-600'}`}>{formatGs(ingresos - egresos)}</td>
                <td className="px-4 py-2.5 text-right tabular-nums text-slate-500">{formatGs(saldoAlCierre)}</td>
              </tr>
            </tfoot>
          )}
        </table>
      </Card>
    </div>
  );
}


/* ------------------------------------------------------------
   10b. SUELDOS (empleados + pagos/adelantos con filtro por fechas)
   Usa la misma colección "pagosPersonal" que la pestaña "Pago de
   Personal" de Caja, así no hay datos duplicados.
   ------------------------------------------------------------ */
function EmpleadosTab() {
  const { empleados, addEmpleado, updateEmpleado, deleteEmpleado, pagosPersonal } = useData();
  const [form, setForm] = useState({ nombre: '', cargo: '', sueldo_base: '', frecuencia: 'Mensual' });

  const agregar = () => {
    if (!form.nombre.trim() || !form.sueldo_base) return;
    addEmpleado({ nombre: form.nombre.trim(), cargo: form.cargo.trim(), sueldo_base: Number(form.sueldo_base), frecuencia: form.frecuencia });
    setForm({ nombre: '', cargo: '', sueldo_base: '', frecuencia: 'Mensual' });
  };

  // Costo mensual estimado de la nómina (para comparar con los costos fijos).
  const factor = { Semanal: 4.33, Quincenal: 2, Mensual: 1 };
  const nominaMensual = empleados.filter((e) => e.activo !== false).reduce((s, e) => s + e.sueldo_base * (factor[e.frecuencia] || 1), 0);

  const mk = monthKey(new Date());
  const pagadoEsteMes = (emp) => pagosPersonal.filter((p) => (p.empleado_id === emp.id || p.empleado === emp.nombre) && p.fecha.slice(0, 7) === mk).reduce((s, p) => s + p.monto, 0);

  return (
    <div className="space-y-4">
      <Card className="p-5">
        <h3 className="text-sm font-semibold text-slate-700 mb-3">Agregar empleado</h3>
        <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
          <Field label="Nombre" required>
            <input className={inputCls} value={form.nombre} onChange={(e) => setForm({ ...form, nombre: e.target.value })} />
          </Field>
          <Field label="Cargo">
            <input className={inputCls} placeholder="Ej: Atención, Producción" value={form.cargo} onChange={(e) => setForm({ ...form, cargo: e.target.value })} />
          </Field>
          <Field label="Sueldo base (Gs.)" required>
            <input type="number" className={inputCls} value={form.sueldo_base} onChange={(e) => setForm({ ...form, sueldo_base: e.target.value })} />
          </Field>
          <Field label="Frecuencia">
            <select className={inputCls} value={form.frecuencia} onChange={(e) => setForm({ ...form, frecuencia: e.target.value })}>
              {FRECUENCIAS_SUELDO.map((f) => <option key={f}>{f}</option>)}
            </select>
          </Field>
          <div className="flex items-end"><Button className="w-full" onClick={agregar}><Plus size={15} /> Agregar</Button></div>
        </div>
      </Card>

      <div className="flex flex-wrap gap-4 text-sm">
        <span className="text-slate-500">Empleados activos: <b className="text-slate-800 tabular-nums">{empleados.filter((e) => e.activo !== false).length}</b></span>
        <span className="text-slate-500">Nómina mensual estimada: <b className="text-rose-600 tabular-nums">{formatGs(nominaMensual)}</b></span>
      </div>

      <Card className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Nombre</th>
              <th className="text-left px-4 py-2.5">Cargo</th>
              <th className="text-right px-4 py-2.5">Sueldo base</th>
              <th className="text-left px-4 py-2.5">Frecuencia</th>
              <th className="text-right px-4 py-2.5">Pagado este mes</th>
              <th className="text-center px-4 py-2.5">Activo</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {empleados.map((e) => (
              <tr key={e.id} className={`border-t border-slate-100 ${e.activo === false ? 'opacity-50' : ''}`}>
                <td className="px-4 py-2.5"><input className={`${inputTableText} font-medium text-slate-700`} value={e.nombre} onChange={(ev) => updateEmpleado(e.id, { nombre: ev.target.value })} /></td>
                <td className="px-4 py-2.5"><input className={inputTableText} value={e.cargo || ''} onChange={(ev) => updateEmpleado(e.id, { cargo: ev.target.value })} /></td>
                <td className="px-4 py-2.5 text-right"><input type="number" className={`${inputSm} w-28`} value={e.sueldo_base} onChange={(ev) => updateEmpleado(e.id, { sueldo_base: Number(ev.target.value) })} /></td>
                <td className="px-4 py-2.5">
                  <select className={`${inputTableText} min-w-[7rem]`} value={e.frecuencia} onChange={(ev) => updateEmpleado(e.id, { frecuencia: ev.target.value })}>
                    {FRECUENCIAS_SUELDO.map((f) => <option key={f}>{f}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5 text-right tabular-nums text-rose-600 font-medium">{formatGs(pagadoEsteMes(e))}</td>
                <td className="px-4 py-2.5 text-center">
                  <input type="checkbox" checked={e.activo !== false} onChange={(ev) => updateEmpleado(e.id, { activo: ev.target.checked })} className="accent-emerald-700" />
                </td>
                <td className="px-4 py-2.5 text-right">
                  <button onClick={() => deleteEmpleado(e.id)} title="Eliminar empleado" className="text-slate-400 hover:text-rose-600"><Trash2 size={15} /></button>
                </td>
              </tr>
            ))}
            {empleados.length === 0 && (
              <tr><td colSpan={7} className="px-4 py-6 text-center text-slate-400">Todavía no cargaste empleados.</td></tr>
            )}
          </tbody>
        </table>
      </Card>
    </div>
  );
}

function PagosSueldoTab() {
  const { empleados, pagosPersonal, registrarPagoPersonal, updatePagoPersonal, deletePagoPersonal } = useData();
  const activos = empleados.filter((e) => e.activo !== false);
  const rango = useRangoFechas('mes');
  const [confirmacion, setConfirmacion] = useState('');
  const vacio = { empleadoId: '', empleado: '', fecha: todayISO(), concepto: CONCEPTOS_PERSONAL[0], monto: '', metodoPago: 'Efectivo', periodo: '', nota: '' };
  const [form, setForm] = useState(vacio);

  // Al elegir empleado, precarga el sueldo base como monto sugerido.
  const elegirEmpleado = (id) => {
    const e = empleados.find((x) => String(x.id) === String(id));
    setForm({ ...form, empleadoId: id, empleado: e ? e.nombre : '', monto: e && !form.monto ? e.sueldo_base : form.monto });
  };

  const guardar = () => {
    const nombre = form.empleado.trim();
    if (!nombre || !Number(form.monto) || !form.fecha) return;
    registrarPagoPersonal({
      fecha: form.fecha, empleado: nombre, concepto: form.concepto, monto: Number(form.monto), nota: form.nota.trim(),
      empleadoId: form.empleadoId ? Number(form.empleadoId) : null, metodoPago: form.metodoPago, periodo: form.periodo.trim(),
    });
    setConfirmacion(`${form.concepto} registrado: ${formatGs(Number(form.monto))} a ${nombre}`);
    setForm(vacio);
    setTimeout(() => setConfirmacion(''), 3500);
  };

  const filtrados = pagosPersonal
    .filter((p) => enRango(p.fecha, rango.desde, rango.hasta))
    .sort((a, b) => (a.fecha < b.fecha ? 1 : -1));
  const esAdelanto = (p) => p.concepto === 'Adelanto';
  const totalSueldos = filtrados.filter((p) => !esAdelanto(p)).reduce((s, p) => s + p.monto, 0);
  const totalAdelantos = filtrados.filter(esAdelanto).reduce((s, p) => s + p.monto, 0);

  const porEmpleado = useMemo(() => {
    const map = {};
    filtrados.forEach((p) => {
      if (!map[p.empleado]) map[p.empleado] = { nombre: p.empleado, sueldos: 0, adelantos: 0 };
      if (esAdelanto(p)) map[p.empleado].adelantos += p.monto; else map[p.empleado].sueldos += p.monto;
    });
    return Object.values(map);
  }, [filtrados]);

  const mediosPago = METODOS_PAGO.filter((m) => m !== 'Crédito' && m !== 'POS');

  return (
    <div className="space-y-4">
      <Card className="p-5">
        <h3 className="text-sm font-semibold text-slate-700 mb-3 flex items-center gap-2"><Banknote size={16} className="text-emerald-700" /> Registrar pago de sueldo o adelanto</h3>
        {confirmacion && (
          <div className="bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm rounded-lg px-4 py-2.5 flex items-center gap-2 mb-4"><Check size={15} /> {confirmacion}</div>
        )}
        <div className="space-y-3">
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <Field label="Empleado" required>
              {activos.length > 0 ? (
                <select className={inputCls} value={form.empleadoId} onChange={(e) => elegirEmpleado(e.target.value)}>
                  <option value="">Seleccionar...</option>
                  {activos.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}
                </select>
              ) : (
                <input className={inputCls} placeholder="Nombre (o cargá empleados en la otra pestaña)" value={form.empleado} onChange={(e) => setForm({ ...form, empleado: e.target.value })} />
              )}
            </Field>
            <Field label="Concepto" required>
              <select className={inputCls} value={form.concepto} onChange={(e) => setForm({ ...form, concepto: e.target.value })}>
                {CONCEPTOS_PERSONAL.map((c) => <option key={c}>{c}</option>)}
              </select>
            </Field>
            <Field label="Monto (Gs.)" required>
              <input type="number" className={inputCls} value={form.monto} onChange={(e) => setForm({ ...form, monto: e.target.value })} />
            </Field>
            <Field label="Fecha de pago" required>
              <input type="date" className={inputCls} value={form.fecha} onChange={(e) => setForm({ ...form, fecha: e.target.value })} />
            </Field>
          </div>
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <Field label="Medio de pago">
              <select className={inputCls} value={form.metodoPago} onChange={(e) => setForm({ ...form, metodoPago: e.target.value })}>
                {mediosPago.map((m) => <option key={m}>{m}</option>)}
              </select>
            </Field>
            <Field label="Período que cubre">
              <input className={inputCls} placeholder="Ej: 1ª quincena nov" value={form.periodo} onChange={(e) => setForm({ ...form, periodo: e.target.value })} />
            </Field>
            <Field label="Nota">
              <input className={inputCls} value={form.nota} onChange={(e) => setForm({ ...form, nota: e.target.value })} />
            </Field>
            <div className="flex items-end"><Button className="w-full" onClick={guardar}>Registrar pago</Button></div>
          </div>
          <p className="text-xs text-slate-400">Cada pago genera automáticamente el egreso de caja en la categoría "Sueldos" y aparece también en Caja → Pago de Personal.</p>
        </div>
      </Card>

      <Card className="p-4">
        <SelectorFechas rango={rango} />
      </Card>

      <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
        <Card className="p-4"><div className="text-xs text-slate-500 mb-1">Sueldos y otros conceptos</div><div className="text-lg font-bold text-rose-600 tabular-nums">{formatGs(totalSueldos)}</div></Card>
        <Card className="p-4"><div className="text-xs text-slate-500 mb-1">Adelantos</div><div className="text-lg font-bold text-amber-600 tabular-nums">{formatGs(totalAdelantos)}</div></Card>
        <Card className="p-4"><div className="text-xs text-slate-500 mb-1">Total nómina del período</div><div className="text-lg font-bold text-slate-800 tabular-nums">{formatGs(totalSueldos + totalAdelantos)}</div></Card>
      </div>

      {porEmpleado.length > 0 && (
        <Card className="p-5">
          <h3 className="text-sm font-semibold text-slate-700 mb-3">Resumen por empleado</h3>
          <div className="space-y-2">
            {porEmpleado.map((r) => (
              <div key={r.nombre} className="flex items-center justify-between text-sm border-b border-slate-100 pb-2 last:border-0">
                <span className="font-medium text-slate-700">{r.nombre}</span>
                <span className="text-xs text-slate-500 tabular-nums">Sueldos {formatGs(r.sueldos)} · Adelantos {formatGs(r.adelantos)} · <b className="text-slate-800">{formatGs(r.sueldos + r.adelantos)}</b></span>
              </div>
            ))}
          </div>
        </Card>
      )}

      <Card className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs uppercase">
            <tr>
              <th className="text-left px-4 py-2.5">Fecha</th>
              <th className="text-left px-4 py-2.5">Empleado</th>
              <th className="text-left px-4 py-2.5">Concepto</th>
              <th className="text-left px-4 py-2.5">Período</th>
              <th className="text-left px-4 py-2.5">Medio</th>
              <th className="text-right px-4 py-2.5">Monto</th>
              <th className="px-4 py-2.5"></th>
            </tr>
          </thead>
          <tbody>
            {filtrados.map((p) => (
              <tr key={p.id} className="border-t border-slate-100">
                <td className="px-4 py-2.5"><input type="date" className={inputTableText} value={p.fecha} onChange={(e) => updatePagoPersonal(p.id, { fecha: e.target.value })} /></td>
                <td className="px-4 py-2.5"><input className={inputTableText} value={p.empleado} onChange={(e) => updatePagoPersonal(p.id, { empleado: e.target.value })} /></td>
                <td className="px-4 py-2.5">
                  <select className={`${inputTableText} min-w-[8rem]`} value={p.concepto} onChange={(e) => updatePagoPersonal(p.id, { concepto: e.target.value })}>
                    {CONCEPTOS_PERSONAL.map((c) => <option key={c}>{c}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5"><input className={inputTableText} value={p.periodo || ''} onChange={(e) => updatePagoPersonal(p.id, { periodo: e.target.value })} /></td>
                <td className="px-4 py-2.5">
                  <select className={`${inputTableText} min-w-[7rem]`} value={p.metodo_pago || 'Efectivo'} onChange={(e) => updatePagoPersonal(p.id, { metodo_pago: e.target.value })}>
                    {mediosPago.map((m) => <option key={m}>{m}</option>)}
                  </select>
                </td>
                <td className="px-4 py-2.5 text-right"><input type="number" className={`${inputSm} w-28`} value={p.monto} onChange={(e) => updatePagoPersonal(p.id, { monto: Number(e.target.value) })} /></td>
                <td className="px-4 py-2.5 text-right">
                  <button onClick={() => deletePagoPersonal(p.id)} title="Eliminar pago" className="text-slate-400 hover:text-rose-600"><Trash2 size={15} /></button>
                </td>
              </tr>
            ))}
            {filtrados.length === 0 && (
              <tr><td colSpan={7} className="px-4 py-6 text-center text-slate-400">No hay pagos en el período seleccionado.</td></tr>
            )}
          </tbody>
        </table>
      </Card>
    </div>
  );
}

function SueldosPage() {
  const [tab, setTab] = useState('Pagos');
  const tabs = [
    { id: 'Pagos', label: 'Pagos y Adelantos' },
    { id: 'Empleados', label: 'Empleados' },
  ];
  return (
    <div className="space-y-5">
      <div>
        <h2 className="text-xl font-semibold text-slate-800">Sueldos</h2>
        <p className="text-sm text-slate-500">Empleados, pagos de sueldo y adelantos. Cada pago impacta automáticamente en Caja y en el Flujo de Caja.</p>
      </div>
      <div className="flex gap-2 border-b border-slate-200">
        {tabs.map((t) => (
          <button key={t.id} onClick={() => setTab(t.id)}
            className={`px-4 py-2 text-sm font-medium border-b-2 -mb-px transition-colors ${
              tab === t.id ? 'border-emerald-700 text-emerald-700' : 'border-transparent text-slate-500 hover:text-slate-700'
            }`}>
            {t.label}
          </button>
        ))}
      </div>
      {tab === 'Pagos' && <PagosSueldoTab />}
      {tab === 'Empleados' && <EmpleadosTab />}
    </div>
  );
}

/* ------------------------------------------------------------
   11. AJUSTES
   ------------------------------------------------------------ */
function AjustesPage() {
  const data = useData();
  const { config, updateConfig, productos, contactos, ventas, compras, movimientos, cuentasCobrar, cuentasPagar, pagosPersonal, empleados } = data;
  const [form, setForm] = useState({
    metaPE: config.metaPE,
    costosFijos: config.costosFijos,
    cajaInicial: config.cajaInicial,
    costoInsumoBase: config.costoInsumoBase,
  });
  const [comisiones, setComisiones] = useState({ ...config.comisiones });
  const [comisionesActivas, setComisionesActivas] = useState(Boolean(config.comisionesActivas));
  const comisionesRegistradas = movimientos.filter((m) => m.comision_venta);
  const [mensaje, setMensaje] = useState('');
  const fileInputRef = useRef(null);

  const guardarConfig = () => {
    updateConfig({
      metaPE: Number(form.metaPE),
      costosFijos: Number(form.costosFijos),
      cajaInicial: Number(form.cajaInicial),
      costoInsumoBase: Number(form.costoInsumoBase),
      comisiones: Object.fromEntries(METODOS_PAGO.map((m) => [m, Number(comisiones[m]) || 0])),
      comisionesActivas,
    });
    setMensaje('Parámetros del negocio actualizados correctamente.');
    setTimeout(() => setMensaje(''), 3000);
  };

  const exportar = () => {
    const backup = { productos, contactos, ventas, compras, movimientos, cuentasCobrar, cuentasPagar, config, pagosPersonal, empleados };
    const blob = new Blob([JSON.stringify(backup, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `cocool_backup_${todayISO()}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const importar = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const json = JSON.parse(ev.target.result);
        data.importState(json);
        if (json.config) setForm(json.config);
        setMensaje('Copia de seguridad importada correctamente.');
      } catch (err) {
        setMensaje('El archivo seleccionado no es una copia de seguridad válida de CoCool.');
      }
      setTimeout(() => setMensaje(''), 4000);
    };
    reader.readAsText(file);
    e.target.value = '';
  };

  return (
    <div className="space-y-6 max-w-2xl">
      <h2 className="text-xl font-semibold text-slate-800">Ajustes y Configuración</h2>

      {mensaje && (
        <div className="bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm rounded-lg px-4 py-2.5">{mensaje}</div>
      )}

      <Card className="p-5 space-y-4">
        <h3 className="text-sm font-semibold text-slate-700">Parámetros del negocio</h3>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <Field label="Costos Fijos Mensuales (Gs.)">
            <input type="number" className={inputCls} value={form.costosFijos} onChange={(e) => setForm({ ...form, costosFijos: e.target.value })} />
          </Field>
          <Field label="Meta de Ventas — Punto de Equilibrio (Gs.)">
            <input type="number" className={inputCls} value={form.metaPE} onChange={(e) => setForm({ ...form, metaPE: e.target.value })} />
          </Field>
          <Field label="Caja Inicial / Saldo Disponible (Gs.)">
            <input type="number" className={inputCls} value={form.cajaInicial} onChange={(e) => setForm({ ...form, cajaInicial: e.target.value })} />
          </Field>
          <Field label="Costo del Insumo Base — ej. costo por coco en Abasto (Gs.)">
            <input type="number" className={inputCls} value={form.costoInsumoBase} onChange={(e) => setForm({ ...form, costoInsumoBase: e.target.value })} />
          </Field>
        </div>
        <div className="pt-2 border-t border-slate-200">
          <div className="flex items-center justify-between gap-3 mb-1">
            <h4 className="text-xs font-semibold text-slate-600">Comisiones por medio de pago (%)</h4>
            <label className="flex items-center gap-2 text-xs font-medium cursor-pointer select-none">
              <span className={comisionesActivas ? 'text-emerald-700' : 'text-slate-400'}>{comisionesActivas ? 'Activadas' : 'Desactivadas'}</span>
              <button type="button" onClick={() => setComisionesActivas(!comisionesActivas)}
                className={`relative w-10 h-5 rounded-full transition-colors ${comisionesActivas ? 'bg-emerald-600' : 'bg-slate-300'}`}>
                <span className={`absolute top-0.5 w-4 h-4 bg-white rounded-full shadow transition-all ${comisionesActivas ? 'left-5' : 'left-0.5'}`} />
              </button>
            </label>
          </div>
          <p className="text-xs text-slate-400 mb-3">
            Lo que te descuenta el posnet o la billetera por cada cobro. Con el interruptor activado, se registra automáticamente como egreso "Comisión Medio de Pago" al confirmar cada venta. Desactivado, las ventas entran por su monto completo. El cambio aplica a las ventas nuevas al tocar "Guardar parámetros".
          </p>
          <div className={`grid grid-cols-2 sm:grid-cols-4 gap-3 ${comisionesActivas ? '' : 'opacity-50'}`}>
            {METODOS_PAGO.filter((m) => m !== 'Crédito').map((m) => (
              <Field key={m} label={m}>
                <input type="number" step="0.1" min="0" className={inputCls} value={comisiones[m] ?? 0}
                  onChange={(e) => setComisiones({ ...comisiones, [m]: e.target.value })} />
              </Field>
            ))}
          </div>
          {comisionesRegistradas.length > 0 && (
            <div className="mt-3 flex flex-wrap items-center justify-between gap-2 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">
              <span className="text-xs text-amber-800">
                Hay {comisionesRegistradas.length} comisión(es) ya registradas en Caja por {formatGs(comisionesRegistradas.reduce((t, m) => t + m.monto, 0))}.
              </span>
              <Button variant="secondary" onClick={() => {
                if (window.confirm('¿Eliminar todas las comisiones de POS/QR que se registraron automáticamente? Las ventas no se tocan.')) {
                  const n = data.borrarComisionesRegistradas();
                  setMensaje(`Se eliminaron ${n} comisión(es) registradas.`);
                  setTimeout(() => setMensaje(''), 3000);
                }
              }}><Trash2 size={13} /> Eliminar comisiones registradas</Button>
            </div>
          )}
        </div>
        <Button onClick={guardarConfig}>Guardar parámetros</Button>
      </Card>

      <Card className="p-5 space-y-4">
        <h3 className="text-sm font-semibold text-slate-700">Copia de seguridad</h3>
        <p className="text-xs text-slate-500">
          Exportá un archivo JSON con todos los datos actuales (productos, ventas, caja y cuentas) o importá uno previamente guardado.
        </p>
        <div className="flex gap-3">
          <Button variant="secondary" onClick={exportar}><Download size={15} /> Exportar Copia de Seguridad (JSON)</Button>
          <Button variant="secondary" onClick={() => fileInputRef.current?.click()}><Upload size={15} /> Importar Copia de Seguridad</Button>
          <input ref={fileInputRef} type="file" accept="application/json" className="hidden" onChange={importar} />
        </div>
      </Card>
    </div>
  );
}

/* ------------------------------------------------------------
   12. APP PRINCIPAL
   ------------------------------------------------------------ */
function AppContent() {
  const [active, setActive] = useState('dashboard');
  const pages = {
    dashboard: <Dashboard />,
    pos: <POSPage />,
    productos: <ProductosPage />,
    compras: <ComprasPage />,
    caja: <CajaPage />,
    flujo: <FlujoCajaPage />,
    sueldos: <SueldosPage />,
    reportes: <ReportesPage />,
    ajustes: <AjustesPage />,
  };
  return (
    <div className="flex min-h-screen bg-slate-50">
      <Sidebar active={active} setActive={setActive} />
      <main className="flex-1 p-6 md:p-8 max-w-6xl">{pages[active]}</main>
    </div>
  );
}

export default function App() {
  return (
    <DataProvider>
      <AppContent />
    </DataProvider>
  );
}
