import streamlit as st
import sqlite3
import pandas as pd
from datetime import datetime
import io
import re

st.set_page_config(page_title="MARAL POS & STOCK", layout="wide")

# --- 1. BASE DE DATOS Y PARCHES DE SEGURIDAD ---
def inicializar_db():
    conn = sqlite3.connect('ventas_profesional.db')
    cursor = conn.cursor()
    # Tabla historial con soporte para cierre manual y devoluciones
    cursor.execute('''CREATE TABLE IF NOT EXISTS ventas_historial 
                   (id INTEGER PRIMARY KEY AUTOINCREMENT, producto TEXT, precio REAL, 
                    fecha_hora TEXT, turno_dia TEXT, metodo TEXT, codigo_prod TEXT, estado TEXT DEFAULT 'ABIERTO')''')
    
    # Parche: Asegurar columnas críticas
    cursor.execute("PRAGMA table_info(ventas_historial)")
    cols_h = [info[1].lower() for info in cursor.fetchall()]
    if 'codigo_prod' not in cols_h:
        cursor.execute("ALTER TABLE ventas_historial ADD COLUMN codigo_prod TEXT")
    if 'estado' not in cols_h:
        cursor.execute("ALTER TABLE ventas_historial ADD COLUMN estado TEXT DEFAULT 'ABIERTO'")

    # Parche: Categorías en productos para que no de error al registrar nuevos
    cursor.execute("PRAGMA table_info(productos)")
    cols_p = [info[1].lower() for info in cursor.fetchall()]
    if 'categoria' not in cols_p:
        cursor.execute("ALTER TABLE productos ADD COLUMN categoria TEXT DEFAULT 'GENERAL'")
    if 'sub categoria' not in cols_p:
        cursor.execute("ALTER TABLE productos ADD COLUMN [sub categoria] TEXT DEFAULT 'VARIOS'")
    
    conn.commit()
    conn.close()

def ejecutar_sql(query, params=()):
    conn = sqlite3.connect('ventas_profesional.db')
    cursor = conn.cursor()
    cursor.execute(query, params)
    conn.commit()
    conn.close()

def obtener_columna_stock():
    conn = sqlite3.connect('ventas_profesional.db')
    cursor = conn.cursor()
    cursor.execute("PRAGMA table_info(productos)")
    cols = [info[1] for info in cursor.fetchall()]
    conn.close()
    # Detecta automáticamente si tu Excel dice Stock, Cantidad o Cant.
    return next((x for x in cols if x.upper() in ["STOCK", "CANTIDAD", "CANT"]), "stock")

inicializar_db()

# --- 2. LÓGICA DE VENTA ---
def finalizar_venta(metodo_final):
    ahora_full = datetime.now().strftime("%d-%m-%Y %H:%M:%S")
    dia_com = datetime.now().strftime("%Y-%m-%d")
    col_s = obtener_columna_stock()
    
    for p in st.session_state.carrito:
        # Registramos la venta con estado ABIERTO para la caja actual
        ejecutar_sql("INSERT INTO ventas_historial (producto, precio, fecha_hora, turno_dia, metodo, codigo_prod, estado) VALUES (?,?,?,?,?,?,?)",
                    (p['Producto'], p['Precio'], ahora_full, dia_com, metodo_final, p['Codigo'], 'ABIERTO'))
        # Descontamos del inventario
        ejecutar_sql(f"UPDATE productos SET [{col_s}] = [{col_s}] - 1 WHERE codigo = ?", (p['Codigo'],))
    
    st.balloons()
    st.session_state.carrito = []
    st.rerun()

# --- 3. INTERFAZ POR PESTAÑAS ---
menu = st.tabs(["🛒 Ventas", "📦 Cargar Almacén", "📋 Inventario Real", "🆕 Nuevo Producto"])

# ==========================================
# PESTAÑA 1: PUNTO DE VENTA (POS)
# ==========================================
with menu[0]:
    st.title("🍸 MARAL - Ventas")
    if 'carrito' not in st.session_state: st.session_state.carrito = []
    
    # --- SIDEBAR: EL CORAZÓN DEL CIERRE ---
    st.sidebar.header("🏧 Control de Caja")
    conn = sqlite3.connect('ventas_profesional.db')
    ventas_abiertas = pd.read_sql_query("SELECT * FROM ventas_historial WHERE estado = 'ABIERTO'", conn)
    conn.close()

    if not ventas_abiertas.empty:
        total_caja = ventas_abiertas['precio'].sum()
        st.sidebar.metric("💰 TOTAL EN CAJA", f"S/ {total_caja:.2f}")
        
        # Desglose detallado por método
        caja_d = {"Efectivo": 0.0, "Yape": 0.0, "Plin": 0.0, "Tarjeta": 0.0}
        for _, fila in ventas_abiertas.iterrows():
            m, p = fila['metodo'], fila['precio']
            if "Mixto" in m:
                nums = re.findall(r"[-+]?\d*\.\d+|\d+", m)
                if len(nums) >= 2:
                    caja_d["Efectivo"] += float(nums[0])
                    for k in ["Yape", "Plin", "Tarjeta"]: 
                        if k in m: caja_d[k] += float(nums[1])
            elif m in caja_d: caja_d[m] += p
        
        for k, v in caja_d.items():
            if v > 0: st.sidebar.write(f"• {k}: **S/ {v:.2f}**")
        
        st.sidebar.markdown("---")
        # BOTÓN DE CIERRE MANUAL
        if st.sidebar.button("🔴 CERRAR DÍA Y LIMPIAR CAJA", use_container_width=True):
            ejecutar_sql("UPDATE ventas_historial SET estado = 'CERRADO' WHERE estado = 'ABIERTO'")
            st.rerun()
            
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
            ventas_abiertas.to_excel(writer, index=False)
        st.sidebar.download_button("📥 Descargar Reporte Turno", data=buffer.getvalue(), file_name=f"Cierre_Maral_{datetime.now().strftime('%d_%m')}.xlsx")
    else:
        st.sidebar.info("La caja está en S/ 0.00")

    # --- ESCANEO DE PRODUCTOS ---
    def procesar_v():
        cod = st.session_state.in_v
        if cod:
            conn = sqlite3.connect('ventas_profesional.db')
            # Buscamos nombre y precio del producto escaneado
            prod = pd.read_sql_query(f"SELECT nombre, precio_venta FROM productos WHERE codigo = '{cod}'", conn)
            conn.close()
            if not prod.empty:
                st.session_state.carrito.append({"Producto": prod.iloc[0]['nombre'], "Precio": prod.iloc[0]['precio_venta'], "Codigo": cod})
            else:
                st.error("Producto no registrado. Vaya a 'Nuevo Producto'.")
            st.session_state.in_v = ""

    st.text_input("ESCANEÉ PRODUCTO", key="in_v", on_change=procesar_v)

    # --- LISTA DEL CARRITO ---
    if st.session_state.carrito:
        st.subheader("Productos en el mostrador:")
        for i, it in enumerate(st.session_state.carrito):
            c1, c2, c3 = st.columns([3, 1, 1])
            c1.write(f"✅ {it['Producto']}")
            c2.write(f"S/ {it['Precio']:.2f}")
            if c3.button("❌", key=f"del_{i}"):
                st.session_state.carrito.pop(i)
                st.rerun()
        
        total_v = sum(x['Precio'] for x in st.session_state.carrito)
        st.markdown(f"### Total a Cobrar: **S/ {total_v:.2f}**")
        
        # --- MÉTODOS DE PAGO ---
        t_pago = st.radio("Forma de pago:", ["Efectivo", "Yape", "Plin", "Tarjeta", "Dividido"], horizontal=True)
        
        if t_pago == "Dividido":
            c1, c2 = st.columns(2)
            c_efec = c1.number_input("¿Cuánto paga en Efectivo?:", min_value=0.0, max_value=float(total_v), step=0.50)
            c_dig = total_v - c_efec
            m_dig = c2.selectbox("¿El resto con qué paga?:", ["Yape", "Plin", "Tarjeta"])
            c2.write(f"Monto Digital: **S/ {c_dig:.2f}**")
            
            if st.button("💰 FINALIZAR VENTA MIXTA"):
                finalizar_venta(f"Mixto ({c_efec} Efec / {c_dig:.2f} {m_dig})")
        else:
            if st.button(f"💰 FINALIZAR VENTA ({t_pago})"):
                finalizar_venta(t_pago)

    # --- HISTORIAL DE DEVOLUCIONES RÁPIDAS (Solo del turno abierto) ---
    if not ventas_abiertas.empty:
        st.markdown("---")
        st.subheader("🔄 Anular últimas ventas")
        # Mostramos las últimas 5 ventas para anular
        v_recientes = ventas_abiertas.sort_values(by='id', ascending=False).head(5)
        for _, v in v_recientes.iterrows():
            col1, col2, col3, col4 = st.columns([1.5, 2, 1, 1])
            col1.write(f"🕒 {v['fecha_hora']}")
            col2.write(v['producto'])
            col3.write(f"S/ {v['precio']:.2f}")
            if col4.button("Anular", key=f"an_{v['id']}"):
                col_s = obtener_columna_stock()
                # Devolvemos el producto al stock
                ejecutar_sql(f"UPDATE productos SET [{col_s}] = [{col_s}] + 1 WHERE codigo = ?", (v['codigo_prod'],))
                # Borramos la venta
                ejecutar_sql("DELETE FROM ventas_historial WHERE id = ?", (v['id'],))
                st.rerun()

# ==========================================
# PESTAÑA 2: CARGA DE STOCK (ALMACÉN)
# ==========================================
with menu[1]:
    st.title("📦 Almacén - Recepción de Mercadería")
    if 'recepcion' not in st.session_state: st.session_state.recepcion = {}
    
    def reg_entrada():
        c = st.session_state.in_s
        if c:
            conn = sqlite3.connect('ventas_profesional.db')
            p = pd.read_sql_query(f"SELECT nombre FROM productos WHERE codigo = '{c}'", conn)
            conn.close()
            if not p.empty:
                n = p.iloc[0]['nombre']
                if c in st.session_state.recepcion: st.session_state.recepcion[c]['cantidad'] += 1
                else: st.session_state.recepcion[c] = {'nombre': n, 'cantidad': 1}
            st.session_state.in_s = ""

    st.text_input("ESCANEÉ PRODUCTOS QUE LLEGAN", key="in_s", on_change=reg_entrada)
    if st.session_state.recepcion:
        st.table(pd.DataFrame.from_dict(st.session_state.recepcion, orient='index'))
        if st.button("✅ CARGAR TODO AL INVENTARIO"):
            col_s = obtener_columna_stock()
            for k, v in st.session_state.recepcion.items():
                ejecutar_sql(f"UPDATE productos SET [{col_s}] = [{col_s}] + ? WHERE codigo = ?", (v['cantidad'], k))
            st.session_state.recepcion = {}
            st.success("¡Stock actualizado!")
            st.rerun()

# ==========================================
# PESTAÑA 3: INVENTARIO REAL
# ==========================================
with menu[2]:
    st.title("📊 Control de Stock e Inventario")
    c_s = obtener_columna_stock()
    busq = st.text_input("🔍 Buscar por nombre del producto:").upper()
    conn = sqlite3.connect('ventas_profesional.db')
    # Usamos corchetes para sub categoria por el espacio
    df_i = pd.read_sql_query(f"SELECT codigo, nombre, categoria, [sub categoria], [{c_s}] FROM productos WHERE nombre LIKE '%{busq}%'", conn)
    conn.close()
    if not df_i.empty:
        df_i.columns = ['Código', 'Producto', 'Categoría', 'Subcategoría', 'Stock']
        st.dataframe(df_i, use_container_width=True, hide_index=True)

# ==========================================
# PESTAÑA 4: REGISTRAR PRODUCTO NUEVO
# ==========================================
with menu[3]:
    st.title("🆕 Añadir Producto Nuevo al Sistema")
    st.info("Complete estos datos si el producto no existe en su base de datos.")
    with st.form("form_nuevo_maral", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1:
            n_cod = st.text_input("1. Escanee el Código de Barras:")
            n_nom = st.text_input("2. Nombre completo del producto:")
            n_pre = st.number_input("3. Precio de Venta (S/):", min_value=0.0, step=0.10)
        with col2:
            n_cat = st.text_input("4. Categoría (Ej: CERVEZAS, GASEOSAS):")
            n_sub = st.text_input("5. Sub-Categoría (Ej: PILSEN, WHISKY):")
            n_sto = st.number_input("6. Stock Inicial (Unidades):", min_value=0, step=1)
        
        if st.form_submit_button("🚀 GUARDAR PRODUCTO NUEVO"):
            if n_cod and n_nom:
                cs = obtener_columna_stock()
                try:
                    ejecutar_sql(f"INSERT INTO productos (codigo, nombre, categoria, [sub categoria], precio_venta, [{cs}]) VALUES (?,?,?,?,?,?)",
                                (n_cod, n_nom.upper(), n_cat.upper(), n_sub.upper(), n_pre, n_sto))
                    st.success(f"¡{n_nom} registrado con éxito!")
                except:
                    st.error("Ese código ya existe. Use 'Cargar Stock' si solo quiere sumar unidades.")