import streamlit as st
import sqlite3
import pandas as pd
from datetime import datetime
import io
import re

# Configuración de pantalla
st.set_page_config(page_title="MARAL POS", layout="centered")

# --- 1. BASE DE DATOS ---
def conectar_db():
    return sqlite3.connect('ventas_profesional.db', check_same_thread=False)

def inicializar_db():
    conn = conectar_db()
    cursor = conn.cursor()
    cursor.execute('''CREATE TABLE IF NOT EXISTS ventas_historial 
                   (id INTEGER PRIMARY KEY AUTOINCREMENT, producto TEXT, precio REAL, 
                    fecha_hora TEXT, turno_dia TEXT, metodo TEXT, codigo_prod TEXT, estado TEXT DEFAULT 'ABIERTO')''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS carrito_movil 
                   (codigo TEXT PRIMARY KEY, nombre TEXT, cantidad INTEGER, precio REAL)''')
    conn.commit()
    conn.close()

# FUNCIÓN CRÍTICA: Detecta cómo se llaman tus columnas en el Excel subido
def detectar_columnas():
    conn = conectar_db()
    cursor = conn.cursor()
    try:
        cursor.execute("PRAGMA table_info(productos)")
        cols = [info[1] for info in cursor.fetchall()]
        conn.close()
        # Buscamos nombres similares a lo que necesitas
        col_prod = next((x for x in cols if x.lower() in ["producto", "nombre", "articulo"]), "producto")
        col_precio = next((x for x in cols if x.lower() in ["precio de venta", "precio_venta", "precio"]), "precio_venta")
        col_stock = next((x for x in cols if x.lower() in ["stock", "cantidad", "cant"]), "stock")
        return col_prod, col_precio, col_stock
    except:
        return "producto", "precio_venta", "stock"

inicializar_db()
c_prod, c_precio, c_stock = detectar_columnas()

# --- 2. LÓGICA DE ESCANEO ---
def procesar_escaneo():
    codigo = st.session_state.widget_scanner 
    if codigo:
        conn = conectar_db()
        cursor = conn.cursor()
        # Usamos las columnas detectadas automáticamente
        cursor.execute(f"SELECT [{c_prod}], [{c_precio}] FROM productos WHERE codigo = ?", (codigo,))
        prod = cursor.fetchone()
        
        if prod:
            nombre, precio = prod
            cursor.execute("SELECT cantidad FROM carrito_movil WHERE codigo = ?", (codigo,))
            existe = cursor.fetchone()
            if existe:
                cursor.execute("UPDATE carrito_movil SET cantidad = ? WHERE codigo = ?", (existe[0] + 1, codigo))
            else:
                cursor.execute("INSERT INTO carrito_movil VALUES (?, ?, ?, ?)", (codigo, nombre, 1, precio))
            conn.commit()
            st.toast(f"✅ {nombre} añadido")
        else:
            st.error(f"❌ Código {codigo} no registrado")
        conn.close()
    st.session_state.widget_scanner = ""

# --- 3. INTERFAZ ---
menu = st.tabs(["🛒 Ventas", "📦 Almacén", "📊 Stock", "🆕 Nuevo"])

with menu[0]:
    st.markdown("<h3 style='text-align: center; color: #1E88E5;'>🏪 MARAL - CAJA</h3>", unsafe_allow_html=True)
    
    st.sidebar.header("🏧 Control de Caja")
    conn = conectar_db()
    ventas_abiertas = pd.read_sql_query("SELECT * FROM ventas_historial WHERE estado = 'ABIERTO'", conn)
    
    if not ventas_abiertas.empty:
        total_caja = ventas_abiertas['precio'].sum()
        st.sidebar.metric("TOTAL EN CAJA", f"S/ {total_caja:.2f}")
        caja_d = {"Efectivo": 0.0, "Yape": 0.0, "Plin": 0.0, "Tarjeta": 0.0}
        for _, fila in ventas_abiertas.iterrows():
            m, p = fila['metodo'], fila['precio']
            if "Mixto" in str(m):
                nums = re.findall(r"[-+]?\d*\.\d+|\d+", str(m))
                if len(nums) >= 2:
                    caja_d["Efectivo"] += float(nums[0])
                    for k in ["Yape", "Plin", "Tarjeta"]: 
                        if k in str(m): caja_d[k] += float(nums[1])
            elif m in caja_d: caja_d[m] += p
        for k, v in caja_d.items():
            if v > 0: st.sidebar.write(f"• {k}: **S/ {v:.2f}**")
        st.sidebar.markdown("---")
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
            ventas_abiertas.to_excel(writer, index=False)
        st.sidebar.download_button("📥 Descargar Excel", data=buffer.getvalue(), file_name="Cierre_Maral.xlsx")
        
        if st.sidebar.button("🔴 CERRAR DÍA"):
            conn.execute("UPDATE ventas_historial SET estado = 'CERRADO' WHERE estado = 'ABIERTO'")
            conn.commit()
            st.rerun()

    st.text_input("ESCANEÉ O ESCRIBA CÓDIGO:", key="widget_scanner", on_change=procesar_escaneo)

    carrito_data = pd.read_sql_query("SELECT * FROM carrito_movil", conn)
    if not carrito_data.empty:
        st.markdown("---")
        for _, it in carrito_data.iterrows():
            c1, c2 = st.columns([4, 1])
            sub = it['cantidad'] * it['precio']
            c1.markdown(f"**{it['nombre']}**\n{it['cantidad']} un. x S/ {it['precio']:.2f} = **S/ {sub:.2f}**")
            if c2.button("❌", key=f"del_{it['codigo']}"):
                conn.execute("DELETE FROM carrito_movil WHERE codigo = ?", (it['codigo'],))
                conn.commit()
                st.rerun()
        
        total_v = (carrito_data['cantidad'] * carrito_data['precio']).sum()
        st.markdown(f"## TOTAL: S/ {total_v:.2f}")
        t_pago = st.radio("Forma de pago:", ["Efectivo", "Yape", "Plin", "Tarjeta", "Mixto"], horizontal=True)
        metodo_final = t_pago
        if t_pago == "Mixto":
            col_e, col_d = st.columns(2)
            monto_efec = col_e.number_input("Monto Efectivo:", min_value=0.0, max_value=float(total_v), step=0.5)
            monto_dig = total_v - monto_efec
            tipo_dig = col_d.selectbox("¿El resto con qué?", ["Yape", "Plin", "Tarjeta"])
            col_d.write(f"Monto {tipo_dig}: **S/ {monto_dig:.2f}**")
            metodo_final = f"Mixto ({monto_efec} Efec / {monto_dig:.2f} {tipo_dig})"

        if st.button("💰 FINALIZAR VENTA", use_container_width=True, type="primary"):
            ahora = datetime.now().strftime("%d-%m-%Y %H:%M:%S")
            dia = datetime.now().strftime("%Y-%m-%d")
            for _, p in carrito_data.iterrows():
                for _ in range(int(p['cantidad'])):
                    conn.execute("INSERT INTO ventas_historial (producto, precio, fecha_hora, turno_dia, metodo, codigo_prod, estado) VALUES (?,?,?,?,?,?,?)",
                                (p['nombre'], p['precio'], ahora, dia, metodo_final, p['codigo'], 'ABIERTO'))
                conn.execute(f"UPDATE productos SET [{c_stock}] = [{c_stock}] - ? WHERE codigo = ?", (p['cantidad'], p['codigo']))
            conn.execute("DELETE FROM carrito_movil")
            conn.commit()
            st.balloons()
            st.rerun()
    else:
        st.info("Esperando productos...")

    if not ventas_abiertas.empty:
        st.markdown("---")
        st.subheader("🔙 Últimas Ventas (Anular)")
        ultimas_v = ventas_abiertas.tail(5).iloc[::-1]
        for _, v in ultimas_v.iterrows():
            c_inf, c_btn = st.columns([4, 1.5])
            c_inf.write(f"{v['producto']} - S/ {v['precio']:.2f}")
            if c_btn.button("Anular 🗑️", key=f"anular_{v['id']}"):
                conn.execute(f"UPDATE productos SET [{c_stock}] = [{c_stock}] + 1 WHERE codigo = ?", (v['codigo_prod'],))
                conn.execute("DELETE FROM ventas_historial WHERE id = ?", (v['id'].item(),)) # .item() por seguridad con pandas
                conn.commit()
                st.warning(f"Venta de {v['producto']} anulada.")
                st.rerun()

with menu[1]:
    st.subheader("📦 Carga de Stock")
    c_ingreso = st.text_input("ESCANEA PARA SUMAR +1", key="in_almacen")
    if c_ingreso:
        conn.execute(f"UPDATE productos SET [{c_stock}] = [{c_stock}] + 1 WHERE codigo = ?", (c_ingreso,))
        conn.commit()
        st.success("Stock actualizado")

with menu[2]:
    st.subheader("📊 Inventario")
    busq = st.text_input("🔍 Buscar:").upper()
    # Usamos las columnas detectadas dinámicamente para evitar el error "no such column"
    df_i = pd.read_sql_query(f"SELECT codigo, [{c_prod}], categoria, [{c_stock}] FROM productos WHERE [{c_prod}] LIKE '%{busq}%'", conn)
    st.dataframe(df_i, use_container_width=True)

with menu[3]:
    st.subheader("🆕 Registro de Producto Nuevo")
    with st.form("nuevo_p", clear_on_submit=True):
        st.write("Complete los datos del producto:")
        nc = st.text_input("Código de Barras")
        nn = st.text_input("Nombre del Producto")
        cat = st.text_input("Categoría")
        subcat = st.text_input("Sub Categoría")
        np = st.number_input("Precio de Venta", min_value=0.0, step=0.1)
        ns = st.number_input("Stock Inicial", min_value=0, step=1)
        
        if st.form_submit_button("✅ Guardar en Inventario"):
            if nc and nn:
                try:
                    conn_n = conectar_db()
                    # Query usando corchetes para nombres con espacios como los de tu Excel
                    q = f"INSERT INTO productos (codigo, [{c_prod}], categoria, [sub categoria], [{c_precio}], [{c_stock}]) VALUES (?,?,?,?,?,?)"
                    conn_n.execute(q, (nc, nn.upper(), cat.upper(), subcat.upper(), np, ns))
                    conn_n.commit()
                    conn_n.close()
                    st.success(f"Producto {nn.upper()} registrado correctamente.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Error: Asegúrese que el código no esté repetido.")
            else:
                st.warning("El código y el nombre son obligatorios.")
