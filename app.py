import os
import pandas as pd
import traceback
import numpy as np
from flask import Flask, render_template, jsonify, request
from datetime import datetime

app = Flask(__name__)
ARCHIVO = "base_datos_pami.xlsx"

# --- CONFIGURACIÓN DE COLUMNAS ---
COLS_PRODUCTOS = ["ID", "Producto", "Cantidad", "Costo_Compra", "Precio_Venta_Sugerido"]
COLS_VENTAS = ["ID_Venta", "Fecha", "ID_Producto", "Producto", "Cantidad", "Precio_Venta_Real", "Total_Venta", "Ganancia", "Cliente", "Direccion"]

# --- UTILIDADES ---
def limpiar_para_json(df):
    """Convierte datos extraños de Excel a tipos nativos de Python"""
    df = df.replace([np.inf, -np.inf], 0)
    
    for col in ["Producto", "Cliente", "Direccion", "Fecha"]:
        if col in df.columns: df[col] = df[col].fillna("")

    cols_num = ["Cantidad", "Costo_Compra", "Precio_Venta_Sugerido", "Precio_Venta_Real", "Total_Venta", "Ganancia", "ID", "ID_Producto", "ID_Venta"]
    for col in cols_num:
        if col in df.columns: df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
            
    return df

def asegurar_excel():
    try:
        if not os.path.exists(ARCHIVO):
            with pd.ExcelWriter(ARCHIVO, engine='openpyxl') as writer:
                pd.DataFrame(columns=COLS_PRODUCTOS).to_excel(writer, sheet_name='Productos', index=False)
                pd.DataFrame(columns=COLS_VENTAS).to_excel(writer, sheet_name='Ventas', index=False)
            return

        xls = pd.ExcelFile(ARCHIVO, engine='openpyxl')
        cambios = False
        dict_df = {}

        for nombre, cols in [('Productos', COLS_PRODUCTOS), ('Ventas', COLS_VENTAS)]:
            if nombre in xls.sheet_names:
                df = pd.read_excel(ARCHIVO, sheet_name=nombre, engine='openpyxl')
                for col in cols:
                    if col not in df.columns:
                        df[col] = 0 if "Producto" not in col and "Fecha" not in col and "Cliente" not in col else ""
                        cambios = True
                dict_df[nombre] = df
            else:
                dict_df[nombre] = pd.DataFrame(columns=cols)
                cambios = True
        
        if cambios:
            with pd.ExcelWriter(ARCHIVO, engine='openpyxl') as writer:
                for k, v in dict_df.items():
                    v.to_excel(writer, sheet_name=k, index=False)

    except Exception as e:
        print(f"⚠️ Error iniciando DB: {e}")

def leer_datos(hoja):
    asegurar_excel()
    try:
        df = pd.read_excel(ARCHIVO, sheet_name=hoja, engine='openpyxl')
        return limpiar_para_json(df)
    except Exception as e:
        print(f"Error leyendo {hoja}: {e}")
        return pd.DataFrame(columns=COLS_PRODUCTOS if hoja=="Productos" else COLS_VENTAS)

def guardar_datos(df, hoja):
    try:
        xls = pd.ExcelFile(ARCHIVO, engine='openpyxl')
        dict_df = {s: xls.parse(s) for s in xls.sheet_names}
        dict_df[hoja] = df
        with pd.ExcelWriter(ARCHIVO, engine='openpyxl') as writer:
            for k, v in dict_df.items():
                v.to_excel(writer, sheet_name=k, index=False)
        return True
    except PermissionError:
        return False
    except Exception as e:
        print(f"Error guardando: {e}")
        return False

# --- RUTAS ---
@app.route("/")
def index():
    return render_template("index.html")

@app.route("/api/inventario", methods=["GET", "POST"])
def api_inventario():
    try:
        df = leer_datos("Productos")
        if request.method == "POST":
            data = request.json
            if not data.get("ID"): 
                data["ID"] = int(datetime.now().timestamp())
                df = pd.concat([df, pd.DataFrame([data])], ignore_index=True)
            else:
                idx = df[df['ID'] == int(data['ID'])].index
                if not idx.empty:
                    for k, v in data.items():
                        if k in df.columns: df.at[idx[0], k] = v
            
            if not guardar_datos(df, "Productos"):
                return jsonify({"error": "Excel abierto. Ciérralo."}), 400
            return jsonify({"mensaje": "Guardado"})
        return jsonify(df.to_dict(orient="records"))
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/borrar_producto", methods=["POST"])
def api_borrar_producto():
    try:
        pid = int(request.json.get("ID"))
        df = leer_datos("Productos")
        df = df[df.ID != pid]
        guardar_datos(df, "Productos")
        return jsonify({"mensaje": "Eliminado"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/ventas", methods=["GET"])
def api_ventas():
    try:
        df = leer_datos("Ventas")
        if not df.empty:
            df = df.sort_values("ID_Venta", ascending=False)
        return jsonify(df.to_dict(orient="records"))
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

@app.route("/api/vender", methods=["POST"])
def api_vender():
    try:
        data = request.json
        df_p = leer_datos("Productos")
        df_v = leer_datos("Ventas")
        
        idx_p = df_p[df_p['ID'] == int(data['ID_Producto'])].index
        if idx_p.empty: return jsonify({"error": "Producto no existe"}), 404
        idx = idx_p[0]
        
        cant = float(data['Cantidad'])
        stock = float(df_p.at[idx, 'Cantidad'])
        if stock < cant: return jsonify({"error": f"Stock insuficiente ({stock})"}), 400
        
        precio = float(data['Precio_Venta_Real'])
        costo = float(df_p.at[idx, 'Costo_Compra'])
        
        df_p.at[idx, 'Cantidad'] = stock - cant
        if not guardar_datos(df_p, "Productos"):
            return jsonify({"error": "Excel bloqueado."}), 400
            
        nueva_venta = {
            "ID_Venta": int(datetime.now().timestamp()),
            "Fecha": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "ID_Producto": int(data['ID_Producto']),
            "Producto": str(df_p.at[idx, 'Producto']),
            "Cantidad": cant,
            "Precio_Venta_Real": precio,
            "Total_Venta": precio * cant,
            "Ganancia": (precio - costo) * cant,
            "Cliente": str(data.get('Cliente') or ""),
            "Direccion": str(data.get('Direccion') or "")
        }
        
        df_v = pd.concat([df_v, pd.DataFrame([nueva_venta])], ignore_index=True)
        guardar_datos(df_v, "Ventas")
        return jsonify({"mensaje": "Venta OK"})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Error: {str(e)}"}), 500

@app.route("/api/borrar_venta", methods=["POST"])
def api_borrar_venta():
    try:
        vid = int(request.json.get("ID_Venta"))
        df_v = leer_datos("Ventas")
        row = df_v[df_v['ID_Venta'] == vid]
        if not row.empty:
            pid = int(row.iloc[0]['ID_Producto'])
            cant = float(row.iloc[0]['Cantidad'])
            df_p = leer_datos("Productos")
            idx_p = df_p[df_p['ID'] == pid].index
            if not idx_p.empty:
                df_p.at[idx_p[0], 'Cantidad'] += cant
                guardar_datos(df_p, "Productos")
            df_v = df_v[df_v['ID_Venta'] != vid]
            guardar_datos(df_v, "Ventas")
        return jsonify({"mensaje": "Eliminada"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/editar_venta", methods=["POST"])
def api_editar_venta():
    try:
        data = request.json
        df_v = leer_datos("Ventas")
        idx = df_v[df_v['ID_Venta'] == int(data['ID_Venta'])].index
        if not idx.empty:
            idx = idx[0]
            df_v.at[idx, 'Cliente'] = str(data['Cliente'] or "")
            df_v.at[idx, 'Direccion'] = str(data['Direccion'] or "")
            nuevo_precio = float(data['Precio_Venta_Real'])
            cant = float(df_v.at[idx, 'Cantidad'])
            pid = int(df_v.at[idx, 'ID_Producto'])
            
            df_p = leer_datos("Productos")
            costo = 0
            idx_p = df_p[df_p['ID'] == pid].index
            if not idx_p.empty: costo = float(df_p.at[idx_p[0], 'Costo_Compra'])
            
            df_v.at[idx, 'Precio_Venta_Real'] = nuevo_precio
            df_v.at[idx, 'Total_Venta'] = nuevo_precio * cant
            df_v.at[idx, 'Ganancia'] = (nuevo_precio - costo) * cant
            guardar_datos(df_v, "Ventas")
        return jsonify({"mensaje": "Editado"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# --- REPORTES CON FILTRO DE FECHAS ---
@app.route("/api/reportes")
def reportes():
    try:
        # Obtener fechas del filtro (query params)
        fecha_inicio = request.args.get('fecha_inicio')
        fecha_fin = request.args.get('fecha_fin')

        df_v = leer_datos("Ventas")
        df_p = leer_datos("Productos")
        
        res = { "total_ingresos": 0, "total_ganancia": 0, "ventas_totales": 0, "top_productos": [], "valor_inventario": 0 }
        
        # 1. Valor inventario (no depende de fechas, es el estado actual)
        if not df_p.empty:
            res["valor_inventario"] = float((df_p["Cantidad"] * df_p["Costo_Compra"]).sum())
            
        # 2. Filtrado de Ventas por fecha
        if not df_v.empty:
            # Convertir columna fecha a datetime
            df_v['Fecha_dt'] = pd.to_datetime(df_v['Fecha'], errors='coerce')
            
            # Aplicar filtros si existen
            if fecha_inicio:
                fi = pd.to_datetime(fecha_inicio)
                df_v = df_v[df_v['Fecha_dt'] >= fi]
            
            if fecha_fin:
                # Ajustamos fecha fin para que incluya todo el día (23:59:59)
                ff = pd.to_datetime(fecha_fin) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
                df_v = df_v[df_v['Fecha_dt'] <= ff]

            # Cálculos finales
            res["total_ingresos"] = float(df_v["Total_Venta"].sum())
            res["total_ganancia"] = float(df_v["Ganancia"].sum())
            res["ventas_totales"] = int(len(df_v))
            
            top = df_v.groupby("Producto")["Cantidad"].sum().sort_values(ascending=False).head(5).reset_index()
            res["top_productos"] = top.to_dict(orient="records")
            
        return jsonify(res)
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": f"Error reportes: {str(e)}"}), 500

if __name__ == "__main__":
    asegurar_excel()
    app.run(debug=True, port=8080)