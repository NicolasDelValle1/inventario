from flask import Flask, render_template, jsonify, request
import pandas as pd
import os

app = Flask(__name__)
ARCHIVO = "inventario.xlsx"

def leer_excel():
    if os.path.exists(ARCHIVO):
        return pd.read_excel(ARCHIVO)
    else:
        return pd.DataFrame(columns=["Producto", "Cantidad", "Precio"])

def guardar_excel(df):
    df.to_excel(ARCHIVO, index=False)

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/inventario")
def inventario():
    df = leer_excel()
    return jsonify(df.to_dict(orient="records"))

@app.route("/guardar", methods=["POST"])
def guardar():
    datos = request.json  # recibe lista de diccionarios
    df = pd.DataFrame(datos)
    guardar_excel(df)
    return jsonify({"mensaje": "Inventario guardado con éxito!"})

if __name__ == "__main__":
    app.run(debug=True, port=8080)
