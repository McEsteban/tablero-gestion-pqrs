"""
Genera datos FICTICIOS de PQRS (peticiones, quejas, reclamos y sugerencias) con la misma
estructura de columnas que exporta un sistema de gestión de PQRS, para probar el tablero.

Ningún nombre, producto, cliente ni dato de contacto corresponde a personas o empresas reales.

Uso:  python data/generar_datos_demo.py            (crea data/pqrs_demo.xlsx)
      python data/generar_datos_demo.py --casos 5000 --semilla 7
"""
import argparse
import random
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

COLUMNAS = [
    "ID", "Código", "Estado", "Fecha creación", "Tipo de Solicitud", "Tipo de Solicitante", "Fecha cierre",
    "Origen", "Usuario", "Tipo de identificacion", "Documento de identificación", "Medio de contacto preferido",
    "Dirección", "E-mail", "Teléfono", "Celular", "País", "Ciudad", "Producto/Servicio", "Estándar incumplido",
    "Detalle del efecto", "Asunto", "Descripción", "¿Aceptó tratamiento de datos?", "Proceso Responsable",
    "Responsable del Proceso", "Responsable del Trámite", "Acción", "Responsable(s)", "Costo de la acción",
    "Seguimiento", "Fecha acción", "Respuesta", "Fecha límite de trámite", "Dió respuesta", "Creador", "Encuesta",
    "Días clasificación", "Días de gestión", "Días vencida", "Fecha de Vencimiento", "Lote",
    "Fecha de Vencimiento.1", "Cantidad de unidades", "Sede",
    "Cómo califica el seguimiento respectivo a sus quejas y reclamos?", "Su queja y reclamo fue solucionado?",
    'Si su respuesta fue "SI", considera que la solución a su queja se realizó en el tiempo apropiado?', "Por qué?",
]

# (valor, peso)
ESTADOS = [("01-Generada", 10), ("02-Asignada", 45), ("03-En Trámite", 6), ("04-Cerrada", 35), ("06-Rechazada", 3), ("07-No Aplica", 1)]
TIPOS_SOLICITUD = [("Quejas", 46), ("Reclamo", 38), ("Reclamo por Servicio", 15), ("Petición", 1)]
SOLICITANTES = [("Promotor de ventas", 50), ("Cliente institucional", 20), ("Cliente supermercado", 16),
                ("Consumidor final", 8), ("Distribuidor", 4), ("Ejecutivo de ventas", 2)]
ORIGENES = [("Interna", 66), ("Telefónica", 28), ("Redes Sociales", 3), ("E-mail", 2), ("Presencial", 1)]
PAISES = {"Costa Rica": ["San José", "Alajuela", "Cartago", "Heredia", "Liberia", "Puntarenas", "Limón", "Pérez Zeledón"],
          "Panamá": ["Ciudad de Panamá", "Colón", "David", "Santiago"],
          "Nicaragua": ["Managua", "León", "Granada", "Masaya"],
          "Guatemala": ["Ciudad de Guatemala", "Quetzaltenango", "Escuintla"]}
PESO_PAIS = {"Costa Rica": 70, "Panamá": 15, "Nicaragua": 10, "Guatemala": 5}
SEDES = [("Sede Central", 75), ("Sede Norte", 25)]
PRODUCTOS = ["Queso fresco 500 g", "Queso fresco 1 kg", "Queso semiduro 400 g", "Queso mozzarella rallado 200 g",
             "Queso crema 250 g", "Natilla 500 g", "Yogurt natural 1 L", "Yogurt de fresa 1 L", "Leche entera 1 L",
             "Leche descremada 1 L", "Mantequilla 250 g", "Dulce de leche 400 g", "Queso ahumado 300 g",
             "Bebida láctea de chocolate 250 ml", "Queso amarillo en rebanadas 12 u", "Servicio de entrega"]
# Fallas de producto (coinciden con las que el tablero agrupa como "fallas de producto")
FALLAS_PRODUCTO = [("Perdida de vacío", 12), ("Inflado", 8), ("Hongo", 6), ("Textura", 7), ("Sueroso", 3),
                   ("Burbuja", 3), ("Color", 2), ("Sabor", 3), ("Grumos", 2), ("Objeto extraño", 1),
                   ("Temperatura alta", 2), ("Perdida de nitrógeno", 1), ("Producto sucio", 1), ("Olor", 2)]
OTRAS_FALLAS = [("Empaque", 10), ("Fecha borrosa", 9), ("Pedido incompleto", 8), ("Fecha de vencimiento corta", 6),
                ("Entrega tardía", 4), ("Precio incorrecto", 2)]
PROCESOS = {"Calidad": ["Laura Méndez", "Andrés Solís"], "Producción": ["Carlos Rojas", "Patricia Vega"],
            "Logística": ["Diego Mora", "Sofía Castro"], "Ventas": ["Marco Jiménez", "Elena Vargas"],
            "Bodega": ["Javier Núñez"], "Servicio al Cliente": ["Gabriela Herrera", "Ricardo Chaves"]}
PROCESO_DE = {"Empaque": "Producción", "Fecha borrosa": "Producción", "Pedido incompleto": "Logística",
              "Fecha de vencimiento corta": "Bodega", "Entrega tardía": "Logística", "Precio incorrecto": "Ventas"}
ACCIONES = ["Reposición del producto", "Nota de crédito", "Capacitación al personal", "Ajuste de la línea de empaque",
            "Revisión del lote en laboratorio", "Seguimiento con el cliente"]


def elegir(rnd, pares):
    valores, pesos = zip(*pares)
    return rnd.choices(valores, weights=pesos, k=1)[0]


def generar(casos: int, semilla: int) -> pd.DataFrame:
    rnd = random.Random(semilla)
    hoy = datetime.now().replace(microsecond=0)
    inicio = hoy - timedelta(days=600)
    filas = []
    for i in range(1, casos + 1):
        creado = inicio + timedelta(seconds=rnd.randint(0, int((hoy - inicio).total_seconds())))
        creado = creado.replace(hour=rnd.randint(7, 17))
        estado = elegir(rnd, ESTADOS)
        if rnd.random() < 0.6:
            falla = elegir(rnd, FALLAS_PRODUCTO)
            proceso = "Calidad" if rnd.random() < 0.7 else "Producción"
        else:
            falla = elegir(rnd, OTRAS_FALLAS)
            proceso = PROCESO_DE[falla]
        producto = "Servicio de entrega" if falla in ("Entrega tardía", "Pedido incompleto") and rnd.random() < 0.5 \
            else rnd.choice(PRODUCTOS[:-1])
        pais = rnd.choices(list(PESO_PAIS), weights=PESO_PAIS.values())[0]
        responsable = rnd.choice(PROCESOS[proceso])
        cliente = f"Cliente {i:05d}"
        dias_clasif = 0 if rnd.random() < 0.6 else rnd.randint(1, 12)
        limite = creado + timedelta(days=15)
        cerrado = estado in ("04-Cerrada", "06-Rechazada", "07-No Aplica")
        cierre = min(creado + timedelta(days=rnd.choice([0, 1, 2, 3, 5, 8, 12, 20, 35, 60])), hoy) if cerrado else None
        fin = cierre or hoy
        dias_gestion = (fin - creado).days
        dias_vencida = (fin - limite).days if fin > limite else None
        accion = rnd.choice(ACCIONES) if estado in ("03-En Trámite", "04-Cerrada") else None
        elaborado = creado - timedelta(days=rnd.randint(5, 60))
        unidades = rnd.choice([1, 1, 2, 3, 5, 6, 10, 12, 24, 48]) if producto != "Servicio de entrega" else 0
        filas.append({
            "ID": i, "Código": f"PQRS-{creado:%y}-{i:05d}", "Estado": estado, "Fecha creación": creado,
            "Tipo de Solicitud": elegir(rnd, TIPOS_SOLICITUD), "Tipo de Solicitante": elegir(rnd, SOLICITANTES),
            "Fecha cierre": cierre, "Origen": elegir(rnd, ORIGENES), "Usuario": cliente,
            "Tipo de identificacion": "Código de cliente", "Documento de identificación": f"C-{i:05d}",
            "Medio de contacto preferido": rnd.choice(["Teléfono", "E-mail"]),
            "Dirección": "Dirección de ejemplo", "E-mail": f"cliente{i:05d}@ejemplo.com",
            "Teléfono": "0000-0000", "Celular": "0000-0000", "País": pais, "Ciudad": rnd.choice(PAISES[pais]),
            "Producto/Servicio": producto, "Estándar incumplido": falla, "Detalle del efecto": falla,
            "Asunto": f"{falla} en {producto.lower()}",
            "Descripción": f"El cliente reporta {falla.lower()} en {unidades or 'el'} {'unidades' if unidades else 'servicio'}.",
            "¿Aceptó tratamiento de datos?": "SI", "Proceso Responsable": proceso,
            "Responsable del Proceso": PROCESOS[proceso][0], "Responsable del Trámite": responsable,
            "Acción": accion, "Responsable(s)": responsable if accion else None,
            "Costo de la acción": round(unidades * rnd.uniform(0.8, 4.5), 2) if accion else None,
            "Seguimiento": "Cliente contactado" if accion else None,
            "Fecha acción": (creado + timedelta(days=rnd.randint(0, max(dias_gestion, 0)))) if accion else None,
            "Respuesta": "Se atendió el caso y se informó al cliente." if cerrado else None,
            "Fecha límite de trámite": limite, "Dió respuesta": responsable if cerrado else None,
            "Creador": rnd.choice(["Mesa de servicio 1", "Mesa de servicio 2", "Portal web", "Promotor"]),
            "Encuesta": None, "Días clasificación": dias_clasif, "Días de gestión": dias_gestion,
            "Días vencida": dias_vencida, "Fecha de Vencimiento": elaborado + timedelta(days=45),
            "Lote": f"L{elaborado:%y%j}{rnd.randint(1, 5)}", "Fecha de Vencimiento.1": elaborado + timedelta(days=45),
            "Cantidad de unidades": unidades, "Sede": elegir(rnd, SEDES),
            "Cómo califica el seguimiento respectivo a sus quejas y reclamos?": rnd.choice(["Bueno", "Excelente", "Regular", None]) if cerrado else None,
            "Su queja y reclamo fue solucionado?": rnd.choice(["SI", "SI", "NO"]) if cerrado else None,
            'Si su respuesta fue "SI", considera que la solución a su queja se realizó en el tiempo apropiado?': rnd.choice(["SI", "NO"]) if cerrado else None,
            "Por qué?": None,
        })
    df = pd.DataFrame(filas)
    return df[COLUMNAS]


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--casos", type=int, default=2400)
    ap.add_argument("--semilla", type=int, default=2026)
    a = ap.parse_args()
    destino = Path(__file__).parent / "pqrs_demo.xlsx"
    generar(a.casos, a.semilla).to_excel(destino, index=False)
    print(f"{a.casos} casos ficticios guardados en {destino}")
