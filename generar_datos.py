#!/usr/bin/env python3
"""Genera datos 100 % SINTETICOS de pedidos (contra entrega) para el proyecto
de validacion automatica con VBA y Power Query.

- Semilla fija: la salida es identica en cada ejecucion.
- Solo biblioteca estandar de Python (sin dependencias).
- No contiene datos reales: sin nombres, telefonos, direcciones ni empresas.
  Los nombres de departamentos/provincias/distritos son geografia publica.

Uso:  python3 scripts/generar_datos.py
Salida: data/pedidos_diario.csv  y  data/verificacion_inyecciones.csv
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

SEMILLA = 2026
N_FILAS = 12_000          # filas de la "descarga diaria"
FECHA_BASE = date(2026, 3, 16)   # fecha de la descarga (ficticia)
DIAS_ATRAS = 14           # los pedidos abarcan los ultimos 14 dias

OUT = Path(__file__).resolve().parent.parent / "data"

# Geografia publica (subconjunto). Lima concentra la mayor parte de pedidos.
UBIGEO = {
    "LIMA": {"LIMA": ["MIRAFLORES", "SURCO", "SAN JUAN DE LURIGANCHO", "COMAS", "ATE", "LA MOLINA", "VILLA EL SALVADOR"]},
    "LA LIBERTAD": {"TRUJILLO": ["TRUJILLO", "VICTOR LARCO HERRERA", "LA ESPERANZA"], "ASCOPE": ["ASCOPE", "CHICAMA"]},
    "AREQUIPA": {"AREQUIPA": ["AREQUIPA", "CAYMA", "YANAHUARA"]},
    "PIURA": {"PIURA": ["PIURA", "CASTILLA"], "SULLANA": ["SULLANA"]},
    "LAMBAYEQUE": {"CHICLAYO": ["CHICLAYO", "LA VICTORIA"]},
    "CUSCO": {"CUSCO": ["CUSCO", "WANCHAQ"]},
    "JUNIN": {"HUANCAYO": ["HUANCAYO", "EL TAMBO"]},
    "ANCASH": {"SANTA": ["CHIMBOTE", "NUEVO CHIMBOTE"]},
}
PESO_DPTO = {"LIMA": 55, "LA LIBERTAD": 12, "AREQUIPA": 8, "PIURA": 8,
             "LAMBAYEQUE": 7, "CUSCO": 4, "JUNIN": 3, "ANCASH": 3}

PRODUCTOS = [  # (nombre generico, precio base S/)
    ("Audifonos inalambricos", 79.9), ("Reloj inteligente", 129.9),
    ("Cargador rapido", 39.9), ("Mochila antirrobo", 89.9),
    ("Lampara LED", 49.9), ("Zapatillas deportivas", 149.9),
    ("Organizador de cocina", 34.9), ("Faja moldeadora", 59.9),
    ("Termo de acero", 44.9), ("Set de maquillaje", 69.9),
]
ESTADOS = ["ENTREGADO"] * 70 + ["NO ENTREGADO"] * 14 + ["DEVUELTO"] * 6 + ["EN RUTA"] * 10
MOTORIZADOS = [f"MOT-{i:03d}" for i in range(1, 41)]


def pedido_base(rng, n, vistos):
    dpto = rng.choices(list(PESO_DPTO), weights=PESO_DPTO.values())[0]
    prov = rng.choice(list(UBIGEO[dpto]))
    dist = rng.choice(UBIGEO[dpto][prov])
    prod, precio = rng.choice(PRODUCTOS)
    cant = rng.choices([1, 2, 3], weights=[80, 15, 5])[0]
    f_ped = FECHA_BASE - timedelta(days=rng.randint(0, DIAS_ATRAS - 1))
    # Evita coincidencias por azar: (cliente, producto, fecha) es unico entre los
    # pedidos base; asi los unicos duplicados son los inyectados a proposito.
    while True:
        cli = f"CLI-{rng.randint(1, 9000):05d}"
        if (cli, prod, f_ped) not in vistos:
            vistos.add((cli, prod, f_ped))
            break
    estado = rng.choice(ESTADOS)
    f_ent = ""
    if estado in ("ENTREGADO", "NO ENTREGADO", "DEVUELTO"):
        f_ent = (f_ped + timedelta(days=rng.randint(1, 4))).isoformat()
    return {
        "id_pedido": f"PED-{n:07d}",
        "fecha_pedido": f_ped.isoformat(),
        "cliente_id": cli,
        "departamento": dpto, "provincia": prov, "distrito": dist,
        "producto": prod, "cantidad": cant,
        "monto": round(precio * cant, 2),
        "estado": estado, "motorizado": rng.choice(MOTORIZADOS),
        "fecha_entrega": f_ent,
    }


def main():
    rng = random.Random(SEMILLA)
    OUT.mkdir(parents=True, exist_ok=True)
    vistos = set()
    filas = [pedido_base(rng, n, vistos) for n in range(1, N_FILAS + 1)]
    log = []  # (id_pedido, tipo_problema)

    def elegir(k, excluir=()):
        pool = [i for i in range(len(filas)) if i not in excluir]
        return rng.sample(pool, k)

    usados = set()

    # 1) Duplicados: mismo cliente+producto+fecha_pedido, distinto id_pedido (~4 %)
    n_dup = int(N_FILAS * 0.04)
    for i in elegir(n_dup):
        copia = dict(filas[i])
        copia["id_pedido"] = f"PED-{len(filas) + 1:07d}"
        filas.append(copia)
        log.append((copia["id_pedido"], "DUPLICADO"))
        usados.add(i)

    # 2) Distrito vacio (~1.5 %)
    for i in elegir(int(N_FILAS * 0.015), usados):
        filas[i]["distrito"] = ""
        log.append((filas[i]["id_pedido"], "DISTRITO_VACIO")); usados.add(i)

    # 3) Departamento con formato inconsistente: minusculas/espacios (~2 %)
    for i in elegir(int(N_FILAS * 0.02), usados):
        d = filas[i]["departamento"]
        filas[i]["departamento"] = rng.choice([f" {d.lower()} ", d.title() + " ", d.lower()])
        log.append((filas[i]["id_pedido"], "DEPARTAMENTO_FORMATO")); usados.add(i)

    # 4) Monto invalido: 0 o negativo (~0.8 %)
    for i in elegir(int(N_FILAS * 0.008), usados):
        filas[i]["monto"] = rng.choice([0, -filas[i]["monto"]])
        log.append((filas[i]["id_pedido"], "MONTO_INVALIDO")); usados.add(i)

    # 5) Fecha de entrega anterior a la de pedido (~0.7 %)
    cand = [i for i in range(N_FILAS) if filas[i]["fecha_entrega"] and i not in usados]
    for i in rng.sample(cand, int(N_FILAS * 0.007)):
        f = date.fromisoformat(filas[i]["fecha_pedido"])
        filas[i]["fecha_entrega"] = (f - timedelta(days=rng.randint(1, 3))).isoformat()
        log.append((filas[i]["id_pedido"], "FECHA_INCONSISTENTE")); usados.add(i)

    # 6) Estado con variantes de escritura (~1.5 %)
    for i in elegir(int(N_FILAS * 0.015), usados):
        e = filas[i]["estado"]
        filas[i]["estado"] = rng.choice([e.title(), e.lower(), e + " "])
        log.append((filas[i]["id_pedido"], "ESTADO_FORMATO")); usados.add(i)

    rng.shuffle(filas)
    campos = list(filas[0])
    with open(OUT / "pedidos_diario.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=campos); w.writeheader(); w.writerows(filas)
    with open(OUT / "verificacion_inyecciones.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(["id_pedido", "tipo_problema"]); w.writerows(sorted(log))

    resumen = {}
    for _, t in log:
        resumen[t] = resumen.get(t, 0) + 1
    print(f"pedidos_diario.csv: {len(filas)} filas")
    for t, c in sorted(resumen.items()):
        print(f"  {t}: {c}")


if __name__ == "__main__":
    main()
