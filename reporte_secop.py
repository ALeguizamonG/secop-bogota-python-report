"""
Reporte automático de contratación pública - Bogotá (SECOP II, 2025)
Genera un Excel con KPIs, tablas y gráficos a partir de SQL Server.
"""
import warnings
import numpy as np
import pandas as pd
import pyodbc
import matplotlib.pyplot as plt

warnings.filterwarnings("ignore", category=UserWarning)


def cargar_datos():
    """Conecta a SQL Server y trae los contratos de Bogotá."""
    # tu conexión, el read_sql y la conversión de fechas
    conexion = pyodbc.connect(
    "DRIVER={ODBC Driver 17 for SQL Server};"
    "SERVER=ALFONSO;"
    "DATABASE=SECOP_Bogota;"
    "Trusted_Connection=yes;"
    )
    print("Conexión exitosa")
    df = pd.read_sql("SELECT * FROM Contratos WHERE jurisdiccion = 'Bogotá'", conexion)
    df["fecha_de_firma"] = pd.to_datetime(df["fecha_de_firma"], errors="coerce")
    df["fecha_de_inicio_del_contrato"] = pd.to_datetime(df["fecha_de_inicio_del_contrato"], errors="coerce")
    df["fecha_de_fin_del_contrato"] = pd.to_datetime(df["fecha_de_fin_del_contrato"], errors="coerce")
    return df


def preparar_datos(df):
    """Agrega las columnas calculadas: grupo_competencia y duracion."""
    # tu np.select y la columna duracion
    modalidad = df["modalidad_de_contratacion"].str.lower()
    condiciones = [
    # 1. con competencia: licitación, selección, mínima cuantía, concurso de méritos
    (modalidad.str.contains("licitaci"))|(modalidad.str.contains("selecci"))|(modalidad.str.contains("nima cuant"))|(modalidad.str.contains("concurso de m")),
    # 2. sin competencia: directa
    (modalidad.str.contains("directa")),
    # 3. régimen especial: especial
    (modalidad.str.contains("especial"))
    ]   
    resultados = ["Con competencia", "Sin competencia", "Régimen especial"]
    df["grupo_competencia"] = np.select(condiciones, resultados, default="Revisar")
    df["grupo_competencia"].value_counts()
    df["duracion"] = (df["fecha_de_fin_del_contrato"] - df["fecha_de_inicio_del_contrato"]).dt.days
    return df


def calcular_tablas(df):
    """Calcula las tablas del reporte."""
    # tus tablas: resumen, por_mes y tabla_kpis
    resumen = df.groupby("grupo_competencia").agg(
    contratos=("id_contrato", "count"),
    valor_total=("valor_del_contrato", "sum"),
    )
    resumen["pct_contratos"] = resumen["contratos"]*100/resumen["contratos"].sum()
    resumen["pct_contratos"] = resumen["pct_contratos"].round(1)
    resumen["pct_valor"] = resumen["valor_total"]*100/resumen["valor_total"].sum()
    resumen["pct_valor"] = resumen["pct_valor"].round(1)
    resumen["valor_billones"] = (resumen["valor_total"] / 1e12).round(2)
    por_mes = df.groupby(df["fecha_de_firma"].dt.month).size()
    por_mes = por_mes.rename("contratos")
    umbral = df["valor_del_contrato"].quantile(0.99)
    kpis = {
    "Total de contratos": len(df),
    "Valor total (billones COP)": round(df["valor_del_contrato"].sum() / 1e12, 2),
    "Duración mediana (días)":df[df["duracion"] >= 0]["duracion"].median(),
    "% que cruza la vigencia":((df["fecha_de_fin_del_contrato"] > "2025-12-31").mean()*100).round(1),
    "% con prórroga":((df["dias_adicionados"] > 0).mean()*100).round(1),
    "% del valor en el top 1 %":(df["valor_del_contrato"][df["valor_del_contrato"] >= umbral].sum()*100/df["valor_del_contrato"].sum()).round(1)
    }
    tabla_kpis = pd.DataFrame(list(kpis.items()), columns=["Indicador", "Valor"])
    return tabla_kpis, resumen, por_mes


def generar_graficos(resumen, por_mes):
    """Guarda los gráficos como PNG."""
    # tus dos gráficos, con savefig y plt.close()
    fig, ax = plt.subplots(figsize=(10, 5))
    ax.bar(por_mes.index, por_mes.values)   # ajusta el nombre de la columna si es distinto
    ax.set_title("Contratos firmados por mes – Bogotá 2025")
    ax.set_xlabel("Mes")
    ax.set_ylabel("Número de contratos")
    ax.set_xticks(range(1, 13))
    ax.set_xticklabels(["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"])
    plt.tight_layout()
    plt.savefig("grafico_meses.png", dpi=150)
    plt.close()
    ax = resumen[["pct_contratos", "pct_valor"]].plot(kind="bar", figsize=(8, 5))
    ax.set_title("% de contratos - % del valor por grupo de competencia")
    ax.set_xlabel("Grupo de competencia")
    plt.xticks(rotation=0)
    ax.set_ylabel("Porcentaje (%)")
    ax.legend(["% de contratos", "% del valor"])
    plt.tight_layout()
    plt.savefig("grafico_competencia.png", dpi=150)
    plt.close()


def exportar_excel(tabla_kpis, resumen, por_mes):
    """Escribe el reporte en Excel."""
    with pd.ExcelWriter("reporte_secop_bogota.xlsx") as writer:
        tabla_kpis.to_excel(writer, sheet_name="KPIs", index=False)
        resumen.drop(columns="valor_total").round(1).to_excel(writer, sheet_name="Competencia")
        por_mes.to_excel(writer, sheet_name="Meses")


if __name__ == "__main__":
    df = cargar_datos()
    df = preparar_datos(df)
    tabla_kpis, resumen, por_mes = calcular_tablas(df)
    generar_graficos(resumen, por_mes)
    exportar_excel(tabla_kpis, resumen, por_mes)
    print("Reporte generado: reporte_secop_bogota.xlsx")