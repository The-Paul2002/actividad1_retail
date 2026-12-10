<div align="center">

# Análisis de Ventas Retail · Movistar

**Patrones de consumo y propuestas de mejora a partir de 55.793 compras (2021–2023)**

Maestría en Inteligencia Artificial · Estadística Descriptiva e Inferencial para los Negocios

![Python](https://img.shields.io/badge/Python-3.10%2B-13294B?logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-an%C3%A1lisis-1A7FD4?logo=pandas&logoColor=white)
![SciPy](https://img.shields.io/badge/SciPy-estad%C3%ADstica-1A7FD4?logo=scipy&logoColor=white)
![Matplotlib](https://img.shields.io/badge/Matplotlib-visualizaci%C3%B3n-1A7FD4)

[**Presentación**](salidas/Actividad1_Estadistica_Retail_Movistar_v2.pptx) &nbsp;·&nbsp;
[**Resultados**](#resultados-principales) &nbsp;·&nbsp;
[**Cómo ejecutarlo**](#cómo-ejecutarlo)

</div>

---

## Equipo

| N.º | Integrante |
|:---:|:---|
| 1 | Jorge Andrés García Ríos |
| 2 | Jaime Eduardo Bravo Calderón |
| 3 | Jorge Luis Blanco Lambruschini |
| 4 | Gerson Herrera Gallo |
| 5 | Paul Andres Melo Ramos · [@The-Paul2002](https://github.com/The-Paul2002) |

**Docente:** Plácido Manuel Arenas Fernández

---

## Sobre el proyecto

Análisis descriptivo y de probabilidad del histórico de ventas de las tiendas Retail de Movistar. El repositorio incluye el código en Python, los gráficos y la presentación final.

| Compras | Clientes | Tiendas | Productos | Ventas | Periodo |
|:---:|:---:|:---:|:---:|:---:|:---:|
| 55.793 | 20.000 | 10 | 66 | 21,18 M€ | 2021–2023 |

## Resultados principales

| Pregunta de negocio | Respuesta |
|:---|:---|
| **¿Qué se vende?** | Teléfonos e internet generan el **80 %** de las ventas. |
| **¿Funcionaron las campañas?** | Atraen tráfico: **+12 % de compras**. El importe medio no cambia. |
| **¿Quién gasta más?** | Quien pide **cita online** (+48 % por compra) y el nivel socioeconómico alto (+27 % frente al bajo). |
| **¿Sirve la fidelización?** | El cliente fidelizado no compra más caro, **compra más veces** (3,7 frente a 2,2). |
| **¿Cuándo se vende más?** | Picos en **mayo y noviembre**, valle en **enero**. Sin crecimiento en tres años. |

---

## Análisis

### 1. Clientes y ventas

- Edad media de **44 años**; la mitad central tiene entre 31 y 57.
- Cada cliente compra **2,8 veces** en tres años. El **18,4 %** compró una sola vez.
- **Teléfonos** aporta el **48,1 %** de las ventas. **Accesorios** supone el **29,4 %** de las compras, pero solo el **8,3 %** del dinero.
- La mediana (**259 €**) describe mejor la compra típica que la media (**380 €**), elevada por los teléfonos caros.

### 2. Campañas de marketing

![Compras por mes, con los meses de campaña resaltados](graficos/campanas.png)

| Campaña | Compras frente a la media sin campaña | Ingreso extra estimado |
|:---|:---:|:---:|
| Abril 2021 | +14,2 % | 66 mil € |
| Septiembre 2022 | +10,3 % | 41 mil € |
| Febrero 2023 | +11,4 % | 65 mil € |

- **Cautelas:** solo hay tres meses con campaña, no hay tiendas de control y noviembre alcanza volúmenes parecidos sin campaña.
- **Cómo demostrar el efecto:** lanzar la próxima campaña en 5 tiendas elegidas al azar, usar las otras 5 como control y comparar la evolución de ambos grupos (diferencias en diferencias).
- **¿Conviene repetirlas?** Sí, como experimento medido y en meses valle. Con un margen supuesto del 30 %, una campaña como la de abril 2021 se paga si cuesta menos de unos 20 mil €.

### 3. Perfiles de gasto

![Diagramas de caja del importe por compra según perfil de cliente](graficos/cajas_perfiles.png)

| Factor | Efecto observado | Lectura |
|:---|:---|:---|
| **Cita online** | 480 € frente a 324 € por compra | Es el factor que más separa el importe. |
| **Nivel socioeconómico** | Alto: +27 % frente a bajo | Diferencia real, pero explica menos del 1 % de la variación. |
| **Fidelización** | 1.386 € frente a 845 € por cliente | Cambia la frecuencia, no el importe por compra. |
| **Género, edad, tienda** | Sin diferencias relevantes | No son palancas de gasto. |

**Probabilidad de que una compra supere los 600 €**

| Con cita online | Sin cita online | Nivel alto | Nivel bajo |
|:---:|:---:|:---:|:---:|
| **30,6 %** | 11,4 % | **23,6 %** | 14,8 % |

### 4. Estacionalidad

![Mapa de calor del índice de compras por categoría y mes](graficos/mapa_calor.png)

- Sin contar las campañas, **mayo** (+8 %) y **noviembre** (+10 %) superan la media; **enero** queda un 7 % por debajo.
- **Teléfonos** concentra el pico (índice 120 en noviembre). Los **paquetes de internet** apenas varían a lo largo del año.
- No hay tendencia: 18.654, 18.391 y 18.748 compras en 2021, 2022 y 2023.

### 5. Propuestas

| # | Propuesta | Se apoya en | Cómo se mide |
|:---:|:---|:---|:---|
| 1 | Campañas locales en enero, con tiendas de control | +12 % de compras; enero es el valle | Diferencias en diferencias y retorno |
| 2 | Cita online con asesor para teléfonos e internet | 2,7 veces más compras de más de 600 € | Tiendas piloto frente a control |
| 3 | Fidelización orientada a la recompra | El 18 % compra una sola vez | Tasa de recompra a 12 meses |
| 4 | Stock y personal para mayo y noviembre; pack teléfono + accesorio | Picos de teléfonos en esos meses | Accesorios por teléfono y roturas de stock |
| 5 | Oferta por nivel: gama premium en alto, financiación en medio y bajo | Teléfono de 735 € (alto) frente a 545 € (bajo) | Importe y mezcla de productos por nivel |

> **Escenario ilustrativo:** subir 10 puntos las compras con cita en teléfonos e internet supondría unos **177 mil € al año**. Es una estimación a partir de asociaciones observadas, no un efecto demostrado.

---

## Cómo ejecutarlo

**Requisitos:** Python 3.10 o superior y el archivo `historico_ventas_Retail.csv` (material del curso, no incluido en el repositorio).

```bash
git clone https://github.com/The-Paul2002/actividad1_retail.git
cd actividad1_retail
python -m pip install -r requirements.txt
```

Copia el CSV en la carpeta `data/` y ejecuta:

```bash
python analisis_retail.py
```

Si el archivo está en otra ubicación:

```bash
python analisis_retail.py --datos "ruta/al/historico_ventas_Retail.csv"
```

El script calcula los indicadores, genera los gráficos en `graficos/` y construye la presentación en `salidas/`.

<details>
<summary><strong>Problemas frecuentes</strong></summary>

| Mensaje | Solución |
|:---|:---|
| `No encuentro el archivo de datos` | Revisa la ruta del CSV o usa `--datos`. |
| `ModuleNotFoundError` | Vuelve a instalar las librerías de `requirements.txt`. |
| `PermissionError` al guardar la presentación | Cierra el archivo en PowerPoint y ejecuta de nuevo. |

</details>

## Estructura del repositorio

```text
actividad1_retail/
├── analisis_retail.py     # Cálculos, gráficos y presentación
├── requirements.txt       # Librerías necesarias
├── data/                  # Aquí va el CSV (no se sube a GitHub)
├── graficos/              # Gráficos en PNG
└── salidas/               # Presentación final (.pptx)
```

| Función | Qué hace |
|:---|:---|
| `cargar_datos()` | Lee el CSV, prepara las fechas y marca los meses con campaña. |
| `calcular()` | Obtiene descriptivos, probabilidades, pruebas, índices y escenarios. |
| `grafico_*()` | Genera los gráficos. |
| `construir_presentacion()` | Arma las 23 diapositivas con las cifras calculadas. |

---

## Metodología y limitaciones

**Metodología**

- Dos unidades de análisis: la **compra** (qué se vende) y el **cliente** (quién compra y cuánto gasta).
- Los índices mensuales excluyen los tres meses de campaña.
- El efecto por tienda (+4,5 % a +18,5 %) es el promedio de las tres campañas.
- Las pruebas estadísticas y las regresiones son un apoyo; las conclusiones son descriptivas.

**Limitaciones**

- No hay datos de costes ni márgenes.
- Con tres meses de campaña y sin grupo de control, los efectos son asociaciones.
- La cita online y la fidelización no se asignan al azar.
- Un tercio de los clientes no tiene género registrado.
- El archivo solo contiene compras entre los días 1 y 28 de cada mes.

<details>
<summary><strong>Glosario</strong></summary>

| Término | Qué significa |
|:---|:---|
| **Media** | Promedio. Se ve afectada por los valores muy altos. |
| **Mediana** | El valor central al ordenar los datos. Resiste bien los extremos. |
| **Desviación típica** | Cuánto se alejan los datos de la media. |
| **Coeficiente de variación** | Desviación típica dividida por la media, en porcentaje. |
| **Rango intercuartílico** | Intervalo que contiene la mitad central de los datos. |
| **Probabilidad condicionada** | Probabilidad de algo sabiendo otra cosa. Ejemplo: P(compra > 600 € \| con cita). |
| **p-valor** | Probabilidad de ver un resultado así si no hubiera diferencia real. |
| **t de Welch** | Prueba que compara dos medias. |
| **ANOVA** | Prueba que compara las medias de varios grupos. |
| **Regresión lineal** | Modelo que estima el efecto de un factor manteniendo fijos los demás. |
| **Índice (100 = media)** | 110 es un 10 % por encima del promedio; 90, un 10 % por debajo. |
| **Grupo de control** | Grupo que no recibe la acción y sirve de comparación. |

</details>

## Uso de inteligencia artificial

La declaración de uso de inteligencia artificial y sus referencias se encuentran en la última diapositiva de la [presentación](salidas/Actividad1_Estadistica_Retail_Movistar_v2.pptx).
