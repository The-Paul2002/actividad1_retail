# Actividad 1 · Análisis de ventas y propuestas de mejora en tiendas Retail de Movistar

Trabajo de la asignatura **Estadística Descriptiva e Inferencial para los Negocios** (Maestría en Inteligencia Artificial).
Equipo: Jorge Andrés García Ríos · Jaime Eduardo Bravo Calderón · Jorge Luis Blanco Lambruschini · Gerson Herrera Gallo · **Paul Andres Melo Ramos**.
Profesor: Plácido Manuel Arenas Fernández.

Este repositorio contiene el **código que reproduce todos los números** de la presentación, los **gráficos** y la **presentación PowerPoint** (versión revisada, con el diseño del equipo).

---

## Índice

1. [Qué pide la tarea](#1-qué-pide-la-tarea)
2. [Qué contiene el repositorio](#2-qué-contiene-el-repositorio)
3. [Requisitos](#3-requisitos)
4. [Pasos para ejecutarlo (paso a paso)](#4-pasos-para-ejecutarlo-paso-a-paso)
5. [Qué hace el script por dentro](#5-qué-hace-el-script-por-dentro)
6. [Interpretación de resultados](#6-interpretación-de-resultados)
7. [Revisión del avance del equipo](#7-revisión-del-avance-del-equipo)
8. [Valor añadido de esta versión](#8-valor-añadido-de-esta-versión)
9. [Limitaciones](#9-limitaciones)
10. [Glosario (explicado sin jerga)](#10-glosario-explicado-sin-jerga)

---

## 1. Qué pide la tarea

Los datos son el **histórico de ventas de 10 tiendas Retail entre 2021 y 2023** (55.793 compras, 20.000 clientes). Cada fila es **una compra**, no un cliente.

El enunciado pide cinco ejercicios:

| Ejercicio | Pregunta | Qué se espera |
|---|---|---|
| **1. Análisis exploratorio** | ¿Cómo son los clientes y qué compran? | Perfil sociodemográfico, pautas de compra, ingresos medios, dispersión y distribución. |
| **2. Campañas de marketing** | ¿Han funcionado las campañas de abril 2021, septiembre 2022 y febrero 2023? | Comparar esos meses con la media y la desviación típica de los meses sin campaña y con el mismo mes de otros años. Explicar cómo se demostraría el efecto y si conviene repetirlas. |
| **3. Perfiles de gasto** | ¿Qué variables separan a los clientes que más gastan? | Comparar perfiles, calcular probabilidades condicionadas (p. ej., P(compra > 600 € | nivel socioeconómico)) y analizar la fidelización por compra y por cliente. |
| **4. Patrones temporales** | ¿Hay más ventas en algunas épocas del año? | Evolución mensual 2021-2023, meses que destacan y el mismo gráfico separado por categoría. |
| **5. Propuestas** | ¿Qué acciones proponemos? | Para cada propuesta, qué datos recoger antes y después para valorar si funcionó. |

**Reglas del enunciado que hay que respetar:**
- No se piden contrastes de hipótesis ni modelos. Si una pregunta dice "cómo se podría demostrar", basta con explicar el análisis.
- Formato: presentación ejecutiva, con una idea por diapositiva y visual.
- El código es voluntario y no entra en la nota.

**Rúbrica:** descripción de datos y análisis descriptivo (30 %), comparación de meses con y sin campaña (30 %), perfiles de gasto y probabilidades condicionadas (30 %), patrones temporales y presentación (5 %) y planes de acción (5 %).

---

## 2. Qué contiene el repositorio

```
actividad1_retail/
├── README.md                 ← este documento
├── analisis_retail.py        ← script principal: calcula, grafica y construye la presentación
├── requirements.txt          ← librerías necesarias
├── .gitignore                ← evita subir datos y archivos temporales
├── data/
│   └── LEEME.txt             ← aquí va el CSV (no se sube a GitHub)
├── graficos/                 ← se genera al ejecutar el script (PNG)
└── salidas/
    └── Actividad1_Estadistica_Retail_Movistar_v2.pptx   ← presentación generada
```

---

## 3. Requisitos

- **Python 3.10 o superior** (en tu equipo ya hay Python 3.11).
- Las librerías del archivo `requirements.txt`: pandas, numpy, scipy, statsmodels, matplotlib y python-pptx.
- El archivo de datos **`historico_ventas_Retail.csv`**, que está en el aula virtual.

---

## 4. Pasos para ejecutarlo (paso a paso)

**Paso 1. Clonar o descargar el repositorio**

```bash
git clone https://github.com/The-Paul2002/actividad1_retail.git
cd actividad1_retail
```

Si no usas Git, descarga el ZIP desde GitHub y descomprímelo.

**Paso 2. Colocar el archivo de datos**

Copia `historico_ventas_Retail.csv` dentro de la carpeta `data/`. Debe quedar así:

```
actividad1_retail/data/historico_ventas_Retail.csv
```

Si lo guardas en otro lugar, no hace falta moverlo: basta con indicar la ruta al ejecutar (paso 4).

**Paso 3. Instalar las librerías**

```bash
python -m pip install -r requirements.txt
```

**Paso 4. Ejecutar el script**

```bash
python analisis_retail.py
```

O, si el CSV está en otra carpeta:

```bash
python analisis_retail.py --datos "C:\ruta\completa\historico_ventas_Retail.csv"
```

Verás algo así en la consola:

```
1/3 Leyendo datos y calculando indicadores...
    compras=55.793  clientes=20.000  ventas=21.178.964,10 €
    incremento de compras con campaña: +12,0 % (p=0,0003)
    efecto por tienda (compras): 4,5 % a 18,5 %
    escenario cita online: 176.508 € al año (ilustrativo)
2/3 Generando gráficos...
3/3 Construyendo la presentación...
Listo: 23 diapositivas en ...\salidas\Actividad1_Estadistica_Retail_Movistar_v2.pptx
```

**Paso 5. Revisar los resultados**

- Abre `salidas/Actividad1_Estadistica_Retail_Movistar_v2.pptx`.
- Los gráficos individuales están en `graficos/`.

**Problemas frecuentes**

| Mensaje | Solución |
|---|---|
| `No encuentro el archivo de datos` | Revisa la ruta del CSV o usa `--datos`. |
| `ModuleNotFoundError: No module named ...` | Ejecuta el paso 3 de nuevo. |
| `PermissionError` al guardar el PPTX | Cierra el PowerPoint si tienes abierto el archivo anterior. |

---

## 5. Qué hace el script por dentro

El archivo `analisis_retail.py` tiene cinco bloques. Cada uno empieza con un comentario que explica qué calcula y por qué.

| Bloque | Función | Qué produce |
|---|---|---|
| 1. Carga | `cargar_datos()` | Lee el CSV, convierte la fecha y marca los 3 meses con campaña. |
| 2. Cálculo | `calcular()` | Todos los indicadores: descriptivos, pruebas, regresiones, índices y escenarios. |
| 3. Gráficos | `grafico_*()` | Once PNG con la paleta del equipo. |
| 4. Presentación | `construir_presentacion()` | 23 diapositivas con los textos y cifras calculados. |
| 5. Principal | `main()` | Ejecuta los pasos en orden. |

**Idea clave:** el script no tiene cifras escritas a mano para el análisis. Todo se calcula desde el CSV. La revisión de las cifras del avance del equipo está en la sección 7; no forma parte de la presentación.

---

## 6. Interpretación de resultados

### 6.1 Clientes y ventas (Ejercicio 1)

- **20.000 clientes**, con **44 años** de media. La mitad central tiene entre 31 y 57 años.
- Cada cliente compra **2,8 veces** en tres años (de 1 a 6). El **18,4 %** solo compró una vez.
- **Teléfonos** aporta el **48,1 %** de las ventas con un ticket de 624 €. **Accesorios** es el **29,4 %** de las compras, pero solo el **8,3 %** del dinero (ticket de 108 €).
- La mediana del importe (**259 €**) describe mejor la compra típica que la media (**380 €**). La media sube por los teléfonos caros.

**Interpretación:** la base de clientes no tiene un perfil demográfico marcado. Lo que distingue a los clientes es **cómo compran**: con qué frecuencia y por qué canal.

### 6.2 Campañas de marketing (Ejercicio 2)

- En los 3 meses con campaña las compras son un **12 % superiores** a la media de los meses sin campaña (p < 0,001).
- El **importe medio** de la compra **no cambia** (373 € frente a 380 €; p = 0,12).
- Los ingresos extra estimados por campaña: **66 mil €** (abril 2021), **41 mil €** (septiembre 2022) y **65 mil €** (febrero 2023).
- La respuesta **varía por tienda**: de +4,5 % (Tienda_10) a +18,5 % (Tienda_4).

**Interpretación:** las campañas atraen **tráfico**, no aumentan el **importe**. Pero hay tres cautelas:
1. Solo hay **3 meses** con campaña. Con tan pocos datos, cualquier contraste es frágil.
2. **No hay tiendas de control**, así que lo que vemos es una asociación, no una prueba causal.
3. **Noviembre** sin campaña alcanza volúmenes parecidos. El calendario también influye.

**Cómo demostrar el efecto (respuesta al enunciado):** en la próxima campaña, elegir 5 tiendas al azar para la acción y 5 como control. Medir compras diarias antes, durante y después, y comparar la diferencia de cambios entre ambos grupos (diferencias en diferencias). Registrar también el coste de la campaña.

**¿Repetirlas?** Sí, pero como experimento y en meses valle (enero). En los picos (mayo, noviembre) las ventas ya son altas.

**Punto de equilibrio:** una campaña solo compensa si su coste queda por debajo del margen que genera el ingreso extra. Con un margen del 30 %, el coste máximo sería de unos 20 mil € para abril 2021. El margen real no está en los datos y debe sustituirse por el del negocio.

### 6.3 Qué separa el gasto (Ejercicio 3)

| Factor | Efecto observado | Lectura |
|---|---|---|
| **Cita online** | Ticket **+48 %** (480 € frente a 324 €) | El factor que más separa el importe. P(compra > 600 €) pasa de 11,4 % a 30,6 %. |
| **Nivel socioeconómico** | Alto **+27 %** frente a bajo | Significativo, pero explica menos del 1 % de la variación del importe. |
| **Fidelización** | Gasto total por cliente **+64 %** (1.386 € frente a 845 €) | Pero el **ticket por compra no cambia** (378 € frente a 381 €). |
| **Género, edad, tienda** | Sin diferencias relevantes | No son palancas de gasto en estos datos. |

**Diagramas de caja:** la presentación compara el importe por compra según cita online, nivel socioeconómico, género y tramo de edad (18-29, 30-44, 45-59, 60-70), con una tabla de media, mediana, cuartiles y P(compra > 600 €) de cada grupo. La caja sube con la cita online y con el nivel alto; con el género y la edad apenas cambia.

**Probabilidad condicionada (lo que pide el enunciado):**
- P(compra > 600 € | nivel alto) = **23,6 %**; P(compra > 600 € | nivel bajo) = **14,8 %**.
- P(compra > 600 € | con cita) = **30,6 %**; P(compra > 600 € | sin cita) = **11,4 %**.

**Fidelización: ¿la misma conclusión por compra y por cliente?** No.
- **Por compra**, no hay diferencia en el importe.
- **Por cliente**, el fidelizado compra **3,7 veces** frente a **2,2** y gasta mucho más en total.
- Conclusión: el fidelizado **no compra más caro, compra más veces**. Puede haber sesgo de selección (se inscriben los clientes que ya compraban más), así que el efecto real del programa requiere un grupo de control.

**Modelo de regresión (apoyo):** al controlar todos los factores a la vez, cita online, nivel socioeconómico y fidelización siguen apareciendo. Edad y género no. El R² es bajo (0,06 por compra): el importe depende sobre todo del producto elegido. Los factores orientan la oferta, pero no predicen cada compra.

### 6.4 Patrones temporales (Ejercicio 4)

- **Picos:** mayo (+8 %) y noviembre (+10 %) sobre la media mensual, sin contar campañas.
- **Valle:** enero (−7 %).
- **Por categoría:** en **teléfonos**, el pico de noviembre llega al **120 %** de su media mensual y el de mayo al **113 %**. Enero es el peor mes (91). En **paquetes de internet** el patrón es casi plano (entre 98 y 106), porque son cuotas anuales.
- **Sin tendencia:** 18.654, 18.391 y 18.748 compras en 2021, 2022 y 2023. No hay crecimiento en tres años.
- **Cuarto trimestre:** el **25,8 %** de los ingresos.

**Interpretación:** el calendario sí influye (ANOVA, p < 0,001), pero el negocio no crece. La oportunidad está en **subir enero** y **preparar stock y personal para mayo y noviembre**, sobre todo en teléfonos.

### 6.5 Propuestas (Ejercicio 5)

| # | Propuesta | Se apoya en | Cómo se mide |
|---|---|---|---|
| 1 | Campañas locales en enero, con 5 tiendas de control | +12 % de compras; enero es el valle | Diferencias en diferencias; retorno |
| 2 | Cita online con asesor para teléfonos e internet | +155 € por compra; ×2,7 compras > 600 € | Tiendas piloto frente a control |
| 3 | Fidelización orientada a la recompra | 18 % compra una sola vez; 3,7 frente a 2,2 compras | Tasa de recompra a 12 meses, con grupo de control |
| 4 | Stock y personal en mayo y noviembre; pack teléfono + accesorio | Teléfonos a 113 % y 120 %; accesorio de 108 € | Accesorios por teléfono; roturas de stock |
| 5 | Oferta por nivel: gama premium en alto, financiación en medio y bajo | Teléfono de 735 € (alto) frente a 545 € (bajo) | Ticket y mix por nivel |

**Escenario de cita online (valor añadido, ilustrativo):** si la proporción de compras con cita sube **10 puntos** en teléfonos e internet, el ingreso adicional sería de unos **177 mil € al año**. Es una estimación basada en asociaciones observadas, no en un experimento. Hay que medirla con tiendas piloto antes de escalar.

---

## 7. Revisión del avance del equipo

Se recalcularon desde el CSV las cifras principales de la presentación del equipo y **se confirmaron**.

| Cifra confirmada | Cómo se calcula |
|---|---|
| ✓ Volúmenes y ventas, ticket medio y mediana, peso de categorías | Sobre todas las compras. |
| ✓ Campañas (+12 %, t = 7,84) e ingresos extra | Meses con campaña frente a meses sin campaña. |
| ✓ Cita online, fidelización, índice mensual | Por compra y por cliente; el índice, sin los meses de campaña. |
| ✓ Regresión de ticket y de gasto por cliente | Mismos coeficientes, salvo redondeo de 0,01 €, y mismo R². |
| ✓ ANOVA: F = 11,12 | Compras de cada mes divididas entre los días del calendario, sin meses de campaña. |
| ✓ Compras por día: +7,76 con campaña, R² = 0,92 | Regresión sobre esa misma serie mensual, con campaña, mes y año. |
| ✓ Efecto por tienda: de −3,7 % a +24,0 % | Compras de cada tienda en cada campaña frente a su media sin campaña. |

La presentación muestra otros valores en dos casos porque usa otra definición, y la conclusión es la misma: **F = 11,25** se calcula con las compras de cada día, y el **efecto por tienda de +4,5 % a +18,5 %** promedia las tres campañas.

Nota sobre los datos: el CSV solo tiene compras entre los días 1 y 28 de cada mes.

**Otras observaciones sobre el avance:**
- Las pruebas estadísticas (t, ANOVA, regresión) van **más allá de lo pedido**. No es un error, pero el enunciado dice que basta con describir. Recomendación: dejar el núcleo descriptivo en la parte principal y las pruebas como anexo.
- Con solo 3 meses de campaña, los p-valores son orientativos.

---

## 8. Valor añadido de esta versión

1. **Verificación de cifras** recalculadas desde el CSV (sección 7).
2. **Mapa de calor categoría × mes** (ejercicio 4): otra forma de ver el gráfico por categoría del avance.
   Además, **diagramas de caja y medidas por perfil**, incluidos los tramos de edad (ejercicio 3).
3. **Efecto de campaña por tienda:** permite elegir tiendas piloto y de control.
4. **Punto de equilibrio de las campañas:** coste máximo rentable según el margen (con márgenes supuestos).
5. **Valor por frecuencia de compra:** los clientes de 4-6 compras son el 28 % de los clientes y generan el 44 % de los ingresos.
6. **Escenario de cita online** (ilustrativo): cuantifica la propuesta 2.
7. **Notas metodológicas y limitaciones** en el anexo.

---

## 9. Limitaciones

- **No hay costes ni márgenes**: el punto de equilibrio usa márgenes supuestos.
- **Solo 3 meses de campaña** y sin grupo de control: los efectos son asociaciones.
- **La cita online y la fidelización no son asignadas al azar**: puede haber variables ocultas (por ejemplo, clientes que ya compraban más).
- **Un tercio de los clientes no tiene género registrado**, lo que limita cualquier análisis por sexo.
- **Los datos son de 2021-2023**: el comportamiento actual puede ser distinto.

---

## 10. Glosario (explicado sin jerga)

| Término | Qué significa |
|---|---|
| **Compra / cliente** | Una compra es una fila del archivo. Un cliente agrupa todas sus compras. |
| **Media** | Promedio. Se ve afectada por los valores muy altos. |
| **Mediana** | El valor del medio cuando ordenas todos los datos. Resiste bien los valores extremos. |
| **Desviación típica** | Cuánto se alejan los datos de la media, en las mismas unidades que los datos. |
| **Coeficiente de variación (CV)** | Desviación típica dividida por la media, en %. Permite comparar dispersión entre cosas distintas. |
| **Rango intercuartílico (Q1–Q3)** | El rango donde está la mitad central de los datos. |
| **Asimetría** | Si la cola de los datos se alarga hacia un lado. Positiva = cola hacia valores altos. |
| **p-valor** | Probabilidad de ver un resultado así si en realidad no hubiera diferencia. Si es menor que 0,05, se considera "significativo". |
| **t de Welch** | Prueba que compara dos medias (por ejemplo, meses con y sin campaña). |
| **ANOVA** | Prueba que compara la media de **varios** grupos a la vez (por ejemplo, los meses del año). |
| **η² (eta cuadrado)** | Qué porcentaje de la variación del importe explica un factor. Pequeño = poca influencia. |
| **d de Cohen** | Tamaño del efecto: cuántas desviaciones típicas separan dos medias. 0,2 pequeño, 0,5 medio, 0,8 grande. |
| **Probabilidad condicionada** | Probabilidad de algo **sabiendo** otra cosa. Ejemplo: P(compra > 600 € \| con cita) = 30,6 %. |
| **Regresión lineal** | Modelo que estima cuánto cambia el resultado (p. ej., el importe) al cambiar un factor, manteniendo los demás fijos. |
| **R²** | Porcentaje de la variación explicada por el modelo. Cerca de 0 = explica poco; cerca de 1 = explica casi todo. |
| **Índice (100 = media)** | Escala donde 100 es el promedio. 110 = un 10 % por encima; 90 = un 10 % por debajo. |
| **Grupo de control** | Un grupo que **no** recibe la acción, para comparar. Es lo que permite afirmar causalidad. |
| **Diferencias en diferencias** | Compara cuánto cambia el grupo con acción frente a cuánto cambia el de control. |
| **Asociación vs causalidad** | Que dos cosas vayan juntas no significa que una cause la otra. |

---

*Análisis reproducible: todas las cifras se calculan en `analisis_retail.py` a partir del CSV original.*
