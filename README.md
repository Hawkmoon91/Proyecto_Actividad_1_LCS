[README.md](https://github.com/user-attachments/files/35642991/README.md)
# Actividad 1 Diseño y comparación de algoritmos para LCS

Asignatura: Diseño Avanzado de Algoritmos. Estudiante: Juan Parrales Amuedo.

El proyecto implementa recursión directa sin memorización (A), Hirschberg (B)
y programación dinámica tabular (C). Las tres versiones devuelven una LCS.
Cada ejecución realiza nuevas mediciones en tu equipo y genera su propio Excel.
No lee resultados precalculados ni una plantilla de resultados.

## Preparación inicial

Se necesita Python 3.10 o posterior. Dentro de `lcs_actividad`, instala una sola
vez la dependencia para crear Excel:

```console
python -m pip install -r requirements.txt
```

XlsxWriter se usa exclusivamente para crear el Excel y los gráficos. Los
algoritmos y la medición utilizan la biblioteca estándar de Python.

## Ejecutar las mediciones y abrir el Excel

```console
python main.py --abrir-excel
```

En Windows también puedes usar `py -3` en lugar de `python`.
El programa comprueba los algoritmos, genera las cadenas y mide las tres versiones.
Cada ejecución crea un archivo distinto en `resultados`:

```text
Resultados_LCS_AAAAMMDD_HHMMSS_microsegundos.xlsx
```

El Excel se actualiza **después de cada medición individual**, incluidas las
repeticiones de CPU y las pasadas de memoria. Primero muestra casos pendientes;
al terminar queda marcado como finalizado. La escritura está fuera de la región
de CPU medida. Mantén ese archivo cerrado en Excel mientras el programa lo actualiza.
`--abrir-excel` lo abre al terminar con la aplicación asociada a los archivos XLSX.

También puedes elegir el nombre o cambiar repeticiones y presupuesto de CPU:

```console
python main.py
python main.py --salida resultados/Mis_mediciones.xlsx
python main.py --repeticiones 5 --limite-cpu 2 --abrir-excel
```

`--salida` sustituye el archivo elegido si existe. Sin esa opción, los archivos
de ejecuciones anteriores se conservan. La consola muestra el avance y la ruta;
las tablas y gráficos de resultados se encuentran en Excel.

## Contenido del Excel generado

- **Pequenas:** compara A, B y C con cadenas de 2, 4, 6, 8 y 10 símbolos y tres gráficos.
- **Aleatorias:** tablas de CPU en ms, pico Python en KiB y RSS en MiB hasta 1000 símbolos, con tres gráficos.
- **Identicas:** las mismas medidas para los controles idénticos y otros tres gráficos.
- **Calculos:** resultados de cada pareja y resumen por tamaño, con mediana, mínimo, máximo, conversiones y estados.
- **Mediciones:** registros individuales de CPU, memoria, repeticiones y LCS obtenidas.
- **Datos:** parámetros, fecha, entorno, semillas y explicación del protocolo.

Los gráficos son nativos y editables. Su eje X usa longitudes numéricas reales.
El tiempo de las cadenas pequeñas e idénticas y la memoria adicional usan escala logarítmica,
indicada en el título. El RSS utiliza escala lineal desde cero. Cada versión
conserva su color en todos los gráficos.

Los cortes y datos pendientes no aparecen como ceros ni como tiempos finales.
Los gráficos de cadenas aleatorias muestran B y C. El RSS parcial de A se conserva
en la tabla, claramente identificado, y se excluye de las curvas de ejecuciones
completas. La memoria trazada de los casos que no terminan queda sin resultado.

## Experimentos

Se generan tres parejas distintas para cada tamaño y grupo, todas sobre `ACGT`:

- Pequeñas: longitudes 2, 4, 6, 8 y 10.
- Aleatorias: longitudes 10, 20, 50, 100, 250, 500 y 1000.
- Idénticas: longitudes 16, 64, 256, 512 y 1000, con `X = Y` en cada pareja.

En total son 51 parejas. Cada una tiene una semilla fija diferente, guardada en
la hoja Datos y en `datasets.json`, donde también se conservan las cadenas exactas.
Las tres parejas de un tamaño se comprueban para que no sean duplicadas.

Cada combinación de pareja y versión se mide en tres procesos independientes.
En cada proceso se repite el cálculo completo hasta acumular al menos 250 ms
de CPU. Se divide la CPU acumulada entre las invocaciones y se informa su mediana,
mínimo y máximo. Las repeticiones utilizan la misma pareja.

Después se resumen las tres parejas de cada tamaño. La tabla principal muestra
la mediana de sus tres tiempos medianos. Por ejemplo, si las parejas tardan
2, 4 y 18 ms, el resumen es 4 ms. El detalle de las tres sigue disponible en
Calculos. La columna «Completas A/B/C» muestra cuántas parejas completó cada
versión, sobre tres. Si A completa dos y B y C completan las tres, muestra 2/3/3.
Si una pareja no termina, no se presenta un tiempo completo para todo ese tamaño.

El RSS es el pico residente del proceso completo, incluido Python y los datos.
Se usa `PeakWorkingSetSize` en Windows y `ru_maxrss` en Unix, tomando el máximo
de los procesos de CPU. En el resumen por tamaño se conserva el mayor RSS
observado entre sus tres parejas. No equivale al espacio auxiliar abstracto del algoritmo.

El pico de asignaciones trazables se mide con `tracemalloc`, en otro proceso,
con una sola invocación. Las entradas se cargan antes de activar el trazado.
Su tiempo no participa en la comparación de CPU. Un MiB equivale a 1 048 576
bytes y un KiB a 1024 bytes. El resumen por tamaño muestra la mediana de los
tres picos trazados, uno por pareja.

A tiene aproximadamente un segundo de CPU por llamada, comprobado cada 4096
llamadas internas. Cuando se corta no se obtiene una solución; el tiempo hasta
el corte y el RSS parcial se conservan en las hojas de detalle. La pasada de
memoria de los casos que completan dispone de al menos diez segundos de CPU.
Existe además un límite externo de 60 segundos de reloj por proceso.

## Otras pruebas y archivos

```console
python main.py --solo-tests
python main.py --resolver ABCBDAB BDCABA --version B
```

`--resolver` solo calcula una LCS, sin medir CPU y memoria, y muestra la respuesta
en consola. No genera un Excel. Permite A, B y C. A no tiene presupuesto de CPU
en este modo y debe reservarse para cadenas pequeñas. `--solo-tests` tampoco
genera un informe.

- `lcs.py`: implementaciones de los algoritmos.
- `benchmark.py`: experimentos y medición en procesos separados.
- `excel_report.py`: construcción del Excel desde las mediciones obtenidas.
- `main.py`: entrada única del proyecto.
- `requirements.txt`: dependencia del generador de Excel.
- `test_lcs.py`: pruebas con oráculo independiente de fuerza bruta.
- `test_excel_report.py`: pruebas de tablas, unidades, gráficos y mediciones interrumpidas.
- `test_datasets.py`: comprueba los tamaños, la variedad de las parejas y su reproducción.
- `Memoria_Actividad_1_LCS.pdf`: memoria revisada que explica el funcionamiento.

Se incluye `resultados/Resultados_verificacion.xlsx` con una ejecución completa
de verificación. Sus mediciones respaldan el resumen del PDF. El entorno exacto
está en Datos. Cada vez que ejecutes el programa se generará otro Excel con
las mediciones de tu equipo; puedes usar ese archivo para tu entrega definitiva.

La base teórica principal son los tres temas facilitados. Para Hirschberg también
se consulta su artículo original de 1975, DOI 10.1145/360825.360861.

Para entregar la actividad, sube el contenido descomprimido a tu repositorio,
ejecuta las mediciones y añade el Excel generado. Entrega la memoria PDF y el
enlace al repositorio en la plataforma indicada en el enunciado.
