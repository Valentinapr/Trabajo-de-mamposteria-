# Paso a paso de las hojas Demanda, Capacidad y DiagInteM14 (muro M14), con correcciones

Grupo G-06 · Mampostería Estructural 2026-2S

Este documento describe, en el orden del Excel de Sarmiento (`EXCEL TERMINADO-SARMIENTO.xlsx`), cómo se obtienen las solicitaciones y la capacidad del muro M14. En cada paso se indica qué habría que corregir y cómo quedaría el resultado.

En cada tabla hay hasta tres columnas de valores:

- **Sarmiento**: valor del Excel de Sarmiento (R = 3,5; incluye su torsión accidental).
- **Nuestro Excel**: el mismo cálculo copiado en `Trabajo Mampostería Estructural G-06 (corregido) (3).xlsx`, enlazado a nuestras hojas, con R = 3,15 y sin torsión.
- **Corregido**: el valor que resulta al aplicar la corrección propuesta. Estas correcciones **no** están en el Excel; están solo aquí para que el grupo decida.

Unidades: kN, m, kN·m y MPa, salvo que se indique otra cosa. Las referencias a la norma son de la NSR-10, Título D.

**Versión.** Los valores de "Nuestro Excel" salen de `(corregido) (3)`, que tiene barra N.º 5 y Fv = 1,55, igual que la memoria. Frente a la versión anterior, hecha con `(corregido) (2)` (barra N.º 4, Fv = 1,56), las fuerzas sísmicas de M14 bajan entre 0,3 y 0,7 % y ninguna conclusión cambia: la flexión con 0,9D + E sigue sin cumplir con el método de Sarmiento (Mu/φMn = 1,025), el cortante sigue sin cumplir con la regla Vu ≥ φVm, y la propuesta N.º 4 @ 0,40 m sigue cumpliendo.

---

## 0. Qué se copió y cómo se enlazó

Se agregaron cuatro hojas a nuestro Excel: **Demanda**, **Capacidad**, **DiagInteM14** y **Rebar**. Rebar es solo la tabla de barras (NSR-10, Tabla C.3.5.3-2); se copió porque DiagInteM14 la consulta con `BUSCARV` para el diámetro y el área de las barras. No se copió la hoja ExcenAcc, que es la torsión accidental.

Las fórmulas se dejaron igual y solo se cambiaron las referencias a las hojas de Sarmiento por las nuestras:

| En el Excel de Sarmiento | En nuestro Excel | Comentario |
|---|---|---|
| `'MurosE-Rigi'!` fila *n* (n ≥ 10) | `'MurosEst-Rigi'!` fila *n − 1* | Nuestra hoja no tiene la fila de R0, así que todo queda una fila más arriba (M1 del apto 1: fila 33 → fila 32). |
| `'MurosE-Rigi'!C9` (R0 = 3,5) | `Capacidad!F19 = 1*0,9*1*3,5 = 3,15` | Es el único cambio de cálculo autorizado: R = ϕa·ϕp·ϕr·R0 (memoria, ec. 2). |
| `'Pi-FHE'!L104:Q120` (Fx y Vx por nivel) | `'CargaAxial-FHE'!L104:Q120` | Las celdas coinciden. |
| `'Pi-FHE'!P..Y` (carga axial acumulada por piso) | Fórmula de Sarmiento escrita en Demanda!N80:O84 usando `'CargaAxial-FHE'!F53, G53, J53, K53, P53, Q53, I14` | Nuestra hoja solo tiene el acumulado en la base (P, Q). Las cargas por piso se arman con la misma fórmula de Sarmiento: P_piso k = F + (5 − k)·J (D) y G + (5 − k)·K (L). |
| `ExcenAcc!P75:R80` (Vtor, Mtor) | 0 | La torsión está pendiente (ajuste A-5). Hay una nota en Demanda!P80. |
| `'Unidad-f´m'!H59` (f′m) | igual | Se creó el nombre `fma.` = `'Unidad-f´m'!$H$59`. |
| `'DiagInteM14 '!H3` (fy) | `DiagInteM14!H3` | Se creó el nombre `fy.` y se quitó el espacio final del nombre de la hoja. |

Los datos de entrada de M14 son iguales en los dos Excel: lw = 5,65 m, te (carga axial) = 87,45 mm, t = 120 mm, h′ = 2,40 m, f′m = 11,507 MPa. Por eso el diagrama de interacción da exactamente los mismos puntos. Las rigideces relativas de M14 (kj/Σki) también coinciden con las de Sarmiento hasta la quinta cifra, porque los dos Excel usan barra N.º 5 (`MurosEst-Rigi!C16 = 5`). Lo que cambia son las fuerzas: nuestro FHE (Vs = 6500,55 kN frente a 6359,89 kN, por Fv = 1,55 y nuestro peso), R = 3,15 y la ausencia de torsión.

**Coherencia con la memoria.** El Excel `(corregido) (3)` coincide con la memoria (main (19).pdf): barra N.º 5, Fv = 1,55, K = 87 010 kN/m en Y y deriva en Y de 0,486 % en el piso 5 (`Def.Met.Prof!I18`), que cumple el 0,5 %. Si se cambia algún dato de entrada, las hojas nuevas se recalculan solas, salvo T141 y T148 de DiagInteM14 (ver paso G-5).

---

## 1. Hoja Demanda: solicitaciones sísmicas por muro y por piso

### D-1. Clasificación de los muros por dirección

**Cómo lo hace Sarmiento.** La tabla tiene los 60 muros (4 apartamentos × 15). Cada fórmula decide la dirección con `VALOR(SUSTITUIR(B12;"M";""))<=8,1`: los muros M1 a M8 (y M8.1) trabajan en Y, y M9 a M15 en X.

**Corrección.** El criterio da bien en nuestro Excel porque nuestros muros se llaman M8 (no M8.1). Hay un riesgo: `VALOR("8.1")` puede fallar o devolver una fecha en un Excel configurado en español, con coma decimal. Si algún día se renombra un muro con punto decimal, conviene agregar una columna con la dirección ("X"/"Y") y usarla en las fórmulas. **Resultado:** no cambia ningún número.

### D-2. Fuerzas por nivel del FHE

**Cómo lo hace Sarmiento.** En la fila 10 trae del FHE la fuerza de cada nivel Fi y el cortante de piso Vx, en Y y en X.

| Nivel | hi (m) | Fi Sarmiento | Fi nuestro | Vx Sarmiento | Vx nuestro |
|---|---|---|---|---|---|
| 5 | 12,5 | 1837,42 | 1874,89 | 1837,42 | 1874,89 |
| 4 | 10,0 | 1808,99 | 1850,27 | 3646,41 | 3725,16 |
| 3 | 7,5 | 1356,74 | 1387,70 | 5003,15 | 5112,86 |
| 2 | 5,0 | 904,49 | 925,13 | 5907,65 | 6037,99 |
| 1 | 2,5 | 452,25 | 462,57 | 6359,89 | 6500,55 |

Son iguales en X y en Y porque S_a y k son iguales en las dos direcciones. **Corrección:** ninguna.

### D-3. Reparto de la fuerza de cada nivel según la rigidez

**Cómo lo hace Sarmiento.** Para cada piso toma la rigidez de cada muro calculada como voladizo de altura igual a la del nivel (columnas S a W de MurosE-Rigi: k a 2,5 m para el piso 1 … k a 12,5 m para el piso 5). Luego calcula:

- kj/Σki, con Σki sumado solo sobre los muros de la misma dirección (filas 72 y 73);
- Fj = (kj/Σki)·Fi, la parte de la fuerza del nivel que toma el muro;
- Vi = (kj/Σki)·Vx, el cortante del muro en el piso;
- Mi = Σ Fj·(hj − hi), el momento con las fuerzas Fj de los niveles de arriba.

Para M14 (dirección X, apto 2, fila 40):

| Piso | kj/Σki Sarmiento | kj/Σki nuestro | Fj nuestro | Vi Sarmiento | Vi nuestro | Mi Sarmiento | Mi nuestro |
|---|---|---|---|---|---|---|---|
| 5 (h = 12,5) | 0,16611 | 0,16611 | 311,44 | 305,22 | 311,44 | 0 | 0 |
| 4 (h = 10,0) | 0,16352 | 0,16352 | 302,55 | 596,26 | 609,14 | 763,05 | 778,61 |
| 3 (h = 7,5) | 0,15852 | 0,15852 | 219,98 | 793,10 | 810,49 | 2265,62 | 2313,61 |
| 2 (h = 5,0) | 0,14750 | 0,14750 | 136,45 | 871,36 | 890,58 | 4305,86 | 4398,55 |
| 1 (h = 2,5) | 0,11980 | 0,11980 | 55,41 | 761,89 | 778,74 | 6679,63 | 6824,63 |
| Base (h = 0) | — | — | — | 761,89 | 778,74 | 9188,84 | 9389,25 |

**Corrección 1: equilibrio del muro.** El cortante y el momento salen de fuerzas distintas. El cortante en la base es 0,11980 × 6500,55 = 778,74 kN, pero las fuerzas Fj con las que se calcula el momento suman 311,44 + 302,55 + 219,98 + 136,45 + 55,41 = 1025,85 kN. Un muro aislado no puede tener 778,74 kN de cortante en la base y, a la vez, un momento producido por 1025,85 kN de fuerzas laterales.

La corrección propuesta conserva el reparto del cortante por piso de Sarmiento y saca el momento integrando ese mismo cortante en la altura: M en la base del piso i = Σ (V de los pisos de arriba e incluido el i) × 2,5 m. Las fuerzas que recibe el muro en cada nivel salen como diferencia de cortantes: 311,44; 297,69; 201,36; 80,09 y −111,84 kN. La fuerza negativa en el nivel 1 es normal en sistemas con muros de rigidez distinta: el diafragma redistribuye fuerza entre muros largos (que trabajan más a cortante) y muros esbeltos.

| Sección | M Sarmiento (método original, nuestros datos) | M corregido |
|---|---|---|
| Base del piso 5 (h = 10,0) | 778,61 | 778,61 |
| Base del piso 4 (h = 7,5) | 2313,61 | 2301,40 |
| Base del piso 3 (h = 5,0) | 4398,55 | 4327,70 |
| Base del piso 2 (h = 2,5) | 6824,63 | 6554,10 |
| Base del piso 1 (h = 0) | 9389,25 | **8501,00** |

Como alternativa se podría usar un único cociente kj/Σki (el de 12,5 m) en todos los niveles, igual que en el modelo de derivas, que trata la estructura como un solo voladizo. El cortante en la base quedaría en 1079,83 kN y el momento en 9655,94 kN·m. Con ese valor, Vu = 342,8 kN supera el máximo φVn,máx = 331,9 kN de la Tabla D.5.8-3 con b = te, así que no se propone salvo que se aumente Amv (ver C-6).

**Corrección 2: qué momento acompaña a cada cortante.** En la tabla de Sarmiento, la fila "Piso i" junta el cortante del piso i con el momento en la losa de **arriba** del piso (h = hi). La sección crítica de cada piso es la de **abajo**, donde el momento es mayor y el cortante es el mismo. Para el diseño, cada piso debe usar Vi con el momento en hi−1, que es el de la tabla de la Corrección 1. En la base coincide con lo que ya usa Sarmiento (fila "Base"). En los demás pisos, Sarmiento subestima el momento: por ejemplo, para el piso 2 usa 4398,55 kN·m cuando le corresponde 6554,10 kN·m.

### D-4. Resumen de solicitaciones de M14 (tabla G77:O85)

**Cómo lo hace Sarmiento.** Arma la tabla Vi, Vtor, Vi final, Mi, Mtor, Mi final y Pi (D y L) por piso. Vtor y Mtor vienen de su hoja ExcenAcc. Pi viene de la hoja de cargas: los pisos 5 a 2 salen de la fila 53 (M14 del apto 2) y el piso 1 sale de la fila 38 (M14 del apto 1).

| Piso | Vi final Sarmiento | Vi nuestro | Mi final Sarmiento | Mi nuestro | Pi,D Sarmiento | Pi,D nuestro | Pi,L (ambos) |
|---|---|---|---|---|---|---|---|
| 5 | 310,30 | 311,44 | 0 | 0 | 20,07 | 20,71 | 8,42 |
| 4 | 606,11 | 609,14 | 775,76 | 778,61 | 74,11 | 75,59 | 16,85 |
| 3 | 806,21 | 810,49 | 2302,94 | 2313,61 | 128,14 | 130,48 | 25,27 |
| 2 | 886,26 | 890,58 | 4375,95 | 4398,55 | 182,17 | 185,36 | 33,70 |
| 1 | 777,37 | 778,74 | 6786,97 | 6824,63 | 275,00 | 279,01 | 42,12 |
| Base | 777,37 | 778,74 | 9337,47 | 9389,25 | 275,00 | 279,01 | 42,12 |

**Correcciones.**

1. **Torsión.** En nuestro Excel Vtor = Mtor = 0 hasta que se haga la hoja de torsión. Cuando esté lista se escribe en Demanda!I80:I85 y L80:L85. En el Excel de Sarmiento la torsión suma entre 5 y 15 kN al cortante (alrededor del 2 %).
2. **Mezcla de apartamentos en Pi.** Sarmiento usa M14 del apto 2 para los pisos 5 a 2 y M14 del apto 1 para el piso 1. Las cargas de los dos son iguales (Aaf = 4,68 m²), así que no cambia el número. En nuestro Excel se usó la fila 53 (apto 2) en todos los pisos, para que corresponda con el muro de la fila 40 de Demanda.
3. **Pi en cada sección.** La acumulación de Sarmiento (P = F + (5 − k)·J) da la carga en la parte alta de cada piso; no incluye el peso del muro del propio piso por encima de la sección crítica. Es un poco conservador para el cortante y la flexión con 0,9D (menos carga axial da menos resistencia), así que se puede dejar así, pero hay que decirlo en la memoria.

---

## 2. Hoja Capacidad: combinaciones y resistencia a cortante

### C-1. Fuerzas de diseño: dividir por R

**Cómo lo hace Sarmiento.** En G21:H26 divide Vi y Mi por R = 3,5 (`'MurosE-Rigi'!C9`). E = F/R.

**Corrección (ya aplicada en nuestro Excel).** R = ϕa·ϕp·ϕr·R0 = 1,0 × 0,9 × 1,0 × 3,5 = **3,15**, por la irregularidad 2P de la planta en cruz (memoria, Sección 5.1.2). Usar 3,5 deja las fuerzas de diseño un 11 % por debajo.

| Piso | Vu = Vi/R Sarmiento (R = 3,5) | Vu nuestro (R = 3,15) | Mu Sarmiento | Mu nuestro | Mu corregido (D-3) |
|---|---|---|---|---|---|
| 5 | 88,66 | 98,87 | 0 | 0 | 247,18 |
| 4 | 173,17 | 193,38 | 221,65 | 247,18 | 730,62 |
| 3 | 230,35 | 257,30 | 657,98 | 734,48 | 1373,87 |
| 2 | 253,22 | 282,72 | 1250,27 | 1396,37 | 2080,68 |
| 1 | 222,10 | 247,22 | 1939,13 | 2166,55 | — |
| Base | 222,10 | 247,22 | 2667,85 | 2980,71 | **2698,73** |

En la columna "corregido", el Mu de cada piso es el de la base de ese piso (Corrección 2 de D-3). La fila "1" ya no hace falta porque la base del piso 1 es la fila "Base".

### C-2. Combinaciones de carga (B.2.4)

**Cómo lo hace Sarmiento.** Para cada piso calcula 1,4D; 1,2D + 1,6L; 1,2D + L + E y 0,9D + E. En las dos últimas, Pu sale de D y L, y Mu y Vu salen de E (D y L no producen cortante ni momento en el plano).

Valores en la base, nuestro Excel: 1,4D = 390,61; 1,2D + 1,6L = 402,20; 1,2D + L + E: Pu = 376,93; 0,9D + E: Pu = 251,11 kN; Mu = 2980,71 kN·m; Vu = 247,22 kN. En el Excel de Sarmiento: 384,99; 397,39; 372,12; 247,50 kN; Mu = 2667,85 kN·m; Vu = 222,10 kN.

**Corrección:** las combinaciones están bien.

### C-3. Relación Mu/(Vu·d)

**Cómo lo hace Sarmiento.** L7:L12 = Mu/(Vu·0,8·lw), con d = 0,8·lw (D.5.8.4.2, sin análisis de compatibilidad).

| Piso | Sarmiento | Nuestro | Corregido (Mu en la base del piso) |
|---|---|---|---|
| 5 | 0 | 0 | 0,553 |
| 4 | 0,283 | 0,283 | 0,836 |
| 3 | 0,632 | 0,632 | 1,181 |
| 2 | 1,092 | 1,093 | 1,628 |
| 1 | 1,932 | 1,939 | — |
| Base | 2,657 | 2,668 | 2,415 |

**Corrección:** la fórmula está bien. Solo cambia el Mu que se usa (D-3). La norma dice que la relación se toma positiva y no necesita ser mayor que 1, y las fórmulas `SI.CONJUNTO` ya lo respetan.

### C-4. Cortante que resiste la mampostería, Vm (Tabla D.5.8-2)

**Cómo lo hace Sarmiento.**

- Mu/(Vu·d) ≤ 0,25: Vm = 0,30·Amv·√f′m + 0,25·Pu
- 0,25 < Mu/(Vu·d) < 1: Vm = [0,33 − 0,13·Mu/(Vu·d)]·Amv·√f′m + 0,25·Pu
- Mu/(Vu·d) ≥ 1: Vm = 0,20·Amv·√f′m + 0,25·Pu

con Amv = lw·te = 5,65 × 0,08745 = 0,4941 m², √f′m = 3,392 MPa y **Pu = carga muerta D sin mayorar** (F7 = Demanda!N80).

En la base: Vm = 0,20 × 0,4941 × 1000 × 3,392 + 0,25 × 279,01 = 335,20 + 69,75 = **404,95 kN** (Sarmiento: 403,95 kN).

**Corrección.** Pu debe ser la carga axial mayorada **de la misma combinación** que produce Vu (D.5.8.4.2 habla de Mu "que ocurre simultáneamente con Vu", y lo mismo aplica a Pu). Con sismo hay dos combinaciones, y la de menor carga axial, **0,9D + E**, es la que da menor Vm, así que es la que controla. En la base: Vm = 335,20 + 0,25 × 251,11 = **397,98 kN**.

### C-5. Cortante que resiste el refuerzo horizontal, Vs (D.5.8.4.3)

**Cómo lo hace Sarmiento.** Barra N.º 3 (Av = 71,26 mm²) cada s = 0,60 m, η = 0,35:

ρn = Av/(s·b) = 71,26/(600 × 87,45) = 0,001358 → Vs = ρn·η·fy·Amv = 0,001358 × 0,35 × 420 × 0,4941 × 1000 = **98,64 kN**

**Corrección 1: el factor η no corresponde a una barra N.º 3.** En la NSR-10 (D.5.8.4.3) y en la clase del 3 de diciembre, η = 0,35 es para el **refuerzo de junta** (grafiles en la junta de pega, D.4.5.11.1) y η = 0,70 para barras dentro de **elementos horizontales embebidos con mortero de relleno** (vigas de cortante o de adherencia, D.4.5.11.2). Una barra N.º 3 (9,5 mm) no cabe en una junta de 10 mm. Además, D.7.2.1.1(b) exige que en DES el refuerzo horizontal de cortante vaya embebido en mortero de relleno. Por eso la barra N.º 3 debe ir en elementos embebidos, con η = 0,70: Vs = 197,27 kN.

**Corrección 2: cuantía mínima sobre el área bruta.** Para revisar las cuantías mínimas (D.7.3.1), la cuantía se calcula sobre el área bruta (t = 120 mm), como insistió el profesor: ρh = 71,26/(600 × 120) = 0,00099. El ρn con b = te sí es el que entra en la fórmula de Vs.

### C-6. Cortante nominal, límite y verificación (D.5.8.4)

**Cómo lo hace Sarmiento.** Vn = Vm + Vs; Vn,máx según la Tabla D.5.8-3 (0,50 / 0,56 − 0,23·Mu/(Vu·d) / 0,33 × Amv·√f′m); φVn = 0,6·mín(Vn; Vn,máx). La verificación es `SI(Y(Q21>P21;Q21>M21);"SI")`.

| Piso | φVn Sarmiento | Vu Sarmiento | φVn nuestro | Vu nuestro | ¿Cumple? (fórmula de Sarmiento) |
|---|---|---|---|---|---|
| 5 | 363,87 | 88,66 | 363,97 | 98,87 | SI |
| 4 | 365,13 | 173,17 | 365,40 | 193,38 | SI |
| 3 | 327,64 | 230,35 | 328,04 | 257,30 | SI |
| 2 | 287,63 | 253,22 | 288,11 | 282,72 | SI (por 5 kN) |
| 1 | 301,55 | 222,10 | 302,15 | 247,22 | SI |
| Base | 301,55 | 222,10 | 302,15 | 247,22 | SI |

**Corrección 1 (la más importante): falta la condición "si Vu ≥ φVm, el refuerzo toma todo el cortante".** D.5.8.4 y la diapositiva de la clase dicen que, si Vu ≥ φVm, entonces Vn = Vs y no se suma Vm. La hoja de Sarmiento no revisa esta condición:

- En nuestro Excel, en la base: φVm = 0,6 × 404,95 = 242,97 kN < Vu = 247,22 kN. Entonces Vn = Vs = 98,64 kN y φVn = **59,18 kN < 247,22 kN: no cumple**.
- En el propio Excel de Sarmiento, el piso 2 tampoco cumple: φVm = 0,6 × 380,75 = 228,45 kN < Vu = 253,22 kN, y φVn = 59,18 kN.

**Corrección 2: diseño del refuerzo horizontal.** Con todas las correcciones (momento de D-3, Pu = 0,9D, la regla Vu ≥ φVm y η = 0,70) los pisos 3, 2 y 1 necesitan que el acero tome todo el cortante. El mayor Vs requerido es Vu/φ = 282,72/0,6 = 471,2 kN, en el piso 2. Opciones:

| Refuerzo horizontal | Vs (kN) | φVn en pisos 1 a 3 (kN) | Vu máx. (kN) | ¿Cumple? |
|---|---|---|---|---|
| N.º 3 @ 0,60 m, η = 0,35 (Sarmiento) | 98,6 | 59,2 | 282,7 | No |
| N.º 3 @ 0,60 m, η = 0,70 | 197,3 | 118,4 | 282,7 | No |
| **N.º 4 @ 0,40 m, η = 0,70 (propuesta)** | **526,1** | **315,6** | 282,7 | **Sí** |

Con N.º 4 @ 0,40 m en vigas embebidas, Vn = 526,1 kN no supera Vn,máx = 553,1 kN, y φVn = 315,6 kN ≥ 282,7 kN. Los pisos 4 y 5 cumplen con Vm + Vs (φVn = 369,8 y 435,2 kN). La cuantía bruta queda ρh = 126,7/(400 × 120) = 0,00264.

**Corrección 3: la verificación de "Cumple".** `SI(Y(Q21>P21;Q21>M21);"SI")` devuelve FALSO en lugar de "NO" cuando no cumple. Debe ser `SI(Q21>=P21;"Cumple";"No cumple")`. Basta con comparar con P21, porque M21 y P21 son el mismo Vu.

**Comentarios que no cambian el resultado:**

- **Amv con te = 87,45 mm.** D.5.4.5.2 define Amv como el área neta del alma. Si se confirma que todas las celdas van inyectadas, el espesor efectivo sería cercano al real (115 a 117 mm, ajuste A-6). Eso subiría Amv, Vm y Vn,máx entre un 32 y un 34 %. Se deja te mientras se cierra A-6.
- **Articulación plástica (D.5.8.4.1).** Si Vn supera el cortante asociado a Mn, la norma pide Vn = Vs en una altura lw desde la base, con s ≤ 3t = 360 mm y s ≤ 600 mm. El profesor dijo en la clase del 3 de diciembre que las articulaciones plásticas y los elementos de borde no se exigen en el curso. Se puede mencionar en la memoria como alcance no cubierto.

### C-7. Verificación de cuantías (B29:C36)

**Cómo lo hace Sarmiento.** ρv = 0,00754 (de DiagInteM14!H11) y ρh = 0,001358. Revisa ρ ≥ 0,0007, ρv + ρh ≥ 0,002 y ρv ≥ ρh/2.

**Corrección 1: la primera fórmula siempre da "cumple".** `SI(Y(C33;B33)>=0,0007;...)` evalúa primero Y(C33;B33), que da VERDADERO si los dos son distintos de cero, y luego compara VERDADERO ≥ 0,0007, que en Excel siempre es cierto. Debe ser `SI(Y(B33>=0,0007;C33>=0,0007);"Cumple";"No cumple")`.

**Corrección 2: los textos.** Cambiar "Melo pa" y "Jodio" por "Cumple" y "No cumple" antes de entregar.

**Corrección 3: la cuantía horizontal.** Usar la cuantía horizontal sobre el área bruta (C-5).

| Requisito (D.7.3.1) | Sarmiento | Corregido (N.º 4 @ 0,40) |
|---|---|---|
| ρv ≥ 0,0007 | 0,00754 ✓ | 0,00754 ✓ |
| ρh ≥ 0,0007 | 0,00136 ✓ | 0,00264 ✓ |
| ρv + ρh ≥ 0,002 | 0,00890 ✓ | 0,01018 ✓ |
| ρv ≥ ρh/2 | ✓ | ✓ |
| D.7.2.1.1(c): Ast,v ≥ 1/3 del refuerzo de cortante | no revisado | 5112 mm² en 5,65 m ≫ 1/3 de (126,7 mm² cada 0,40 m) ✓ |

---

## 3. Hoja DiagInteM14: diagrama de interacción y flexo-compresión

### G-1. Datos del muro y del refuerzo vertical

**Cómo lo hace Sarmiento.** lw = 5650 mm, t = 120 mm, t real = 117 mm, te = 87,45 mm, Ae = te·lw = 494 080 mm², f′m = 11,507 MPa, Em = 750·f′m = 8630 MPa, fy = 420 MPa, Es = 200 000 MPa, εmu = 0,003. El refuerzo vertical son 18 barras N.º 6 distribuidas de manera uniforme, con recubrimiento al centro de la primera celda de 52,5 mm y separación s = 325,05 mm. Ast = 18 × 284 = 5112 mm², ρv = 5112/(5650 × 120) = 0,00754.

**Corrección: el refuerzo del diseño no es el del modelo de rigidez.** Para el espesor efectivo de rigidez (MurosEst-Rigi) se supuso barra N.º 5 en unas 6 celdas, cada 1,1 m. El diagrama usa 18 N.º 6 cada 0,325 m. El refuerzo que se diseñe debe ser el mismo que se usó para la rigidez, o hay que recalcular te y las derivas con el refuerzo final. Con más acero el muro es más rígido, así que las derivas no empeoran, pero el cálculo debe ser coherente. Los requisitos de D.7.3.2 sí se cumplen: separación ≤ 1200 mm y al menos una N.º 4 en cada extremo.

### G-2. Resistencia axial máxima (D.5.5)

**Cómo lo hace Sarmiento.**

- Re = 1 − [h′/(42·t)]² = 1 − [2400/(42 × 117)]² = 0,7615 (h′/t = 20,5 ≤ 30 ✓)
- Po = 0,80·f′m·(Ae − Ast) + fy·Ast = 6648,3 kN, limitado a f′m·Ae = **5685,3 kN**
- Pn,máx = 0,80·Po·Re = **3463,3 kN**

**Corrección:** ninguna; coincide con D.5.5.1 a D.5.5.3.

### G-3. Construcción del diagrama (D.5.1.6)

**Cómo lo hace Sarmiento.** Bloque rectangular de 0,80·f′m en una profundidad a = 0,85c sobre el ancho te. Las deformaciones del acero son lineales con εmu = 0,003 y fs se limita a ±fy. Para cada c:

- Pn = Cm + ΣTsi, con Cm = 0,8·f′m·a·te;
- Mn = Cm·(lw/2 − a/2) + ΣTsi·(lw/2 − di).

Recorre 18 puntos: Pn,máx, cuatro intermedios, εs = 0,002, balanceado, cuatro intermedios, εs = 0,005, cuatro intermedios, P = 0 y tracción pura.

| Punto | c/lw | Pn (kN) | Mn (kN·m) |
|---|---|---|---|
| 0,80·Po·Re | 0,6986 | 3463,3 | 5036,9 |
| εs = 0,002 | 0,5934 | 2682,6 | 5573,0 |
| Balanceado (εs = εy = 0,0021) | 0,5818 | 2587,1 | 5627,6 |
| εs = 0,005 | 0,3709 | 898,3 | 5451,7 |
| P = 0 | 0,2585 | 0 | 4531,2 |

Estos puntos son iguales en los dos Excel. **Corrección:** ninguna. Se revisó que a = 0,85c, 0,80·f′m y εmu = 0,003 son los valores de D.5.1.6.5 y D.5.1.6.6.

### G-4. Factor φ

**Cómo lo hace Sarmiento.** φ = 0,60 en todos los puntos (D.5.1.5.2(b), flexo-compresión con fuerzas en el plano del muro).

**Corrección.** La misma norma permite subir φ linealmente hasta 0,85 cuando φPn baja desde el menor valor entre 0,10·f′m·Ae y 0,25·Pb hasta cero, si el refuerzo es simétrico y fy ≤ 420 MPa (las dos condiciones se cumplen). El límite es mín(0,10 × 11,507 × 494 080/1000; 0,25 × 2587,1) = mín(568,5; 646,8) = 568,5 kN. Usar φ = 0,60 en todo el diagrama es conservador y válido. En nuestro Excel, con R = 3,15, la diferencia importa (ver G-5).

### G-5. Verificación de las combinaciones de diseño (B19:H21 y T141:T153)

**Cómo lo hace Sarmiento.** Para cada combinación con sismo en la base (Pu, Mu de Capacidad!K26:L26 y N26:O26) busca el c que da Pn = Pu (celdas T141 y T148, que son valores fijos hallados con Buscar objetivo) y calcula Mn y φMn = 0,6·Mn.

| Combinación | Pu | Mu | c/lw | Mn | φMn (φ = 0,6) | Mu/φMn | ¿Cumple? |
|---|---|---|---|---|---|---|---|
| Sarmiento 1,2D + L + E | 372,12 | 2667,85 | 0,3054 | 4982,4 | 2989,4 | 0,892 | Sí |
| Sarmiento 0,9D + E | 247,50 | 2667,85 | 0,2896 | 4840,8 | 2904,5 | 0,919 | Sí |
| Nuestro 1,2D + L + E | 376,93 | 2980,71 | 0,3060 | 4987,8 | 2992,7 | 0,996 | Sí (justo) |
| **Nuestro 0,9D + E** | 251,11 | 2980,71 | 0,2901 | 4844,9 | 2907,0 | **1,025** | **No** |

En nuestro Excel, T141 y T148 ya se resolvieron para nuestras cargas (0,30603 y 0,29006). La nota en DiagInteM14!S140 recuerda que hay que repetir Buscar objetivo (Y143 = 0 cambiando T141; Y150 = 0 cambiando T148) si cambian las cargas, por ejemplo al agregar la torsión.

**Correcciones y cómo queda:**

1. **Con el momento corregido de D-3** (Mu = 8501,00/3,15 = 2698,73 kN·m), las dos combinaciones cumplen con φ = 0,6: Mu/φMn = 0,902 para 1,2D + L + E y 0,928 para 0,9D + E.
2. **Con φ variable (G-4)**, aun con el momento de Sarmiento:
   - 0,9D + E: φ = 0,60 + 0,25 × (1 − 251,11/568,5) = 0,7396, φMn = 3583,2 kN·m ≥ 2980,71 ✓;
   - 1,2D + L + E: φ = 0,6843, φMn = 3412,9 kN·m ✓.
3. **Agregar 1,4D y 1,2D + 1,6L** al gráfico como puntos con M = 0 (390,6 y 402,2 kN). Quedan muy por debajo de φPn,máx = 0,6 × 3463,3 = 2078 kN.

### G-6. Resistencia mínima a flexión (D.5.8.2), no revisada por Sarmiento

**Corrección (agregar).** Mn ≥ α·Mcr, con α = 1,8 para todas las celdas inyectadas y Mcr = fr·b·lw²/6. Con fr = 1,12 MPa (Tabla D.5.8-1: perforación vertical rellena, mortero de cemento portland y cal, tipo H, tensión perpendicular a las juntas horizontales) y b = 120 mm: Mcr = 1,12 × 120 × 5650²/6 = 715,1 kN·m, y 1,8·Mcr = 1287,1 kN·m. El Mn mínimo de las combinaciones es 4844,9 kN·m ≥ 1287,1 ✓.

---

## 4. Resumen de correcciones

| # | Hoja / celda | Qué hace Sarmiento | Corrección | Efecto en M14 (nuestro Excel) |
|---|---|---|---|---|
| 1 | Capacidad!F19 | R = R0 = 3,5 | R = 3,15 (**aplicada en el Excel**) | Vu y Mu suben 11 % |
| 2 | Demanda (columnas N, S, X, AC, AD) | M con Fj que no suman el cortante del muro | M = Σ Vi·h de piso | M base: 9389,3 → 8501,0 kN·m |
| 3 | Demanda / Capacidad fila 21 a 26 | Vi con el M de la losa superior del piso | Vi con el M de la base del piso | Mu piso 2: 1396,4 → 2080,7 kN·m |
| 4 | Demanda!I80:L85 | Torsión de ExcenAcc | 0 hasta tener la torsión (**en el Excel**) | Pendiente A-5 |
| 5 | Capacidad!F7:F12 | Pu = D sin mayorar en Vm | Pu = 0,9D (combinación simultánea con Vu) | Vm base: 404,95 → 397,98 kN |
| 6 | Capacidad!M7:P12 | Vn = Vm + Vs siempre | Si Vu ≥ φVm, Vn = Vs | Base: φVn 302,2 → 59,2 kN, **no cumple** |
| 7 | Capacidad!G7:K12 | N.º 3 @ 0,60, η = 0,35 | N.º 4 @ 0,40 en vigas embebidas, η = 0,70 | φVn = 315,6 ≥ 282,7 kN ✓ |
| 8 | Capacidad!N7, C33 | ρh sobre te | ρh sobre el área bruta para cuantías mínimas | 0,00136 → 0,00099 (N.º 3) |
| 9 | Capacidad!C34 | `SI(Y(C33;B33)>=0,0007…)` siempre cumple | `SI(Y(B33>=0,0007;C33>=0,0007)…)` | Sin cambio numérico |
| 10 | Capacidad!R21:R26 | Sin rama "NO" | `SI(Q21>=P21;"Cumple";"No cumple")` | — |
| 11 | DiagInteM14!H20:H21 | φ = 0,6 fijo | Opcional: φ variable hasta 0,85 (D.5.1.5.2) | 0,9D+E: 2907,0 → 3583,2 kN·m |
| 12 | DiagInteM14 | Sin Mn ≥ 1,8·Mcr | Agregar D.5.8.2 | 4844,9 ≥ 1287,1 ✓ |
| 13 | DiagInteM14!F10:F11 | 18 N.º 6 | Mismo refuerzo que el del modelo de rigidez, o recalcular te | Coherencia |

**Cómo quedaría M14 en la base con las correcciones 1 a 7:** Vu = 247,2 kN, Mu = 2698,7 kN·m, Pu = 251,1 kN (0,9D + E) y 376,9 kN (1,2D + L + E). Flexo-compresión: φMn = 2907,0 kN·m ≥ 2698,7 ✓ (φ = 0,6). Cortante con N.º 4 @ 0,40 m en vigas embebidas: φVn = 315,6 kN ≥ Vu ✓. El piso más exigido a cortante es el piso 2 (Vu = 282,7 kN), no la base.

## 5. Pendientes que afectan estos resultados

1. **Torsión accidental (A-5).** En la hoja de Sarmiento sube Vu y Mu alrededor de un 2 %. Con la propuesta N.º 4 @ 0,40, el margen a cortante en el piso 2 es 315,6/282,7 = 1,12, así que lo absorbe.
2. **Espesor efectivo para cortante (A-6).** Si se confirma b ≈ 117 mm, Amv sube un 34 %. En ese caso se puede revisar si alcanza un refuerzo horizontal menor.
