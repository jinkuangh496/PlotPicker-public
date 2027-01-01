# PlotPicker 1.0.0 · Manual

> En 1.0.0, arrastre la imagen e inicie el reconocimiento. Compare las series con el original, corríjalas si hace falta y exporte los datos. La operación combinada de versiones anteriores consta ahora de dos pasos. Los lotes se exportan automáticamente. Pulse F1 para abrir la ayuda.

[简体中文](guide-zh-CN.md) · [繁體中文](guide-zh-TW.md) · [English](guide-en.md) · [日本語](guide-ja.md) · [한국어](guide-ko.md) · [Deutsch](guide-de.md) · [Français](guide-fr.md) · **Español** · [Português (Brasil)](guide-pt-BR.md) · [Русский](guide-ru.md)

[PlotPicker](../README.md) · [Descargar · Windows x64](https://github.com/jinkuangh496/PlotPicker-public/releases/tag/v1.0.0) · [SHA-256](../README.md#install)

Extraiga datos de gráficos en imágenes y PDF. Compare las curvas con el original en Excel.

**[05a · Marcar el primer punto](#first)** · [Exportación automática](#guide) · [Excel, TXT, DAT](#export)

Guarde su trabajo y cierre PlotPicker. Ejecute el EXE directamente o extraiga primero todo el ZIP. El instalador propone el idioma de Windows. F1 abre la ayuda en el idioma de la interfaz.

[De una gráfica a una tabla de datos](#intro) · [Cambiar de idioma y consultar la ayuda](#language) · [Orientarse y exportar a Excel en un clic](#guide) · [Corregir fotos y guardar copias por lotes](#photos) · [Tolerancia automática, de 3 o de 5 píxeles](#recognition-precision) · [Resolver símbolos solapados y puntos ausentes](#overlap) · [Interpretar gráficas y reconstruir mapas de calor](#graphs) · [Columnas, barras horizontales y gráficas combinadas](#bars) · [Volver al original y recuperar el trabajo](#review) · [Extraer figuras de PDF, Word, WPS e imágenes](#document-batch) · [Guardar, reabrir y compartir proyectos](#library) · [Configurar el asistente y controlar qué se comparte](#assistant) · [Conectar WorkBuddy, Codex y PowerShell](#automation) · [Revisar todos los paneles, las fechas y el segundo eje Y](#whole) · [Agrupar fechas e interpretar escalas de esfuerzo](#readings) · [Medir el primer punto del ejemplo 05a](#first) · [Seguir un tramo y revisar las bifurcaciones](#journey) · [Revisar las sugerencias del modelo de visión](#vision) · [Capturar una curva y elegir páginas de un PDF](#literature) · [Importar, guardar y cerrar](#files)

[Leer los ejes y comprobar la calibración](#axes) · [Practicar con cinco tipos de escala](#scales) · [Calibrar ejes interiores y marcos múltiples](#special)

[Asignar símbolos, casos y series](#legend) · [Añadir, corregir, ordenar y copiar puntos](#pick) · [Reconocer C14 y confirmar el borrador](#auto) · [Corregir cruces y trazos interrumpidos](#repair) · [Volver a muestrear líneas de predicción](#sample) · [Comparar el ensayo con la predicción](#compare) · [Vincular dos paneles y revisar sus correspondencias](#multi) · [Combinar dos gráficas para el mismo valor de q](#pair) · [Separar curvas CU del mismo color](#cu-density) · [Registrar decisiones y tratar retornos ausentes](#cu-active) · [Revisar rutas alternativas y recalcular los extremos](#cu-feedback)

[Exportar a Excel, TXT y DAT](#export) · [Procesar archivos por lotes desde PowerShell](#batch) · [Atajos de teclado y activación](#keys) · [Instalar y actualizar en Windows x64](#updates) · [Solucionar problemas antes de entregar los datos](#faq)

<a name="intro"></a>

## De una gráfica a una tabla de datos

PlotPicker convierte la posición de cada punto de una gráfica en coordenadas mediante la **calibración**. Una **serie** reúne los símbolos de una medición o los nodos de una curva. El **caso** agrupa las series de un mismo ensayo. Por ejemplo, use nombres distintos para los círculos rojos y la línea de predicción roja y asigne el caso VC a ambos.

Para obtener una tabla rápida, importe una imagen y pulse **Autoexportar**. Si necesita mediciones concretas, pruebe el ejercicio 05a. Para varias curvas, lea los ejes, compruebe la leyenda y revise el borrador antes de exportar. Conserve el proyecto editable. El grosor del trazo y la resolución limitan la precisión. Los puntos muestreados en una curva no permiten recuperar los pasos del cálculo original.

<a name="language"></a>

## Cambiar de idioma y consultar la ayuda

**设置 → 语言 / Language → Español**

Ajustes → Idioma → Español · Ayuda → Ayuda rápida

El instalador propone el idioma de Windows. F1 abre la ayuda en el idioma de la interfaz.

<a name="guide"></a>

## Orientarse y exportar a Excel en un clic

Pulse **Ctrl+I** para importar un PNG, JPEG, BMP, TIFF, WebP o GIF de hasta 160 MiB y 40 millones de píxeles. El botón verde **Autoexportar** procesa toda la imagen en memoria sin clave de modelo. Si solo queda el ejemplo inicial intacto o cerró el proyecto, se abrirá el selector de archivos. Cancelar no crea ningún archivo.

Revise las advertencias en **识图摘要** y siga el enlace a **读数 1**. La primera fila identifica grupos, la segunda contiene campos y unidades y la tercera inicia los datos. Busque el XLSX junto a la imagen o proyecto, o en `Documents\PlotPicker` para ejemplos e imágenes pegadas.

En C14 espere cuatro casos y ocho series. Para exportar correcciones manuales, confirme el borrador y pulse **Ctrl+E**. Autoexportar vuelve a leer la imagen. Si un botón está desactivado, pulse la indicación azul de abajo a la izquierda.

<a name="photos"></a>

## Corregir fotos y guardar copias por lotes

Fotografíe una página cada vez sobre un fondo que contraste con el papel. Incluya las cuatro esquinas y los bordes completos. Evite brillos, dedos y sombras cerca del lomo. Con **Ctrl+I** o **Ctrl+V**, PlotPicker corrige la perspectiva y el curvado si detecta bien los bordes.

Compruebe la cuadrícula y varias marcas conocidas antes de calibrar. Los píxeles u, v y la imagen de Excel corresponden a la versión corregida. Si faltan ejes o se deforman las marcas, vuelva a importar el original con **Ctrl+Alt+I**.

Con Ctrl+I, seleccione varias imágenes usando Ctrl o Mayús y elija una carpeta. La corrección por lotes conserva los originales, genera copias PNG numeradas y registra origen, destino, resultado y explicación en un CSV. Esta operación solo guarda imágenes.

<a name="recognition-precision"></a>

## Tolerancia automática, de 3 o de 5 píxeles

En **Ajustes → Tolerancia de reconocimiento**, empiece con **Automático**. PlotPicker compara radios de 3, 4 y 5 píxeles por caso o curva. Según la nitidez, también puede probar 2, 6 o 7. Si hay empate, prefiere 3.

Pruebe **3 píxeles** cuando dos series nítidas se mezclen. Elija **5 píxeles** si faltan símbolos parcialmente tapados o persisten desajustes tras corregir una foto. Si aparecen asociaciones erróneas, reduzca el radio.

Vuelva a ejecutar **Autoexportar** y compare el resumen de Excel y los giros de cada curva. Pueden aparecer varios radios para distintas zonas. Esta tolerancia delimita la búsqueda local. No garantiza un error máximo de coordenadas ni cambia los decimales de Excel. Los resultados anteriores se conservan.

<a name="overlap"></a>

## Resolver símbolos solapados y puntos ausentes

Importe en una sola imagen los paneles del mismo ensayo con sus ejes y leyenda completos. Si abre los archivos por separado, el programa no podrá vincularlos automáticamente. Pulse **Autoexportar** y compruebe los recuentos por caso. Antes de dar por perdido un punto, averigüe si los paneles comparten el mismo muestreo.

Si los símbolos se solapan en una trayectoria de esfuerzos, contraste q con el panel de deformación y esfuerzo desviador. Compruebe las ramas antes y después de cada giro. Dos valores iguales de q pueden corresponder a etapas distintas.

Active **Método de extracción** y **Notas de revisión** en las columnas de Excel. Lea los comentarios amarillos para distinguir entre una marca parcialmente visible, un cálculo a partir de otro panel y una estimación por interpolación. Conserve los huecos sin evidencia suficiente.

<a name="graphs"></a>

## Interpretar gráficas y reconstruir mapas de calor

Compare **重绘图表** con **导入原图**. Compruebe unidades, sentido de los ejes y comentarios amarillos. Cada recuadro o intervalo tras una ruptura del eje puede requerir calibración propia. Las barras de error indican extremos. Reste el centro al límite superior y el límite inferior al centro. En gráficos ternarios, los tres porcentajes deben sumar aproximadamente 100.

Para un mapa de calor, elija la imagen de alta resolución en los ajustes de reconstrucción de Excel. Exporte y compruebe las X en la fila 2, las Y en la primera columna y el primer valor en B3. Con **Píxeles en celdas**, cambie B3, compruebe el color y deshaga con Ctrl+Z.

Si aparece **Python 复原 1**, copie el intervalo completo de la columna A en `plot.py` con codificación UTF-8. El script incorpora los datos exportados, muestra la figura y guarda un PNG. Los cambios posteriores del libro no se sincronizan.

~~~powershell
python -m pip install -U numpy matplotlib
python plot.py
~~~

<a name="bars"></a>

## Columnas, barras horizontales y gráficas combinadas

Con una línea de base común y marcas legibles, pulse **Autoexportar**. Compare las categorías por filas y las series por columnas. Active **Método de extracción** antes de exportar para distinguir el valor calculado a partir del extremo de la barra de una anotación impresa.

En una gráfica de tiempos para 50, 300, 1000 y 3000 iteraciones, las etiquetas pueden indicar 7, 36, 123 y 332 minutos. Revise el comentario de la barra más corta. El grosor de su borde puede alterar la estimación.

Si una línea de porcentajes se superpone a las barras, abra **重绘数据 1**. Compruebe el eje derecho y separe sus porcentajes de las alturas de las barras. Deje en blanco las barras ocultas que no pueda medir.

<a name="review"></a>

## Volver al original y recuperar el trabajo

Tras una exportación automática correcta, abra **Archivo → Revisión y recuperación**. Guarde la instantánea con **Ctrl+Alt+S** y ábrala con **Ctrl+Alt+R** antes de cerrar la ventana. Guarde las modificaciones posteriores con Ctrl+S. Si el resultado cuenta puntos, recibirá un borrador editable. Si cuenta filas, el proyecto incluirá la tabla y la imagen.

En **Lecturas**, pulse una celda para ver el valor, el origen y la posición en la imagen, si existe. Use **F4** para pasar a otra duda y Ctrl+Av Pág o Ctrl+Re Pág para cambiar de página. Ctrl+E exporta la tabla o los puntos según la página activa.

**Ctrl+Alt+E** exporta solo observaciones directas trazables, sin cambios ni dudas. Conserve el libro completo para comparar. Tras un cierre inesperado, use **Ctrl+Alt+O** para abrir una copia de recuperación.

<a name="document-batch"></a>

## Extraer figuras de PDF, Word, WPS e imágenes

Abra **Asistente → Por lote**, mantenga Ctrl para seleccionar varios archivos y elija una carpeta de salida con permiso de escritura. El proceso es local y funciona sin cuenta de modelo. Si hay una biblioteca conectada, indique si desea añadir los proyectos correctos. **Detener** conserva los resultados ya terminados.

Pruebe a insertar C14 en un DOCX vacío y añada un pie de figura debajo. Busque el título, documento, página y número de figura en el informe JSON. Abra el XLSX correspondiente. Si hay un archivo `.plotdraft`, ábralo con **Ctrl+O** y compruebe ejes, unidades y puntos.

Los formatos DOC y WPS antiguos pueden necesitar un conversor local. Si falta una figura, guarde el documento en DOCX o PDF o importe un recorte de alta resolución con ejes y leyenda.

<a name="library"></a>

## Guardar, reabrir y compartir proyectos

Pulse **Ctrl+S** para guardar el trabajo confirmado en un archivo `.plotpicker` o **Ctrl+Mayús+S** para guardarlo con otro nombre. Si aún está revisando, use **Revisar → Borrador** para crear un `.plotdraft`.

Para reunir varios proyectos, seleccione **Archivo → Proyectos → Nueva base**. Asigne un nombre y una nota al proyecto actual y guárdelo en la biblioteca `.plotlibrary`. Busque por título, nota o archivo original. Haga doble clic en una fila para continuar. Para reemplazar una entrada, selecciónela y confirme **Actualizar**. Guardar un archivo independiente deja la entrada intacta.

**Guardar como** genera una copia portátil del proyecto. **Copiar** duplica la biblioteca y mantiene conectado el original. Desconéctela antes de moverla. La base SQLite se guarda sin cifrar. Protéjala igual que las imágenes.

Los proyectos eliminados pasan a la **Papelera** de la biblioteca. Seleccione el proyecto y pulse **Restaurar como copia** para recuperarlo con un identificador nuevo.

<a name="assistant"></a>

## Configurar el asistente y controlar qué se comparte

En **Asistente → Modelo**, seleccione el servicio, confirme la URL y el identificador del modelo, introduzca su clave y pulse **Guardar y volver**. Guardar no envía solicitudes. Reinicie y compruebe que la clave esté oculta. Windows DPAPI protege los perfiles de la cuenta actual.

DeepSeek usa de forma predeterminada 1 048 576 tokens, incluidas las respuestas. Si su modelo admite menos, escriba por ejemplo 32768. **Máx** restablece el valor. Pruebe a preguntar cuántos puntos hay con **Ctrl+Enter**. Revise las acciones antes de pulsar **Confirmar**. **Parar** conserva las acciones terminadas. Use `/clear` para vaciar el chat.

El proveedor puede recibir mensajes recientes, estado, controles y resultados. Para datos sensibles elija un servicio local de confianza. Nunca incluya claves en las preguntas ni en proyectos compartidos.

<a name="automation"></a>

## Conectar WorkBuddy, Codex y PowerShell

Abra PlotPicker con la misma cuenta de Windows y elija **Asistente → MCP / CLI**. Compruebe el estado del servicio y el identificador de proceso (PID). En WorkBuddy, pegue la configuración JSON en una configuración vacía o añada solo la entrada `plotpicker` a `mcpServers`. En Codex, incorpore la configuración correspondiente a `config.toml`. Vuelva a generarla si mueve el programa.

Pida al cliente que consulte `plotpicker_sessions` y `plotpicker_state`. Si hay varias sesiones, indique el PID. Desde la carpeta de instalación, ejecute en PowerShell estas comprobaciones.

~~~powershell
.\plotpicker.cmd ui sessions
.\plotpicker.cmd ui audit
.\plotpicker.cmd ui state
.\plotpicker.cmd ui describe
.\plotpicker.cmd mcp-config
~~~

Tras un cambio, espere a que termine la tarea y compruebe de nuevo el resultado. El cliente puede ver trabajo sin guardar. Para desactivar el control externo, establezca `PLOTPICKER_AUTOMATION=0` antes de iniciar PlotPicker.

<a name="whole"></a>

## Revisar todos los paneles, las fechas y el segundo eje Y

Importe o pegue una imagen y pulse **Ctrl+Mayús+A**. La revisión completa busca marcos, ejes, leyendas y símbolos. En **Pendiente**, recorra las páginas y compruebe el lado y la unidad de cada eje Y.

Una figura con tres paneles puede generar cinco páginas de lecturas si dos paneles tienen sendos ejes derechos. En el ejemplo con fechas, el segundo panel muestra el movimiento de una junta en mm a la izquierda y la temperatura diaria en °C a la derecha.

Antes de confirmar, use Ctrl+S para guardar el conjunto como borrador. Examine las páginas vacías y corrija las escalas o asociaciones equivocadas. Cuando termine, confirme todas las páginas y guarde el proyecto.

<a name="readings"></a>

## Agrupar fechas e interpretar escalas de esfuerzo

Después de revisar la imagen completa, pulse **Ctrl+Mayús+J**. Para un eje temporal, elija fechas separadas si necesita cada observación, agrupe por fecha si necesita un valor representativo por serie y día redondeado, o seleccione los nodos de curva para recuperar los vértices de una línea.

Compare mínimo y máximo antes de usar un valor diario. Una fecha candidata vacía indica incertidumbre. Mantenga separados los datos de ejes distintos.

Si falta la escala radial, compruebe otro panel, las unidades y el caso, o introduzca un radio conocido distinto de cero. Si carece de referencias, conserve los píxeles. Distinga los símbolos reconstruidos a partir de bordes visibles de las estimaciones basadas en trazos vecinos.

<a name="first"></a>

## Medir el primer punto del ejemplo 05a

Guarde su trabajo. Cargue **Ayuda → Ejemplos → 05a**. Con **Marco**, arrastre desde la esquina superior izquierda del panel superior izquierdo hasta su esquina inferior derecha, siguiendo el centro del marco negro y excluyendo las etiquetas.

En **Ejes**, deje intactos los píxeles. Use escalas lineales. Para X, εₐ en %, introduzca 0 a la izquierda y 12 a la derecha. Para Y, q en kPa, introduzca 0 abajo y 150 arriba. Pulse **Manual** y compruebe que el centro marque (6, 75).

Elija VC de ensayo. Amplíe y pulse el centro del círculo rojo hueco justo a la derecha de X = 6. Espere **6,2 % y 135 kPa**. Si obtiene 132, deshaga con Ctrl+Z y evite la línea continua. Guarde con Ctrl+S y exporte con Ctrl+E. Compruebe A3 y B3 en **读数 1**.

<a name="journey"></a>

## Seguir un tramo y revisar las bifurcaciones

Pulse **Ctrl+Mayús+R**, seleccione una fila y elija **Todo**. Siga el trazo antes y después del cruce. Para elegir la ruta, pulse una parte donde las líneas se distingan con claridad. La vista previa naranja solo modifica los datos al pulsar **Aplicar**.

Si dos líneas se superponen, conserve el tramo compartido cuando esté justificado. Si la salida es dudosa, deje un hueco. Compruebe también el inicio y el extremo final de la curva a mayor escala.

Con **Ctrl+Mayús+U** puede revisar rápidamente ramas de descarga e inicios ocultos por un eje. Compare la dirección a ambos lados del tramo antes de prolongarlo.

<a name="vision"></a>

## Revisar las sugerencias del modelo de visión

Confirme la calibración y pulse **Ctrl+Mayús+I**. Compruebe qué recortes de imagen y textos incluirá la consulta. Puede limitarla a la gráfica o incluir las marcas y una miniatura para aclarar el contexto. Si quiere procesar todo localmente, inicie primero un servicio de visión compatible y compruebe el puerto y el modelo.

Contraste cada propuesta con el original. Revise títulos, unidades, funciones de símbolos y líneas, flechas de referencia y ramas indeterminadas. Use **Aceptar**, **Rechazar** o **Aplazar** según la evidencia. Una sugerencia dudosa puede quedar pendiente. Tras pulsar **A leyenda**, compruebe de nuevo los casos y los roles antes de confirmar.

<a name="literature"></a>

## Capturar una curva y elegir páginas de un PDF

Con una imagen abierta, pulse **Ctrl+Q**. Para pegar e iniciar la captura rápida, use **Ctrl+Mayús+V**. Haga clic en el trazo y revise los límites de cada tramo antes de interpolar. Copie los pares XY o incluya su procedencia para distinguir observaciones, muestras de una tendencia e interpolaciones.

Para revisar parte de una publicación, pulse **Ctrl+B**, seleccione el PDF y la carpeta de borradores, introduzca las páginas y busque los marcos. Compruebe la selección y añada a mano los que falten. El identificador 1.1 indica el primer marco de la primera página. Vincule una tabla fuente solo si coinciden la serie y las unidades. Ejecute la selección y abra el borrador. Si corrige un marco, repita únicamente ese elemento.

<a name="files"></a>

## Importar, guardar y cerrar

Use **Ctrl+I** para importar archivos o **Ctrl+V** para pegar. Si hay un campo de texto activo, cambie el foco al lienzo antes de pegar. Incluya ejes, marcas y leyenda en las capturas. Las transparencias aparecen blancas y en archivos de varias imágenes se usa la primera. HEIC y HEIF requieren los códecs de Windows.

Con **Ctrl+Alt+I** puede importar directamente una gráfica vectorial en PDF de una página, SVG o WMF. Amplíe la imagen y compruebe los nodos y símbolos independientes.

**Ctrl+O** recupera el proyecto con su imagen y calibración. **Ctrl+W** cierra el proyecto y **Alt+F4** sale de la aplicación. Si aparece una pregunta de guardado, **Cancelar** mantiene abierto el trabajo. Resuelva también los borradores o cambios pendientes.

<a name="axes"></a>

## Leer los ejes y comprobar la calibración

Pulse **Leer ejes** y use **Elegir panel**. Compruebe los cuatro bordes, los signos negativos, los decimales, las unidades y las escalas. En **Revisar escala**, el recuadro azul señala la marca actual. El signo ! indica una marca excluida y el asterisco una modificada. Un error elevado al omitir una marca significa que las demás predicen una posición diferente.

Introduzca el valor correcto y pulse Enter o **Recalcular**. Borre cualquier título confundido con una marca. Para una calibración manual, delimite la zona de datos y seleccione dos marcas conocidas bien separadas en cada eje. Compruebe el resultado situando el puntero en una intersección que haya dejado fuera de la calibración.

<a name="scales"></a>

## Practicar con cinco tipos de escala

Elija una gráfica de práctica, guarde el PNG, impórtelo y desactive el ajuste automático. Marque el rectángulo e introduzca directamente los valores impresos, incluso cuando el eje sea logarítmico.

En escala lineal, X va de 0 a 20 e Y de 0 a 100. El centro debe indicar (10, 50). Con X logarítmica de 1 a 10 000 espere (100, 50). Si solo Y es logarítmica, de 0,01 a 100, espere (10, 1). Con ambos ejes logarítmicos, (100, 1).

Para los ejes invertidos, introduzca X de 20 a 0 e Y de 60 abajo a −20 arriba. El centro será (10, 20). Si los extremos coinciden pero el centro falla, revise el tipo de escala. Los ejes logarítmicos exigen valores positivos.

<a name="special"></a>

## Calibrar ejes interiores y marcos múltiples

Use **Todo** para localizar el marco y **Panel** para examinarlo de cerca. Cuando los ejes se crucen dentro de la gráfica, delimite el rectángulo exterior de los datos y use marcas con valores legibles como referencias. El cruce de los ejes no tiene por qué ser una esquina ni el origen.

Respete los signos negativos en los ejes de profundidad. Un eje horizontal superior puede crecer hacia cualquiera de los lados. Si se desconoce el valor de un extremo, use una marca interior. Compruebe cada recuadro por separado para evitar duplicar puntos del gráfico principal. Guarde el proyecto de varios paneles antes de iniciar un borrador individual.

<a name="legend"></a>

## Asignar símbolos, casos y series

Pulse **Confirmar y ver leyenda**. Seleccione una fila y localice el símbolo o la flecha correspondiente en la imagen. Compruebe el color, la forma, el tipo de línea, el rol y el caso. Guarde cada corrección con **Editar fila** y retire las entradas falsas con **Excluir**. Debe quedar al menos una serie.

Para VC, cree una serie de ensayo con círculos y otra de predicción con línea continua. Use nombres distintos y el mismo caso VC para poder compararlas. Confirme las parejas y adopte las series. Si ya hay puntos, cambie las entradas individualmente en **Gestionar series**. En los ejemplos ya preparados puede elegir **Usar series** para conservar las asignaciones.

<a name="pick"></a>

## Añadir, corregir, ordenar y copiar puntos

Active la superposición y desbloquee la serie. Amplíe con la rueda y arrastre con el botón derecho o central para desplazarse. Use **Punto** para marcar centros y **Elegir** para seleccionar. Con el foco en el lienzo, las flechas desplazan un píxel y Mayús+flecha, 0,1 píxeles. Para valores exactos, use **Aplicar XY**.

Pulse **I** para insertar entre vecinos y **P** para volver a marcar. Tab fija la lupa. Haga doble clic dentro y pulse Tab para soltarla. Arrastre con **R** para ordenar o con **E** para borrar. Mayús y arrastre vertical ajustan el pincel. Esc cancela y Ctrl+Z deshace. **V** alterna las curvas.

En **Datos**, seleccione el primer punto de otro tramo y pulse **Dividir**. **Unir** reconecta los tramos. Tras confirmar, Ctrl+C copia XY, Ctrl+Mayús+C añade detalles y Ctrl+Alt+C incluye todas las series con datos del panel. Se copian los nodos anteriores al remuestreo.

<a name="auto"></a>

## Reconocer C14 y confirmar el borrador

Cargue C14 y pulse **Leer ejes**. Compruebe que X vaya de 0 a 20 % e Y de 0 a 14 000 kPa. Pulse **Usar series**. En **Auto**, compruebe los ocho estilos de los cuatro casos. Seleccione la serie actual o todas las visibles y desbloqueadas. Un lote ordinario admite hasta 12 series.

Si un símbolo de la leyenda aparece entre los datos, use **Excluir área** y ajuste el marco al símbolo. Inicie la detección. Cuando aparezca **Pendiente**, pulse **Otra duda** para revisar las marcas naranjas. Examine también los máximos, mínimos y extremos sin marcar. Corrija los trazos antes de pulsar **Confirmar** y lea cualquier advertencia sobre sustitución de datos.

<a name="repair"></a>

## Corregir cruces y trazos interrumpidos

En **Revisar**, recorra los grupos e inspeccione cada punto. **Revisado** deja constancia de la comprobación y conserva la advertencia original sin desplazar el punto. Para un error aislado, arrastre el punto en **Datos**.

Si un tramo entero sigue el trazo equivocado, elija una curva visible y desbloqueada. Use **Retrazar** entre dos nodos originales correctos del mismo tramo continuo. Antes de elegir el segundo extremo, mantenga Mayús y pulse hasta 32 posiciones de guía.

Si dos curvas intercambian sus recorridos después de un cruce, seleccione otra curva editable del mismo rol. Pulse **Intercambiar**, marque el cruce real y compruebe ambos tramos resaltados antes de aplicar.

<a name="sample"></a>

## Volver a muestrear líneas de predicción

Confirme el borrador y abra **Muestreo**. Elija una predicción visible, desbloqueada y con al menos dos nodos. Indique la cantidad de puntos o el intervalo. En un único tramo monótono de X = 0 a 20, 101 puntos dan un paso de 0,2. En una escala porcentual equivale a 0,2 puntos porcentuales.

Para curvas casi verticales, use Y. Para bucles o unidades muy distintas, use la longitud de arco en píxeles. Abra **Vista previa**. Si la desviación supera un píxel, aumente la cantidad o reduzca el intervalo. Esta cifra mide la fidelidad al trazo.

Se conservan los extremos y se respetan los huecos. Pulse **Aplicar** o **Restaurar nodos**. Las observaciones de los ensayos permanecen intactas.

<a name="compare"></a>

## Comparar el ensayo con la predicción

Asigne el mismo caso al ensayo y la predicción. En **Comparar**, fije X para comparar Y o fije Y para comparar X. Localice una observación y compruebe dónde corta la curva de predicción. La diferencia se calcula como **predicción menos observación**. El cálculo utiliza los nodos originales, independientemente de la densidad elegida para exportar.

En un bucle, examine los candidatos morados en orden de recorrido. Pulse **Usar rama** para elegir la intersección correcta. La elección solo afecta a esa fila y dirección. **Borrar** restaura la selección automática. Deje vacíos los valores fuera de rango, los huecos y las intersecciones dudosas. Revise la comparación tras cambiar puntos o calibraciones.

<a name="multi"></a>

## Vincular dos paneles y revisar sus correspondencias

En **Panel**, cree paneles a partir de marcos o combine proyectos individuales. Pruebe con 05a y 05b y su eje X común. En **Vincular**, compruebe los casos y las unidades y elija A y B. Seleccione un nodo de A y examine la posición correspondiente en B. Compruebe los huecos y las intersecciones alternativas cerca de los giros.

Guarde el conjunto y pulse **Ctrl+Mayús+E** para exportar la pareja. La página local de revisión permite examinar los puntos uno a uno. La hoja de tres columnas reúne, por ejemplo, εₐ, q y p′ por serie. Alinee los datos por la variable compartida y la rama, nunca solo por el número de fila. Repita la vinculación si modifica la calibración o los puntos.

<a name="pair"></a>

## Combinar dos gráficas para el mismo valor de q

Este procedimiento requiere dos proyectos confirmados con ejes lineales y exactamente los mismos píxeles de origen. Use q en MPa. El ejemplo habitual 05a está en kPa.

Importe la imagen completa y prepare B con p′ en MPa o e sin dimensiones en horizontal y q en vertical. Confirme los datos de ensayo. Una trayectoria debe tener al menos dos nodos. Guarde `B.plotpicker`. Importe de nuevo la misma imagen y prepare A con εₐ en % y q en MPa. Compruebe las flechas y la presión o índice de huecos inicial. Guarde `A.plotpicker`.

Desde A pulse **Ctrl+Mayús+E**, seleccione B y cree un libro. B se abre en modo de lectura. Revise el nodo de A y sus vecinos en B. Conserve el orden de carga, descarga y recarga. Ordenar únicamente por q mezclaría ramas.

<a name="cu-density"></a>

## Separar curvas CU del mismo color

Para gráficas de ensayos CU de arena de Toyoura, prepare el panel A de deformación y esfuerzo y el panel B de trayectoria de esfuerzos. Compruebe las puntas de las flechas que asignan cada caso. Siga por separado las ramas ascendentes, descendentes y de recarga.

El muestreo adaptativo CU utiliza de forma predeterminada hasta 49 nodos originales por caso. Empiece por las filas de mayor riesgo. Compare la correspondencia estricta para el mismo valor de q con la lectura restringida por el máximo o mínimo. Conserve el valor real de q en B y el criterio usado. En el análisis o la exportación por pares, use `--cu-points` para cambiar la cantidad o `--cu-uniform` para espaciar los puntos por longitud de arco.

<a name="cu-active"></a>

## Registrar decisiones y tratar retornos ausentes

Abra la página de revisión activa en la carpeta del análisis. Compare ambas trayectorias completas antes y después del cruce. Siga cada una hasta que vuelvan a separarse. Decida solo si la imagen justifica la elección. Guarde las respuestas y páselas al nuevo análisis con `--cu-answers`. Use `--cu-library` para conservar las decisiones confirmadas y compruebe cada correspondencia transferida a otra imagen.

Si la rama de retorno falta o está oculta, contraste las hipótesis disponibles con la referencia de presión constante. Conserve cada hipótesis por separado. Si la evidencia no basta para elegir, deje p′ vacío en la tabla principal y anote el motivo de la incertidumbre.

<a name="cu-feedback"></a>

## Revisar rutas alternativas y recalcular los extremos

Abra la página de candidatos en la carpeta de la imagen analizada. Recorra las opciones con las flechas y compare las ramas a ambos lados del giro. Compruebe el sentido de recorrido y los puntos vecinos antes de fijar una referencia.

En la página de giros, seleccione el recorrido y use el archivo guardado con `--cu-route`. En la página de máximos y mínimos, marque las referencias y páselas con `--cu-pins`. Vuelva a procesar la imagen en una carpeta nueva. Compare las superposiciones anterior y posterior, incluidas las ramas adyacentes. Una sola decisión puede cambiar un tramo largo. Revise también las sugerencias procedentes de otras figuras antes de aceptarlas.

<a name="export"></a>

## Exportar a Excel, TXT y DAT

Confirme el borrador con al menos un punto, resuelva las vistas previas y guarde el proyecto. Se incluyen las series ocultas o bloqueadas con datos y el muestreo aplicado a las predicciones.

**Ctrl+E** crea un XLSX incluso sin Excel instalado. En **读数 1**, los datos empiezan en la fila 3. En C14, las columnas A/B corresponden al ensayo del caso 800 y C/D a su predicción. E separa los casos. En los ajustes de columnas active, si lo necesita, u hacia la derecha, v hacia abajo, método y notas. Edite las lecturas y respete las fórmulas de reconstrucción.

**Archivo → Exportar TXT** genera texto UTF-8 con BOM, encabezados y tabuladores. Importe nombres como texto. **Exportar DAT** genera UTF-8 sin BOM. Omita las líneas que empiezan por #. Cada fila contiene X e Y separadas por tabulador. Una línea vacía divide tramos. El valor 12 % se guarda como 12.

<a name="batch"></a>

## Procesar archivos por lotes desde PowerShell

Abra PowerShell en la carpeta de instalación. El siguiente ejemplo procesa la imagen completa, incluidos los demás paneles, en una carpeta nueva. Busque el XLSX, el borrador editable y el informe JSON. En la versión 0.3.0, la prueba con esta imagen produjo 1629 puntos candidatos en tres hojas de lecturas.

~~~powershell
$out = Join-Path $env:TEMP ("PlotPicker-" + [guid]::NewGuid())
.\plotpicker.cmd documents ".\resources\05_VC_HC_试验与预测.png" -o $out
Get-ChildItem -LiteralPath $out
~~~

Use `whole` para agrupar las páginas de cada imagen en un borrador. Con `scan`, compruebe `index.json`, `overlay.svg` y `draft.json`. Para continuar en el área de trabajo, abra el archivo `.plotdraft`. El análisis de directorios cubre el primer nivel. Para repetir una lectura, use una imagen intacta y un archivo de puntos de hasta 256 KiB.

Si guardó el proyecto como `practice.plotpicker`, puede exportarlo así.

~~~powershell
.\plotpicker.cmd export ".\practice.plotpicker" -o ".\result.xlsx"
.\plotpicker.cmd scan --help
~~~

<a name="keys"></a>

## Atajos de teclado y activación

**Alt+F**, **Alt+E**, **Alt+V** y **Alt+H** abren Archivo, Editar, Ver y Ayuda. Ctrl+I importa una imagen, Ctrl+O abre un proyecto y Ctrl+S guarda. Ctrl+Z deshace y Ctrl+Y rehace. Esc cancela la edición o la vista previa. Use Ctrl+Mayús+A para revisar toda la imagen y Ctrl+Mayús+R para un tramo. En el manual, Ctrl+F busca texto y Ctrl+P imprime.

El título muestra el estado de activación o los días restantes de la prueba de 30 días. En **Ayuda → Registro y licencia**, copie el ID del equipo, siga las instrucciones y pulse **Activar**. Tras el vencimiento podrá consultar y guardar. Para marcar puntos, crear o confirmar borradores, exportar o procesar por consola necesitará una licencia válida. Mantenga privados los datos de activación.

<a name="updates"></a>

## Instalar y actualizar en Windows x64

En Assets de la publicación de GitHub, descargue el EXE independiente o extraiga por completo el ZIP. Compruebe el SHA-256 del archivo elegido. Los archivos automáticos de código fuente contienen solo documentación. Guarde el trabajo y cierre la versión anterior antes de instalar. Mantenga el directorio de instalación si actualiza.

La aplicación instalada busca actualizaciones unos cuatro segundos después de iniciarse. También puede abrir **Ayuda → Acerca de PlotPicker** y elegir **Buscar actualizaciones**. Compruebe la versión y el tamaño antes de descargar. El programa verifica la firma del manifiesto y el resumen del instalador. Cuando pida confirmación, puede seguir trabajando o aceptar para salir y abrir el instalador. Reinicie y compruebe la versión.

<a name="faq"></a>

## Solucionar problemas antes de entregar los datos

**Al pulsar no aparece ningún punto.** Vuelva a **Datos**, confirme la calibración, muestre la superposición, desbloquee la serie y active **Punto** en lugar de **Elegir**.

**La exportación está desactivada.** Aplique las entradas, cierre las vistas previas y compruebe que hay al menos un punto. Confirme el borrador y espere a que termine la detección.

**El libro se guardó pero no se abrió.** Busque la ruta mostrada y use Abrir con para elegir Excel o WPS. Cierre el archivo de destino o elija otro nombre.

**Las cantidades no coinciden.** Revise el panel, el lado del eje, el muestreo y los cortes. Compare el primer y último punto y los extremos de cada serie con la imagen original. Conserve el proyecto junto al resultado.
