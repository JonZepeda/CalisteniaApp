# Plan de Implementación: Aplicación de Escritorio C# para Calistenia 🏋️‍♂️💻

Para lograr **la interfaz más premium, moderna y nativa posible** en Windows, utilizaremos **WPF (Windows Presentation Foundation) sobre .NET 9**. 

Crearemos una ventana personalizada sin bordes clásicos (borderless), con un diseño de cristal esmerilado (glassmorphism), tema oscuro profundo y acentos de luces de neón. Todo el diseño visual se definirá directamente en XAML para asegurar un rendimiento del 100% y compatibilidad inmediata sin depender de librerías visuales externas pesadas que puedan fallar en la compilación.

---

## 🛠️ Arquitectura y Tecnologías Propuestas

1. **Interfaz Gráfica (WPF Custom Chrome)**:
   - Ventana sin bordes nativos de Windows, con barra de título personalizada y botones de control modernos.
   - Panel izquierdo de navegación con efectos hover fluidos.
   - Pestañas con transiciones y paneles con esquinas redondeadas, fondo translúcido y bordes con degradados de neón.
   - Scrollbars, TextBox y botones personalizados para encajar con el tema oscuro.

2. **Base de Datos (Excel)**:
   - Integración con **ClosedXML** para escribir y leer directamente un archivo `.xlsx` real en la misma carpeta (`Historial_Peso.xlsx`).
   - Si el archivo no existe al iniciar la app, se creará automáticamente con encabezados limpios (`Fecha` y `Peso (kg)`).

3. **Lector Dinámico de Rutina**:
   - Parseador de Markdown integrado en C#. La aplicación leerá tu archivo [Plan_Entrenamiento_Calistenia.md](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/Plan_Entrenamiento_Calistenia.md) dinámicamente. 
   - Si decides modificar tu rutina en el archivo Markdown en el futuro, los cambios se reflejarán inmediatamente en la aplicación.

4. **Gráfico de Peso a Medida (Canvas Core)**:
   - En lugar de usar librerías de gráficos pesadas, dibujaremos un gráfico de líneas vectoriales dinámico y minimalista directamente en un control `Canvas` de WPF, usando líneas de neón cian, nodos brillantes y etiquetas de escala.

5. **Entrenador Interactivo (Temporizador)**:
   - Panel de entrenamiento con un temporizador circular para los ejercicios de tiempo (Caminata de oso, Plancha, Escaladores) y los descansos.
   - Alertas sonoras del sistema al terminar un intervalo o ronda.

---

## Propuesta de Cambios

### [NEW] [CalisteniaApp.csproj](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/CalisteniaApp.csproj)
Define el proyecto .NET 9 de tipo WPF con la dependencia `ClosedXML` para manejar Excel.

### [NEW] [App.xaml](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/App.xaml) & [App.xaml.cs](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/App.xaml.cs)
Estilos y disparadores de recursos visuales globales para los botones, entradas de texto y scrollbars en modo oscuro.

### [NEW] [MainWindow.xaml](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/MainWindow.xaml)
Define la estructura visual en XAML:
- Ventana sin bordes con bordes redondeados y sombra.
- Barra de control superior (Minimizar, Cerrar, Arrastrar).
- Menú lateral (Inicio, Rutina, Historial y Peso).
- Vista de Registro de Peso con tabla del historial y el gráfico dinámico.
- Vista del Reproductor de Entrenamiento (Temporizadores y lista de ejercicios).

### [NEW] [MainWindow.xaml.cs](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/MainWindow.xaml.cs)
Controlador principal en C# que implementa:
- Arrastre de ventana con `DragMove()`.
- Lectura de tu archivo Markdown `Plan_Entrenamiento_Calistenia.md` usando expresiones regulares simples para extraer fases y ejercicios.
- Lógica del temporizador (`DispatcherTimer`) con alarmas sonoras.
- Creación, lectura y escritura del archivo Excel `Historial_Peso.xlsx` usando `ClosedXML`.
- Renderizado del gráfico de peso en el Canvas.

---

## Plan de Verificación y Compilación
1. **Crear y Restaurar**: Ejecutar `dotnet restore` para descargar e instalar ClosedXML.
2. **Compilar y Ejecutar**: Ejecutar `dotnet run` para iniciar la aplicación y verificar que la ventana se renderiza perfectamente en modo oscuro.
3. **Guardar Peso**: Registrar un peso (ej. `75.5 kg`), verificar que aparece en la tabla y que se crea/actualiza el archivo `Historial_Peso.xlsx`.
4. **Verificar Gráfico**: Añadir un segundo peso con fecha diferente y comprobar que el gráfico de líneas se traza correctamente.
5. **Verificar Rutina**: Iniciar el entrenamiento de Calistenia y comprobar el temporizador de ejercicios.
