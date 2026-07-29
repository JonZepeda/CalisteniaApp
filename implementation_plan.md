# Plan de Implementación: Guía Visual de Técnica de Ejercicios 🏋️‍♂️ℹ️

Para que puedas visualizar la técnica correcta de **cada uno de los ejercicios** directamente en tu aplicación sin depender de archivos de imagen externos, implementaremos una **Guía Visual de Técnica (Modal Interactivo)**.

---

## 🎨 Características de la Guía Visual

1. **Botón de Información `ℹ️` en cada Ejercicio**:
   - En la lista de ejercicios del Workout Player (Entrenamiento Activo), añadiremos un botón `ℹ️ Ver Técnica` al lado de cada movimiento.
   
2. **Tarjeta de Referencia Visual (Popup / Modal)**:
   Al presionar el botón o hacer clic en el ejercicio, se abrirá un panel desplegable con:
   - **Diagrama Vectorial de Postura**: Representación gráfica limpia en código vectorial XAML con acentos de neón indicando la alineación recta del cuerpo y ángulos de rodilla/codos.
   - **Músculos Objetivos (Target Muscles)**: Lista visual de músculos primarios y secundarios involucrados.
   - **Guía Paso a Paso (Paso 1, 2 y 3)**: Instrucciones claras para preparar, ejecutar y terminar el movimiento.
   - **Errores Comunes a Evitar**: Consejos clave para evitar lesiones (ej. *"Evitar caer la cadera en plancha"*, *"Mantener talones plantados en sentadillas"*).

---

## 🛠️ Modificaciones de Archivos

### [MODIFY] [MainWindow.xaml](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/MainWindow.xaml)
- Añadir el botón `ℹ️ Técnica` en la tarjeta del ejercicio activo.
- Diseñar el control flotante (Modal Overlay) para mostrar los detalles del ejercicio y el diagrama vectorial.

### [MODIFY] [MainWindow.xaml.cs](file:///c:/Users/jzepe/OneDrive/Escritorio/Calistenia/MainWindow.xaml.cs)
- Enriquecer la clase `Exercise` con campos para:
  - `StepByStep` (instrucciones paso a paso).
  - `CommonMistakes` (errores comunes).
  - `TargetMuscles` (músculos activados).
- Agregar la lógica para abrir/cerrar el popup de técnica al hacer clic.

---

## Plan de Verificación
1. **Compilación**: Ejecutar `dotnet build` para asegurar 0 errores.
2. **Prueba Visual**: Probar el botón `ℹ️ Técnica` en la app para verificar que abre la tarjeta de referencia con los consejos de postura para cada ejercicio.
