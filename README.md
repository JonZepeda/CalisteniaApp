# Calistenia Pro

Aplicación de escritorio para Windows (WPF, .NET 9) que convierte un plan de entrenamiento de calistenia y running en una experiencia interactiva: reproductor de entrenamiento guiado con temporizadores, registro de peso corporal respaldado en Excel, y un historial en calendario mensual — todo con una interfaz oscura, sin bordes y con acentos de neón.

![.NET 9](https://img.shields.io/badge/.NET-9.0-512BD4) ![WPF](https://img.shields.io/badge/WPF-Windows-0078D6)

## Características

- **Dashboard**: sugiere la rutina del día según el día de la semana y muestra el estado de la semana activa.
- **Reproductor de entrenamiento**: guía paso a paso por fases (movilidad, circuito principal, vuelta a la calma), con temporizador circular, descansos automáticos entre ejercicios y rondas, alertas sonoras, e imágenes de referencia para los ejercicios del circuito principal.
- **Control de peso**: registro de peso corporal con nota, guardado directamente en un archivo `.xlsx` mediante ClosedXML, y un gráfico de evolución dibujado a mano sobre un `Canvas` (sin librerías de gráficos externas).
- **Historial**: calendario mensual navegable que marca los días entrenados vs. no entrenados, con opción de marcar un día como completado manualmente.
- **Rutina dinámica**: la app parsea `Plan_Entrenamiento_Calistenia.md` al iniciar — modificar ese archivo actualiza la rutina sin tocar el código.

## Requisitos

- Windows 10/11
- [.NET 9 SDK](https://dotnet.microsoft.com/download) para compilar/ejecutar desde el código fuente

## Uso

```bash
dotnet build     # compilar
dotnet run       # ejecutar en modo desarrollo
```

### Generar un ejecutable independiente

```bash
dotnet publish -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true
```

El `.exe` resultante (`bin/Release/net9.0-windows/win-x64/publish/CalisteniaApp.exe`) es autocontenido: no requiere tener .NET instalado en la máquina destino.

## Estructura del proyecto

| Archivo | Contenido |
|---|---|
| `MainWindow.xaml` / `MainWindow.xaml.cs` | Interfaz y lógica completa de la aplicación |
| `Plan_Entrenamiento_Calistenia.md` | Fuente de la rutina de ejercicios, parseada dinámicamente |
| `guia_ejercicios.md` | Guía de técnica de los ejercicios del circuito principal |
| `images/` | Imágenes de referencia visual por ejercicio |
| `Registro_Peso.xlsx` | Historial de peso y entrenamientos (generado localmente, no versionado) |

Ver [`CLAUDE.md`](./CLAUDE.md) para una descripción más detallada de la arquitectura interna.

## Licencia

Proyecto personal sin licencia formal.
