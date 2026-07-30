using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;
using System.Windows.Threading;
using ClosedXML.Excel;

namespace CalisteniaApp
{
    public partial class MainWindow : Window
    {
        // Lists of parsed exercises
        private List<Exercise> _calisteniaExercises = new List<Exercise>();
        private List<Exercise> _runningExercises = new List<Exercise>();
        private List<Exercise> _flexibilidadExercises = new List<Exercise>();

        // Active workout state
        private string _activeRoutineName = "";
        private List<Exercise> _activeExercises = new List<Exercise>();
        private int _currentExerciseIndex = 0;
        private int _currentRound = 1;
        private int _totalRounds = 4;
        private int _timerSecondsRemaining = 0;
        private int _exerciseRestDuration = 30; // seconds
        private int _roundRestDuration = 120;  // seconds (2 min)
        private bool _isResting = false;
        private bool _isRoundRest = false;
        private bool _isTimerRunning = false;
        private DispatcherTimer _workoutTimer;
        private int _totalSecondsForProgress = 0;

        // Excel Database History Lists
        public List<WeightRecord> WeightHistoryList { get; set; } = new List<WeightRecord>();
        public List<WorkoutRecord> WorkoutHistoryList { get; set; } = new List<WorkoutRecord>();
        public List<NutritionRecord> NutritionHistoryList { get; set; } = new List<NutritionRecord>();

        // Monthly history calendar state
        private DateTime _calendarViewMonth = new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);

        public MainWindow()
        {
            InitializeComponent();
            
            // Set up WPF timer
            _workoutTimer = new DispatcherTimer();
            _workoutTimer.Interval = TimeSpan.FromSeconds(1);
            _workoutTimer.Tick += WorkoutTimer_Tick;

            // Load and parse markdown routine
            LoadRoutineFromMarkdown();

            // Load history from Excel
            LoadHistoryFromExcel();

            // Setup Dashboard View
            SetupDashboard();
            
            // Update sidebar info
            UpdateSidebarStats();
        }

        #region Window Control Events
        private void TitleBar_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount == 2)
            {
                // Toggle Maximize/Normal
                this.WindowState = this.WindowState == WindowState.Maximized ? WindowState.Normal : WindowState.Maximized;
            }
            else
            {
                this.DragMove();
            }
        }

        private void BtnMinimize_Click(object sender, RoutedEventArgs e)
        {
            this.WindowState = WindowState.Minimized;
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            this.Close();
        }
        #endregion

        #region Navigation
        private void NavBtn_Checked(object sender, RoutedEventArgs e)
        {
            if (MainTabs == null) return;
            
            var radioButton = sender as RadioButton;
            if (radioButton == null) return;

            switch (radioButton.Content.ToString())
            {
                case "Inicio":
                    MainTabs.SelectedIndex = 0;
                    SetupDashboard(); // refresh
                    break;
                case "Entrenamiento":
                    MainTabs.SelectedIndex = 1;
                    break;
                case "Control de Peso":
                    MainTabs.SelectedIndex = 2;
                    // Redraw chart when entering tab
                    Dispatcher.BeginInvoke(new Action(() => DrawWeightChart()), DispatcherPriority.Background);
                    break;
                case "Nutrición":
                    MainTabs.SelectedIndex = 3;
                    Dispatcher.BeginInvoke(new Action(() => DrawNutritionChart()), DispatcherPriority.Background);
                    break;
                case "Historial":
                    MainTabs.SelectedIndex = 4;
                    PopulateMonthlyCalendar();
                    break;
            }
        }
        #endregion

        #region Routine Markdown Parser
        private void LoadRoutineFromMarkdown()
        {
            string filePath = System.IO.Path.Combine(AppContext.BaseDirectory, "Plan_Entrenamiento_Calistenia.md");
            string statusSuffix;
            string[] lines;

            if (File.Exists(filePath))
            {
                lines = File.ReadAllLines(filePath);
                statusSuffix = "Plan_Entrenamiento_Calistenia.md";
            }
            else
            {
                lines = ReadEmbeddedRoutineMarkdown();
                statusSuffix = "Plan_Entrenamiento_Calistenia.md (incrustado)";
            }

            try
            {
                string currentRoutine = "";
                string currentPhase = "";
                Exercise? currentExercise = null;

                _calisteniaExercises.Clear();
                _runningExercises.Clear();
                _flexibilidadExercises.Clear();

                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i].Trim();
                    if (string.IsNullOrWhiteSpace(line)) continue;

                    // Detect Routine type
                    if (line.StartsWith("## ") && line.Contains("Calistenia"))
                    {
                        if (currentExercise != null) { _calisteniaExercises.Add(currentExercise); currentExercise = null; }
                        currentRoutine = "Calistenia";
                        currentPhase = "";
                        continue;
                    }
                    else if (line.StartsWith("## ") && line.Contains("Running"))
                    {
                        if (currentExercise != null) { _calisteniaExercises.Add(currentExercise); currentExercise = null; }
                        currentRoutine = "Running";
                        currentPhase = "";
                        continue;
                    }
                    else if (line.StartsWith("## ") && line.Contains("Flexibilidad"))
                    {
                        if (currentExercise != null) { _calisteniaExercises.Add(currentExercise); currentExercise = null; }
                        currentRoutine = "Flexibilidad";
                        currentPhase = "";
                        continue;
                    }

                    // Detect Phase
                    if (line.StartsWith("### "))
                    {
                        if (currentExercise != null && currentRoutine == "Calistenia")
                        {
                            _calisteniaExercises.Add(currentExercise);
                            currentExercise = null;
                        }
                        currentPhase = line.Replace("###", "").Trim();
                        continue;
                    }

                    // Parse Exercise in Calistenia
                    if (currentRoutine == "Calistenia")
                    {
                        if (currentPhase.Contains("Fase 1") || currentPhase.Contains("Movilidad"))
                        {
                            if (Regex.IsMatch(line, @"^\d+\.\s+\*\*"))
                            {
                                var match = Regex.Match(line, @"^\d+\.\s+\*\*(.+?)\*\*:\s*(.+)");
                                if (match.Success)
                                {
                                    var exe = new Exercise
                                    {
                                        Name = match.Groups[1].Value.Trim(),
                                        Phase = "Fase 1: Movilidad Dinámica",
                                        Volume = match.Groups[2].Value.Trim(),
                                        Focus = "Preparación articular",
                                        IsTimeBased = match.Groups[2].Value.Contains("segundos") || match.Groups[2].Value.Contains("min"),
                                        Seconds = ParseSeconds(match.Groups[2].Value)
                                    };
                                    _calisteniaExercises.Add(exe);
                                }
                            }
                        }
                        else if (currentPhase.Contains("Fase 2") || currentPhase.Contains("Circuito"))
                        {
                            if (Regex.IsMatch(line, @"^\d+\.\s+\*\*"))
                            {
                                if (currentExercise != null) _calisteniaExercises.Add(currentExercise);
                                var match = Regex.Match(line, @"^\d+\.\s+\*\*(.+?)\*\*");
                                if (match.Success)
                                {
                                    currentExercise = new Exercise
                                    {
                                        Name = match.Groups[1].Value.Trim(),
                                        Phase = "Fase 2: Circuito Principal"
                                    };
                                }
                            }
                            else if (line.StartsWith("-") && currentExercise != null)
                            {
                                if (line.Contains("Enfoque:"))
                                {
                                    currentExercise.Focus = CleanMarkdownText(line.Substring(line.IndexOf("Enfoque:") + 8));
                                }
                                else if (line.Contains("Volumen:"))
                                {
                                    string vol = CleanMarkdownText(line.Substring(line.IndexOf("Volumen:") + 8));
                                    currentExercise.Volume = vol;
                                    currentExercise.IsTimeBased = vol.Contains("segundos") || vol.Contains("segundo") || vol.Contains("min");
                                    currentExercise.Seconds = ParseSeconds(vol);
                                }
                                else if (line.Contains("Técnica:"))
                                {
                                    currentExercise.Technique = CleanMarkdownText(line.Substring(line.IndexOf("Técnica:") + 8));
                                }
                            }
                        }
                        else if (currentPhase.Contains("Fase 3") || currentPhase.Contains("Vuelta"))
                        {
                            if (line.StartsWith("-") || Regex.IsMatch(line, @"^\d+\."))
                            {
                                var exe = new Exercise
                                {
                                    Name = "Vuelta a la Calma",
                                    Phase = "Fase 3: Vuelta a la Calma",
                                    Volume = "3 minutos",
                                    Focus = "Estabilizar pulsaciones",
                                    Technique = line.TrimStart('-', '1', '2', '3', '.', ' '),
                                    IsTimeBased = true,
                                    Seconds = 180
                                };
                                _calisteniaExercises.Add(exe);
                            }
                        }
                    }
                    // Parse Exercise in Running
                    else if (currentRoutine == "Running")
                    {
                        if (Regex.IsMatch(line, @"^\d+\.\s+\*\*"))
                        {
                            var match = Regex.Match(line, @"^\d+\.\s+\*\*(.+?)\*\*:\s*(.+)");
                            if (match.Success)
                            {
                                string name = match.Groups[1].Value.Trim();
                                string vol = match.Groups[2].Value.Trim();
                                var exe = new Exercise
                                {
                                    Name = name,
                                    Phase = "Running (Cardio)",
                                    Volume = vol,
                                    Focus = "Cardio y Resistencia",
                                    IsTimeBased = vol.Contains("min") || vol.Contains("segundos"),
                                    Seconds = ParseSeconds(vol)
                                };
                                _runningExercises.Add(exe);
                            }
                        }
                    }
                    // Parse Exercise in Flexibilidad
                    else if (currentRoutine == "Flexibilidad")
                    {
                        if (Regex.IsMatch(line, @"^\d+\.\s+\*\*"))
                        {
                            var match = Regex.Match(line, @"^\d+\.\s+\*\*(.+?)\*\*:\s*(.+)");
                            if (match.Success)
                            {
                                string name = match.Groups[1].Value.Trim();
                                string tech = match.Groups[2].Value.Trim();
                                var exe = new Exercise
                                {
                                    Name = name,
                                    Phase = "Viernes: Flexibilidad",
                                    Volume = "30-45 segundos",
                                    Focus = "Estiramiento y recuperación",
                                    Technique = tech,
                                    IsTimeBased = true,
                                    Seconds = 40 // default to 40s
                                };
                                _flexibilidadExercises.Add(exe);
                            }
                        }
                    }
                }

                // Add the last exercise of Calistenia circuit
                if (currentExercise != null)
                {
                    _calisteniaExercises.Add(currentExercise);
                }

                RoutineStatusText.Text = statusSuffix;
            }
            catch
            {
                LoadFallbackRoutine();
                RoutineStatusText.Text = "Error al parsear Markdown (Usando default)";
            }
        }

        private string[] ReadEmbeddedRoutineMarkdown()
        {
            var assembly = System.Reflection.Assembly.GetExecutingAssembly();
            string resourceName = assembly.GetManifestResourceNames()
                .First(n => n.EndsWith("Plan_Entrenamiento_Calistenia.md"));

            using var stream = assembly.GetManifestResourceStream(resourceName)!;
            using var reader = new StreamReader(stream);
            var lines = new List<string>();
            string? line;
            while ((line = reader.ReadLine()) != null)
            {
                lines.Add(line);
            }
            return lines.ToArray();
        }

        private string CleanMarkdownText(string text)
        {
            return text.Replace("**", "").Replace("*", "").Trim();
        }

        private int ParseSeconds(string val)
        {
            var sMatch = Regex.Match(val, @"(\d+)\s*segundos");
            if (sMatch.Success) return int.Parse(sMatch.Groups[1].Value);

            var sMatch2 = Regex.Match(val, @"(\d+)\s*s\b");
            if (sMatch2.Success) return int.Parse(sMatch2.Groups[1].Value);

            var mMatch = Regex.Match(val, @"(\d+)-(\d+)\s*min");
            if (mMatch.Success) return int.Parse(mMatch.Groups[2].Value) * 60;

            var mMatch2 = Regex.Match(val, @"(\d+)\s*min");
            if (mMatch2.Success) return int.Parse(mMatch2.Groups[1].Value) * 60;

            return 0;
        }

        private void LoadFallbackRoutine()
        {
            // Calistenia
            _calisteniaExercises = new List<Exercise>
            {
                new Exercise { 
                    Name = "Círculos de Muñecas y Hombros", 
                    Phase = "Fase 1: Movilidad Dinámica", 
                    Volume = "30 segundos", 
                    Focus = "Proteger articulaciones de muñecas y hombros", 
                    IsTimeBased = true, 
                    Seconds = 30,
                    TargetMuscles = "Articulaciones de muñeca, manguito rotador y hombros",
                    StepByStep = "1. Junta las manos entrelazando dedos y gira suavemente las muñecas en círculos.\n2. Extiende brazos a los lados y realiza círculos amplios con los hombros hacia adelante y atrás.",
                    CommonMistakes = "❌ Moverse de forma brusca sin calentamiento previo.\n❌ Forzar la articulación en caso de dolor."
                },
                new Exercise { 
                    Name = "Rotación de Torso al Pie Opuesto (Windmills)", 
                    Phase = "Fase 1: Movilidad Dinámica", 
                    Volume = "10 repeticiones por lado", 
                    Focus = "Calentar torso y flexibilidad lumbar", 
                    IsTimeBased = false,
                    TargetMuscles = "Isquiotibiales, Oblicuos, Lumbares y Columna vertebral",
                    StepByStep = "1. Separa piernas el doble del ancho de hombros con brazos extendidos en cruz.\n2. Flexiona el torso e intenta tocar la punta del pie contrario con la mano opuesta.\n3. Mantén la mirada en la mano libre levantada hacia el techo.",
                    CommonMistakes = "❌ Doblar excesivamente las rodillas al bajar.\n❌ Forzar el toque si falta flexibilidad."
                },
                new Exercise { 
                    Name = "Balanceo de Piernas Libres", 
                    Phase = "Fase 1: Movilidad Dinámica", 
                    Volume = "10 oscilaciones por pierna", 
                    Focus = "Calentar articulación de la cadera", 
                    IsTimeBased = false,
                    TargetMuscles = "Flexores de cadera, Glúteo mayor e Isquiotibiales",
                    StepByStep = "1. Apóyate levemente en una pared o mantén el equilibrio sobre un pie.\n2. Balancea la pierna libre de adelante hacia atrás de forma rítmica y fluida.",
                    CommonMistakes = "❌ Descontrolar el torso balanceándolo hacia adelante y atrás."
                },
                
                new Exercise { 
                    Name = "Flexiones de Brazos (Push-ups)", 
                    Phase = "Fase 2: Circuito Principal", 
                    Volume = "8 a 12 repeticiones", 
                    Focus = "Pecho, tríceps y hombro anterior", 
                    Technique = "Cuerpo alineado, abdomen apretado. Baja rozando el suelo y empuja explosivo.",
                    TargetMuscles = "Pectoral Mayor, Tríceps Braquial, Deltoides Anterior y Core",
                    StepByStep = "1. Manos apoyadas al ancho de los hombros en el suelo.\n2. Cuerpo completamente recto alineando cabeza, espalda y talones.\n3. Baja doblando codos a 45° hasta rozar el suelo con el pecho.\n4. Empuja con fuerza hasta extender los brazos.",
                    CommonMistakes = "❌ Dejar caer la cadera hacia abajo.\n❌ Abrir los codos a 90° respecto al cuerpo.\n❌ No bajar completamente el pecho."
                },
                new Exercise { 
                    Name = "Sentadillas Profundas (Squats)", 
                    Phase = "Fase 2: Circuito Principal", 
                    Volume = "15 a 20 repeticiones", 
                    Focus = "Cuádriceps, glúteos y core", 
                    Technique = "Pies al ancho de hombros. Baja cadera rompiendo paralelo, torso erguido.",
                    TargetMuscles = "Cuádriceps, Glúteo Mayor, Isquiotibiales y Abdomen",
                    StepByStep = "1. Pies al ancho de los hombros con puntas levemente hacia afuera.\n2. Empuja la cadera hacia atrás y abajo como si fueras a sentarte.\n3. Rompe el paralelo de las rodillas manteniendo los talones pegados al suelo.\n4. Empuja con fuerza a través de los talones para ponerte de pie.",
                    CommonMistakes = "❌ Despegar los talones del suelo.\n❌ Meter las rodillas hacia adentro al subir (valgo).\n❌ Encorvar la espalda."
                },
                new Exercise { 
                    Name = "Caminata de Oso a Plancha Baja", 
                    Phase = "Fase 2: Circuito Principal", 
                    Volume = "45 segundos continuos", 
                    Focus = "Hombros y core completo", 
                    Technique = "En cuadrupedia con rodillas suspendidas, avanza, transiciona a plancha baja, sostén 2s y regresa.", 
                    IsTimeBased = true, 
                    Seconds = 45,
                    TargetMuscles = "Core profundo, Hombros (Deltoides), Serrato anterior y Cuádriceps",
                    StepByStep = "1. Posición de cuadrupedia despegando las rodillas a 2 cm del suelo.\n2. Avanza dos pasos moviendo mano y pie opuestos.\n3. Pasa a apoyar antebrazos en plancha baja reteniendo 2 segundos.\n4. Regresa a las manos y retrocede dos pasos.",
                    CommonMistakes = "❌ Levantar demasiado la cadera como una pirámide.\n❌ Apoyar las rodillas en el piso durante el recorrido."
                },
                new Exercise { 
                    Name = "Zancadas Alternas hacia Atrás (Reverse Lunges)", 
                    Phase = "Fase 2: Circuito Principal", 
                    Volume = "10 repeticiones por pierna", 
                    Focus = "Piernas, glúteos y estabilidad", 
                    Technique = "Da paso firme atrás bajando rodilla casi a tocar el suelo. Evita balanceos.",
                    TargetMuscles = "Cuádriceps, Glúteo Mayor e Isquiotibiales",
                    StepByStep = "1. De pie erguido, da un paso largo firme hacia atrás.\n2. Flexiona la rodilla trasera bajándola casi a tocar el suelo en ángulo de 90°.\n3. Mantén la rodilla delantera fija sin que sobrepase la punta del pie.\n4. Empuja con el talón delantero para volver al punto inicial.",
                    CommonMistakes = "❌ Inclinarse demasiado hacia adelante.\n❌ Tambalear la rodilla delantera de lado a lado."
                },
                new Exercise { 
                    Name = "Escaladores de Montaña Controlados (Mountain Climbers)", 
                    Phase = "Fase 2: Circuito Principal", 
                    Volume = "40 segundos continuos", 
                    Focus = "Transmisión de fuerza, core y resistencia", 
                    Technique = "Posición de flexión alta. Lleva rodillas al pecho de forma fluida.", 
                    IsTimeBased = true, 
                    Seconds = 40,
                    TargetMuscles = "Recto Abdominal, Flexores de Cadera, Hombros y Cardio",
                    StepByStep = "1. Colócate en posición de plancha alta con brazos rectos bajo hombros.\n2. Trae una rodilla al pecho rápidamente sin subir la cadera.\n3. Alterna las piernas continuamente con ritmo constante.",
                    CommonMistakes = "❌ Rebotar la cadera arriba y abajo.\n❌ Desplazar los hombros por detrás de las manos."
                },
                
                new Exercise { 
                    Name = "Vuelta a la Calma", 
                    Phase = "Fase 3: Vuelta a la Calma", 
                    Volume = "3 minutos", 
                    Focus = "Estabilizar pulsaciones y respiración", 
                    Technique = "Camina despacio y realiza respiraciones profundas diafragmáticas.", 
                    IsTimeBased = true, 
                    Seconds = 180,
                    TargetMuscles = "Sistema Nervioso y Ritmo Cardíaco",
                    StepByStep = "1. Camina suavemente por tu cuarto sin detenerte en seco.\n2. Inhala profundo por la nariz en 4 segundos y exhala despacio por la boca.",
                    CommonMistakes = "❌ Sentarse o tumbarse de golpe tras el circuito."
                }
            };

            // Running
            _runningExercises = new List<Exercise>
            {
                new Exercise { Name = "Calentamiento (Caminata ágil)", Phase = "Running (Cardio)", Volume = "5 minutos", Focus = "Elevar temperatura", IsTimeBased = true, Seconds = 300 },
                new Exercise { Name = "Carrera Continua (Ritmo aeróbico)", Phase = "Running (Cardio)", Volume = "25 minutos", Focus = "Resistencia aeróbica", Technique = "Ritmo conversacional cómodo.", IsTimeBased = true, Seconds = 1500 },
                new Exercise { Name = "Enfriamiento (Caminata lenta)", Phase = "Running (Cardio)", Volume = "3 minutos", Focus = "Reajustar ritmo cardíaco", IsTimeBased = true, Seconds = 180 }
            };

            // Flexibilidad
            _flexibilidadExercises = new List<Exercise>
            {
                new Exercise { Name = "Postura del Niño Extendida", Phase = "Viernes: Flexibilidad", Volume = "45 segundos", Focus = "Hombros y espalda", Technique = "Siéntate en talones, estira brazos al frente relajando el pecho.", IsTimeBased = true, Seconds = 45 },
                new Exercise { Name = "Estiramiento de Pecho Boca Abajo", Phase = "Viernes: Flexibilidad", Volume = "45 segundos", Focus = "Cadena pectoral", Technique = "Acostado boca abajo en cruz, gira el torso despegando hombro.", IsTimeBased = true, Seconds = 45 },
                new Exercise { Name = "El Zancudo Bajo", Phase = "Viernes: Flexibilidad", Volume = "45 segundos", Focus = "Psoas (flexor cadera)", Technique = "Zancada profunda, rodilla trasera apoyada, empuja cadera adelante.", IsTimeBased = true, Seconds = 45 },
                new Exercise { Name = "Estiramiento de Glúteos Sentado", Phase = "Viernes: Flexibilidad", Volume = "45 segundos", Focus = "Glúteos y lumbares", Technique = "Sentado, cruza pierna doblada sobre la otra y abraza con fuerza.", IsTimeBased = true, Seconds = 45 },
                new Exercise { Name = "Pinza Sentado (Isquiotibiales)", Phase = "Viernes: Flexibilidad", Volume = "45 segundos", Focus = "Isquiotibiales", Technique = "Piernas estiradas, flexiona el torso buscando tocar puntas de pies.", IsTimeBased = true, Seconds = 45 }
            };
        }
        #endregion

        #region Excel Database Integration
        private void LoadHistoryFromExcel()
        {
            string filePath = "Registro_Peso.xlsx";
            WeightHistoryList.Clear();
            WorkoutHistoryList.Clear();
            NutritionHistoryList.Clear();

            if (!File.Exists(filePath))
            {
                return;
            }

            try
            {
                using (var workbook = new XLWorkbook(filePath))
                {
                    // 1. Read Weight History
                    if (workbook.Worksheets.TryGetWorksheet("HistorialPeso", out var wsWeight))
                    {
                        var rows = wsWeight.RowsUsed().Skip(1); // Skip header
                        foreach (var row in rows)
                        {
                            string dateStr = row.Cell(1).GetString();
                            double weightVal = 0;
                            double.TryParse(row.Cell(2).GetString(), out weightVal);
                            string note = row.Cell(3).GetString();

                            if (weightVal > 0)
                            {
                                WeightHistoryList.Add(new WeightRecord(dateStr, weightVal, note));
                            }
                        }
                    }

                    // 2. Read Workout History
                    if (workbook.Worksheets.TryGetWorksheet("HistorialEntrenamiento", out var wsWorkout))
                    {
                        var rows = wsWorkout.RowsUsed().Skip(1);
                        foreach (var row in rows)
                        {
                            string dateStr = row.Cell(1).GetString();
                            string type = row.Cell(2).GetString();
                            WorkoutHistoryList.Add(new WorkoutRecord(dateStr, type));
                        }
                    }

                    // 3. Read Nutrition History
                    if (workbook.Worksheets.TryGetWorksheet("HistorialNutricion", out var wsNutrition))
                    {
                        var rows = wsNutrition.RowsUsed().Skip(1);
                        foreach (var row in rows)
                        {
                            string dateStr = row.Cell(1).GetString();
                            double calories = 0, protein = 0, carbs = 0, fat = 0;
                            double.TryParse(row.Cell(2).GetString(), out calories);
                            double.TryParse(row.Cell(3).GetString(), out protein);
                            double.TryParse(row.Cell(4).GetString(), out carbs);
                            double.TryParse(row.Cell(5).GetString(), out fat);
                            string note = row.Cell(6).GetString();

                            if (calories > 0)
                            {
                                NutritionHistoryList.Add(new NutritionRecord(dateStr, calories, protein, carbs, fat, note));
                            }
                        }
                    }
                }

                // Bind list view
                WeightHistoryListView.ItemsSource = null;
                WeightHistoryListView.ItemsSource = WeightHistoryList.OrderByDescending(w => w.DateString).ToList();

                NutritionHistoryListView.ItemsSource = null;
                NutritionHistoryListView.ItemsSource = NutritionHistoryList.OrderByDescending(n => n.DateString).ToList();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error al leer el archivo Excel: {ex.Message}\nEs posible que esté abierto en otra aplicación.", "Error de Lectura", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void SaveWeightToExcel(double weight, string note)
        {
            string filePath = "Registro_Peso.xlsx";
            try
            {
                using (var workbook = File.Exists(filePath) ? new XLWorkbook(filePath) : new XLWorkbook())
                {
                    // Ensure weight worksheet exists
                    IXLWorksheet wsWeight;
                    if (!workbook.Worksheets.TryGetWorksheet("HistorialPeso", out wsWeight))
                    {
                        wsWeight = workbook.Worksheets.Add("HistorialPeso");
                        wsWeight.Cell(1, 1).Value = "Fecha";
                        wsWeight.Cell(1, 2).Value = "Peso (kg)";
                        wsWeight.Cell(1, 3).Value = "Nota";
                    }

                    int lastRow = wsWeight.LastRowUsed()?.RowNumber() ?? 1;
                    int targetRow = lastRow + 1;

                    wsWeight.Cell(targetRow, 1).Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm");
                    wsWeight.Cell(targetRow, 2).Value = weight;
                    wsWeight.Cell(targetRow, 3).Value = note;

                    wsWeight.Columns().AdjustToContents();

                    workbook.SaveAs(filePath);
                }

                // Reload and update
                LoadHistoryFromExcel();
                UpdateSidebarStats();
                DrawWeightChart();
                MessageBox.Show($"Peso de {weight} kg registrado correctamente en Excel.", "Registro Exitoso", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error al escribir en Excel: {ex.Message}\nAsegúrate de que 'Registro_Peso.xlsx' no esté abierto en Excel.", "Error de Excel", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SaveNutritionToExcel(double calories, double protein, double carbs, double fat, string note)
        {
            string filePath = "Registro_Peso.xlsx";
            try
            {
                using (var workbook = File.Exists(filePath) ? new XLWorkbook(filePath) : new XLWorkbook())
                {
                    // Ensure nutrition worksheet exists
                    IXLWorksheet wsNutrition;
                    if (!workbook.Worksheets.TryGetWorksheet("HistorialNutricion", out wsNutrition))
                    {
                        wsNutrition = workbook.Worksheets.Add("HistorialNutricion");
                        wsNutrition.Cell(1, 1).Value = "Fecha";
                        wsNutrition.Cell(1, 2).Value = "Calorías (kcal)";
                        wsNutrition.Cell(1, 3).Value = "Proteína (g)";
                        wsNutrition.Cell(1, 4).Value = "Carbohidratos (g)";
                        wsNutrition.Cell(1, 5).Value = "Grasas (g)";
                        wsNutrition.Cell(1, 6).Value = "Nota";
                    }

                    int lastRow = wsNutrition.LastRowUsed()?.RowNumber() ?? 1;
                    int targetRow = lastRow + 1;

                    wsNutrition.Cell(targetRow, 1).Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm");
                    wsNutrition.Cell(targetRow, 2).Value = calories;
                    wsNutrition.Cell(targetRow, 3).Value = protein;
                    wsNutrition.Cell(targetRow, 4).Value = carbs;
                    wsNutrition.Cell(targetRow, 5).Value = fat;
                    wsNutrition.Cell(targetRow, 6).Value = note;

                    wsNutrition.Columns().AdjustToContents();

                    workbook.SaveAs(filePath);
                }

                // Reload and update
                LoadHistoryFromExcel();
                DrawNutritionChart();
                MessageBox.Show($"Registro de {calories} kcal guardado correctamente en Excel.", "Registro Exitoso", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error al escribir en Excel: {ex.Message}\nAsegúrate de que 'Registro_Peso.xlsx' no esté abierto en Excel.", "Error de Excel", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SaveWorkoutToExcel(string routineType)
        {
            string filePath = "Registro_Peso.xlsx";
            try
            {
                using (var workbook = File.Exists(filePath) ? new XLWorkbook(filePath) : new XLWorkbook())
                {
                    // Ensure training worksheet exists
                    IXLWorksheet wsWorkout;
                    if (!workbook.Worksheets.TryGetWorksheet("HistorialEntrenamiento", out wsWorkout))
                    {
                        wsWorkout = workbook.Worksheets.Add("HistorialEntrenamiento");
                        wsWorkout.Cell(1, 1).Value = "Fecha";
                        wsWorkout.Cell(1, 2).Value = "Tipo_Rutina";
                    }

                    int lastRow = wsWorkout.LastRowUsed()?.RowNumber() ?? 1;
                    int targetRow = lastRow + 1;

                    wsWorkout.Cell(targetRow, 1).Value = DateTime.Now.ToString("yyyy-MM-dd HH:mm");
                    wsWorkout.Cell(targetRow, 2).Value = routineType;

                    wsWorkout.Columns().AdjustToContents();
                    workbook.SaveAs(filePath);
                }

                LoadHistoryFromExcel();
                UpdateSidebarStats();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"No se pudo registrar el entrenamiento en Excel: {ex.Message}", "Error al registrar entrenamiento", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }
        #endregion

        #region Stats & Sidebar Updates
        private void UpdateSidebarStats()
        {
            if (WeightHistoryList.Count > 0)
            {
                var lastRecord = WeightHistoryList.OrderByDescending(w => w.DateString).First();
                LastWeightSidebar.Text = $"Peso: {lastRecord.WeightValue:F1} kg";
                StatsLastWeight.Text = $"{lastRecord.WeightValue:F1} kg";
            }
            else
            {
                LastWeightSidebar.Text = "Peso: -- kg";
                StatsLastWeight.Text = "-- kg";
            }

            StatsCompletedCount.Text = WorkoutHistoryList.Count.ToString();

            // Calculate Streak
            StatsStreakCount.Text = $"{CalculateStreak()} días";
        }

        private int CalculateStreak()
        {
            if (WorkoutHistoryList.Count == 0) return 0;

            var dates = WorkoutHistoryList
                .Select(w => {
                    DateTime dt;
                    return DateTime.TryParse(w.DateString, out dt) ? dt.Date : DateTime.MinValue;
                })
                .Where(d => d != DateTime.MinValue)
                .Distinct()
                .OrderByDescending(d => d)
                .ToList();

            if (dates.Count == 0) return 0;

            // Check if last completed is today or yesterday, otherwise streak is broken
            DateTime today = DateTime.Today;
            if (dates[0] != today && dates[0] != today.AddDays(-1))
            {
                return 0;
            }

            int streak = 1;
            for (int i = 0; i < dates.Count - 1; i++)
            {
                if (dates[i] - dates[i + 1] == TimeSpan.FromDays(1))
                {
                    streak++;
                }
                else if (dates[i] == dates[i + 1])
                {
                    // Skip same-day duplicates
                    continue;
                }
                else
                {
                    break;
                }
            }

            return streak;
        }
        #endregion

        #region Dashboard logic
        private void SetupDashboard()
        {
            DateTime today = DateTime.Now;
            TitleDateText.Text = today.ToString("dddd, d 'de' MMMM", new System.Globalization.CultureInfo("es-ES"));

            // Suggest routine based on Day of Week
            string suggestedType = "";
            switch (today.DayOfWeek)
            {
                case DayOfWeek.Monday:
                    suggestedType = "Calistenia (Torso & Core)";
                    break;
                case DayOfWeek.Tuesday:
                    suggestedType = "Calistenia (Piernas & Glúteos)";
                    break;
                case DayOfWeek.Wednesday:
                    suggestedType = "Calistenia (Torso & Control Excéntrico)";
                    break;
                case DayOfWeek.Thursday:
                    suggestedType = "Calistenia (Piernas & Circuito Full Body)";
                    break;
                case DayOfWeek.Friday:
                    suggestedType = "Flexibilidad (Suelo en Cuarto)";
                    break;
                case DayOfWeek.Saturday:
                    suggestedType = "Descanso Total Obligatorio";
                    break;
                case DayOfWeek.Sunday:
                    suggestedType = "Running Opcional (o Descanso Libre)";
                    break;
            }

            DashboardTodayWorkout.Text = suggestedType;
            if (today.DayOfWeek == DayOfWeek.Saturday)
            {
                DashboardHeaderTitle.Text = "Sábado: ¡Descanso Total Obligatorio!";
            }
            else if (today.DayOfWeek == DayOfWeek.Sunday)
            {
                DashboardHeaderTitle.Text = "Domingo: Running Opcional / Descanso Libre:";
            }
            else
            {
                DashboardHeaderTitle.Text = "Entrenamiento sugerido para hoy:";
            }

            // Generate weekly calendar row in grid
            PopulateWeeklyCalendar();
        }

        private void PopulateWeeklyCalendar()
        {
            WeeklyCalendarGrid.Children.Clear();

            string[] days = { "Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo" };
            string[] workouts = { "Torso & Core", "Piernas", "Torso & Control", "Piernas/Full", "Flexibilidad", "Descanso Oblig.", "Running/Libre" };
            DayOfWeek[] dayOfWeeks = { DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday, DayOfWeek.Friday, DayOfWeek.Saturday, DayOfWeek.Sunday };

            // Compute current week's Monday
            DateTime today = DateTime.Today;
            int diff = (7 + (today.DayOfWeek - DayOfWeek.Monday)) % 7;
            DateTime startOfWeek = today.AddDays(-1 * diff).Date;

            // Get training dates for this week
            var thisWeeksCompletedDays = WorkoutHistoryList
                .Select(w => {
                    DateTime dt;
                    return DateTime.TryParse(w.DateString, out dt) ? dt.Date : DateTime.MinValue;
                })
                .Where(d => d >= startOfWeek)
                .Select(d => d.DayOfWeek)
                .Distinct()
                .ToList();

            for (int i = 0; i < 7; i++)
            {
                bool isCompleted = thisWeeksCompletedDays.Contains(dayOfWeeks[i]);
                bool isToday = today.DayOfWeek == dayOfWeeks[i];

                // Create visual card
                var border = new Border
                {
                    Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#15112B")),
                    BorderThickness = new Thickness(isToday ? 2 : 1),
                    BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(isToday ? "#00F0FF" : "#302758")),
                    CornerRadius = new CornerRadius(8),
                    Padding = new Thickness(8, 10, 8, 10),
                    Margin = new Thickness(i == 0 ? 0 : 3, 0, i == 6 ? 0 : 3, 0)
                };

                if (isToday)
                {
                    border.Effect = new DropShadowEffect
                    {
                        Color = (Color)ColorConverter.ConvertFromString("#00F0FF"),
                        BlurRadius = 8,
                        ShadowDepth = 0,
                        Opacity = 0.3
                    };
                }

                var stack = new StackPanel();
                
                // Day name
                stack.Children.Add(new TextBlock
                {
                    Text = days[i],
                    Foreground = Brushes.White,
                    FontSize = 11,
                    FontWeight = FontWeights.Bold,
                    HorizontalAlignment = HorizontalAlignment.Center
                });

                // Routine name
                stack.Children.Add(new TextBlock
                {
                    Text = workouts[i],
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#8E93B3")),
                    FontSize = 9,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Margin = new Thickness(0, 4, 0, 8),
                    TextTrimming = TextTrimming.CharacterEllipsis
                });

                // Completed Status badge
                var badgeText = "";
                var badgeColor = "";
                if (i == 5) // Sábado
                {
                    badgeText = "💤 Descanso";
                    badgeColor = "#5A5D75";
                }
                else if (isCompleted)
                {
                    badgeText = "✔ Listo";
                    badgeColor = "#00F0FF";
                }
                else if (i == 6) // Domingo
                {
                    badgeText = "🏃 Opcional";
                    badgeColor = "#8E93B3";
                }
                else
                {
                    badgeText = "⏳ Pendiente";
                    badgeColor = "#BD00FF";
                }

                stack.Children.Add(new TextBlock
                {
                    Text = badgeText,
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString(badgeColor)),
                    FontSize = 10,
                    FontWeight = FontWeights.Bold,
                    HorizontalAlignment = HorizontalAlignment.Center
                });

                border.Child = stack;
                Grid.SetColumn(border, i);
                WeeklyCalendarGrid.Children.Add(border);
            }
        }

        private void BtnStartWorkout_Click(object sender, RoutedEventArgs e)
        {
            // Detect workout today and load it
            DateTime today = DateTime.Now;
            string routineName = "";
            List<Exercise> exercisesToLoad = new List<Exercise>();

            switch (today.DayOfWeek)
            {
                case DayOfWeek.Monday:
                    routineName = "Calistenia (Torso & Core)";
                    exercisesToLoad = _calisteniaExercises;
                    _totalRounds = 4;
                    break;
                case DayOfWeek.Tuesday:
                    routineName = "Calistenia (Piernas & Glúteos)";
                    exercisesToLoad = _calisteniaExercises;
                    _totalRounds = 4;
                    break;
                case DayOfWeek.Wednesday:
                    routineName = "Calistenia (Torso & Control Excéntrico)";
                    exercisesToLoad = _calisteniaExercises;
                    _totalRounds = 4;
                    break;
                case DayOfWeek.Thursday:
                    routineName = "Calistenia (Piernas & Circuito Full Body)";
                    exercisesToLoad = _calisteniaExercises;
                    _totalRounds = 4;
                    break;
                case DayOfWeek.Friday:
                    routineName = "Flexibilidad (Suelo en Cuarto)";
                    exercisesToLoad = _flexibilidadExercises;
                    _totalRounds = 1;
                    break;
                case DayOfWeek.Saturday:
                    MessageBox.Show("¡Hoy es Sábado de descanso total obligatorio!\nAprovecha para que tus músculos se reparen y crezcan.", "Día de Descanso", MessageBoxButton.OK, MessageBoxImage.Information);
                    return;
                case DayOfWeek.Sunday:
                    routineName = "Running Opcional (Cardio Aeróbico)";
                    exercisesToLoad = _runningExercises;
                    _totalRounds = 1;
                    break;
            }

            StartWorkoutSession(routineName, exercisesToLoad);
        }
        #endregion

        #region Monthly History Calendar (Tab 4)
        private void BtnPrevMonth_Click(object sender, RoutedEventArgs e)
        {
            _calendarViewMonth = _calendarViewMonth.AddMonths(-1);
            PopulateMonthlyCalendar();
        }

        private void BtnNextMonth_Click(object sender, RoutedEventArgs e)
        {
            _calendarViewMonth = _calendarViewMonth.AddMonths(1);
            PopulateMonthlyCalendar();
        }

        private void BtnMarkTodayDone_Click(object sender, RoutedEventArgs e)
        {
            DateTime today = DateTime.Today;
            bool alreadyLogged = WorkoutHistoryList.Any(w =>
                DateTime.TryParse(w.DateString, out DateTime dt) && dt.Date == today);

            if (alreadyLogged)
            {
                MessageBox.Show("Hoy ya tienes un entrenamiento registrado.", "Ya registrado", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            SaveWorkoutToExcel("Registro Manual");
            PopulateMonthlyCalendar();
            MessageBox.Show("¡Día marcado como completado!", "Registro Exitoso", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void PopulateMonthlyCalendar()
        {
            MonthlyCalendarGrid.Children.Clear();

            CalendarMonthLabel.Text = _calendarViewMonth.ToString("MMMM yyyy", new System.Globalization.CultureInfo("es-ES"));

            var trainedDays = WorkoutHistoryList
                .Select(w => DateTime.TryParse(w.DateString, out DateTime dt) ? dt.Date : DateTime.MinValue)
                .Where(d => d != DateTime.MinValue)
                .Distinct()
                .ToHashSet();

            DateTime firstOfMonth = _calendarViewMonth;
            DateTime today = DateTime.Today;

            // Leading blank cells so the 1st lands under the correct weekday (Monday-first week)
            int leadingBlanks = (7 + (firstOfMonth.DayOfWeek - DayOfWeek.Monday)) % 7;
            for (int i = 0; i < leadingBlanks; i++)
            {
                MonthlyCalendarGrid.Children.Add(new Border { Margin = new Thickness(4) });
            }

            int daysInMonth = DateTime.DaysInMonth(firstOfMonth.Year, firstOfMonth.Month);
            for (int day = 1; day <= daysInMonth; day++)
            {
                DateTime cellDate = new DateTime(firstOfMonth.Year, firstOfMonth.Month, day);
                bool isFuture = cellDate > today;
                bool isTrained = trainedDays.Contains(cellDate);
                bool isToday = cellDate == today;

                string badgeColor;
                string badgeText;
                if (isTrained)
                {
                    badgeColor = "#00F0FF";
                    badgeText = "✔";
                }
                else if (isFuture)
                {
                    badgeColor = "#302758";
                    badgeText = "";
                }
                else
                {
                    badgeColor = "#FF4B6E";
                    badgeText = "✕";
                }

                var border = new Border
                {
                    Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#15112B")),
                    BorderThickness = new Thickness(isToday ? 2 : 1),
                    BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(isToday ? "#00F0FF" : "#302758")),
                    CornerRadius = new CornerRadius(8),
                    Padding = new Thickness(8),
                    Margin = new Thickness(4),
                    MinHeight = 60
                };

                var stack = new StackPanel();
                stack.Children.Add(new TextBlock
                {
                    Text = day.ToString(),
                    Foreground = Brushes.White,
                    FontSize = 13,
                    FontWeight = FontWeights.Bold
                });
                stack.Children.Add(new TextBlock
                {
                    Text = badgeText,
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString(badgeColor)),
                    FontSize = 16,
                    FontWeight = FontWeights.Bold,
                    Margin = new Thickness(0, 8, 0, 0)
                });

                border.Child = stack;
                MonthlyCalendarGrid.Children.Add(border);
            }
        }
        #endregion

        #region Workout Session Player (Tab 2)
        private void StartWorkoutSession(string routineName, List<Exercise> exercises)
        {
            _activeRoutineName = routineName;
            _activeExercises = exercises;
            _currentExerciseIndex = 0;
            _currentRound = 1;
            _isResting = false;
            _isRoundRest = false;
            _isTimerRunning = false;
            _workoutTimer.Stop();

            PlayerRoutineTitle.Text = routineName;
            
            // Switch navigation to tab
            MainTabs.SelectedIndex = 1;

            // Highlight in navbar menu (check second RadioButton in hierarchy)
            // Just select tab manually, navigation will follow
            
            LoadActiveExercise();
        }

        private void LoadActiveExercise()
        {
            if (_activeExercises.Count == 0 || _currentExerciseIndex >= _activeExercises.Count)
            {
                FinishWorkoutSession();
                return;
            }

            var exe = _activeExercises[_currentExerciseIndex];

            // Setup left checklist
            PopulatePlayerExerciseList();

            // Update visual guide image for this exercise
            UpdateGuideImage(exe);

            // Update details
            PlayerExercisePhase.Text = exe.Phase.ToUpper();
            PlayerExerciseName.Text = exe.Name;
            PlayerExerciseFocus.Text = $"Enfoque: {exe.Focus}";

            if (!string.IsNullOrEmpty(exe.Technique))
            {
                PlayerExerciseFocus.Text += $"\nTécnica: {exe.Technique}";
            }

            // Setup Round indicator
            if (exe.Phase.Contains("Circuito"))
            {
                PlayerRoundText.Visibility = Visibility.Visible;
                PlayerRoundText.Text = $"Ronda {_currentRound} de {_totalRounds}";
            }
            else
            {
                PlayerRoundText.Visibility = Visibility.Collapsed;
            }

            // Setup timer
            _isResting = false;
            _isRoundRest = false;
            
            if (exe.IsTimeBased)
            {
                _timerSecondsRemaining = exe.Seconds;
                _totalSecondsForProgress = exe.Seconds;
                PlayerTimerLabel.Text = "TIEMPO RESTANTE";
                PlayerTimerText.FontSize = 46;
                PlayerTimerText.Text = FormatTime(exe.Seconds);
                PlayerActionBtn.Content = "Comenzar ⏳";
                _isTimerRunning = false;
            }
            else
            {
                // Rep based
                PlayerTimerLabel.Text = "VOLUMEN SUGERIDO";
                PlayerTimerText.FontSize = exe.Volume.Length > 12 ? 22 : 32;
                PlayerTimerText.Text = exe.Volume;
                PlayerActionBtn.Content = "Completado ✔";
                _isTimerRunning = false;

                // Draw a solid circle
                TimerCircleProgress.StrokeDashOffset = 0;
            }
        }

        private void UpdateGuideImage(Exercise exe)
        {
            string? imageFile = GetGuideImageFile(exe.Name);
            if (imageFile == null)
            {
                PlayerGuideImageBorder.Visibility = Visibility.Collapsed;
                return;
            }

            try
            {
                PlayerGuideImage.Source = new BitmapImage(new Uri($"pack://application:,,,/images/{imageFile}"));
                PlayerGuideImageBorder.Visibility = Visibility.Visible;
            }
            catch
            {
                PlayerGuideImageBorder.Visibility = Visibility.Collapsed;
            }
        }

        private string? GetGuideImageFile(string exerciseName)
        {
            string n = exerciseName.ToLowerInvariant();
            if (n.Contains("push-up") || n.Contains("flexion")) return "push_ups.jpg";
            if (n.Contains("squat") || n.Contains("sentadilla")) return "squats.jpg";
            if (n.Contains("oso") || n.Contains("bear")) return "bear_crawl.jpg";
            if (n.Contains("zancada") || n.Contains("lunge")) return "reverse_lunges.jpg";
            if (n.Contains("escalador") || n.Contains("mountain climber")) return "mountain_climbers.jpg";
            return null;
        }

        private void PopulatePlayerExerciseList()
        {
            PlayerExerciseList.Children.Clear();
            for (int i = 0; i < _activeExercises.Count; i++)
            {
                var exe = _activeExercises[i];
                bool isCurrent = i == _currentExerciseIndex && !_isResting;
                
                var border = new Border
                {
                    Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString(isCurrent ? "#251F45" : "Transparent")),
                    BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(isCurrent ? "#00F0FF" : "Transparent")),
                    BorderThickness = new Thickness(0, 0, 0, isCurrent ? 2 : 0),
                    Padding = new Thickness(8, 6, 8, 6),
                    CornerRadius = new CornerRadius(4),
                    Margin = new Thickness(0, 2, 0, 2)
                };

                var stack = new StackPanel();
                stack.Children.Add(new TextBlock
                {
                    Text = exe.Name,
                    Foreground = Brushes.White,
                    FontSize = 12,
                    FontWeight = isCurrent ? FontWeights.Bold : FontWeights.Normal,
                    TextTrimming = TextTrimming.CharacterEllipsis
                });
                stack.Children.Add(new TextBlock
                {
                    Text = exe.Volume,
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString(isCurrent ? "#00F0FF" : "#5A5D75")),
                    FontSize = 10
                });

                border.Child = stack;
                PlayerExerciseList.Children.Add(border);
            }
        }

        private void WorkoutTimer_Tick(object? sender, EventArgs e)
        {
            if (_timerSecondsRemaining > 0)
            {
                _timerSecondsRemaining--;
                PlayerTimerText.Text = FormatTime(_timerSecondsRemaining);

                // Update circle progress bar
                if (_totalSecondsForProgress > 0)
                {
                    double ratio = (double)_timerSecondsRemaining / _totalSecondsForProgress;
                    TimerCircleProgress.StrokeDashOffset = 500 * (1 - ratio);
                }

                // Sound ticks
                if (_timerSecondsRemaining <= 3 && _timerSecondsRemaining > 0)
                {
                    Console.Beep(800, 100);
                }
                else if (_timerSecondsRemaining == 0)
                {
                    Console.Beep(1200, 300);
                    TimerFinished();
                }
            }
        }

        private void TimerFinished()
        {
            _workoutTimer.Stop();
            _isTimerRunning = false;

            if (_isResting)
            {
                // Rest is over! Load the next exercise.
                _isResting = false;
                if (_isRoundRest)
                {
                    // Move index back to first exercise of circuit
                    int firstCircuitIndex = _activeExercises.FindIndex(e => e.Phase.Contains("Circuito"));
                    if (firstCircuitIndex >= 0)
                    {
                        _currentExerciseIndex = firstCircuitIndex;
                    }
                }
                else
                {
                    _currentExerciseIndex++;
                }
                LoadActiveExercise();
            }
            else
            {
                // Exercise timer is over! Trigger rest.
                TriggerRestPeriod();
            }
        }

        private void TriggerRestPeriod()
        {
            var exe = _activeExercises[_currentExerciseIndex];

            // Rest only occurs inside Circuito Principal (Phase 2)
            if (exe.Phase.Contains("Circuito"))
            {
                // Check if this was the last exercise of Phase 2
                int lastCircuitIndex = _activeExercises.FindLastIndex(e => e.Phase.Contains("Circuito"));
                bool isLastInCircuit = _currentExerciseIndex == lastCircuitIndex;

                if (isLastInCircuit)
                {
                    if (_currentRound < _totalRounds)
                    {
                        // ROUND REST
                        _isResting = true;
                        _isRoundRest = true;
                        _currentRound++;
                        _timerSecondsRemaining = _roundRestDuration;
                        _totalSecondsForProgress = _roundRestDuration;

                        PlayerExercisePhase.Text = "DESCANSO DE RONDA";
                        PlayerExerciseName.Text = $"¡Ronda {_currentRound - 1} Completada!";
                        
                        int nextCircuitIndex = _activeExercises.FindIndex(e => e.Phase.Contains("Circuito"));
                        string nextExeName = nextCircuitIndex >= 0 ? _activeExercises[nextCircuitIndex].Name : "";
                        PlayerExerciseFocus.Text = $"Prepárate para la Ronda {_currentRound}.\nSiguiente ejercicio: {nextExeName}";
                        PlayerRoundText.Text = $"Ronda {_currentRound} de {_totalRounds}";

                        PlayerTimerLabel.Text = "DESCANSO";
                        PlayerTimerText.Text = FormatTime(_timerSecondsRemaining);
                        PlayerActionBtn.Content = "Saltar Descanso ➜";

                        _workoutTimer.Start();
                        _isTimerRunning = true;
                    }
                    else
                    {
                        // No more rounds! Move to next phase
                        _currentExerciseIndex++;
                        LoadActiveExercise();
                    }
                }
                else
                {
                    // EXERCISE REST
                    _isResting = true;
                    _isRoundRest = false;
                    _timerSecondsRemaining = _exerciseRestDuration;
                    _totalSecondsForProgress = _exerciseRestDuration;

                    PlayerExercisePhase.Text = "DESCANSO INTERMEDIO";
                    PlayerExerciseName.Text = "Recupera el aliento...";
                    
                    string nextExeName = _currentExerciseIndex + 1 < _activeExercises.Count ? _activeExercises[_currentExerciseIndex + 1].Name : "";
                    PlayerExerciseFocus.Text = $"Descansa {_exerciseRestDuration} segundos.\nSiguiente: {nextExeName}";

                    PlayerTimerLabel.Text = "DESCANSO";
                    PlayerTimerText.Text = FormatTime(_timerSecondsRemaining);
                    PlayerActionBtn.Content = "Saltar Descanso ➜";

                    _workoutTimer.Start();
                    _isTimerRunning = true;
                }
            }
            else
            {
                // Warmup or Cooldown phase, no rest: move directly
                _currentExerciseIndex++;
                LoadActiveExercise();
            }
        }

        private void FinishWorkoutSession()
        {
            _workoutTimer.Stop();
            _isTimerRunning = false;
            
            // Play success beeps
            Console.Beep(1000, 200);
            Console.Beep(1200, 200);
            Console.Beep(1500, 400);

            // Log completion in Excel
            SaveWorkoutToExcel(_activeRoutineName);

            MessageBox.Show($"¡Felicidades! Has completado con éxito la rutina de '{_activeRoutineName}'.\nTu esfuerzo ha sido registrado.", "¡Entrenamiento Completado!", MessageBoxButton.OK, MessageBoxImage.Information);

            // Return to dashboard
            MainTabs.SelectedIndex = 0;
            SetupDashboard();
        }

        private string FormatTime(int secs)
        {
            int m = secs / 60;
            int s = secs % 60;
            return $"{m:D2}:{s:D2}";
        }

        // Action Buttons in Player
        private void BtnPlayerAction_Click(object sender, RoutedEventArgs e)
        {
            if (_activeExercises.Count == 0) return;

            var exe = _activeExercises[_currentExerciseIndex];

            if (_isResting)
            {
                // Skip Rest
                TimerFinished();
            }
            else if (exe.IsTimeBased)
            {
                // Play / Pause timer
                if (_isTimerRunning)
                {
                    _workoutTimer.Stop();
                    _isTimerRunning = false;
                    PlayerActionBtn.Content = "Reanudar ⏳";
                }
                else
                {
                    _workoutTimer.Start();
                    _isTimerRunning = true;
                    PlayerActionBtn.Content = "Pausar ⏸";
                }
            }
            else
            {
                // Rep based: complete reps and trigger rest
                TriggerRestPeriod();
            }
        }

        private void BtnPlayerReset_Click(object sender, RoutedEventArgs e)
        {
            _workoutTimer.Stop();
            _isTimerRunning = false;
            LoadActiveExercise();
        }

        private void BtnPlayerSkip_Click(object sender, RoutedEventArgs e)
        {
            _workoutTimer.Stop();
            _isTimerRunning = false;
            
            if (_isResting)
            {
                _isResting = false;
                if (_isRoundRest)
                {
                    int idx = _activeExercises.FindIndex(e => e.Phase.Contains("Circuito"));
                    if (idx >= 0) _currentExerciseIndex = idx;
                }
                else
                {
                    _currentExerciseIndex++;
                }
            }
            else
            {
                _currentExerciseIndex++;
            }

            LoadActiveExercise();
        }

        private void BtnShowTechnique_Click(object sender, RoutedEventArgs e)
        {
            if (_activeExercises.Count == 0 || _currentExerciseIndex >= _activeExercises.Count) return;
            
            var exe = _activeExercises[_currentExerciseIndex];

            ModalExeName.Text = exe.Name;
            
            ModalTargetMuscles.Text = !string.IsNullOrEmpty(exe.TargetMuscles) 
                ? exe.TargetMuscles 
                : $"Enfoque principal: {exe.Focus}";

            ModalStepByStep.Text = !string.IsNullOrEmpty(exe.StepByStep)
                ? exe.StepByStep
                : (!string.IsNullOrEmpty(exe.Technique) ? exe.Technique : "1. Adopta la postura inicial con alineación recta.\n2. Ejecuta el movimiento de forma fluida y controlada.\n3. Mantén la tensión en el abdomen y respira coordinadamente.");

            ModalCommonMistakes.Text = !string.IsNullOrEmpty(exe.CommonMistakes)
                ? exe.CommonMistakes
                : "❌ Curvar o arquear la espalda baja durante la ejecución.\n❌ Moverse demasiado rápido perdiendo la tensión muscular.\n❌ Aguantar la respiración (apnea).";

            TechniqueModal.Visibility = Visibility.Visible;
        }

        private void BtnCloseTechnique_Click(object sender, RoutedEventArgs e)
        {
            TechniqueModal.Visibility = Visibility.Collapsed;
        }
        #endregion

        #region Weight Logging & Canvas Chart (Tab 3)
        private void BtnRegisterWeight_Click(object sender, RoutedEventArgs e)
        {
            string weightText = InputWeightVal.Text.Trim();
            string noteText = InputWeightNote.Text.Trim();

            // Validate
            if (string.IsNullOrEmpty(weightText))
            {
                MessageBox.Show("Por favor ingresa un peso válido.", "Datos Incompletos", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Replace comma with dot for parsing
            weightText = weightText.Replace(",", ".");

            double weightVal;
            if (!double.TryParse(weightText, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out weightVal) || weightVal <= 20 || weightVal >= 300)
            {
                MessageBox.Show("Ingresa un número de peso válido (ej. 74.5).", "Formato Incorrecto", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            // Save to Excel
            SaveWeightToExcel(weightVal, noteText);

            // Clean inputs
            InputWeightVal.Text = "";
            InputWeightNote.Text = "Ayunas";
        }

        private void WeightChartCanvas_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            DrawWeightChart();
        }

        private void DrawWeightChart()
        {
            WeightChartCanvas.Children.Clear();

            if (WeightHistoryList.Count < 2)
            {
                var textBlock = new TextBlock
                {
                    Text = "Registra al menos 2 pesos en Excel para ver la gráfica.",
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#5A5D75")),
                    FontSize = 12,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center
                };
                
                Canvas.SetLeft(textBlock, 50);
                Canvas.SetTop(textBlock, 80);
                WeightChartCanvas.Children.Add(textBlock);
                return;
            }

            double width = WeightChartCanvas.ActualWidth;
            double height = WeightChartCanvas.ActualHeight;
            double paddingLeft = 45;
            double paddingRight = 20;
            double paddingTop = 25;
            double paddingBottom = 25;

            if (width <= 0 || height <= 0) return;

            // Sort chronology
            var sortedList = WeightHistoryList.OrderBy(w => w.DateString).ToList();

            // Find scale bounds
            double minWeight = sortedList.Min(r => r.WeightValue);
            double maxWeight = sortedList.Max(r => r.WeightValue);

            double weightRange = maxWeight - minWeight;
            if (weightRange == 0)
            {
                minWeight -= 1.0;
                maxWeight += 1.0;
                weightRange = 2.0;
            }
            else
            {
                // 10% padding
                minWeight -= weightRange * 0.15;
                maxWeight += weightRange * 0.15;
                weightRange = maxWeight - minWeight;
            }

            // Draw Y-axis grid
            int gridLines = 4;
            for (int i = 0; i <= gridLines; i++)
            {
                double currentWeightGrid = minWeight + (weightRange * i / gridLines);
                double y = height - paddingBottom - ((currentWeightGrid - minWeight) / weightRange * (height - paddingTop - paddingBottom));

                // Line
                var line = new Line
                {
                    X1 = paddingLeft,
                    Y1 = y,
                    X2 = width - paddingRight,
                    Y2 = y,
                    Stroke = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#181432")),
                    StrokeThickness = 1
                };
                WeightChartCanvas.Children.Add(line);

                // Label
                var label = new TextBlock
                {
                    Text = $"{currentWeightGrid:F1} kg",
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#5A5D75")),
                    FontSize = 9,
                    TextAlignment = TextAlignment.Right
                };
                Canvas.SetLeft(label, 5);
                Canvas.SetTop(label, y - 6);
                WeightChartCanvas.Children.Add(label);
            }

            // Slice last 10 points to avoid overcrowding
            var recordsToDraw = sortedList.Skip(Math.Max(0, sortedList.Count - 10)).ToList();
            int drawCount = recordsToDraw.Count;

            double stepX = (width - paddingLeft - paddingRight) / (drawCount - 1);
            var points = new PointCollection();
            var nodeCoordinates = new List<Point>();

            for (int i = 0; i < drawCount; i++)
            {
                double x = paddingLeft + (i * stepX);
                double y = height - paddingBottom - ((recordsToDraw[i].WeightValue - minWeight) / weightRange * (height - paddingTop - paddingBottom));
                var p = new Point(x, y);
                points.Add(p);
                nodeCoordinates.Add(p);
            }

            // Draw connecting path
            var polyline = new Polyline
            {
                Points = points,
                Stroke = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#00F0FF")),
                StrokeThickness = 2.5
            };

            var glowEffect = new DropShadowEffect
            {
                Color = (Color)ColorConverter.ConvertFromString("#00F0FF"),
                BlurRadius = 8,
                ShadowDepth = 0,
                Opacity = 0.7
            };
            polyline.Effect = glowEffect;
            WeightChartCanvas.Children.Add(polyline);

            // Draw nodes
            for (int i = 0; i < drawCount; i++)
            {
                var pt = nodeCoordinates[i];

                var nodeGlow = new Ellipse
                {
                    Width = 8,
                    Height = 8,
                    Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#00F0FF")),
                    Effect = glowEffect
                };
                Canvas.SetLeft(nodeGlow, pt.X - 4);
                Canvas.SetTop(nodeGlow, pt.Y - 4);
                WeightChartCanvas.Children.Add(nodeGlow);

                var nodeInner = new Ellipse
                {
                    Width = 4,
                    Height = 4,
                    Fill = Brushes.White
                };
                Canvas.SetLeft(nodeInner, pt.X - 2);
                Canvas.SetTop(nodeInner, pt.Y - 2);
                WeightChartCanvas.Children.Add(nodeInner);

                // Value above node
                var valLabel = new TextBlock
                {
                    Text = $"{recordsToDraw[i].WeightValue:F1}",
                    Foreground = Brushes.White,
                    FontSize = 9,
                    FontWeight = FontWeights.Bold
                };
                Canvas.SetLeft(valLabel, pt.X - 10);
                Canvas.SetTop(valLabel, pt.Y - 16);
                WeightChartCanvas.Children.Add(valLabel);

                // Date below node
                string dateStr = recordsToDraw[i].DateString;
                if (DateTime.TryParse(dateStr, out DateTime dt))
                {
                    dateStr = dt.ToString("dd/MM");
                }
                else if (dateStr.Length > 5)
                {
                    dateStr = dateStr.Substring(5, 5);
                }

                var dateLabel = new TextBlock
                {
                    Text = dateStr,
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#5A5D75")),
                    FontSize = 8,
                    HorizontalAlignment = HorizontalAlignment.Center
                };
                Canvas.SetLeft(dateLabel, pt.X - 12);
                Canvas.SetTop(dateLabel, height - 18);
                WeightChartCanvas.Children.Add(dateLabel);
            }
        }
        #endregion

        #region Nutrition Logging & Canvas Chart (Tab 4)
        private void BtnRegisterNutrition_Click(object sender, RoutedEventArgs e)
        {
            string caloriesText = InputCaloriesVal.Text.Trim();
            string proteinText = InputProteinVal.Text.Trim().Replace(",", ".");
            string carbsText = InputCarbsVal.Text.Trim().Replace(",", ".");
            string fatText = InputFatVal.Text.Trim().Replace(",", ".");
            string noteText = InputNutritionNote.Text.Trim();

            if (string.IsNullOrEmpty(caloriesText))
            {
                MessageBox.Show("Por favor ingresa las calorías del día.", "Datos Incompletos", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            double caloriesVal;
            if (!double.TryParse(caloriesText, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out caloriesVal) || caloriesVal <= 0 || caloriesVal >= 10000)
            {
                MessageBox.Show("Ingresa un número de calorías válido (ej. 2200).", "Formato Incorrecto", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            double.TryParse(proteinText, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double proteinVal);
            double.TryParse(carbsText, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double carbsVal);
            double.TryParse(fatText, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double fatVal);

            SaveNutritionToExcel(caloriesVal, proteinVal, carbsVal, fatVal, noteText);

            InputCaloriesVal.Text = "";
            InputProteinVal.Text = "";
            InputCarbsVal.Text = "";
            InputFatVal.Text = "";
            InputNutritionNote.Text = "";
        }

        private void NutritionChartCanvas_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            DrawNutritionChart();
        }

        private void DrawNutritionChart()
        {
            NutritionChartCanvas.Children.Clear();

            if (NutritionHistoryList.Count < 2)
            {
                var textBlock = new TextBlock
                {
                    Text = "Registra al menos 2 días de nutrición para ver la gráfica.",
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#5A5D75")),
                    FontSize = 12,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center
                };

                Canvas.SetLeft(textBlock, 50);
                Canvas.SetTop(textBlock, 80);
                NutritionChartCanvas.Children.Add(textBlock);
                return;
            }

            double width = NutritionChartCanvas.ActualWidth;
            double height = NutritionChartCanvas.ActualHeight;
            double paddingLeft = 55;
            double paddingRight = 20;
            double paddingTop = 25;
            double paddingBottom = 25;

            if (width <= 0 || height <= 0) return;

            var sortedList = NutritionHistoryList.OrderBy(n => n.DateString).ToList();

            double minCal = sortedList.Min(r => r.Calories);
            double maxCal = sortedList.Max(r => r.Calories);

            double calRange = maxCal - minCal;
            if (calRange == 0)
            {
                minCal -= 100;
                maxCal += 100;
                calRange = 200;
            }
            else
            {
                minCal -= calRange * 0.15;
                maxCal += calRange * 0.15;
                calRange = maxCal - minCal;
            }

            // Draw Y-axis grid
            int gridLines = 4;
            for (int i = 0; i <= gridLines; i++)
            {
                double currentCalGrid = minCal + (calRange * i / gridLines);
                double y = height - paddingBottom - ((currentCalGrid - minCal) / calRange * (height - paddingTop - paddingBottom));

                var line = new Line
                {
                    X1 = paddingLeft,
                    Y1 = y,
                    X2 = width - paddingRight,
                    Y2 = y,
                    Stroke = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#181432")),
                    StrokeThickness = 1
                };
                NutritionChartCanvas.Children.Add(line);

                var label = new TextBlock
                {
                    Text = $"{currentCalGrid:F0}",
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#5A5D75")),
                    FontSize = 9,
                    TextAlignment = TextAlignment.Right
                };
                Canvas.SetLeft(label, 5);
                Canvas.SetTop(label, y - 6);
                NutritionChartCanvas.Children.Add(label);
            }

            // Slice last 10 points to avoid overcrowding
            var recordsToDraw = sortedList.Skip(Math.Max(0, sortedList.Count - 10)).ToList();
            int drawCount = recordsToDraw.Count;

            double stepX = (width - paddingLeft - paddingRight) / (drawCount - 1);
            var points = new PointCollection();
            var nodeCoordinates = new List<Point>();

            for (int i = 0; i < drawCount; i++)
            {
                double x = paddingLeft + (i * stepX);
                double y = height - paddingBottom - ((recordsToDraw[i].Calories - minCal) / calRange * (height - paddingTop - paddingBottom));
                var p = new Point(x, y);
                points.Add(p);
                nodeCoordinates.Add(p);
            }

            var polyline = new Polyline
            {
                Points = points,
                Stroke = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#BD00FF")),
                StrokeThickness = 2.5
            };

            var glowEffect = new DropShadowEffect
            {
                Color = (Color)ColorConverter.ConvertFromString("#BD00FF"),
                BlurRadius = 8,
                ShadowDepth = 0,
                Opacity = 0.7
            };
            polyline.Effect = glowEffect;
            NutritionChartCanvas.Children.Add(polyline);

            for (int i = 0; i < drawCount; i++)
            {
                var pt = nodeCoordinates[i];

                var nodeGlow = new Ellipse
                {
                    Width = 8,
                    Height = 8,
                    Fill = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#BD00FF")),
                    Effect = glowEffect
                };
                Canvas.SetLeft(nodeGlow, pt.X - 4);
                Canvas.SetTop(nodeGlow, pt.Y - 4);
                NutritionChartCanvas.Children.Add(nodeGlow);

                var nodeInner = new Ellipse
                {
                    Width = 4,
                    Height = 4,
                    Fill = Brushes.White
                };
                Canvas.SetLeft(nodeInner, pt.X - 2);
                Canvas.SetTop(nodeInner, pt.Y - 2);
                NutritionChartCanvas.Children.Add(nodeInner);

                var valLabel = new TextBlock
                {
                    Text = $"{recordsToDraw[i].Calories:F0}",
                    Foreground = Brushes.White,
                    FontSize = 9,
                    FontWeight = FontWeights.Bold
                };
                Canvas.SetLeft(valLabel, pt.X - 12);
                Canvas.SetTop(valLabel, pt.Y - 16);
                NutritionChartCanvas.Children.Add(valLabel);

                string dateStr = recordsToDraw[i].DateString;
                if (DateTime.TryParse(dateStr, out DateTime dt))
                {
                    dateStr = dt.ToString("dd/MM");
                }
                else if (dateStr.Length > 5)
                {
                    dateStr = dateStr.Substring(5, 5);
                }

                var dateLabel = new TextBlock
                {
                    Text = dateStr,
                    Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#5A5D75")),
                    FontSize = 8,
                    HorizontalAlignment = HorizontalAlignment.Center
                };
                Canvas.SetLeft(dateLabel, pt.X - 12);
                Canvas.SetTop(dateLabel, height - 18);
                NutritionChartCanvas.Children.Add(dateLabel);
            }
        }
        #endregion
    }

    #region Helper Models
    public class Exercise
    {
        public string Name { get; set; } = "";
        public string Focus { get; set; } = "";
        public string Volume { get; set; } = "";
        public string Technique { get; set; } = "";
        public string Phase { get; set; } = "";
        public bool IsTimeBased { get; set; } = false;
        public int Seconds { get; set; } = 0;

        public string TargetMuscles { get; set; } = "";
        public string StepByStep { get; set; } = "";
        public string CommonMistakes { get; set; } = "";
    }

    public class WeightRecord
    {
        public string DateString { get; set; } = "";
        public double WeightValue { get; set; }
        public string Note { get; set; } = "";

        public WeightRecord(string dateStr, double weight, string note)
        {
            DateString = dateStr;
            WeightValue = weight;
            Note = note;
        }
    }

    public class WorkoutRecord
    {
        public string DateString { get; set; } = "";
        public string RoutineType { get; set; } = "";

        public WorkoutRecord(string dateStr, string type)
        {
            DateString = dateStr;
            RoutineType = type;
        }
    }

    public class NutritionRecord
    {
        public string DateString { get; set; } = "";
        public double Calories { get; set; }
        public double Protein { get; set; }
        public double Carbs { get; set; }
        public double Fat { get; set; }
        public string Note { get; set; } = "";

        public NutritionRecord(string dateStr, double calories, double protein, double carbs, double fat, string note)
        {
            DateString = dateStr;
            Calories = calories;
            Protein = protein;
            Carbs = carbs;
            Fat = fat;
            Note = note;
        }
    }
    #endregion
}
