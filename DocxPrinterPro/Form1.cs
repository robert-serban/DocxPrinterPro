using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Diagnostics; // Pentru Process.Start
using System.Runtime.InteropServices; // Pentru Marshal
using System.Text.RegularExpressions;

namespace DocxPrinterPro
{
    public partial class Form1 : Form
    {
        // Local helpers for Word COM numeric constants to avoid compile-time interop dependency
        private const int WORD_ALERTS_NONE = 0;
        private const int WD_EXPORT_FORMAT_PDF = 17;

        // Cancellation support for stopping background printing
        private CancellationTokenSource _cts;

        public Form1()
        {
            InitializeComponent();
        }

        // --- 1. BUTONUL SELECTEAZĂ FOLDER ---
        private void btnSelectFolder_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog fbd = new FolderBrowserDialog())
            {
                if (fbd.ShowDialog() == DialogResult.OK)
                {
                    txtFolderPath.Text = fbd.SelectedPath;
                    Log($"Folder selectat: {fbd.SelectedPath}");
                }
            }
        }

        // --- 2. LOGICA DE START (BUTONUL PRINCIPAL) ---
        private async void btnPrint_Click(object sender, EventArgs e)
        {
            string folderPath = txtFolderPath.Text;

            // Validări simple
            if (string.IsNullOrEmpty(folderPath) || !Directory.Exists(folderPath))
            {
                MessageBox.Show("Selectează un folder valid!");
                return;
            }

            // Blocăm butonul ca să nu se apese de 2 ori
            btnPrint.Enabled = false;
            btnStop.Enabled = true;
            Log("--- Începere proces ---");

            _cts = new CancellationTokenSource();

            try
            {
                // Obținem fișierele DOCX - use natural sort so numeric filenames sort as humans expect
                var files = Directory.GetFiles(folderPath, "*.docx")
                                     .OrderBy(f => NaturalSortKey(f))
                                     .ToList();

                if (files.Count == 0) { Log("Nu am găsit fișiere .docx în folder."); return; }

                // Calculăm ce trebuie printat
                var jobList = ParseFiles(files);
                Log($"Au fost planificate {jobList.Count} sarcini de printare.");

                // Pornim procesul pe un alt fir de execuție (Task) și transmitem tokenul
                await Task.Run(() => ProcessPrintJobs(jobList, _cts.Token), _cts.Token);

                if (_cts.IsCancellationRequested)
                {
                    Log("--- Procesul a fost anulat de utilizator. ---");
                    MessageBox.Show("Printare anulată.");
                }
                else
                {
                    Log("--- GATA! Toate fișierele au fost procesate. ---");
                    MessageBox.Show("Printare completă!");
                }
            }
            catch (OperationCanceledException)
            {
                Log("Procesul a fost anulat.");
                MessageBox.Show("Printare anulată.");
            }
            catch (Exception ex)
            {
                Log($"EROARE CRITICĂ: {ex.Message}");
            }
            finally
            {
                btnPrint.Enabled = true;
                btnStop.Enabled = false;
                _cts?.Dispose();
                _cts = null;
            }
        }

        // --- STOP BUTTON HANDLER ---
        private void btnStop_Click(object sender, EventArgs e)
        {
            if (_cts != null && !_cts.IsCancellationRequested)
            {
                Log("Utilizatorul a cerut anularea...");
                _cts.Cancel();
                btnStop.Enabled = false;
            }
        }

        // --- Natural sort helper (pads numbers so "file2" < "file10") ---
        private static string NaturalSortKey(string path)
        {
            string name = Path.GetFileNameWithoutExtension(path);
            // replace each number with zero-padded number (width 10)
            return Regex.Replace(name, @"\d+", m => m.Value.PadLeft(10, '0'), RegexOptions.Compiled);
        }
        // --- 3. PROCESAREA EFECTIVĂ (Rulează în fundal) ---
        private void ProcessPrintJobs(List<PrintJob> jobs, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();

            // Deschidem Word o singură dată folosind late-binding COM (fără referință la Microsoft.Office.Interop.Word)
            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                Log("Eroare: Microsoft Word nu este instalat pe acest sistem.");
                return;
            }

            object wordAppObj = null;

            try
            {
                wordAppObj = Activator.CreateInstance(wordType);
                dynamic wordApp = wordAppObj; // dynamic pentru a apela membrii COM

                wordApp.Visible = false; // Rulăm invizibil
                try { wordApp.DisplayAlerts = WORD_ALERTS_NONE; } catch { /* ignore if not settable */ }

                foreach (var job in jobs)
                {
                    if (token.IsCancellationRequested) break;

                    Log($"Deschidere: {job.FileName}");

                    // Convertim DOCX -> PDF Temporar
                    string pdfPath = Path.ChangeExtension(job.FilePath, ".pdf");

                    try
                    {
                        dynamic doc = wordApp.Documents.Open(job.FilePath, ReadOnly: true);
                        // ExportAsFixedFormat signature: (OutputFileName, ExportFormat, ...)
                        doc.ExportAsFixedFormat(pdfPath, WD_EXPORT_FORMAT_PDF);
                        doc.Close(false); // Închidem documentul Word
                        // Release doc COM object if possible
                        try { Marshal.ReleaseComObject(doc); } catch { /* ignore */ }
                    }
                    catch (Exception ex)
                    {
                        Log($"Eroare conversie {job.FileName}: {ex.Message}");
                        continue; // Sărim la următorul fișier
                    }

                    // Printare PDF
                    for (int i = 0; i < job.Copies; i++)
                    {
                        if (token.IsCancellationRequested) break;

                        PrintPdf(pdfPath);
                        Log($"--> Trimis la imprimantă: {job.FileName} (Copia {i + 1}/{job.Copies})");

                        // Așteptăm să se elibereze imprimanta (metodă robustă dar simplă)
                        WaitForPrinter(token);
                    }

                    // Curățenie: Ștergem PDF-ul
                    if (File.Exists(pdfPath)) File.Delete(pdfPath);
                }
            }
            finally
            {
                // Închidem Word complet la final
                if (wordAppObj != null)
                {
                    try
                    {
                        // Attempt to call Quit via dynamic (if available)
                        try
                        {
                            dynamic wa = wordAppObj;
                            wa.Quit();
                        }
                        catch { /* ignore */ }

                        Marshal.ReleaseComObject(wordAppObj);
                    }
                    catch { /* ignore */ }
                }
            }

            token.ThrowIfCancellationRequested();
        }

        // --- 4. LOGICA PENTRU INTERVALE ȘI REPETĂRI ---
        private List<PrintJob> ParseFiles(List<string> allFiles)
        {
            // Sanitize user input: ignore designer/sample text that contains letters (e.g. "Exemplu")
            string rawRange = txtRange.Text ?? string.Empty;
            string rawRepeat = txtRepeat.Text ?? string.Empty;
            if (Regex.IsMatch(rawRange, @"[A-Za-z]")) rawRange = string.Empty;
            if (Regex.IsMatch(rawRepeat, @"[A-Za-z]")) rawRepeat = string.Empty;

            // Ensure files are sorted consistently and assign positions after sorting
            var sorted = allFiles.OrderBy(f => NaturalSortKey(f)).ToList();

            var candidates = sorted
                .Select((p, i) =>
                {
                    string name = Path.GetFileNameWithoutExtension(p);
                    var m = Regex.Match(name ?? string.Empty, @"\d+");
                    int id = m.Success ? int.Parse(m.Value) : (i + 1); // extracted numeric id or fallback to position
                    return new { Path = p, Name = name, Position = i + 1, Id = id };
                })
                .ToList();

            // Collect numbers referenced by user input (range and repeats) using sanitized inputs
            var referencedNumbers = new HashSet<int>();
            var rangeMatch = Regex.Match(rawRange, @"(\d+)\s*-\s*(\d+)");
            if (rangeMatch.Success)
            {
                if (int.TryParse(rangeMatch.Groups[1].Value, out int a) &&
                    int.TryParse(rangeMatch.Groups[2].Value, out int b))
                {
                    referencedNumbers.Add(a); referencedNumbers.Add(b);
                }
            }
            else
            {
                var single = Regex.Match(rawRange, @"^\s*(\d+)\s*$");
                if (single.Success && int.TryParse(single.Groups[1].Value, out int one))
                    referencedNumbers.Add(one);
            }

            foreach (Match m in Regex.Matches(rawRepeat, @"(\d+)\s*=\s*\d+"))
            {
                if (int.TryParse(m.Groups[1].Value, out int k)) referencedNumbers.Add(k);
            }

            // Decide interpretation: treat user numbers as filename-IDs only if they match extracted ids
            var allIds = new HashSet<int>(candidates.Select(c => c.Id));
            bool useIds = referencedNumbers.Count > 0 && referencedNumbers.Any(n => allIds.Contains(n));

            // Defaults
            int selStartPos = 1;
            int selEndPos = Math.Max(1, candidates.Count);
            int selStartId = candidates.Any() ? candidates.Min(c => c.Id) : 1;
            int selEndId = candidates.Any() ? candidates.Max(c => c.Id) : 1;

            int selStart = useIds ? selStartId : selStartPos;
            int selEnd = useIds ? selEndId : selEndPos;

            if (rangeMatch.Success)
            {
                int s = int.Parse(rangeMatch.Groups[1].Value);
                int e = int.Parse(rangeMatch.Groups[2].Value);
                if (useIds)
                {
                    selStart = Math.Min(s, e);
                    selEnd = Math.Max(s, e);
                }
                else
                {
                    selStart = Math.Max(selStartPos, Math.Min(s, e));
                    selEnd = Math.Min(selEndPos, Math.Max(s, e));
                }
            }
            else
            {
                var single = Regex.Match(rawRange, @"^\s*(\d+)\s*$");
                if (single.Success)
                {
                    int one = int.Parse(single.Groups[1].Value);
                    if (useIds) { selStart = selEnd = one; }
                    else { selStart = selEnd = Math.Max(selStartPos, Math.Min(one, selEndPos)); }
                }
            }

            // Parse repeats into dictionary (keys are interpreted later as ids or positions)
            var repeats = new Dictionary<int, int>();
            if (!string.IsNullOrWhiteSpace(rawRepeat))
            {
                foreach (Match m in Regex.Matches(rawRepeat, @"(\d+)\s*=\s*(\d+)"))
                {
                    if (int.TryParse(m.Groups[1].Value, out int fileIdx) &&
                        int.TryParse(m.Groups[2].Value, out int count))
                    {
                        repeats[fileIdx] = count;
                    }
                }
            }

            // Select candidates based on chosen interpretation (ids vs positions)
            var selectedCandidates = candidates
                .Where(c => useIds ? (c.Id >= selStart && c.Id <= selEnd) : (c.Position >= selStart && c.Position <= selEnd))
                .ToList();

            // Build final job list (copies taken from repeats mapping using the same key interpretation)
            var selectedJobs = new List<PrintJob>();
            foreach (var c in selectedCandidates)
            {
                int key = useIds ? c.Id : c.Position;
                int copies = repeats.ContainsKey(key) ? repeats[key] : 1;
                selectedJobs.Add(new PrintJob { FilePath = c.Path, Copies = copies });
            }

            // Reverse order if requested
            if (chkReverse.Checked)
            {
                selectedJobs.Reverse();
                Log("Ordinea a fost inversată.");
            }

            // Debug log to help verify selection logic
            Log($"ParseFiles: useIds={useIds}, selStart={selStart}, selEnd={selEnd}, selected={selectedJobs.Count}");

            return selectedJobs;
        }

        // --- 5. HELPERS (PRINTARE ȘI LOG) ---

        private void PrintPdf(string filePath)
        {
            var p = new Process();
            p.StartInfo = new ProcessStartInfo
            {
                FileName = filePath,
                Verb = "print", // Comanda magică de Windows
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden,
                UseShellExecute = true
            };
            p.Start();
        }

        private void WaitForPrinter(CancellationToken token)
        {
            // Așteptăm puțin ca job-ul să ajungă în coadă
            for (int i = 0; i < 6; i++) // up to ~6 * 500ms = 3s total, checking cancellation frequently
            {
                token.ThrowIfCancellationRequested();
                Thread.Sleep(500);
            }

            try
            {
                // Try to use System.Printing via reflection if available at runtime.
                // If not present, fallback to a safe wait.
                Type printServerType = Type.GetType("System.Printing.LocalPrintServer, System.Printing");
                if (printServerType != null)
                {
                    dynamic printServer = Activator.CreateInstance(printServerType);
                    dynamic defaultQueue = printServer.DefaultPrintQueue;

                    // While there are jobs, wait (check token in loop)
                    while ((int)defaultQueue.NumberOfJobs > 0)
                    {
                        token.ThrowIfCancellationRequested();
                        Thread.Sleep(1000);
                        defaultQueue.Refresh();
                    }

                    try { Marshal.ReleaseComObject(defaultQueue); } catch { }
                    try { Marshal.ReleaseComObject(printServer); } catch { }
                }
                else
                {
                    // No System.Printing available in target runtime -> conservative sleep with cancellation checks
                    for (int i = 0; i < 6; i++)
                    {
                        token.ThrowIfCancellationRequested();
                        Thread.Sleep(500);
                    }
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                Log($"Atenție: Nu am putut verifica coada de printare ({ex.Message}). Continuăm...");
                for (int i = 0; i < 6; i++)
                {
                    token.ThrowIfCancellationRequested();
                    Thread.Sleep(500);
                }
            }
        }

        private void Log(string message)
        {
            if (rtbLog.InvokeRequired)
            {
                rtbLog.Invoke(new Action(() => Log(message)));
            }
            else
            {
                rtbLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{Environment.NewLine}");
                rtbLog.ScrollToCaret();
            }
        }
    }
}