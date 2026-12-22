using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using Microsoft.Win32;

namespace ExcelAPdf
{
    /// <summary>
    /// Convierte libros a PDF con una instancia propia e invisible de Excel.
    /// Debe crearse, usarse y liberarse desde un mismo hilo STA.
    /// </summary>
    public sealed class Converter : IDisposable
    {
        const int XlTypePdf = 0;
        const int XlQualityStandard = 0;          // la calidad alta; 1 = tamaño mínimo
        const int XlOpenXmlWorkbook = 51;
        const int XlSheetVisible = -1;
        const int HighDpi = 600;
        const string PdfPrinter = "Microsoft Print to PDF";
        const int MsoAutomationSecurityForceDisable = 3;

        // Con una contraseña incorrecta Excel devuelve un error en lugar de
        // abrir un diálogo invisible. Los libros sin contraseña la ignoran.
        const string DummyPassword = "\u00A7sin-clave\u00A7";

        /// <summary>Imágenes del último PDF que siguen en JPEG (solo en alta resolución).</summary>
        public int JpegImagesLeft { get; private set; }

        string tempCopy;
        dynamic excel;
        int excelPid;

        public Converter()
        {
            Type type = Type.GetTypeFromProgID("Excel.Application");
            if (type == null)
                throw new InvalidOperationException("Microsoft Excel no está instalado en este equipo.");

            MessageFilter.Register();
            try
            {
                excel = Activator.CreateInstance(type);
                uint pid;
                GetWindowThreadProcessId(new IntPtr((int)excel.Hwnd), out pid);
                excelPid = (int)pid;

                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.ScreenUpdating = false;
                excel.EnableEvents = false;
                excel.AskToUpdateLinks = false;
                excel.AutomationSecurity = MsoAutomationSecurityForceDisable;
            }
            catch
            {
                Dispose();
                throw;
            }
        }

        /// <summary>Convierte un libro y devuelve la ruta del PDF. No sobrescribe archivos.</summary>
        public string Convert(string source, string outputFolder, bool fitToWidth, bool highResolution)
        {
            if (!File.Exists(source))
                throw new FileNotFoundException("El archivo ya no existe.");

            Directory.CreateDirectory(outputFolder);
            string target = FreePdfPath(outputFolder, Path.GetFileNameWithoutExtension(source));

            JpegImagesLeft = 0;
            dynamic books = null;
            dynamic book = null;
            try
            {
                books = excel.Workbooks;
                book = books.Open(
                    Filename: source,
                    UpdateLinks: 0,
                    ReadOnly: true,
                    Password: DummyPassword,
                    IgnoreReadOnlyRecommended: true,
                    AddToMru: false);

                if (fitToWidth)
                    FitToWidth(book);

                if (!HasPages(book))
                    throw new InvalidOperationException("El libro no tiene nada que imprimir.");

                if (highResolution)
                {
                    SelectPdfPrinter();
                    Print(book, target);
                    RestoreImages(book, source, target);
                }
                else
                    book.ExportAsFixedFormat(
                        Type: XlTypePdf,
                        Filename: target,
                        Quality: XlQualityStandard,
                        IncludeDocProperties: true,
                        IgnorePrintAreas: false,
                        OpenAfterPublish: false);

                if (!File.Exists(target))
                    throw new IOException("Excel no generó el PDF.");
                return target;
            }
            catch
            {
                // El nombre estaba libre, así que lo que haya es un PDF a medias nuestro.
                try { File.Delete(target); } catch (Exception) { }
                throw;
            }
            finally
            {
                if (book != null)
                {
                    try { book.Close(false); } catch (COMException) { }
                    Marshal.FinalReleaseComObject((object)book);
                }
                if (books != null)
                    Marshal.FinalReleaseComObject((object)books);
                if (tempCopy != null)
                {
                    try { File.Delete(tempCopy); } catch (IOException) { }
                    tempCopy = null;
                }
            }
        }

        void RestoreImages(dynamic book, string source, string pdf)
        {
            if (!LosslessImages.HasJpeg(pdf)) return;
            if (Path.GetExtension(source).Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                JpegImagesLeft = LosslessImages.Restore(pdf, source);
                return;
            }
            // Un .xls no permite leer sus imágenes directamente: se usa una copia temporal .xlsx.
            // Convert la borra después de cerrar el libro, que la mantiene bloqueada.
            tempCopy = Path.Combine(Path.GetTempPath(), "ExcelAPdf-" + Guid.NewGuid().ToString("N") + ".xlsx");
            book.SaveAs(Filename: tempCopy, FileFormat: XlOpenXmlWorkbook, AddToMru: false);
            JpegImagesLeft = LosslessImages.Restore(pdf, tempCopy);
        }

        static bool HasPages(dynamic book)
        {
            if (book.Charts.Count > 0) return true;
            foreach (dynamic sheet in book.Worksheets)
                if (sheet.Visible == XlSheetVisible && sheet.PageSetup.Pages.Count > 0)
                    return true;
            return false;
        }

        // Las calidades admitidas dependen de la impresora activa. Excel la nombra
        // «<impresora> en <puerto>», con la preposición en su idioma, así que se
        // copia la del nombre actual. Solo cambia en esta instancia de Excel.
        void SelectPdfPrinter()
        {
            string current = excel.ActivePrinter;
            if (current.StartsWith(PdfPrinter + " ")) return;

            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(
                @"Software\Microsoft\Windows NT\CurrentVersion\Devices"))
            {
                string pdfPort = key == null ? null : PortOf(key, PdfPrinter);
                if (pdfPort == null)
                    throw new InvalidOperationException("Falta la impresora «" + PdfPrinter +
                        "». Actívala en las características de Windows o desmarca la alta resolución.");

                foreach (string name in key.GetValueNames())
                {
                    string port = PortOf(key, name);
                    if (port == null || !current.StartsWith(name + " ") || !current.EndsWith(" " + port)
                        || current.Length <= name.Length + port.Length)
                        continue;
                    string link = current.Substring(name.Length, current.Length - name.Length - port.Length);
                    excel.ActivePrinter = PdfPrinter + link + pdfPort;
                    return;
                }
            }
        }

        // El registro guarda «winspool,Ne00:».
        static string PortOf(RegistryKey devices, string printer)
        {
            string value = devices.GetValue(printer) as string;
            int comma = value == null ? -1 : value.IndexOf(',');
            return comma < 0 ? null : value.Substring(comma + 1).Split(',')[0];
        }

        // ExportAsFixedFormat reduce las imágenes a unos 200 ppp. La impresora PDF
        // de Windows las conserva hasta 600 ppp y mantiene el texto vectorial.
        static void Print(dynamic book, string target)
        {
            // Excel divide el trabajo si las hojas tienen calidades distintas, y cada
            // parte sobrescribiría a la anterior: todas deben tener la misma.
            foreach (dynamic sheet in book.Sheets)
            {
                if (sheet.Visible != XlSheetVisible) continue;
                try
                {
                    sheet.PageSetup.PrintQuality = HighDpi;
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException(
                        "No se pudo fijar la resolución de la hoja «" + sheet.Name +
                        "». Prueba sin alta resolución. (" + ex.Message.Trim() + ")");
                }
            }

            book.PrintOut(
                Copies: 1,
                Preview: false,
                ActivePrinter: PdfPrinter,
                PrintToFile: true,
                Collate: true,
                PrToFileName: target);
            WaitForPdf(target);
        }

        // La cola de impresión escribe el archivo después de que PrintOut termine.
        static void WaitForPdf(string path)
        {
            Stopwatch idle = Stopwatch.StartNew();
            long lastLength = -1;
            while (!IsCompletePdf(path))
            {
                FileInfo info = new FileInfo(path);
                long length = info.Exists ? info.Length : -1;
                if (length != lastLength)
                {
                    lastLength = length;
                    idle.Restart();
                }
                if (idle.Elapsed.TotalSeconds > 120)
                    throw new TimeoutException("La impresora PDF de Windows no responde.");
                Thread.Sleep(100);
            }
        }

        static bool IsCompletePdf(string path)
        {
            try
            {
                using (FileStream f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    byte[] tail = new byte[Math.Min(32, f.Length)];
                    f.Seek(-tail.Length, SeekOrigin.End);
                    int read = f.Read(tail, 0, tail.Length);
                    return Encoding.ASCII.GetString(tail, 0, read).TrimEnd().EndsWith("%%EOF");
                }
            }
            catch (IOException) { return false; }                  // aún no existe o se está escribiendo
            catch (UnauthorizedAccessException) { return false; }
        }

        static void FitToWidth(dynamic book)
        {
            foreach (dynamic sheet in book.Worksheets)
            {
                try
                {
                    dynamic setup = sheet.PageSetup;
                    setup.Zoom = false;
                    setup.FitToPagesWide = 1;
                    setup.FitToPagesTall = false;
                }
                catch (Exception ex)
                {
                    throw new InvalidOperationException(
                        "No se pudo ajustar el ancho de la hoja «" + sheet.Name +
                        "». Prueba sin esa opción. (" + ex.Message.Trim() + ")");
                }
            }
        }

        public static string FreePdfPath(string folder, string name)
        {
            string path = Path.Combine(folder, name + ".pdf");
            for (int i = 2; File.Exists(path); i++)
                path = Path.Combine(folder, name + " (" + i + ").pdf");
            return path;
        }

        public void Dispose()
        {
            if (excel != null)
            {
                try { excel.Quit(); } catch (COMException) { }
                Marshal.FinalReleaseComObject((object)excel);
                excel = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
                EnsureExcelClosed();
            }
            MessageFilter.Revoke();
        }

        // Solo afecta al proceso de Excel que ha creado esta clase.
        void EnsureExcelClosed()
        {
            if (excelPid == 0) return;
            try
            {
                using (Process p = Process.GetProcessById(excelPid))
                {
                    if (p.ProcessName.Equals("EXCEL", StringComparison.OrdinalIgnoreCase)
                        && !p.WaitForExit(8000))
                        p.Kill();
                }
            }
            catch (ArgumentException) { }          // ya había terminado
            catch (InvalidOperationException) { }
            catch (System.ComponentModel.Win32Exception) { }
        }

        [DllImport("user32.dll")]
        static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    }

    /// <summary>Reintenta las llamadas que Excel rechaza mientras está ocupado.</summary>
    [ComImport, Guid("00000016-0000-0000-C000-000000000046"),
     InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleMessageFilter
    {
        [PreserveSig]
        int HandleInComingCall(int callType, IntPtr caller, int tickCount, IntPtr info);
        [PreserveSig]
        int RetryRejectedCall(IntPtr callee, int tickCount, int rejectType);
        [PreserveSig]
        int MessagePending(IntPtr callee, int tickCount, int pendingType);
    }

    sealed class MessageFilter : IOleMessageFilter
    {
        public static void Register()
        {
            IOleMessageFilter old;
            CoRegisterMessageFilter(new MessageFilter(), out old);
        }

        public static void Revoke()
        {
            IOleMessageFilter old;
            CoRegisterMessageFilter(null, out old);
        }

        public int HandleInComingCall(int callType, IntPtr caller, int tickCount, IntPtr info)
        {
            return 0; // SERVERCALL_ISHANDLED
        }

        public int RetryRejectedCall(IntPtr callee, int tickCount, int rejectType)
        {
            // Reintentar cada 200 ms, como mucho durante un minuto.
            return rejectType == 2 && tickCount < 60000 ? 200 : -1;
        }

        public int MessagePending(IntPtr callee, int tickCount, int pendingType)
        {
            return 2; // PENDINGMSG_WAITDEFPROCESS
        }

        [DllImport("ole32.dll")]
        static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);
    }
}
