using Aveva.Core.PMLNet;
using System;
using System.Management;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Win32;
using System.IO.Compression;
using System.Windows.Forms;
using System.Collections;
using System.IO;
using Word = Microsoft.Office.Interop.Word;
using System.Diagnostics;
using System.Threading;
using System.Linq;
using System.Collections.Generic;
using ComTypes = System.Runtime.InteropServices.ComTypes;

namespace Ai.Pdms.Gene.Helpers
{
    [@PMLNetCallable()]
    public class AiPdmsGeneHelpers
    {

        [@PMLNetCallable()]
        public AiPdmsGeneHelpers()
        {

        }

        [@PMLNetCallable()]
        public void Assign(AiPdmsGeneHelpers that)
        {

        }

        [@PMLNetCallable()]
        public Hashtable LogPrinterConnections()
        {
            // Create a hashtable to store the printer information
            Hashtable printerTable = new Hashtable();

            try
            {
                // Step 1: Using WMI (Windows Management Instrumentation) to get detailed printer information
                var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_Printer");
                int index = 0;

                // Step 2: Loop through the results and add to hashtable
                foreach (ManagementObject printer in searcher.Get())
                {
                    // Add printer name to the hashtable with an index as the key
                    printerTable.Add(index, printer["Name"].ToString());
                    index++;
                }

                // Return the populated hashtable
                return printerTable;
            }
            catch (Exception ex)
            {
                // If an error occurs, create a hashtable to store the error message
                Hashtable errorTable = new Hashtable
                {
                    { "Error", $"Error: {ex.Message}" }
                };
                return errorTable;
            }
        }

        [@PMLNetCallable()]
        public Hashtable LogDrives()
        {
            // Create a hashtable to store the drive information
            Hashtable driveTable = new Hashtable();

            try
            {
                // Step 1: Using WMI (Windows Management Instrumentation) to get drive information
                var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_LogicalDisk");
                int index = 0;

                // Step 2: Loop through all the drives and store their types in the hashtable
                foreach (ManagementObject drive in searcher.Get())
                {
                    string driveLetter = drive["DeviceID"]?.ToString();
                    uint driveType = (uint)drive["DriveType"];

                    string driveTypeString = driveLetter + " = ";

                    // Map the DriveType value to a human-readable string
                    switch (driveType)
                    {
                        case 0:
                            driveTypeString += "Unknown";
                            break;
                        case 1:
                            driveTypeString += "No Root Directory";
                            break;
                        case 2:
                            driveTypeString += "Removable";
                            break;
                        case 3:
                            driveTypeString += "Fixed";
                            break;
                        case 4:
                            driveTypeString += "Remote (Network)";
                            break;
                        case 5:
                            driveTypeString += "CD-ROM";
                            break;
                        case 6:
                            driveTypeString += "RAM Disk";
                            break;
                        default:
                            driveTypeString += "Unknown Type";
                            break;
                    }

                    // Add the drive information to the hashtable
                    driveTable.Add(index, driveTypeString);
                    index++;
                }

                // Return the populated hashtable
                return driveTable;
            }
            catch (Exception ex)
            {
                // In case of an error, return a hashtable containing the error message
                Hashtable errorTable = new Hashtable
        {
            { "Error", $"Error: {ex.Message}" }
        };
                return errorTable;
            }
        }

        [@PMLNetCallable()]
        public Hashtable LogMicroStationInfo()
        {
            // Create a hashtable to store the MicroStation information in sequence
            Hashtable microstationInfoTable = new Hashtable();
            int index = 0; // Index to store data sequentially in the hashtable
            dynamic ustn = null;
            dynamic workspace = null;
            bool startedByUs = false;      // true only when this function started MicroStation itself
            Process startedProcess = null; // set when this function started a MicroStation exe directly

            try
            {
                // Step 1: Get MicroStation
                string newestExe = FindNewestMicroStationExe();

                // a) Use the user's running MicroStation if there is one (the newest, if several are running).
                //    When MicroStation CONNECT/2023/2024/2025 is installed, a running V8i is ignored,
                //    e.g. a hidden V8i left open by an earlier export.
                ustn = GetNewestRunningMicroStation();
                if ((object)ustn != null && newestExe != null && GetMajorVersion(VersionOf(ustn)) < 10)
                {
                    ReleaseQuietly(ustn);
                    ustn = null;
                }

                if ((object)ustn == null)
                {
                    // b) Nothing running: start the newest installed MicroStation CONNECT/2023/2024/2025.
                    //    It is started by its exe and not through COM: the COM registration
                    //    "MicroStationDGN.Application" can only belong to one version, and when V8i is
                    //    also installed it normally keeps it, so COM would always start V8i.
                    if (newestExe != null)
                    {
                        startedProcess = StartMicroStationProcess(newestExe);
                        startedByUs = true;
                        ustn = WaitForMicroStation(newestExe, startedProcess, 120);
                        if ((object)ustn == null)
                        {
                            microstationInfoTable.Add(index++, $"Error: Started {newestExe}, but could not connect to it.");
                            return microstationInfoTable;
                        }
                    }
                    else
                    {
                        // c) No CONNECT or later installed: start through COM as before (V8i)
                        Type microstationType = Type.GetTypeFromProgID("MicroStationDGN.Application");
                        if (microstationType == null)
                        {
                            microstationInfoTable.Add(index++, "Error: MicroStation is not installed.");
                            return microstationInfoTable; // Return error message in hashtable
                        }
                        ustn = Activator.CreateInstance(microstationType);
                        startedByUs = true;
                    }

                    // Keep the MicroStation started here hidden; it is closed again at the end (see finally)
                    try { ustn.Visible = false; } catch (Exception) { }
                }

                workspace = ustn.ActiveWorkspace;
                string version = ustn.Version;

                // Step 2: Add version, path and configuration information to the hashtable.
                // Positions in the PML array (0-based) are the same for all versions up to [2]:
                //   [0] version, [1] program path, [2] _USTN_WORKSPACEROOT
                bool isV10OrLater = IsMicroStationV10OrLater(version, workspace);

                // V10+: when the user has their own configuration folder
                // (C:\Users\<user>\Data\Bentley\V10\MicroStation\Configuration), report that in [2] and [3]
                // instead of what MicroStation returns
                string userConfiguration = isV10OrLater ? GetUserConfigurationFolder() : null;

                microstationInfoTable.Add(index++, version);
                microstationInfoTable.Add(index++, (string)ustn.FullName);
                microstationInfoTable.Add(index++, userConfiguration != null
                    ? Path.Combine(userConfiguration, "WorkSpaces")
                    : GetConfigVar(workspace, "_USTN_WORKSPACEROOT"));

                if (isV10OrLater)
                {
                    // MicroStation CONNECT and later (V10+): WorkSpace/WorkSet configuration
                    //   [3] _USTN_CONFIGURATION (or the user's folder), [4] _USTN_WORKSPACENAME,
                    //   [5] _USTN_WORKSETNAME,                          [6] _USTN_WORKSETROOT
                    microstationInfoTable.Add(index++, userConfiguration != null
                        ? userConfiguration.TrimEnd('\\') + "\\"
                        : GetConfigVar(workspace, "_USTN_CONFIGURATION"));
                    microstationInfoTable.Add(index++, GetConfigVar(workspace, "_USTN_WORKSPACENAME"));
                    microstationInfoTable.Add(index++, GetConfigVar(workspace, "_USTN_WORKSETNAME"));
                    microstationInfoTable.Add(index++, GetConfigVar(workspace, "_USTN_WORKSETROOT"));
                }
                else
                {
                    // MicroStation V8i: user configuration (.ucf), unchanged
                    //   [3] _USTN_USER, [4] _USTN_USERNAME, [5] _USTN_USERCFG
                    microstationInfoTable.Add(index++, GetConfigVar(workspace, "_USTN_USER"));
                    microstationInfoTable.Add(index++, GetConfigVar(workspace, "_USTN_USERNAME"));
                    microstationInfoTable.Add(index++, GetConfigVar(workspace, "_USTN_USERCFG"));
                }

                // Step 3: Check if there is an active design file (last position in the array)
                string designFileName = "No active design file.";

                try
                {
                    string activeName = ustn.ActiveDesignFile?.Name;
                    if (!string.IsNullOrEmpty(activeName))
                    {
                        designFileName = activeName;
                    }
                }
                catch (Exception)
                {
                    // MicroStation throws here when no design file is open; keep the default text
                }

                // Add the design file information to the hashtable
                microstationInfoTable.Add(index++, designFileName);

                // Return the populated hashtable with MicroStation information
                return microstationInfoTable;
            }
            catch (COMException ex)
            {
                // Return COM-related error message in the hashtable
                microstationInfoTable.Add(index++, $"Error: MicroStation encountered an error. {ex.Message}");
                return microstationInfoTable;
            }
            catch (Exception ex)
            {
                // Return general error message in the hashtable
                microstationInfoTable.Add(index++, $"Error: An unexpected error occurred. {ex.Message}");
                return microstationInfoTable;
            }
            finally
            {
                // Close MicroStation only if this function started it - never the user's own session.
                // This also runs when an error occurred, so no hidden MicroStation is left behind.
                if (startedByUs && (object)ustn != null)
                {
                    try { ustn.Quit(); } catch (Exception) { }
                }
                if ((object)workspace != null)
                {
                    try { Marshal.ReleaseComObject((object)workspace); } catch (Exception) { }
                }
                if ((object)ustn != null)
                {
                    try { Marshal.ReleaseComObject((object)ustn); } catch (Exception) { }
                }

                // If this function started the exe itself, make sure that process really ends
                if (startedProcess != null)
                {
                    try
                    {
                        if (!startedProcess.HasExited && !startedProcess.WaitForExit(15000))
                        {
                            startedProcess.Kill();
                        }
                    }
                    catch (Exception) { }
                    startedProcess.Dispose();
                }
            }
        }

        // Reads a MicroStation configuration variable.
        // Returns an empty string when the variable is not defined, instead of failing,
        // so the array returned to PML always has the same number of items.
        private static string GetConfigVar(dynamic workspace, string name)
        {
            try
            {
                return (string)workspace.ConfigurationVariableValue(name);
            }
            catch (COMException)
            {
                return string.Empty;
            }
        }

        // V8i reports version 08.x, CONNECT Edition 10.x and later releases higher numbers.
        // If the version text cannot be read, check for a WorkSet, which only exists in V10+.
        private static bool IsMicroStationV10OrLater(string version, dynamic workspace)
        {
            int major = GetMajorVersion(version);
            if (major >= 0)
            {
                return major >= 10;
            }
            return GetConfigVar(workspace, "_USTN_WORKSETNAME").Length > 0;
        }

        // First number in a MicroStation version text, e.g. "Version 08.11.09.919 Windows x86" -> 8.
        // Returns -1 when no number is found.
        private static int GetMajorVersion(string version)
        {
            var match = System.Text.RegularExpressions.Regex.Match(version ?? string.Empty, @"\d+");
            if (match.Success && int.TryParse(match.Value, out int major))
            {
                return major;
            }
            return -1;
        }

        // ---------------------------------------------------------------------------------------
        // Finding a specific MicroStation version instead of the one COM is registered for
        // ---------------------------------------------------------------------------------------

        [DllImport("ole32.dll")]
        private static extern int GetRunningObjectTable(int reserved, out ComTypes.IRunningObjectTable prot);

        [DllImport("ole32.dll")]
        private static extern int CreateBindCtx(int reserved, out ComTypes.IBindCtx ppbc);

        // All MicroStation sessions in the Running Object Table, whatever their version.
        // Marshal.GetActiveObject("MicroStationDGN.Application") only finds the version that owns
        // the COM registration, so the table is read directly instead.
        private static List<object> GetRunningMicroStations()
        {
            var result = new List<object>();
            ComTypes.IRunningObjectTable rot = null;
            ComTypes.IEnumMoniker monikers = null;
            ComTypes.IBindCtx bindCtx = null;

            try
            {
                if (GetRunningObjectTable(0, out rot) != 0 || rot == null) return result;
                if (CreateBindCtx(0, out bindCtx) != 0 || bindCtx == null) return result;
                rot.EnumRunning(out monikers);
                if (monikers == null) return result;

                var moniker = new ComTypes.IMoniker[1];
                while (monikers.Next(1, moniker, IntPtr.Zero) == 0)
                {
                    object obj = null;
                    try
                    {
                        // Applications register themselves as "!{CLSID}"; skip files and other entries
                        moniker[0].GetDisplayName(bindCtx, null, out string displayName);
                        if (displayName == null || !displayName.StartsWith("!{")) continue;
                        if (rot.GetObject(moniker[0], out obj) != 0 || obj == null) continue;

                        // Other programs (Excel, Word, ...) are also in the table: keep MicroStation only
                        string exeName = Path.GetFileName(FullNameOf(obj) ?? string.Empty);
                        if (exeName.Equals("microstation.exe", StringComparison.OrdinalIgnoreCase) ||
                            exeName.Equals("ustation.exe", StringComparison.OrdinalIgnoreCase))
                        {
                            result.Add(obj);
                            obj = null; // handed to the caller, do not release here
                        }
                    }
                    catch (Exception)
                    {
                        // Entry could not be read (busy or protected application); skip it
                    }
                    finally
                    {
                        ReleaseQuietly(obj);
                        ReleaseQuietly(moniker[0]);
                        moniker[0] = null;
                    }
                }
            }
            catch (Exception)
            {
                // Running Object Table not available; return what was found so far
            }
            finally
            {
                ReleaseQuietly(monikers);
                ReleaseQuietly(bindCtx);
                ReleaseQuietly(rot);
            }

            return result;
        }

        // The running MicroStation with the highest version, or null when none is running.
        private static object GetNewestRunningMicroStation()
        {
            object newest = null;
            int newestMajor = int.MinValue;

            foreach (object app in GetRunningMicroStations())
            {
                int major = GetMajorVersion(VersionOf(app));
                if (newest == null || major > newestMajor)
                {
                    ReleaseQuietly(newest);
                    newest = app;
                    newestMajor = major;
                }
                else
                {
                    ReleaseQuietly(app);
                }
            }

            return newest;
        }

        // Path of the newest installed MicroStation CONNECT/2023/2024/2025 (64-bit), or null.
        // V8i (32-bit, under Program Files (x86)) is not included on purpose.
        private static string FindNewestMicroStationExe()
        {
            try
            {
                // ProgramW6432 is the 64-bit "Program Files", also when this code runs in a 32-bit process
                string programFiles = Environment.GetEnvironmentVariable("ProgramW6432");
                if (string.IsNullOrEmpty(programFiles))
                {
                    programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
                }

                string bentleyRoot = Path.Combine(programFiles, "Bentley");
                if (!Directory.Exists(bentleyRoot)) return null;

                string newestExe = null;
                System.Version newestVersion = null;

                // e.g. "MicroStation 2025\MicroStation\microstation.exe",
                //      "MicroStation CONNECT Edition\MicroStation\microstation.exe"
                foreach (string dir in Directory.GetDirectories(bentleyRoot, "MicroStation*"))
                {
                    string[] candidates =
                    {
                        Path.Combine(dir, "MicroStation", "microstation.exe"),
                        Path.Combine(dir, "microstation.exe")
                    };

                    foreach (string exe in candidates)
                    {
                        if (!File.Exists(exe)) continue;

                        FileVersionInfo info = FileVersionInfo.GetVersionInfo(exe);
                        var exeVersion = new System.Version(info.FileMajorPart, info.FileMinorPart, info.FileBuildPart, info.FilePrivatePart);
                        if (newestVersion == null || exeVersion > newestVersion)
                        {
                            newestVersion = exeVersion;
                            newestExe = exe;
                        }
                    }
                }

                return newestExe;
            }
            catch (Exception)
            {
                return null;
            }
        }

        // The user's own MicroStation configuration, below the user profile:
        //   C:\Users\<user>\Data\Bentley\V10\MicroStation\Configuration
        private const string UserConfigurationSubPath = @"Data\Bentley\V10\MicroStation\Configuration";

        // Starts MicroStation as an automation server (no design file, no WorkPage)
        private static Process StartMicroStationProcess(string exePath)
        {
            var startInfo = new ProcessStartInfo
            {
                FileName = exePath,
                Arguments = "-automation",
                WorkingDirectory = Path.GetDirectoryName(exePath),
                UseShellExecute = false
            };
            return Process.Start(startInfo);
        }

        // C:\Users\<user>\Data\Bentley\V10\MicroStation\Configuration, or null when it does not exist
        private static string GetUserConfigurationFolder()
        {
            try
            {
                string profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                if (string.IsNullOrEmpty(profile)) return null;

                string folder = Path.Combine(profile, UserConfigurationSubPath);
                return Directory.Exists(folder) ? folder : null;
            }
            catch (Exception)
            {
                return null;
            }
        }

        // Waits until the MicroStation started from exePath shows up in the Running Object Table.
        // Returns null when it does not appear within the timeout or the process ends.
        private static object WaitForMicroStation(string exePath, Process process, int timeoutSeconds)
        {
            DateTime deadline = DateTime.Now.AddSeconds(timeoutSeconds);

            while (DateTime.Now < deadline)
            {
                if (process == null || process.HasExited) return null;

                object found = null;
                foreach (object app in GetRunningMicroStations())
                {
                    if (found == null && IsSamePath(FullNameOf(app), exePath))
                    {
                        found = app;
                    }
                    else
                    {
                        ReleaseQuietly(app);
                    }
                }
                if (found != null) return found;

                Thread.Sleep(1000);
            }

            return null;
        }

        private static string FullNameOf(object app)
        {
            try { return (string)((dynamic)app).FullName; } catch (Exception) { return null; }
        }

        private static string VersionOf(object app)
        {
            try { return (string)((dynamic)app).Version; } catch (Exception) { return null; }
        }

        private static bool IsSamePath(string a, string b)
        {
            if (string.IsNullOrEmpty(a) || string.IsNullOrEmpty(b)) return false;
            try
            {
                return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception)
            {
                return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
            }
        }

        private static void ReleaseQuietly(object comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                try { Marshal.ReleaseComObject(comObject); } catch (Exception) { }
            }
        }

        [@PMLNetCallable()]
        public bool IsMicroStationActive()
        {
            try
            {
                // 1) Process check: V8i/CONNECT run as "ustation", MicroStation 2023+ as "microstation"
                var procs = Process.GetProcessesByName("ustation")
                    .Concat(Process.GetProcessesByName("microstation"))
                    .ToArray();
                if (procs.Length == 0) return false;

                // Require a visible UI (filters out background/thumbnail sessions)
                if (!procs.Any(p => !p.HasExited && p.MainWindowHandle != IntPtr.Zero))
                    return false;

                // 2) ROT check + ping
                object obj = Marshal.GetActiveObject("MicroStationDGN.Application");
                if (obj == null) return false;

                dynamic app = obj;
                try
                {
                    // Touch a cheap property; throws if the COM server is a zombie
                    bool _ = app.Visible;
                    return true;
                }
                catch
                {
                    return false;
                }
            }
            catch
            {
                return false;
            }
        }

        [@PMLNetCallable()]
        // Function to get a registry key value
        public string GetRegistryKeyValue(string registryKey)
        {
            try
            {
                // Step 1: Split the registry key into hive and key path parts
                string hive = registryKey.Split('\\')[0];
                string keyPathAndValue = registryKey.Substring(hive.Length + 1);
                string keyPath = keyPathAndValue.Substring(0, keyPathAndValue.LastIndexOf('\\'));
                string valueName = keyPathAndValue.Substring(keyPathAndValue.LastIndexOf('\\') + 1);

                // Step 2: Select the appropriate registry hive (like HKEY_CURRENT_USER or HKEY_LOCAL_MACHINE)
                RegistryKey baseKey;
                switch (hive.ToUpper())
                {
                    case "HKEY_CURRENT_USER":
                        baseKey = Registry.CurrentUser;
                        break;
                    case "HKEY_LOCAL_MACHINE":
                        baseKey = Registry.LocalMachine;
                        break;
                    case "HKEY_CLASSES_ROOT":
                        baseKey = Registry.ClassesRoot;
                        break;
                    case "HKEY_USERS":
                        baseKey = Registry.Users;
                        break;
                    case "HKEY_CURRENT_CONFIG":
                        baseKey = Registry.CurrentConfig;
                        break;
                    default:
                        throw new ArgumentException("Unsupported registry hive.");
                }

                // Step 3: Open the registry key and get the value
                using (RegistryKey key = baseKey.OpenSubKey(keyPath))
                {
                    if (key == null)
                    {
                        return "Key not found.";
                    }

                    object value = key.GetValue(valueName);
                    if (value != null)
                    {
                        return value.ToString();
                    }
                    else
                    {
                        return "Value not found.";
                    }
                }
            }
            catch (Exception ex)
            {
                // Return the error message in case of failure
                return $"Error: {ex.Message}";
            }
        }

        // P/Invoke for setting the default printer
        [DllImport("winspool.drv", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern bool SetDefaultPrinterW(string printerName);

        [@PMLNetCallable()]
        // Function to set the default printer
        public string SetDefaultPrinter(string printerName)
        {
            // Check if the printer name is valid
            if (string.IsNullOrEmpty(printerName))
            {
                return "Error: No printer specified";
            }

            try
            {
                // Use ManagementObjectSearcher to get the list of printers
                ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT * FROM Win32_Printer");

                bool printerFound = false;

                // Iterate through the list of printers
                foreach (ManagementObject printer in searcher.Get())
                {
                    string name = printer["Name"].ToString();

                    // If the printer name matches
                    if (name.Equals(printerName, StringComparison.OrdinalIgnoreCase))
                    {
                        printerFound = true;

                        // Use P/Invoke to set the default printer
                        if (SetDefaultPrinterW(printerName))
                        {
                            return $"Success: '{printerName}' is now set as the default printer";
                        }
                        else
                        {
                            return $"Error: Failed to set '{printerName}' as the default printer";
                        }
                    }
                }

                // If printer is not found
                if (!printerFound)
                {
                    return $"Error: Printer '{printerName}' not found";
                }
            }
            catch (Exception ex)
            {
                // Handle any exceptions
                return $"Error: {ex.Message}";
            }

            return "Unknown Error";
        }

        [@PMLNetCallable()]
        // Function to get and print the default printer
        public string GetDefaultPrinter()
        {
            try
            {
                // Use ManagementObjectSearcher to get the list of printers
                ManagementObjectSearcher searcher = new ManagementObjectSearcher("SELECT * FROM Win32_Printer");

                // Iterate through the list of printers to find the default one
                foreach (ManagementObject printer in searcher.Get())
                {
                    // Check if the printer is the default one
                    if (printer["Default"] != null && (bool)printer["Default"])
                    {
                        string defaultPrinterName = printer["Name"].ToString();
                        return $"Default Printer: {defaultPrinterName}";
                    }
                }

                // If no default printer is found
                return "Error: No default printer set.";
            }
            catch (Exception ex)
            {
                // Handle any exceptions
                return $"Error: {ex.Message}";
            }
        }

        [DllImport("user32.dll")]
        static extern int GetWindowThreadProcessId(IntPtr hWnd, out int lpdwProcessId);

        [@PMLNetCallable()]
        public string FormatCsvToXls(string csvFilePath, string xlsFilePath)
        {
            if (string.IsNullOrEmpty(csvFilePath) || !File.Exists(csvFilePath))
            {
                return "Error: CSV file not found.";
            }

            Excel.Application excelApp = null;
            Workbook csvWorkbook = null;
            Worksheet csvSheet = null;
            Workbook xlsWorkbook = null;
            Worksheet xlsSheet = null;
            Range xlsUsedRange = null;
            Range csvUsedRange = null;
            Range startCell = null;

            try
            {
                excelApp = new Excel.Application
                {
                    Visible = true,
                    DisplayAlerts = false
                };

                // Get Excel process ID
                int hwnd = excelApp.Hwnd;
                GetWindowThreadProcessId((IntPtr)hwnd, out int excelPid);
                Process excelProc = Process.GetProcessById(excelPid);

                // Step 1: Open CSV file
                excelApp.Workbooks.OpenText(
                    Filename: csvFilePath,
                    DataType: XlTextParsingType.xlDelimited,
                    Comma: true
                );

                csvWorkbook = excelApp.Workbooks[1];
                csvSheet = (Worksheet)csvWorkbook.Sheets[1];
                csvUsedRange = csvSheet.UsedRange;

                // Step 2: Create a new workbook
                xlsWorkbook = excelApp.Workbooks.Add();
                xlsSheet = (Worksheet)xlsWorkbook.Sheets[1];

                // Step 3: Copy CSV to XLS
                csvUsedRange.Copy();
                startCell = (Range)xlsSheet.Cells[1, 1];
                xlsSheet.Paste(startCell);

                // Step 4: Format
                xlsUsedRange = xlsSheet.UsedRange;
                xlsUsedRange.AutoFormat(XlRangeAutoFormat.xlRangeAutoFormatClassic1);
                xlsUsedRange.AutoFilter(1);
                xlsUsedRange.Columns.AutoFit();
                startCell.Select();

                // Freeze Panes
                xlsSheet.Activate();
                excelApp.ActiveWindow.SplitRow = 1;
                excelApp.ActiveWindow.FreezePanes = true;

                // Step 5: Save
                xlsWorkbook.SaveAs(xlsFilePath, XlFileFormat.xlWorkbookNormal);

                // Optional: Clean up and force close Excel
                csvWorkbook.Close(false);
                xlsWorkbook.Close(true);
                excelApp.Quit();

                Marshal.ReleaseComObject(startCell);
                Marshal.ReleaseComObject(xlsUsedRange);
                Marshal.ReleaseComObject(csvUsedRange);
                Marshal.ReleaseComObject(xlsSheet);
                Marshal.ReleaseComObject(csvSheet);
                Marshal.ReleaseComObject(xlsWorkbook);
                Marshal.ReleaseComObject(csvWorkbook);
                Marshal.ReleaseComObject(excelApp);

                GC.Collect();
                GC.WaitForPendingFinalizers();

                // Kill the Excel process directly
                if (!excelProc.HasExited)
                    excelProc.Kill();

                return "Success: File saved as XLS and Excel process closed.";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
        }

        [@PMLNetCallable()]
        public string FormatExcelFile(string filePath, double firstColumnHeaderRow, double lastColumnHeaderRow)
        {
            if (string.IsNullOrEmpty(filePath) || !System.IO.File.Exists(filePath))
            {
                return "Error: Excel file not found.";
            }

            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            Excel.Range usedRange = null;

            try
            {
                excelApp = new Excel.Application
                {
                    Visible = true,
                    DisplayAlerts = false
                };

                // Capture Excel process ID
                int excelProcessId = 0;
                GetWindowThreadProcessId((IntPtr)excelApp.Hwnd, out excelProcessId);

                workbook = excelApp.Workbooks.Open(filePath);
                worksheet = (Excel.Worksheet)workbook.Sheets[1];
                usedRange = worksheet.UsedRange;

                int lastRow = usedRange.Rows.Count;
                int lastColumn = usedRange.Columns.Count;

                // Format header part
                if (firstColumnHeaderRow > 1)
                {
                    Excel.Range headerRange = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[firstColumnHeaderRow - 1, lastColumn]];
                    headerRange.Interior.ColorIndex = 0;
                    headerRange.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeTop, Excel.XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeRight, Excel.XlBorderWeight.xlMedium);
                    Marshal.ReleaseComObject(headerRange);
                }

                // Format column headers
                Excel.Range columnHeaderRange = worksheet.Range[worksheet.Cells[firstColumnHeaderRow, 1], worksheet.Cells[lastColumnHeaderRow, lastColumn]];
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeTop, Excel.XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeRight, Excel.XlBorderWeight.xlMedium);
                columnHeaderRange.Borders[Excel.XlBordersIndex.xlInsideVertical].LineStyle = Excel.XlLineStyle.xlContinuous;
                columnHeaderRange.Borders[Excel.XlBordersIndex.xlInsideVertical].Weight = Excel.XlBorderWeight.xlMedium;
                Marshal.ReleaseComObject(columnHeaderRange);

                // Freeze panes
                Excel.Range freezeRange = (Excel.Range)worksheet.Cells[lastColumnHeaderRow + 1, 1];
                freezeRange.Select();
                excelApp.ActiveWindow.FreezePanes = true;
                Marshal.ReleaseComObject(freezeRange);

                // AutoFit columns
                usedRange.Columns.AutoFit();

                // Set print area
                worksheet.PageSetup.PrintArea = usedRange.Address;

                // Select cell A1
                ((Excel.Range)worksheet.Cells[1, 1]).Select();

                // Save workbook
                workbook.Save();

                // Clean up
                workbook.Close(false);
                Marshal.ReleaseComObject(workbook);
                Marshal.ReleaseComObject(usedRange);
                Marshal.ReleaseComObject(worksheet);
                excelApp.Quit();
                Marshal.ReleaseComObject(excelApp);

                GC.Collect();
                GC.WaitForPendingFinalizers();

                try
                {
                    Process excelProc = Process.GetProcessById(excelProcessId);
                    if (!excelProc.HasExited)
                    {
                        excelProc.Kill();
                    }
                }
                catch
                {
                    // Ignore if process already exited
                }

                // Reopen the file in a new Excel instance
                Excel.Application reopenApp = new Excel.Application
                {
                    Visible = true,
                    DisplayAlerts = true
                };
                reopenApp.Workbooks.Open(filePath);

                return "Success: Excel file formatted, saved, and Excel process closed.";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
        }

        private void ApplyBorder(Range range, XlBordersIndex borderIndex, XlBorderWeight weight)
        {
            range.Borders[borderIndex].LineStyle = XlLineStyle.xlContinuous;
            range.Borders[borderIndex].Weight = weight;
        }

        [@PMLNetCallable()]
        public string FormatExcelFileAndQuit(string filePath, double firstColumnHeaderRow, double lastColumnHeaderRow)
        {
            if (string.IsNullOrEmpty(filePath) || !System.IO.File.Exists(filePath))
            {
                return "Error: Excel file not found.";
            }

            Excel.Application excelApp = null;
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            Excel.Range usedRange = null;
            Excel.Range headerRange = null;
            Excel.Range columnHeaderRange = null;

            try
            {
                excelApp = new Excel.Application
                {
                    Visible = false,
                    DisplayAlerts = false
                };

                // Capture Excel process ID
                int excelProcessId = 0;
                GetWindowThreadProcessId((IntPtr)excelApp.Hwnd, out excelProcessId);

                workbook = excelApp.Workbooks.Open(filePath);
                worksheet = (Excel.Worksheet)workbook.Sheets[1];
                usedRange = worksheet.UsedRange;

                int lastRow = usedRange.Rows.Count;
                int lastColumn = usedRange.Columns.Count;

                // Format header part
                if (firstColumnHeaderRow > 1)
                {
                    headerRange = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[firstColumnHeaderRow - 1, lastColumn]];
                    headerRange.Interior.ColorIndex = 0;
                    headerRange.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeTop, Excel.XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, Excel.XlBordersIndex.xlEdgeRight, Excel.XlBorderWeight.xlMedium);
                    Marshal.ReleaseComObject(headerRange);
                }

                // Format column headers
                columnHeaderRange = worksheet.Range[worksheet.Cells[firstColumnHeaderRow, 1], worksheet.Cells[lastColumnHeaderRow, lastColumn]];
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeTop, Excel.XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, Excel.XlBordersIndex.xlEdgeRight, Excel.XlBorderWeight.xlMedium);
                columnHeaderRange.Borders[Excel.XlBordersIndex.xlInsideVertical].LineStyle = Excel.XlLineStyle.xlContinuous;
                columnHeaderRange.Borders[Excel.XlBordersIndex.xlInsideVertical].Weight = Excel.XlBorderWeight.xlMedium;
                Marshal.ReleaseComObject(columnHeaderRange);

                // Freeze panes
                worksheet.Application.ActiveWindow.SplitRow = (int)lastColumnHeaderRow;
                worksheet.Application.ActiveWindow.FreezePanes = true;

                // AutoFit columns
                usedRange.Columns.AutoFit();

                // Set print area
                worksheet.PageSetup.PrintArea = usedRange.Address;

                // Save changes
                workbook.Save();

                // Clean up
                workbook.Close(false);
                Marshal.ReleaseComObject(workbook);
                Marshal.ReleaseComObject(usedRange);
                Marshal.ReleaseComObject(worksheet);
                excelApp.Quit();
                Marshal.ReleaseComObject(excelApp);

                GC.Collect();
                GC.WaitForPendingFinalizers();

                try
                {
                    Process excelProc = Process.GetProcessById(excelProcessId);
                    if (!excelProc.HasExited)
                    {
                        excelProc.Kill();
                    }
                }
                catch
                {
                    // Ignore if process already exited
                }

                return "Success: Excel file formatted, saved, and closed.";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
        }

        private void ReleaseComObject(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                Marshal.ReleaseComObject(obj);
            }

        }

        [@PMLNetCallable()]
        public Hashtable GetMicroStationConfiguration(string username, string projectName = "")
        {
            // Create a hashtable to store the configuration values
            Hashtable configTable = new Hashtable();
            int index = 0; // Index to store data sequentially in the hashtable
            dynamic ustn = null;

            try
            {
                // Step 1: Create object for MicroStation application
                Type microstationType = Type.GetTypeFromProgID("MicrostationDGN.Application");
                if (microstationType == null)
                {
                    configTable.Add(index++, "Error: MicroStation is not installed.");
                    return configTable; // Return error message in hashtable
                }

                ustn = Activator.CreateInstance(microstationType);
                ustn.Visible = false; // Set the application to invisible

                // Step 2: Add configuration variables to MicroStation workspace
                ustn.ActiveWorkspace.AddConfigurationVariable("_USTN_USERNAME", username);
                if (!string.IsNullOrEmpty(projectName))
                {
                    ustn.ActiveWorkspace.AddConfigurationVariable("_USTN_PROJECTNAME", projectName);
                }

                // Step 3: Retrieve configuration values and add them to the hashtable
                configTable.Add(index++, $"_USTN_USERNAME: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_USERNAME")}");
                configTable.Add(index++, $"_USTN_PROJECTNAME: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_PROJECTNAME")}");
                configTable.Add(index++, $"_USTN_USERCFG: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_USERCFG")}");
                configTable.Add(index++, $"_USTN_USER: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_USER")}");
                configTable.Add(index++, $"_USTN_PROJECT: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_PROJECT")}");
                configTable.Add(index++, $"_USTN_PROJECTSROOT: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_PROJECTSROOT")}");
                configTable.Add(index++, $"_USTN_PROJECTDESCR: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_PROJECTDESCR")}");
                configTable.Add(index++, $"_USTN_PROJECTDATA: {ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_PROJECTDATA")}");
                configTable.Add(index++, $"MS_FONTPATH: {ustn.ActiveWorkspace.ConfigurationVariableValue("MS_FONTPATH")}");
                configTable.Add(index++, $"MS_DWGFONTPATH: {ustn.ActiveWorkspace.ConfigurationVariableValue("MS_DWGFONTPATH")}");
                configTable.Add(index++, $"MS_LEVEL_LIB_DIR: {ustn.ActiveWorkspace.ConfigurationVariableValue("MS_LEVEL_LIB_DIR")}");
            }
            catch (COMException ex)
            {
                // Add COM-related error message in the hashtable
                configTable.Add(index++, $"Error: MicroStation encountered an error. {ex.Message}");
            }
            catch (Exception ex)
            {
                // Add general error message in the hashtable
                configTable.Add(index++, $"Error: An unexpected error occurred. {ex.Message}");
            }
            finally
            {
                // Step 4: Always quit the hidden MicroStation started above, also when an error occurred
                if ((object)ustn != null)
                {
                    try { ustn.Quit(); } catch (Exception) { }
                    try { Marshal.ReleaseComObject((object)ustn); } catch (Exception) { }
                }
            }

            // Return the populated hashtable with configuration values
            return configTable;
        }

        [@PMLNetCallable()]
        public string CreateZipArchive(string args)
        {
            if (string.IsNullOrEmpty(args))
            {
                return "Error: Usage - target.zip sourceFile1;sourceDir1;...;sourceFileN;sourceDirN";
            }

            // Split the args string into individual paths based on the semicolon separator
            string[] paths = args.Split(';');

            if (paths.Length < 2)
            {
                return "Error: Usage - target.zip sourceFile1;sourceDir1;...;sourceFileN;sourceDirN";
            }

            string zipFilePath = paths[0];

            try
            {
                // Create or overwrite the zip file
                using (FileStream zipToOpen = new FileStream(zipFilePath, FileMode.Create))
                {
                    using (ZipArchive archive = new ZipArchive(zipToOpen, ZipArchiveMode.Create))
                    {
                        // Loop through the remaining paths and add them to the zip file
                        for (int i = 1; i < paths.Length; i++)
                        {
                            string sourcePath = paths[i];

                            if (File.Exists(sourcePath))
                            {
                                // Add file to the zip
                                archive.CreateEntryFromFile(sourcePath, Path.GetFileName(sourcePath));
                            }
                            else if (Directory.Exists(sourcePath))
                            {
                                // Add directory to the zip
                                AddDirectoryToZip(archive, sourcePath, Path.GetFileName(sourcePath));
                            }
                            else
                            {
                                return $"Error: Source path does not exist - {sourcePath}";
                            }
                        }
                    }
                }

                return "Success: Files and directories have been zipped successfully!";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
        }

        // Helper function to add a directory recursively
        static void AddDirectoryToZip(ZipArchive archive, string sourceDir, string entryName)
        {
            string[] files = Directory.GetFiles(sourceDir, "*.*", SearchOption.AllDirectories);
            foreach (string file in files)
            {
                string relativePath = Path.Combine(entryName, Path.GetFileName(file));
                archive.CreateEntryFromFile(file, relativePath);
            }
        }

        [@PMLNetCallable()]
        public string SelectFolder()
        {
            string selectedPath = string.Empty;

            // Open folder browser dialog
            using (var folderDialog = new FolderBrowserDialog())
            {
                folderDialog.Description = "Choose Directory";

                if (folderDialog.ShowDialog() == DialogResult.OK)
                {
                    selectedPath = folderDialog.SelectedPath;
                }
            }

            return selectedPath; // Return the selected folder path as string
        }

        [@PMLNetCallable()]
        public string GadgetReport(string strFile, string strDest)
        {
            Excel.Application objExcel = null;
            Workbook objWorkbook = null;
            try
            {
                // Create Excel application instance
                objExcel = new Excel.Application();

                // Disable visibility of the Excel instance
                objExcel.Visible = false;

                // Open the workbook
                objWorkbook = objExcel.Workbooks.Open(strFile);

                // Refresh all data connections
                objWorkbook.RefreshAll();

                // Save the workbook to the new destination
                objWorkbook.SaveAs(strDest);

                // Return success status
                return $"Successfully refreshed and saved the workbook to {strDest}";
            }
            catch (Exception ex)
            {
                // Return failure status with the error message
                return $"Failed to refresh and save the workbook. Error: {ex.Message}";
            }
            finally
            {
                // Close the workbook and Excel instance if they were initialized
                if (objWorkbook != null)
                {
                    objWorkbook.Close();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(objWorkbook);
                }
                if (objExcel != null)
                {
                    objExcel.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(objExcel);
                }

                // Force garbage collection
                objWorkbook = null;
                objExcel = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        [@PMLNetCallable()]
        public string GadgetReleaseChecklist(string cos, string date, string name, string strFile)
        {
            Word.Application wordApp = null;
            Word.Document doc = null;

            try
            {
                // Create Word application instance
                wordApp = new Word.Application();

                // Open the document
                doc = wordApp.Documents.Open(strFile);

                // Make Word application visible (if needed)
                wordApp.Visible = true;

                // Access the first table in the document and update cells
                Word.Table table = doc.Tables[1]; // Table index starts at 1 in Word Interop

                table.Cell(4, 1).Range.Text = cos;  // Update cell (4,1)
                table.Cell(5, 1).Range.Text = "Date:  " + date;  // Update cell (5,1)
                table.Cell(4, 2).Range.Text = name;  // Update cell (4,2)

                // Optional: Set the Word window state (visible and normal)
                wordApp.ActiveWindow.WindowState = Word.WdWindowState.wdWindowStateNormal;

                // Save the document
                doc.Save();

                return "Document updated and saved successfully!";
            }
            catch (Exception ex)
            {
                return "Error: " + ex.Message;
            }
            finally
            {
                // Clean up
                if (doc != null)
                {
                    doc.Close(false); // Close without saving changes
                    doc = null;
                }
                if (wordApp != null)
                {
                    wordApp.Quit();
                    wordApp = null;
                }
            }

        }

        [@PMLNetCallable()]
        // Function to update specific cells in a Word document table
        public string GadgetSdiFrontsheet(string engName, string date, string sdiNo, string rev, string subject, string strFile)
        {
            Word.Application wordApp = null;
            Word.Document doc = null;

            try
            {
                // Initialize Word application
                wordApp = new Word.Application();

                // Open the specified document file
                doc = wordApp.Documents.Open(strFile);

                // Make the Word application visible (optional, for debugging or user interaction)
                wordApp.Visible = true;

                // Access the first table in the document and update specific cells
                Word.Table table = doc.Tables[1];
                table.Cell(4, 1).Range.Text = engName;  // Update cell at row 4, column 1 with Engineer's Name
                table.Cell(6, 1).Range.Text = date;     // Update cell at row 6, column 1 with Date
                table.Cell(6, 2).Range.Text = sdiNo;    // Update cell at row 6, column 2 with SDI Number
                table.Cell(6, 3).Range.Text = rev;      // Update cell at row 6, column 3 with Revision
                table.Cell(8, 1).Range.Text = subject;  // Update cell at row 8, column 1 with Subject

                // Set Word window state to normal, bringing it to the foreground
                wordApp.ActiveWindow.WindowState = Word.WdWindowState.wdWindowStateNormal;

                // Save the changes made to the document
                doc.Save();

                // Return success message if everything is completed successfully
                return "Document updated and saved successfully!";
            }
            catch (Exception ex)
            {
                // Return error message if an exception occurs
                return "Error: " + ex.Message;
            }
            finally
            {
                // Clean up resources in the finally block to ensure they are released
                if (doc != null)
                {
                    doc.Close(false); // Close document without saving additional changes
                    doc = null;
                }
                if (wordApp != null)
                {
                    wordApp.Quit();   // Quit Word application
                    wordApp = null;
                }
            }
        }

        [@PMLNetCallable()]
        public void ConvertDgnToDwg(string processFileName)
        {
            Process pro = new Process();
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = @"C:\Program Files (x86)\Bentley\MicroStation\ustation.exe",
                Arguments = "-waAiPdmsDgntoDwg " + processFileName,
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            pro.StartInfo = startInfo;
            pro.Start();


            string output = pro.StandardOutput.ReadToEnd();
            Console.WriteLine(output);


            string error = pro.StandardError.ReadToEnd();
            if (!string.IsNullOrEmpty(error))
            {
                Console.WriteLine("Error: " + error);
            }

            pro.WaitForExit();
        }

        [@PMLNetCallable()]
        public void CheckGadgetNotificationMail(string processFileName)
        {
            // Get the environment variable 'msw_dir'
            string mswDir = Environment.GetEnvironmentVariable("msw_dir");

            // Check if 'msw_dir' is set, otherwise handle the case (e.g., by throwing an exception)
            if (string.IsNullOrEmpty(mswDir))
            {
                Console.WriteLine("Environment variable 'msw_dir' is not set.");
                return;
            }

            // Use the environment variable in the file path
            Process pro = new Process();
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = $@"{mswDir}\Exe\sendemail\CheckGadgetNotificationMail.exe",
                Arguments = $"\"{processFileName}\"",
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            pro.StartInfo = startInfo;
            pro.Start();

            // Read the output and error streams
            string output = pro.StandardOutput.ReadToEnd();
            Console.WriteLine(output);

            string error = pro.StandardError.ReadToEnd();
            if (!string.IsNullOrEmpty(error))
            {
                Console.WriteLine("Error: " + error);
            }

            pro.WaitForExit();
        }

        [@PMLNetCallable()]
        public void CheckGadgetReleaseEmail(string processFileName)
        {
            // Get the environment variable 'msw_dir'
            string mswDir = Environment.GetEnvironmentVariable("msw_dir");

            // Check if 'msw_dir' is set, otherwise handle the case (e.g., by throwing an exception)
            if (string.IsNullOrEmpty(mswDir))
            {
                Console.WriteLine("Environment variable 'msw_dir' is not set.");
                return;
            }

            // Use the environment variable in the file path
            Process pro = new Process();
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = $@"{mswDir}\Exe\sendemailhtml\CheckGadgetReleaseEmail.exe",
                Arguments = $"\"{processFileName}\"",
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            pro.StartInfo = startInfo;
            pro.Start();

            // Read the output and error streams
            string output = pro.StandardOutput.ReadToEnd();
            Console.WriteLine(output);

            string error = pro.StandardError.ReadToEnd();
            if (!string.IsNullOrEmpty(error))
            {
                Console.WriteLine("Error: " + error);
            }

            pro.WaitForExit();
        }

        [@PMLNetCallable()]
        public void ChangeAttributes(string processFileName)
        {
            Process pro = new Process();
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = @"C:\Program Files (x86)\Bentley\MicroStation\ustation.exe",
                Arguments = "-waAiGeneDgnOpenandAttrChange " + processFileName,
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            pro.StartInfo = startInfo;
            pro.Start();


            string output = pro.StandardOutput.ReadToEnd();
            Console.WriteLine(output);


            string error = pro.StandardError.ReadToEnd();
            if (!string.IsNullOrEmpty(error))
            {
                Console.WriteLine("Error: " + error);
            }

            pro.WaitForExit();

        }

    }

}