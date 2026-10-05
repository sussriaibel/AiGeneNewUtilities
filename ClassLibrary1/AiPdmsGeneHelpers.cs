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

namespace Ai.Pdms.Gene.Helpers
{
#if INCLUDE_MICROSTATION
    [PMLNetCallable()]
#endif
    public class AiPdmsGeneHelpers
    {

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
        public AiPdmsGeneHelpers()
        {

        }

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
        public void Assign(AiPdmsGeneHelpers that)
        {

        }

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

        [PMLNetCallable()]
        public Hashtable LogMicroStationInfo()
        {
            // Create a hashtable to store the MicroStation information in sequence
            Hashtable microstationInfoTable = new Hashtable();
            int index = 0; // Index to store data sequentially in the hashtable

            try
            {
                // Step 1: Create object for MicroStation application
                Type microstationType = Type.GetTypeFromProgID("MicrostationDGN.Application");
                if (microstationType == null)
                {
                    microstationInfoTable.Add(index++, "Error: MicroStation is not installed.");
                    return microstationInfoTable; // Return error message in hashtable
                }

                dynamic ustn = Activator.CreateInstance(microstationType);

                // Step 2: Add version and path information to the hashtable
                microstationInfoTable.Add(index++, ustn.Version);
                microstationInfoTable.Add(index++, ustn.FullName);
                microstationInfoTable.Add(index++, ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_WORKSPACEROOT"));
                microstationInfoTable.Add(index++, ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_USER"));
                microstationInfoTable.Add(index++, ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_USERNAME"));
                microstationInfoTable.Add(index++, ustn.ActiveWorkspace.ConfigurationVariableValue("_USTN_USERCFG"));

                // Step 3: Check if there is an active design file
                string designFileName = string.Empty;

                try
                {
                    designFileName = ustn.ActiveDesignFile?.Name;

                    // If there is no active design file, quit MicroStation
                    if (string.IsNullOrEmpty(designFileName))
                    {
                        ustn.Quit();
                        designFileName = "No active design file.";
                    }
                }
                catch (Exception)
                {
                    // Handle the exception when there is no active design file
                    designFileName = "No active design file.";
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
        }

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
        public bool IsMicroStationActive()
        {
            try
            {
                // 1) Process check: MicroStation CONNECT uses "ustation"
                var procs = Process.GetProcessesByName("ustation");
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
        public Hashtable GetMicroStationConfiguration(string username, string projectName = "")
        {
            // Create a hashtable to store the configuration values
            Hashtable configTable = new Hashtable();
            int index = 0; // Index to store data sequentially in the hashtable

            try
            {
                // Step 1: Create object for MicroStation application
                Type microstationType = Type.GetTypeFromProgID("MicrostationDGN.Application");
                if (microstationType == null)
                {
                    configTable.Add(index++, "Error: MicroStation is not installed.");
                    return configTable; // Return error message in hashtable
                }

                dynamic ustn = Activator.CreateInstance(microstationType);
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

                // Step 4: Quit MicroStation application
                ustn.Quit();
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

            // Return the populated hashtable with configuration values
            return configTable;
        }
        
#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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


#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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

#if INCLUDE_MICROSTATION
        [PMLNetCallable()]
#endif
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
