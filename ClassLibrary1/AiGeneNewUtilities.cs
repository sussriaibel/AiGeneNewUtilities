using Aveva.Core.PMLNet;
using System;
using System.Management;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Win32;
using System.IO.Compression;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Net.Mail;
using System.Net;
using System.Collections;
using System.IO;
using Word = Microsoft.Office.Interop.Word;
using System.Text;
using System.Diagnostics;

namespace Ai.Gene.New.Utilities
{
    [PMLNetCallable()]
    public class AiGeneNewUtilities
    {

        [PMLNetCallable()]
        public AiGeneNewUtilities()
        {

        }

        [PMLNetCallable()]
        public void Assign(AiGeneNewUtilities that)
        {

        }
        
        [PMLNetCallable()]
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

        [PMLNetCallable()]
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
                            driveTypeString += "Removable";
                            break;
                        case 2:
                            driveTypeString += "Fixed";
                            break;
                        case 3:
                            driveTypeString += "Remote (Network)";
                            break;
                        case 4:
                            driveTypeString += "CD-ROM";
                            break;
                        case 5:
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

        [PMLNetCallable()]
        public bool IsMicroStationActive()
        {
            try
            {
                // Try to get the running instance of MicroStation using the ApplicationObjectConnector
                Type microstationType = Type.GetTypeFromProgID("MicroStationDGN.ApplicationObjectConnector");

                if (microstationType == null)
                {
                    // MicroStation is not installed
                    return false;
                }

                // Try to connect to an active instance of MicroStation
                dynamic microstationInstance = Activator.CreateInstance(microstationType);

                // If no exception occurs, MicroStation is running
                return true;
            }
            catch (COMException)
            {
                // If an exception occurs, MicroStation is not running
                return false;
            }
            catch (Exception)
            {
                // In case of any other exceptions, return false
                return false;
            }
        }

        [PMLNetCallable()]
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


        [PMLNetCallable()]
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



        [PMLNetCallable()]
        public string FormatCsvToXls(string csvFilePath, string xlsFilePath)
        {
            // Check if files exist
            if (string.IsNullOrEmpty(csvFilePath) || !File.Exists(csvFilePath))
            {
                return "Error: CSV file not found.";
            }

            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = null;

            try
            {
                // Set Excel invisible
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;

                // Open the CSV file
                excelApp.Workbooks.OpenText(
                    Filename: csvFilePath,
                    DataType: XlTextParsingType.xlDelimited,
                    Comma: true
                );

                // Get the opened workbook (the first workbook is the one we just opened)
                workbook = excelApp.Workbooks[1];  // Access the first workbook

                // Get the first worksheet
                Worksheet worksheet = workbook.Sheets[1];
                Range usedRange = worksheet.UsedRange;

                // Text to Columns based on delimiters
                usedRange.TextToColumns(
                    Destination: usedRange,
                    DataType: XlTextParsingType.xlDelimited,
                    Comma: true
                );

                // Auto format, auto fit columns, and freeze panes
                usedRange.AutoFormat(XlRangeAutoFormat.xlRangeAutoFormatClassic1);
                usedRange.AutoFilter(1);
                usedRange.Columns.AutoFit();
                worksheet.Cells[1, 1].Select();

                // Freeze Panes using ActiveWindow
                worksheet.Activate();
                excelApp.ActiveWindow.SplitRow = 1; // Define the row to freeze
                excelApp.ActiveWindow.FreezePanes = true; // Enable Freeze Panes

                // Save as XLS
                workbook.SaveAs(xlsFilePath, XlFileFormat.xlWorkbookNormal);

                return "Success: File saved as XLS.";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
            finally
            {
                // Clean up
                if (workbook != null)
                {
                    workbook.Close(false);
                    Marshal.ReleaseComObject(workbook);
                }
                excelApp.Quit();
                Marshal.ReleaseComObject(excelApp);
            }
        }

        [PMLNetCallable()]
        public string FormatExcelFile(string filePath, double firstColumnHeaderRow, double lastColumnHeaderRow)
        {

            bool shouldQuit = false;
            if (string.IsNullOrEmpty(filePath) || !System.IO.File.Exists(filePath))
            {
                return "Error: Excel file not found.";
            }

            Excel.Application excelApp = null;
            Workbook workbook = null;

            try
            {
                excelApp = new Excel.Application();
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;
                workbook = excelApp.Workbooks.Open(filePath);
                Worksheet worksheet = (Worksheet)workbook.Sheets[1];
                Range usedRange = worksheet.UsedRange;

                int lastRow = usedRange.Rows.Count;
                int lastColumn = usedRange.Columns.Count;

                // Format header part
                if (firstColumnHeaderRow > 1)
                {
                    Range headerRange = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[firstColumnHeaderRow - 1, lastColumn]];
                    headerRange.Interior.ColorIndex = 0;
                    headerRange.Borders.LineStyle = XlLineStyle.xlLineStyleNone;
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeTop, XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeBottom, XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeLeft, XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeRight, XlBorderWeight.xlMedium);
                }

                // Format column headers
                Range columnHeaderRange = worksheet.Range[worksheet.Cells[firstColumnHeaderRow, 1], worksheet.Cells[lastColumnHeaderRow, lastColumn]];
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeTop, XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeBottom, XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeLeft, XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeRight, XlBorderWeight.xlMedium);
                columnHeaderRange.Borders[XlBordersIndex.xlInsideVertical].LineStyle = XlLineStyle.xlContinuous;
                columnHeaderRange.Borders[XlBordersIndex.xlInsideVertical].Weight = XlBorderWeight.xlMedium;

                // Freeze panes
                Range freezeRange = worksheet.Cells[lastColumnHeaderRow + 1, 1];
                freezeRange.Select();
                excelApp.ActiveWindow.FreezePanes = true;

                // AutoFit columns
                usedRange.Columns.AutoFit();

                // Set print area
                worksheet.PageSetup.PrintArea = usedRange.Address;

                // Select cell A1
                worksheet.Cells[1, 1].Select();

                // Save workbook
                workbook.Save();

                return "Success: Excel file formatted and saved successfully.";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
            finally
            {
                // Close workbook but do NOT quit Excel
                if (workbook != null)
                {
                    workbook.Close(false);
                    workbook = null;
                }

                // Excel stays open for further manual work or inspection
                if (excelApp != null && shouldQuit)
                {
                    excelApp.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);
                    excelApp = null;
                }

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void ApplyBorder(Range range, XlBordersIndex borderIndex, XlBorderWeight weight)
        {
            range.Borders[borderIndex].LineStyle = XlLineStyle.xlContinuous;
            range.Borders[borderIndex].Weight = weight;
        }

        [PMLNetCallable()]
        public string FormatExcelFileAndQuit(string filePath, double firstColumnHeaderRow, double lastColumnHeaderRow)
        {
            bool shouldQuit = true;
            if (string.IsNullOrEmpty(filePath) || !System.IO.File.Exists(filePath))
            {
                return "Error: Excel file not found.";
            }


            Excel.Application excelApp = null;
            Workbook workbook = null;

            try
            {
                excelApp = new Excel.Application();
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;
                workbook = excelApp.Workbooks.Open(filePath);
                Worksheet worksheet = (Worksheet)workbook.Sheets[1];
                Range usedRange = worksheet.UsedRange;

                int lastRow = usedRange.Rows.Count;
                int lastColumn = usedRange.Columns.Count;

                // Format header part
                if (firstColumnHeaderRow > 1)
                {
                    Range headerRange = worksheet.Range[worksheet.Cells[1, 1], worksheet.Cells[firstColumnHeaderRow - 1, lastColumn]];
                    headerRange.Interior.ColorIndex = 0;
                    headerRange.Borders.LineStyle = XlLineStyle.xlLineStyleNone;
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeTop, XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeBottom, XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeLeft, XlBorderWeight.xlMedium);
                    ApplyBorder(headerRange, XlBordersIndex.xlEdgeRight, XlBorderWeight.xlMedium);
                }

                // Format column headers
                Range columnHeaderRange = worksheet.Range[worksheet.Cells[firstColumnHeaderRow, 1], worksheet.Cells[lastColumnHeaderRow, lastColumn]];
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeTop, XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeBottom, XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeLeft, XlBorderWeight.xlMedium);
                ApplyBorder(columnHeaderRange, XlBordersIndex.xlEdgeRight, XlBorderWeight.xlMedium);
                columnHeaderRange.Borders[XlBordersIndex.xlInsideVertical].LineStyle = XlLineStyle.xlContinuous;
                columnHeaderRange.Borders[XlBordersIndex.xlInsideVertical].Weight = XlBorderWeight.xlMedium;

                // Freeze panes
                Range freezeRange = worksheet.Cells[lastColumnHeaderRow + 1, 1];
                freezeRange.Select();
                excelApp.ActiveWindow.FreezePanes = true;

                // AutoFit columns
                usedRange.Columns.AutoFit();

                // Set print area
                worksheet.PageSetup.PrintArea = usedRange.Address;

                // Select cell A1
                worksheet.Cells[1, 1].Select();

                // Save workbook
                workbook.Save();

                return "Success: Excel file formatted and saved successfully , Excel App is Quiting now";
            }
            catch (Exception ex)
            {
                return $"Error: {ex.Message}";
            }
            finally
            {
                // Close workbook but do NOT quit Excel
                if (workbook != null)
                {
                    workbook.Close(false);
                    workbook = null;
                }

                // Excel stays open for further manual work or inspection
                if (excelApp != null && shouldQuit)
                {
                    excelApp.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);
                    excelApp = null;
                }

                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        [PMLNetCallable()]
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

        //this is not possible as c# with PML does not take the string as argumenterene
        [PMLNetCallable()]
        public string CreateZipArchive(string[] args)
        {
            if (args.Length < 2)
            {
                return "Error: Usage - target.zip sourceFile1 sourceDir1 ... sourceFileN sourceDirN";
            }

            string zipFilePath = args[0];

            try
            {
                // Create or overwrite the zip file
                using (FileStream zipToOpen = new FileStream(zipFilePath, FileMode.Create))
                {
                    using (ZipArchive archive = new ZipArchive(zipToOpen, ZipArchiveMode.Create))
                    {
                        // Loop through the remaining arguments and add them to the zip file
                        for (int i = 1; i < args.Length; i++)
                        {
                            string sourcePath = args[i];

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


        [PMLNetCallable()]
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

        [PMLNetCallable()]
        // only Ok , cancel
        // Function to display the message box and return the result as a double
        public double ShowMessageBox(string message, string title = "Message")
        {
            MessageBoxButtons buttons = MessageBoxButtons.OKCancel;
            MessageBoxIcon icon = MessageBoxIcon.Question;
            // Display the message box
            DialogResult result = MessageBox.Show(message, title, buttons, icon);

            // Convert DialogResult to double
            double returnValue = 0;
            switch (result)
            {
                case DialogResult.OK:
                    returnValue = 1;
                    break;
                case DialogResult.Cancel:
                    returnValue = 2;
                    break;
                case DialogResult.Abort:
                    returnValue = 3;
                    break;
                case DialogResult.Retry:
                    returnValue = 4;
                    break;
                case DialogResult.Ignore:
                    returnValue = 5;
                    break;
                case DialogResult.Yes:
                    returnValue = 6;
                    break;
                case DialogResult.No:
                    returnValue = 7;
                    break;
            }

            return returnValue;
        }

        [PMLNetCallable()]
        public string RefreshAndSaveExcel(string strFile, string strDest)
        {
            Excel.Application objExcel = null;
            Excel.Workbook objWorkbook = null;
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

        [PMLNetCallable()]
        public string SendEmail(string subjectStr, string fromStr, string toStr, string ccStr, string bodyStr)
        {
            try
            {
                // Replace %?% with a double quote
                bodyStr = bodyStr.Replace("%?%", "\"");

                // Rebuild the body with new lines
                string strBody = bodyStr.Replace(Environment.NewLine, "\n"); // Optional formatting

                // Create a new mail message
                MailMessage MyEmail = new MailMessage
                {
                    Subject = subjectStr,
                    From = new MailAddress(fromStr),
                    Body = strBody,
                    IsBodyHtml = false // Set to true if your body is HTML
                };

                // Add recipient(s)
                MyEmail.To.Add(toStr);

                // Add CC if provided
                if (!string.IsNullOrEmpty(ccStr))
                {
                    MyEmail.CC.Add(ccStr);
                }

                // Set SMTP server settings for Aibel SMTP on port 25
                SmtpClient smtpClient = new SmtpClient("smtp.aibel.com")
                {
                    Port = 25, // Port 25 for SMTP
                    DeliveryMethod = SmtpDeliveryMethod.Network,
                    UseDefaultCredentials = true, // Use the default network credentials
                    Timeout = 60000, // Timeout in milliseconds (60 seconds)
                    EnableSsl = false 
                };

                // Send the email
                smtpClient.Send(MyEmail);

                return "Email sent successfully.";
            }
            catch (SmtpException smtpEx)
            {
                // Handle SMTP-specific errors
                return $"Failed to send email. SMTP Error: {smtpEx.Message}";
            }
            catch (Exception ex)
            {
                // Handle general errors
                return $"Failed to send email. Error: {ex.Message}";
            }
        }

        [PMLNetCallable()]
        public string UpdateWordDocument(string cos, string date, string name, string strFile)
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

        [PMLNetCallable()]
        public void ConvertDgnToDwg(string processFileName)
        {
            Process pro = new Process();
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = @"C:\Program Files (x86)\Bentley\MicroStation\ustation.exe",
                Arguments = "-waAiPdmsDgntoDwg " + processFileName
            };
            pro.StartInfo = startInfo;
            pro.Start();
            pro.WaitForExit();
        }


    }


}
