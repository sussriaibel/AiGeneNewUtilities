using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Bentley.Interop.MicroStationDGN;
using System.Collections;
using System.IO;
using Aveva.Core.PMLNet;
using System.Runtime.InteropServices;

namespace Microstation.Processor
{

    [@PMLNetCallable()]
    public class MicroStationProcessor
    {
        public dynamic ustnApp;
        private dynamic modelRef;
        private dynamic deleteCriteria;
        private dynamic dropCriteria;
        private dynamic designFile;
        public Dictionary<int, string> Settings; 
        public Dictionary<int, string> TextSettings; 
        public string user, project, colortable;


        [@PMLNetCallable()]
        public MicroStationProcessor()
        {

        }

        [@PMLNetCallable()]
        public void Assign(MicroStationProcessor that)
        {

        }

        [@PMLNetCallable()]
        public void ConvertDgnToDwg(string dgnFilePath, string outputDwgPath)
        {
            try
            {
                // Delete the output file if it already exists to allow overwriting
                if (File.Exists(outputDwgPath))
                {
                    File.Delete(outputDwgPath);
                }
                LogMessage("Starting MicroStation");

                // Create the MicroStation COM object
                ustnApp = Activator.CreateInstance(Type.GetTypeFromProgID("MicrostationDGN.Application"));
                
                // Open the DGN design file
                designFile = ustnApp.OpenDesignFile(dgnFilePath, true); // Open in read-write mode

                // Save the design file as DWG at the specified output path
                designFile.SaveAs(outputDwgPath);

                LogMessage($"File saved as DWG at {outputDwgPath}");
            }
            catch (Exception ex)
            {
                // Handle any exceptions that occur during the save process
                LogMessage("Error converting DGN to DWG: " + ex.Message);
            }
            finally
            {   
                ustnApp?.Quit();
            }
        }



        [@PMLNetCallable()]
        public string ChangeAttributesMain(string receiptFile,string dgnFile,string settingsFileAttributes, string settingsFileText,string user = null,string project = null,bool debug = false)
        {
            // Check environment variable for color table
            colortable = Environment.ExpandEnvironmentVariables("%COLORTABLE%");
            if (!string.IsNullOrEmpty(colortable) && !File.Exists(colortable))
            {
                colortable = "";
            }

            // Check and delete receipt file if it exists
            if (File.Exists(receiptFile))
            {
                try
                {
                    File.Delete(receiptFile);
                }
                catch
                {
                    return "Receipt file could not be deleted. Exiting...";
                }
            }

            // Validate the existence of settings files
            bool doChangeAtts = !string.IsNullOrEmpty(settingsFileAttributes) && File.Exists(settingsFileAttributes);
            bool doChangeText = !string.IsNullOrEmpty(settingsFileText) && File.Exists(settingsFileText);

            // Get DGN file list
            var dgnFiles = GetDgnFileList(dgnFile);
            if (dgnFiles.Count == 0)
            {
                return "No valid DGN files found. Exiting...";
            }

            // Read settings for changing attributes
            if (doChangeAtts)
            {
                Settings = SettingsFromFile(settingsFileAttributes);
            }

            // Read settings for changing text
            if (doChangeText)
            {
                TextSettings = SettingsFromFile(settingsFileText);
            }

            // Connect to Microstation
            ConnectToUstn(user, project);

            // Process each DGN file
            foreach (var filename in dgnFiles.Values)
            {
                if (File.Exists((string)filename))
                {
                    for (int i = 1; i <= 3; i++)
                    {
                        try
                        {
                            ProcessFile((string)filename, colortable, doChangeAtts, doChangeText);
                            break; // Exit loop on success
                        }
                        catch (Exception ex)
                        {
                            LogError(ex);
                            ConnectToUstn(user, project); // Reconnect on error
                        }
                    }
                }
            }

            // Write to receipt file
            using (var file = File.CreateText(receiptFile))
            {
                file.WriteLine("Done");
            }

            // Quit Microstation application
            ustnApp?.Quit();

            // Debug message
            if (debug)
            {
                Console.WriteLine("Finished Processing");
            }

            // Cleanup resources
            Cleanup();

            return "Processing completed successfully.";
        }


        public Hashtable GetDgnFileList(string inputFile)
        {
            Hashtable dgnFiles = new Hashtable();
            string extension = Path.GetExtension(inputFile).ToLower();

            if (extension == ".dgn")
            {
                dgnFiles.Add(0, inputFile); // Directly add the DGN file with key 0
            }
            else
            {
                // Open the text file and read its lines
                using (var txtFile = new StreamReader(inputFile))
                {
                    int count = 0; // To track the index for the Hashtable
                    while (!txtFile.EndOfStream)
                    {
                        string line = txtFile.ReadLine();
                        if (!string.IsNullOrWhiteSpace(line)) // Optional: skip empty lines
                        {
                            dgnFiles.Add(++count, line); // Add each line to the Hashtable
                        }
                    }
                }
            }

            return dgnFiles;
        }

        public Dictionary<int, string> SettingsFromFile(string filePath)
        {
            Dictionary<int, string> settings = new Dictionary<int, string>();

            if (File.Exists(filePath))
            {
                string[] lines = File.ReadAllLines(filePath);

                int count = 0;
                foreach (var line in lines)
                {
                    // Trim the line and skip if it starts with "--" or is empty
                    string trimmedLine = line.Trim();
                    if (!trimmedLine.StartsWith("--") && !string.IsNullOrEmpty(trimmedLine))
                    {
                        // Check if the line contains more than 5 semicolons
                        int semicolonCount = trimmedLine.Count(c => c == ';');
                        if (semicolonCount > 5)
                        {
                            settings.Add(count, trimmedLine);
                            count++;
                        }
                    }
                }
            }
            else
            {
                Console.WriteLine("File not found: " + filePath);
            }

            return settings;
        }



        public MicroStationProcessor(dynamic microStationApp)
        {
            ustnApp = microStationApp;
            modelRef = ustnApp.ActiveModelReference;
        }

        public string ConnectToUstn(string user, string project)
        {
            try
            {
                LogMessage("Starting MicroStation");

                // Create the MicroStation COM object
                ustnApp = Activator.CreateInstance(Type.GetTypeFromProgID("MicrostationDGN.Application"));

                // Add configuration variables
                ustnApp.ActiveWorkspace.AddConfigurationVariable("PROJECT_SELECTOR", "Draft");

                if (!string.IsNullOrEmpty(user))
                {
                    LogMessage($"Setting _USTN_USERNAME to: {user}");
                    ustnApp.ActiveWorkspace.AddConfigurationVariable("_USTN_USERNAME", user);
                }

                if (!string.IsNullOrEmpty(project))
                {
                    LogMessage($"Setting _USTN_PROJECTNAME to: {project}");
                    ustnApp.ActiveWorkspace.AddConfigurationVariable("_USTN_PROJECTNAME", project);
                }

                // Remove configuration variables
                ustnApp.ActiveWorkspace.RemoveConfigurationVariable("MS_V7TOV8_CSVNAME");
                ustnApp.ActiveWorkspace.RemoveConfigurationVariable("MS_VBAAUTOLOADPROJECTS");
                ustnApp.ActiveWorkspace.RemoveConfigurationVariable("MS_DGNAPPS");

                // Log some of the configuration variables
                LogMessage($"MicroStation configuration variable MS_FONTPATH: {ustnApp.ActiveWorkspace.ConfigurationVariableValue("MS_FONTPATH")}");
                LogMessage($"MicroStation configuration variable MS_DWGFONTPATH: {ustnApp.ActiveWorkspace.ConfigurationVariableValue("MS_DWGFONTPATH")}");
                LogMessage($"MicroStation configuration variable MS_LEVEL_LIB_DIR: {ustnApp.ActiveWorkspace.ConfigurationVariableValue("MS_LEVEL_LIB_DIR")}");

                // Set visibility to false
                ustnApp.Visible = false;

                // Create element scan criteria
                deleteCriteria = Activator.CreateInstance(Type.GetTypeFromProgID("MicrostationDGN.ElementScanCriteria"));
                deleteCriteria.ExcludeNonGraphical();
                deleteCriteria.ExcludeAllColors();
                deleteCriteria.IncludeColor(255);

                return "Connected to MicroStation successfully";
            }
            catch (COMException comEx)
            {
                LogMessage($"Error connecting to MicroStation: {comEx.Message}");
                return $"Error: {comEx.Message}";
            }
            catch (Exception ex)
            {
                LogMessage($"General error: {ex.Message}");
                return $"Error: {ex.Message}";
            }
        }

        public void ProcessFile(string filename, string colorTable, bool doChangeText, bool doChangeAtts)
        {

            try
            {
                LogMessage("--------------------------------------------------");
                LogMessage($"Processing file: {filename}");
                LogMessage("");

                // Open the design file
                designFile = ustnApp.OpenDesignFile(filename);
                modelRef = ustnApp.ActiveModelReference;

                // Attach color table if specified
                if (!string.IsNullOrEmpty(colorTable))
                {
                    LogMessage($"Attaching color table: {colorTable}");
                    ustnApp.CadInputQueue.SendKeyin($"CT={colorTable}");

                    if (designFile.ExtractColorTable.Name != colorTable)
                    {
                        LogMessage("Failed to attach color table.");
                    }
                }

                // Call other processing methods (equivalent to DropCells, DeleteElements)
                DropCells();
                DeleteElements();

                // Change text font and size if required
                if (doChangeText)
                {
                    ChangeText(TextSettings);
                }

                // Change attributes on elements if required
                if (doChangeAtts)
                {
                    ChangeAtts(Settings);
                }

                // Fit view and save settings
                dynamic view1 = ustnApp.ActiveDesignFile.Views(1);
                view1.Fit(0);
                ustnApp.SaveSettings();
                designFile.Save();
                designFile.Close();
            }
            catch (COMException comEx)
            {
                LogMessage($"Error processing file {filename}: {comEx.Message}");
                // Handle COM exceptions
            }
            catch (Exception ex)
            {
                LogMessage($"General error processing file {filename}: {ex.Message}");
                // Handle general exceptions
            }
        }

        // Function to drop cells
        public void DropCells()
        {
            try
            {
                LogMessage("--------------------------------------------------");
                LogMessage("Running Sub DropCells()");
                LogMessage("");

                // Create ElementScanCriteria in MicroStation
                dropCriteria = ustnApp.CreateObjectInMicroStation("MicrostationDGN.ElementScanCriteria");

                // Set criteria to scan for cells (type 2) and type 35 elements
                dropCriteria.ExcludeAllTypes();
                dropCriteria.IncludeType(2);   // Cell type
                dropCriteria.IncludeType(35);  // Another type, adjust as needed
                dropCriteria.ExcludeNonGraphical();

                // Scan the active model
                dynamic scanEnumerator = modelRef.Scan(dropCriteria);
                scanEnumerator.Reset();

                // Iterate over found elements
                while (scanEnumerator.MoveNext())
                {
                    dynamic element = scanEnumerator.Current;
                    LogMessage($"Checking cell (element type {element.Type}), filePosition {element.FilePosition} for tags.");

                    if (!HasTag(element))  // Assuming HasTag is implemented
                    {
                        LogMessage($"Dropping element type: {element.Type}, filePosition {element.FilePosition}");
                        Drop(element);
                    }
                }

                // Clean up
                scanEnumerator = null;
            }
            catch (Exception ex)
            {
                LogMessage($"Error in DropCells: {ex.Message}");
            }
        }

        // Function to drop an element into its sub-elements
        private void Drop(dynamic element)
        {
            try
            {
                // Drop the element into its sub-elements
                dynamic enumerator = element.Drop();

                // Remove the original element from the model
                modelRef.RemoveElement(element);

                // Iterate over the dropped sub-elements and add them back to the model
                while (enumerator.MoveNext())
                {
                    dynamic subElement = enumerator.Current;
                    LogMessage($"   sub element type: {subElement.Type}, filePosition {subElement.FilePosition}");
                    modelRef.AddElement(subElement);
                }

                // Clean up
                enumerator = null;
            }
            catch (Exception ex)
            {
                LogMessage($"Error in Drop: {ex.Message}");
            }
        }

        private bool HasTag(dynamic element)
        {
            try
            {
                if (element.IsCellElement)
                {
                    dynamic cell = element.AsCellElement;

                    // Check if the cell has any tags
                    if (cell.HasAnyTags)
                    {
                        return true;
                    }

                    // Get sub-elements of the cell
                    dynamic cellEnum = cell.GetSubElements();
                    if (cellEnum == null)
                    {
                        return false;
                    }

                    // Iterate over sub-elements to check for type 37 (tag element)
                    while (cellEnum.MoveNext())
                    {
                        dynamic cElement = cellEnum.Current;
                        if (cElement.Type == 37) // 37 is the type for tags
                        {
                            return true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                LogMessage($"Error in HasTag: {ex.Message}");
            }

            // If no tags were found, return false
            return false;
        }
        public void DeleteElements()
        {
            try
            {
                LogMessage("--------------------------------------------------");
                LogMessage("Running DeleteElements()");
                LogMessage("");

                // First pass: scan elements, but skip cells (Type 2)
                dynamic oScanEnumerator = modelRef.Scan(deleteCriteria);
                oScanEnumerator.Reset();

                while (oScanEnumerator.MoveNext())
                {
                    dynamic oElement = oScanEnumerator.Current;

                    if (oElement.Type != 2) // Skip cells (Type 2)
                    {
                        LogMessage($"Deleting element type: {oElement.Type}, filePosition {oElement.FilePosition}");
                        modelRef.RemoveElement(oElement);
                    }
                }

                // Second pass: scan cells (Type 2) and check their color
                dynamic cellCriteria = ustnApp.CreateObjectInMicroStation("MicrostationDGN.ElementScanCriteria");
                cellCriteria.ExcludeAllTypes();
                cellCriteria.IncludeType(2); // Include cells (Type 2)

                oScanEnumerator = modelRef.Scan(cellCriteria);
                oScanEnumerator.Reset();

                while (oScanEnumerator.MoveNext())
                {
                    dynamic oElement = oScanEnumerator.Current;

                    if (oElement.IsGraphical)
                    {
                        if (oElement.Color == 255) // Check for color 255
                        {
                            LogMessage($"Deleting element type: {oElement.Type}, filePosition {oElement.FilePosition}");
                            modelRef.RemoveElement(oElement);
                        }
                    }
                }

                oScanEnumerator = null; // Clear the enumerator
            }
            catch (Exception ex)
            {
                LogMessage($"Error in DeleteElements: {ex.Message}");
            }
        }


        public void ChangeText(dynamic TextSettings)
        {
            try
            {
                LogMessage("--------------------------------------------------");
                LogMessage("Running ChangeText()");
                LogMessage("");

                foreach (var kvp in TextSettings)
                {
                    var attribs = kvp.Value;
                    // Split the semicolon-delimited string into individual attributes
                    var attribArray = attribs.Split(';');

                    do
                    {
                        LogMessage($"Processing line: {string.Join(", ", attribs)}");

                        // Create a new scan criteria object
                        dynamic oScanCriteria = ustnApp.CreateObjectInMicroStation("MicrostationDGN.ElementScanCriteria");

                        // Input Level
                        if (!string.IsNullOrEmpty(attribArray[0]))
                        {
                            LogMessage($"input level: { attribArray[0]}");
                            dynamic inputLevel = getLevel(attribArray[0], false);
                            if (inputLevel == null)
                            {
                                LogMessage($"input Level { attribArray[0]} does not exist, Line will be ignored!");
                                break;
                            }
                            oScanCriteria.ExcludeAllLevels();
                            oScanCriteria.IncludeLevel(inputLevel);
                        }

                        // Input Line Weight
                        if (!string.IsNullOrEmpty(attribArray[1]))
                        {
                            LogMessage($"input lineWeight: { attribArray[1]}");
                            long inputLineWeight = Convert.ToInt64(attribArray[1]);
                            oScanCriteria.ExcludeAllLineWeights();
                            oScanCriteria.IncludeLineWeight(inputLineWeight);
                        }

                        // Input Color
                        if (!string.IsNullOrEmpty(attribArray[2]))
                        {
                            LogMessage($"input color: { attribArray[2]}");
                            long inputColor = Convert.ToInt64(attribArray[2]);
                            oScanCriteria.ExcludeAllColors();
                            oScanCriteria.IncludeColor(inputColor);
                        }

                        // Exclude all other types, include specific types: cells (2), text nodes (7), and text elements (17)
                        oScanCriteria.ExcludeAllTypes();
                        oScanCriteria.IncludeType(2); // Cells
                        oScanCriteria.IncludeType(7); // Text Nodes
                        oScanCriteria.IncludeType(17); // Text Elements

                        // Output Level
                        dynamic outputLevel = null;
                        if (!string.IsNullOrEmpty(attribArray[8]))
                        {
                            LogMessage($"output level: { attribArray[8]}");
                            outputLevel = getLevel(attribArray[8], true);
                            if (outputLevel == null)
                            {
                                LogMessage($"output Level { attribArray[8]} does not exist, Line will be ignored!");
                                break;
                            }
                        }

                        // Output Font
                        dynamic outputFont = null;
                        if (!string.IsNullOrEmpty(attribArray[9]))
                        {
                            LogMessage($"output font: {attribArray[9]}");
                            outputFont = getFont(attribArray[9]);
                            if (outputFont == null)
                            {
                                LogMessage($"output Font {attribArray[9]} does not exist, Line will be ignored!");
                                break;
                            }
                        }

                        // Scan the model reference based on criteria
                        dynamic oScanEnumerator = modelRef.Scan(oScanCriteria);
                        oScanEnumerator.Reset();

                        // Iterate through scanned elements
                        while (oScanEnumerator.MoveNext())
                        {
                            dynamic oElement = oScanEnumerator.Current;

                            if (oElement.IsCellElement || oElement.IsTextNodeElement || oElement.IsTextElement)
                            {
                                // Call CheckText method to process element with the specified attributes
                                CheckText(attribArray, outputLevel, outputFont, oElement);
                            }
                        }

                    } while (false); // Loop executes once, provides structure for the "Exit Do" pattern in VB
                }
                LogMessage("");
            }
            catch (Exception ex)
            {
                LogMessage($"Error in ChangeText: {ex.Message}");
            }
        }

        private Level getLevel(string name, bool create)
        {
            if (!string.IsNullOrEmpty(name))
            {
                foreach (Level level in designFile.Levels)
                {
                    if (string.Equals(level.Name, name, StringComparison.OrdinalIgnoreCase))
                    {
                        LogMessage("Found level: " + level.Name);
                        return level;
                    }
                }
            }
            if (create)
            {
                Level newLevel = designFile.AddNewLevel(name);
                designFile.Levels.Rewrite();
                return newLevel;
            }
            LogMessage("Could not find level " + name);
            return null;
        }

        private Font getFont(string name)
        {
            if (!string.IsNullOrEmpty(name))
            {
                foreach (Font font in designFile.Fonts)
                {   
                    
                    if (font.Name.Contains(name))
                    //if (string.Equals(font.Name, name, StringComparison.OrdinalIgnoreCase))
                    {
                    return font;
                    }
                }
            }
            LogMessage("Could not find Font " + name);
            return null;
        }

        private void CheckText(string[] attribs, Level level, Font font, Element element)
        {
            LogMessage("Checking element type: " + element.Type + ", filePosition " + element.FilePosition);

            // Use Element as the base type
            CellElement cellElement = null;
            TextElement textElement = null;

            if (element.IsCellElement() || element.IsTextNodeElement())
            {
                if (element.IsCellElement())
                {
                    cellElement = element.AsCellElement(); // This is a CellElement
                }
                else
                {
                    textElement = (TextElement)element.AsTextNodeElement(); // This is a TextNodeElement
                }

                // Assuming we can use the correct method to get sub-elements
                ElementEnumerator elemEnum = cellElement?.GetSubElements();
                if (elemEnum != null)
                {
                    while (elemEnum.MoveNext())
                    {
                        Element cElement = elemEnum.Current;
                        if (cElement.IsCellElement() || cElement.IsTextNodeElement() || cElement.IsTextElement())
                        {
                            CheckText(attribs, level, font, cElement);
                        }
                    }
                }
            }
            else if (element.IsTextElement())
            {
                textElement = element.AsTextElement(); // Cast to TextElement

                // Check font
                if (!string.IsNullOrEmpty(attribs[3]))
                {
                    LogMessage("checking font: " + textElement.TextStyle.Font.Name + " against " + attribs[3]);
                    if (textElement.TextStyle.Font.Name != attribs[3])
                    {
                        return; // Skip this element
                    }
                }

                // Check text size (Height/Width against min/max)
                if (!string.IsNullOrEmpty(attribs[4]))
                {
                    LogMessage("checking text height: " + textElement.TextStyle.Height + " against minimum " + attribs[4]);
                    if (textElement.TextStyle.Height < Convert.ToDouble(attribs[4]))
                    {
                        return; // Skip this element
                    }
                }
                if (!string.IsNullOrEmpty(attribs[5]))
                {
                    LogMessage("checking text Width: " + textElement.TextStyle.Width + " against minimum " + attribs[5]);
                    if (textElement.TextStyle.Width < Convert.ToDouble(attribs[5]))
                    {
                        return; // Skip this element
                    }
                }
                if (!string.IsNullOrEmpty(attribs[6]))
                {
                    LogMessage("checking text height: " + textElement.TextStyle.Height + " against maximum " + attribs[6]);
                    if (textElement.TextStyle.Height > Convert.ToDouble(attribs[6]))
                    {
                        return; // Skip this element
                    }
                }
                if (!string.IsNullOrEmpty(attribs[7]))
                {
                    LogMessage("checking text Width: " + textElement.TextStyle.Width + " against maximum " + attribs[7]);
                    if (textElement.TextStyle.Width > Convert.ToDouble(attribs[7]))
                    {
                        return; // Skip this element
                    }
                }

                // Change Level
                if (!string.IsNullOrEmpty(attribs[8]))
                {
                    LogMessage("changing level");
                    textElement.Level = level; // Set the new level
                }

                // Change Font
                if (!string.IsNullOrEmpty(attribs[9]))
                {
                    LogMessage("changing font");
                    textElement.TextStyle.Font = font; // Set the new font
                }

                // Change text Height
                if (!string.IsNullOrEmpty(attribs[10]))
                {
                    LogMessage("changing text height to " + attribs[10]);
                    textElement.TextStyle.Height = Convert.ToDouble(attribs[10]); // Set the new height
                }

                // Change text Width
                if (!string.IsNullOrEmpty(attribs[11]))
                {
                    LogMessage("changing text width to " + attribs[11]);
                    textElement.TextStyle.Width = Convert.ToDouble(attribs[11]); // Set the new width
                }

                textElement.Rewrite(); // Rewrite the changes to the element
            }
        }


        private void ChangeAtts(dynamic Settings)
        {
            string[] attrib;
            Level inputLevel;
            LineStyle inputLineStyle;
            ElementEnumerator scanEnumerator;
            Element element;
            Level outputLevel = null;
            LineStyle outputLineStyle = null;
            long outputColor = 0;
            long outputLineweight = 0;

            LogMessage("--------------------------------------------------");
            LogMessage("Running method ChangeAtts()");
            LogMessage("");

            foreach (var kvp in Settings)
            {
                attrib = kvp.Value.Split(';'); // Split the settings by semicolon

                do
                {
                    LogMessage("Processing line: " + string.Join(", ", attrib));

                    // Set the input level and line style
                    inputLevel = designFile.Levels[1];
                    inputLineStyle = designFile.LineStyles["0"];
                    dynamic scanCriteria = Activator.CreateInstance(Type.GetTypeFromProgID("MicrostationDGN.ElementScanCriteria"));

                    if (!string.IsNullOrEmpty(attrib[0]))
                    {
                        LogMessage("Input Level " + attrib[0]);
                        inputLevel = getLevel(attrib[0], false);
                        if (inputLevel == null)
                        {
                            LogMessage("Input Level " + attrib[0] + " does not exist, line will be ignored!");
                            break;
                        }
                        scanCriteria.ExcludeAllLevels();
                        scanCriteria.IncludeLevel(inputLevel);
                    }

                    if (!string.IsNullOrEmpty(attrib[1]))
                    {
                        LogMessage("Input Linestyle " + attrib[1]);
                        inputLineStyle = designFile.LineStyles[Convert.ToString(attrib[1])];
                        scanCriteria.ExcludeAllLineStyles();
                        scanCriteria.IncludeLineStyle(inputLineStyle);
                    }

                    if (!string.IsNullOrEmpty(attrib[2]))
                    {
                        LogMessage("Input Colour " + attrib[2]);
                        long inputColor = Convert.ToInt64(attrib[2]);
                        scanCriteria.ExcludeAllColors();
                        scanCriteria.IncludeColor(inputColor);
                    }

                    if (!string.IsNullOrEmpty(attrib[3]) && attrib[3].ToUpper() == "TEXT")
                    {
                        scanCriteria.ExcludeAllTypes();
                        scanCriteria.IncludeType(2); // msdElementTypeCellHeader
                        scanCriteria.IncludeType(7); // msdElementTypeTextNode
                        scanCriteria.IncludeType(17); // msdElementTypeText
                    }

                    if (!string.IsNullOrEmpty(attrib[4]))
                    {
                        LogMessage("Output Level " + attrib[4]);
                        outputLevel = getLevel(attrib[4], true);
                        if (outputLevel == null)
                        {
                            LogMessage("Output Level " + attrib[4] + " does not exist, line will be ignored!");
                            break;
                        }
                    }

                    if (!string.IsNullOrEmpty(attrib[5]))
                    {
                        LogMessage("Output Linestyle " + attrib[5]);
                        outputLineStyle = designFile.LineStyles[Convert.ToString(attrib[5])];
                    }

                    if (!string.IsNullOrEmpty(attrib[6]))
                    {
                        LogMessage("Output Color " + attrib[6]);
                        outputColor = Convert.ToInt64(attrib[6]);
                    }

                    if (!string.IsNullOrEmpty(attrib[7]))
                    {
                        LogMessage("Output LineWeight " + attrib[7]);
                        outputLineweight = Convert.ToInt64(attrib[7]);
                    }

                    scanEnumerator = modelRef.Scan(scanCriteria);
                    scanEnumerator.Reset();
                    while (scanEnumerator.MoveNext())
                    {
                        element = scanEnumerator.Current;

                        if (element.IsCellElement())
                        {
                            CellElement cell = element.AsCellElement();
                            ElementEnumerator cellEnum = cell.GetSubElements();
                            while (cellEnum.MoveNext())
                            {
                                Element cElement = cellEnum.Current;
                                if (string.IsNullOrEmpty(attrib[0]) || cElement.Level == inputLevel)
                                {
                                    if (string.IsNullOrEmpty(attrib[1]) || cElement.LineStyle == inputLineStyle)
                                    {
                                        if (string.IsNullOrEmpty(attrib[2]) || cElement.Color == Convert.ToInt64(attrib[2]))
                                        {
                                            if (string.IsNullOrEmpty(attrib[3]) || cElement.Type == MsdElementType.CellHeader || cElement.Type == MsdElementType.TextNode || cElement.Type == MsdElementType.Text)
                                            {
                                                ChangeAttr(attrib, outputLevel, outputLineStyle, outputColor, outputLineweight, cElement);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        else if (element.IsGraphical)
                        {
                            ChangeAttr(attrib, outputLevel, outputLineStyle, outputColor, outputLineweight, element);
                        }
                    }
                } while (false);
            }
            LogMessage("");
        }



        private void ChangeAttr(string[] attribs, Level outputLevel, LineStyle outputLineStyle, long outputColor, long outputLineweight, Element element)
        {
            LogMessage("Processing element type: " + element.Type + ", filePosition " + element.FilePosition);

            if (!string.IsNullOrEmpty(attribs[4]))
            {
                element.Level = outputLevel;
                LogMessage("Changing Level");
            }
            if (!string.IsNullOrEmpty(attribs[5]))
            {
                element.LineStyle = outputLineStyle;
                LogMessage("Changing LineStyle");
            }
            if (!string.IsNullOrEmpty(attribs[6]))
            {
                element.Color = (int)outputColor;
                LogMessage("Changing Color");
            }
            if (!string.IsNullOrEmpty(attribs[7]))
            {   
                element.LineWeight = (int)outputLineweight;
                LogMessage("Changing Lineweight");
            }

            element.Rewrite(); // Commit the changes
        }

        private void LogMessage(string message)
        {
            // Implement your logging logic here
            Console.WriteLine(message);
        }
        private void LogError(Exception ex)
        {
            // Print error message to console
            Console.WriteLine("Error: " + ex.Message);
        }

        private void Cleanup()
        {
            // Print cleanup message to console
            Console.WriteLine("Cleaning up resources.");

            // Dispose of Microstation application object if it's not null
            if (ustnApp != null)
            {
                try
                {
                    // Assuming ustnApp has a proper Dispose or Quit method, call it here
                    ustnApp.Quit(); // This may vary based on how your ustnApp is defined
                    Console.WriteLine("Microstation application closed.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error while closing Microstation: " + ex.Message);
                }
            }

            // Release any other resources if necessary
            Settings = null;
            TextSettings = null;

            Console.WriteLine("All resources cleaned up successfully.");
        }
    }
}
