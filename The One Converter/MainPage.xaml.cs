using Android.Icu.Util;
using Aspose.Words;
using Aspose.Words.Loading;
using Aspose.Words.Saving;
using Microsoft.Maui.Storage;

namespace The_One_Converter
{
    public partial class MainPage : ContentPage
    {
        private string _uploadedFilePath;
        private string _detectedInputFormat;
        private Dictionary<string, string[]> _supportedExtensions = new()
        {
            { "Word", new[] { "docx", "doc" } },
            { "PDF", new[] { "pdf" } }
        };

        public MainPage()
        {
            InitializeComponent();
            OutputFormatPicker.SelectedIndexChanged += OnOutputFormatChanged;
            SetLicense();
        }

        private void SetLicense()
        {
            try
            {
                // If you have a license file, uncomment and use this
                // var license = new License();
                // license.SetLicense("Aspose.Words.lic");
            }
            catch
            {
                // License not set, will use evaluation mode
            }
        }

        private void OnOutputFormatChanged(object sender, EventArgs e)
        {
            UpdateConvertButtonState();
            UpdateSaveLocationInfo();
        }

        private string DetectFileFormat(string extension)
        {
            extension = extension.TrimStart('.').ToLower();
            foreach (var format in _supportedExtensions)
            {
                if (format.Value.Contains(extension))
                    return format.Key;
            }
            return null;
        }

        private void UpdateConvertButtonState()
        {
            var outputFormat = OutputFormatPicker.SelectedItem?.ToString();
            ConvertButton.IsEnabled = !string.IsNullOrEmpty(outputFormat) && 
                                    outputFormat != _detectedInputFormat;
        }

        private void UpdateSaveLocationInfo()
        {
            var outputFormat = OutputFormatPicker.SelectedItem?.ToString();
            if (string.IsNullOrEmpty(outputFormat)) return;

            var defaultExtension = _supportedExtensions[outputFormat][0];
            string savePath;

#if WINDOWS
            savePath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "File Converter");
#else
            savePath = Path.Combine(FileSystem.CacheDirectory, "File Converter");
#endif

            SaveLocationLabel.Text = savePath;
            SaveLocationFrame.IsVisible = true;
        }

        private async void OnFileUploadClicked(object sender, EventArgs e)
        {
            try
            {
                // Create a list of all supported file types
                var allSupportedTypes = _supportedExtensions
                    .SelectMany(format => format.Value)
                    .ToList();

                var supportedTypes = new FilePickerFileType(new Dictionary<DevicePlatform, IEnumerable<string>>
                {
                    { DevicePlatform.WinUI, allSupportedTypes.Select(ext => $".{ext}") },
                    { DevicePlatform.macOS, allSupportedTypes },
                    { DevicePlatform.iOS, allSupportedTypes },
                    { DevicePlatform.MacCatalyst, allSupportedTypes },
                    { DevicePlatform.Android, allSupportedTypes.Select(ext => $"application/{ext}") }
                });

                var result = await FilePicker.Default.PickAsync(new PickOptions
                {
                    PickerTitle = "Select a file to convert",
                    FileTypes = supportedTypes
                });

                if (result != null)
                {
                    _uploadedFilePath = result.FullPath;
                    SelectedFileLabel.Text = $"Selected: {result.FileName}";

                    // Detect and show input format
                    var extension = Path.GetExtension(result.FileName);
                    _detectedInputFormat = DetectFileFormat(extension);
                    if (_detectedInputFormat != null)
                    {
                        DetectedFormatLabel.Text = $"Detected format: {_detectedInputFormat}";
                        OutputFormatFrame.IsVisible = true;
                        
                        // Update output format picker to exclude input format
                        var formats = new List<string> { "Word", "PDF" };
                        formats.Remove(_detectedInputFormat);
                        OutputFormatPicker.ItemsSource = formats;
                        OutputFormatPicker.SelectedIndex = 0; // Auto-select the other format
                    }
                }
            }
            catch (Exception ex)
            {
                await DisplayAlert("Error", $"File selection failed: {ex.Message}", "OK");
            }
        }

        private async void OnConvertButtonClicked(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_uploadedFilePath))
            {
                await DisplayAlert("Error", "Please select a file first.", "OK");
                return;
            }

            var outputFormat = OutputFormatPicker.SelectedItem?.ToString();
            if (string.IsNullOrEmpty(outputFormat))
            {
                await DisplayAlert("Error", "Please select an output format.", "OK");
                return;
            }

            LoadingOverlay.IsVisible = true;

            try
            {
                var saveLocation = await GetSaveLocation(outputFormat);
                if (string.IsNullOrEmpty(saveLocation))
                {
                    LoadingOverlay.IsVisible = false;
                    return;
                }

                await ConvertFile(_uploadedFilePath, saveLocation, _detectedInputFormat, outputFormat);
                await DisplayAlert("Success", $"File converted and saved to:\n{saveLocation}", "OK");
            }
            catch (Exception ex)
            {
                await DisplayAlert("Error", $"Conversion failed: {ex.Message}", "OK");
            }
            finally
            {
                LoadingOverlay.IsVisible = false;
            }
        }

        private async Task<string> GetSaveLocation(string outputFormat)
        {
            var defaultExtension = _supportedExtensions[outputFormat][0];
            var fileName = $"Converted_{DateTime.Now:yyyyMMddHHmmss}.{defaultExtension}";

#if WINDOWS
            var folderPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "File Converter");
#else
            var folderPath = Path.Combine(FileSystem.CacheDirectory, "File Converter");
#endif

            // Create directory if it doesn't exist
            Directory.CreateDirectory(folderPath);
            return Path.Combine(folderPath, fileName);
        }

        private async Task ConvertFile(string inputPath, string outputPath, string inputFormat, string outputFormat)
        {
            byte[] fileContent;

            try
            {
                // First, read the entire file into memory
                using (var fileStream = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var memoryStream = new MemoryStream())
                {
                    await fileStream.CopyToAsync(memoryStream);
                    fileContent = memoryStream.ToArray();
                }

                if (inputFormat.ToLower() == "pdf" && outputFormat.ToLower() == "word")
                {
                    // Use a different variable name to avoid CS0136
                    using (var pdfStream = new MemoryStream(fileContent))
                    {
                        var loadOptions = new PdfLoadOptions
                        {
                            PageCount = 0, // Load all pages
                            LoadFormat = LoadFormat.Pdf,
                            TextExtractionMode = PdfTextExtractionMode.Flow,
                            PreserveFormFields = true,
                            RecognitionMode = PdfRecognitionMode.Textbox
                        };

                        var doc = new Document(pdfStream, loadOptions);

                        doc.LayoutOptions.IgnorePrinterMetrics = false;

                        var docxSaveOptions = new OoxmlSaveOptions(SaveFormat.Docx)
                        {
                            PrettyFormat = true,
                            KeepLegacyControlChars = false,
                            Compliance = OoxmlCompliance.Iso29500_2008_Strict,
                            UpdateFields = true,
                            MeasureUnit = MeasureUnit.Point,
                            MemoryOptimization = true,
                            //ResourceSavingCallback = new ResourceSavingCallback()
                        };

                        // Save to temporary file first
                        var tempFile = Path.GetTempFileName();
                        try
                        {
                            doc.Save(tempFile, docxSaveOptions);

                            // If save was successful, move to final location
                            if (File.Exists(tempFile))
                            {
                                File.Copy(tempFile, outputPath, true);
                            }
                        }
                        finally
                        {
                            if (File.Exists(tempFile))
                            {
                                File.Delete(tempFile);
                            }
                        }
                    }
                }
                else if (inputFormat.ToLower() == "word" && outputFormat.ToLower() == "pdf")
                {
                    // Use a different variable name to avoid CS0136
                    using (var wordStream = new MemoryStream(fileContent))
                    {
                        var doc = new Document(wordStream);

                        var pdfSaveOptions = new PdfSaveOptions
                        {
                            PageLayout = PdfPageLayout.OneColumn,
                            TextCompression = PdfTextCompression.Flate,
                            UseHighQualityRendering = true,
                            ImageCompression = PdfImageCompression.Jpeg,
                            JpegQuality = 100,
                            MetafileRenderingOptions = new MetafileRenderingOptions
                            {
                                RenderingMode = MetafileRenderingMode.VectorWithFallback
                            },
                            UseCoreFonts = false,
                            PreserveFormFields = true,
                            OptimizeOutput = false,
                            MemoryOptimization = true
                        };

                        // Save to temporary file first
                        var tempFile = Path.GetTempFileName();
                        try
                        {
                            doc.Save(tempFile, pdfSaveOptions);

                            // If save was successful, move to final location
                            if (File.Exists(tempFile))
                            {
                                File.Copy(tempFile, outputPath, true);
                            }
                        }
                        finally
                        {
                            if (File.Exists(tempFile))
                            {
                                File.Delete(tempFile);
                            }
                        }
                    }
                }

                if (DeviceInfo.Platform != DevicePlatform.WinUI)
                {
                    await Share.Default.RequestAsync(new ShareFileRequest
                    {
                        Title = "Save Converted File",
                        File = new ShareFile(outputPath)
                    });
                }
            }
            catch (Exception ex)
            {
                var errorMessage = ex switch
                {
                    FileNotFoundException => "The input file could not be found.",
                    UnauthorizedAccessException => "Access to the file was denied. Make sure you have proper permissions.",
                    IOException ioe when ioe.Message.Contains("being used by another process")
                        => "The file is being used by another process. Please close any programs that might be using it.",
                    BadImageFormatException => "The file format is not supported or the file is corrupted.",
                    OutOfMemoryException => "The file is too large to process.",
                    _ => $"Conversion failed: {ex.Message}"
                };
                throw new Exception(errorMessage, ex);
            }
        }

        private class ResourceSavingCallback : IResourceSavingCallback
        {
            public void ResourceSaving(ResourceSavingArgs args)
            {
                // Handle embedded resources if needed
                args.KeepResourceStreamOpen = false;
            }
        }

        // Custom resource loading callback to handle embedded resources
        private class ResourceLoadingCallback : IResourceLoadingCallback
        {
            public ResourceLoadingAction ResourceLoading(ResourceLoadingArgs args)
            {
                // Attempt to load the resource
                if (File.Exists(args.OriginalUri))
                {
                    args.SetData(File.ReadAllBytes(args.OriginalUri));
                    return ResourceLoadingAction.UserProvided;
                }
                return ResourceLoadingAction.Default;
            }
        }
    }
}
