//using Microsoft.AspNetCore.Mvc;
//using Microsoft.AspNetCore.Mvc.RazorPages;
//using ClosedXML.Excel; // Library for Excel
//using System.Text.RegularExpressions; // For cleaning strings
//using System.IO;
//using System.Threading.Tasks;
//using System.Collections.Generic;
//using System.Linq; // For .Any()

//namespace PhoneNumberNormalizer.Pages
//{
//    // This class handles all server-side logic for the Index.cshtml page.
//    public class IndexModel : PageModel
//    {
//        // This property is used to display error messages on the web page.
//        // [BindProperty] means it can be set from the C# code.
//        [BindProperty]
//        public string ErrorMessage { get; set; } = string.Empty;

//        // This method handles GET requests (when the user first visits the page).
//        public void OnGet()
//        {
//            // No action needed when the page is just loaded.
//        }

//        // This method handles POST requests (when the user submits the form).
//        public async Task<IActionResult> OnPostAsync(IFormFile fileUpload)
//        {
//            if (fileUpload == null || fileUpload.Length == 0)
//            {
//                ErrorMessage = "Please select a file to upload.";
//                return Page(); // Return to the page to show the error.
//            }

//            // We use a List to store the original and normalized numbers.
//            var results = new List<(string Original, string Normalized)>();

//            try
//            {
//                // Use a MemoryStream to read the file in memory without saving it to disk.
//                await using (var memoryStream = new MemoryStream())
//                {
//                    await fileUpload.CopyToAsync(memoryStream);
//                    memoryStream.Position = 0; // Reset stream position

//                    // Open the Excel workbook from the stream.
//                    using (var workbook = new XLWorkbook(memoryStream))
//                    {
//                        var worksheet = workbook.Worksheets.FirstOrDefault();
//                        if (worksheet == null)
//                        {
//                            ErrorMessage = "The Excel file is empty or corrupted.";
//                            return Page();
//                        }

//                        // Get the first column (Column A).
//                        var column = worksheet.Column(1);

//                        // Iterate over all used cells in that column, skipping the header row (row 1).
//                        foreach (var cell in column.CellsUsed().Skip(0)) // Start from first cell
//                        {
//                            string originalValue = cell.GetValue<string>().Trim();
//                            if (!string.IsNullOrWhiteSpace(originalValue))
//                            {
//                                string normalizedValue = NormalizePhoneNumber(originalValue);
//                                results.Add((originalValue, normalizedValue));
//                            }
//                        }
//                    }
//                }

//                if (!results.Any())
//                {
//                    ErrorMessage = "No phone numbers were found in the first column.";
//                    return Page();
//                }

//                // If we're here, we have results. Now, create the new Excel file.
//                var newWorkbook = new XLWorkbook();
//                var newWorksheet = newWorkbook.Worksheets.Add("NormalizedNumbers");

//                // Add headers
//                newWorksheet.Cell("A1").Value = "OriginalNumber";
//                newWorksheet.Cell("B1").Value = "NormalizedNumber";
//                newWorksheet.Row(1).Style.Font.Bold = true; // Make headers bold

//                // Add the data
//                for (int i = 0; i < results.Count; i++)
//                {
//                    newWorksheet.Cell(i + 2, 1).Value = results[i].Original;
//                    newWorksheet.Cell(i + 2, 2).Value = results[i].Normalized;
//                }

//                newWorksheet.Columns().AdjustToContents(); // Auto-fit column width

//                // Save the new workbook to a memory stream.
//                await using (var outputStream = new MemoryStream())
//                {
//                    newWorkbook.SaveAs(outputStream);
//                    outputStream.Position = 0;

//                    // Return the file to the user's browser for download.
//                    return File(
//                        outputStream.ToArray(),
//                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
//                        "NormalizedPhoneNumbers.xlsx"
//                    );
//                }
//            }
//            catch (Exception ex)
//            {
//                // Catch any unexpected errors.
//                ErrorMessage = $"An error occurred: {ex.Message}";
//                return Page();
//            }
//        }

//        /// <summary>
//        /// Applies the specific normalization rules to a single phone number string.
//        /// </summary>
//        /// <param name="original">The raw string from the Excel cell.</param>
//        /// <returns>A normalized phone number or an error/status message.</returns>
//        private string NormalizePhoneNumber(string original)
//        {
//            if (string.IsNullOrWhiteSpace(original))
//            {
//                return "Invalid (Empty)";
//            }

//            // Rule 4 (Text): Remove all non-numeric characters.
//            string num = Regex.Replace(original, @"[^\d]", "");

//            // Rule 4 (Short): If the total number of digits <= 5, ignore.
//            if (num.Length <= 5)
//            {
//                return "Invalid (Too Short)";
//            }

//            // Rule 2 (Mobile Ideal): If number starts with 2648x
//            // We also check length to be reasonably sure it's a full number.
//            if (num.StartsWith("2648") && num.Length >= 11) // 264 + 8 digits
//            {
//                return num; // Already ideal
//            }

//            // Rule 3 (Fixed Ideal): If number starts with 2646x
//            if (num.StartsWith("2646") && num.Length >= 10) // 264 + 7 digits
//            {
//                return num; // Already ideal
//            }

//            // Rule 2 (Mobile Transform): If number starts with 08[1,3,5]
//            if (num.StartsWith("081") || num.StartsWith("083") || num.StartsWith("085"))
//            {
//                // "Remove 0" & "Add 264 prefix."
//                return "264" + num.Substring(1); // e.g., 081... -> 26481...
//            }

//            // Rule 3 (Fixed Transform): If number starts with 06[1–9]
//            if (num.StartsWith("06") && num.Length > 2 && (num[2] >= '1' && num[2] <= '9'))
//            {
//                // "Remove 0" & "Add 264 prefix."
//                return "264" + num.Substring(1); // e.g., 061... -> 26461...
//            }

//            // Rule 1 (Remove Prefix and Zeros) - for international or other numbers
//            // "Remove any leading “+” sign." (Done by Regex)
//            // "Remove all leading zeros (0)."
//            string internationalNum = num.TrimStart('0');

//            // Re-check length after stripping leading 0s
//            if (internationalNum.Length <= 5)
//            {
//                return "Invalid (Too Short after 0-strip)";
//            }

//            // At this point, it's not a known local format.
//            // It could be international (e.g., 27...) or a non-standard NAM number.
//            // The rule "Non-264 prefix and more than 5 digits"
//            // and "264" prefix (non-mobile/fixed) are both handled here.
//            return internationalNum;
//        }
//    }
//}