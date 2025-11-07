using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using ClosedXML.Excel;
using System.Text.RegularExpressions;

namespace PhoneNumberNormalizer.Pages
{
    public class IndexModel : PageModel
    {
        [BindProperty]
        public string ErrorMessage { get; set; } = string.Empty;

        public void OnGet()
        {
        }

        public async Task<IActionResult> OnPostAsync(IFormFile fileUpload)
        {
            if (fileUpload == null || fileUpload.Length == 0)
            {
                ErrorMessage = "Please select a file to upload.";
                return Page();
            }

            var results = new List<(string Original, string Normalized, bool WasTransformed)>();

            try
            {
                await using (var memoryStream = new MemoryStream())
                {
                    await fileUpload.CopyToAsync(memoryStream);
                    memoryStream.Position = 0;

                    using (var workbook = new XLWorkbook(memoryStream))
                    {
                        var worksheet = workbook.Worksheets.FirstOrDefault();
                        if (worksheet == null)
                        {
                            ErrorMessage = "The Excel file is empty or corrupted.";
                            return Page();
                        }

                        var column = worksheet.Column(1);

                        foreach (var cell in column.CellsUsed().Skip(0))
                        {
                            string originalValue = cell.GetValue<string>().Trim();
                            if (!string.IsNullOrWhiteSpace(originalValue))
                            {
                                var (normalizedValue, wasTransformed) = NormalizePhoneNumber(originalValue);
                                results.Add((originalValue, normalizedValue, wasTransformed));
                            }
                        }
                    }
                }

                if (!results.Any())
                {
                    ErrorMessage = "No phone numbers were found in the first column.";
                    return Page();
                }

                var newWorkbook = new XLWorkbook();
                var newWorksheet = newWorkbook.Worksheets.Add("NormalizedNumbers");

                newWorksheet.Cell("A1").Value = "OriginalNumber";
                newWorksheet.Cell("B1").Value = "NormalizedNumber";
                newWorksheet.Row(1).Style.Font.Bold = true;

                var lightGreen = XLColor.FromHtml("#C6EFCE");

                for (int i = 0; i < results.Count; i++)
                {
                    newWorksheet.Cell(i + 2, 1).Value = results[i].Original;

                    var normalizedCell = newWorksheet.Cell(i + 2, 2);
                    normalizedCell.Value = results[i].Normalized;

                    if (results[i].WasTransformed)
                    {
                        normalizedCell.Style.Fill.BackgroundColor = lightGreen;
                    }
                }

                newWorksheet.Columns().AdjustToContents();

                await using (var outputStream = new MemoryStream())
                {
                    newWorkbook.SaveAs(outputStream);
                    outputStream.Position = 0;

                    return File(
                        outputStream.ToArray(),
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        "NormalizedPhoneNumbers.xlsx"
                    );
                }
            }
            catch (Exception ex)
            {
                ErrorMessage = $"An error occurred: {ex.Message}";
                return Page();
            }
        }

        private (string Normalized, bool WasTransformed) NormalizePhoneNumber(string original)
        {
            if (string.IsNullOrWhiteSpace(original))
            {
                return ("Invalid (Empty)", false);
            }

            // Rule 4 (Text): Remove all non-numeric characters.
            string num = Regex.Replace(original, @"[^\d]", "");

            // Rule 4 (Short): If the total number of digits <= 5, ignore.
            if (num.Length <= 5)
            {
                return ("Invalid (Too Short)", false);
            }

            // Rule 2 (Mobile Ideal): If number starts with 2648x
            // We also check length to be reasonably sure it's a full number.
            if (num.StartsWith("2648") && num.Length >= 11) // 264 + 8 digits
            {
                return (num, false); // Already ideal
            }

            // Rule 3 (Fixed Ideal): If number starts with 2646x
            if (num.StartsWith("2646") && num.Length >= 10) // 264 + 7 digits
            {
                return (num, false); // Already ideal
            }

            // If number starts with 81 and has 7 digits after (total 9)
            if (num.StartsWith("81") && num.Length == 9)
            {
                return ("264" + num, true); // e.g., 812843075 -> 264812843075
            }

            // Rule 2 (Mobile Transform): If number starts with 08[1,3,5]
            if (num.StartsWith("081") || num.StartsWith("083") || num.StartsWith("085"))
            {
                // "Remove 0" & "Add 264 prefix."
                return ("264" + num.Substring(1), true); // e.g., 081... -> 26481...
            }

            // Rule 3 (Fixed Transform): If number starts with 06[1–9]
            if (num.StartsWith("06") && num.Length > 2 && (num[2] >= '1' && num[2] <= '9'))
            {
                // "Remove 0" & "Add 264 prefix."
                return ("264" + num.Substring(1), true); // e.g., 061... -> 26461...
            }

            // Rule 1 (Remove Prefix and Zeros) - for international or other numbers
            // "Remove any leading “+” sign." (Done by Regex)
            // "Remove all leading zeros (0)."
            string internationalNum = num.TrimStart('0');

            // Re-check length after stripping leading 0s
            if (internationalNum.Length <= 5)
            {
                return ("Invalid (Too Short after 0-strip)", false);
            }

            // Check if stripping zeros was the transformation
            if (num != internationalNum)
            {
                return (internationalNum, true); // Transformed by stripping zeros
            }

            // At this point, it's not a known local format.
            // It's likely international or a non-standard number that's already clean.
            return (internationalNum, false);
        }
    }
}