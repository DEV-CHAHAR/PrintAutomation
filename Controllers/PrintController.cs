using Microsoft.AspNetCore.Mvc;
using System.Threading.Tasks;
using System.IO;
using bpac;
using System.Runtime.InteropServices;
using PrintAgent.Models; // Make sure to include this if your PrintRequest is in Models

namespace PrintAgent.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class PrintController : ControllerBase
    {
        // NEW: Add GET endpoint for URL-based requests from SyteLine
        [HttpGet]
        // [Route("print")]
        public async Task<IActionResult> PrintFromUrl(
            [FromQuery] string partNumber, 
            [FromQuery] string drawingNumber, 
            [FromQuery] int printQuantity = 1)
        {
            if (string.IsNullOrEmpty(partNumber) || string.IsNullOrEmpty(drawingNumber) || printQuantity < 1)
            {
                return Content(GenerateErrorHtml("Invalid parameters. Part Number and Drawing Number are required."), "text/html");
            }

            var logPath = Path.Combine(Directory.GetCurrentDirectory(), "print_log.txt");
            await System.IO.File.AppendAllTextAsync(logPath,
                $"GET Print request: partNumber={partNumber}, drawingNumber={drawingNumber}, Quantity={printQuantity}\n");

            // Process print requests
            for (int i = 0; i < printQuantity; i++)
            {
                var result = PrintWithBrotherSDK(partNumber, drawingNumber);
                if (!result.Success)
                {
                    return Content(GenerateErrorHtml(result.ErrorMessage), "text/html");
                }
            }

            // Return success HTML page
            return Content(GenerateSuccessHtml(partNumber, drawingNumber, printQuantity), "text/html");
        }

        // KEEP: Original POST endpoint for backward compatibility or other uses
        [HttpPost]
        public async Task<IActionResult> Print([FromBody] PrintRequest request)
        {
            if (request == null || request.printQuantity < 1)
                return BadRequest("Invalid print request.");

            var logPath = Path.Combine(Directory.GetCurrentDirectory(), "print_log.txt");
            await System.IO.File.AppendAllTextAsync(logPath,
                $"POST Print request: partNumber={request.partNumber}, drawingNumber={request.drawingNumber}, Quantity={request.printQuantity}\n");

            for (int i = 0; i < request.printQuantity; i++)
            {
                var result = PrintWithBrotherSDK(request.partNumber, request.drawingNumber);
                if (!result.Success)
                    return StatusCode(500, result.ErrorMessage);
            }

            return Ok(new { status = "Print job received", details = request });
        }

        // Enhanced error reporting (unchanged)
        private (bool Success, string ErrorMessage) PrintWithBrotherSDK(string partNumber, string drawingNumber)
        {
            string templatePath = @"C:\Users\devch\PrintAgent\Templates\Layout.lbx"; // Update as needed
            DocumentClass doc = null;
            try
            {
                doc = new bpac.DocumentClass();
                
                // Try to open the template
                if (!doc.Open(templatePath))
                    return (false, $"Failed to open template at \"{templatePath}\". Check if the file exists and is a valid bPAC template.");

                // Try to set label fields
                try
                {
                    doc.GetObject("partNumber").Text = partNumber;
                    doc.GetObject("drawingNumber").Text = drawingNumber;
                }
                catch (Exception fieldEx)
                {
                    return (false, $"Template \"{templatePath}\" does not have required objects (partNumber/drawingNumber). Error: {fieldEx.Message}");
                }

                // Try to print
                bool printResult = doc.PrintOut(1, bpac.PrintOptionConstants.bpoDefault);
                if (!printResult)
                {
                    // Further diagnose: check printer name
                    var printerName = doc.Printer?.Name ?? "(none)";
                    return (false, $"Print command failed. Printer in use: \"{printerName}\". Is the printer connected and online?");
                }

                doc.Close();
                return (true, null);
            }
            catch (COMException comEx)
            {
                return (false, $"bPAC COM error: {comEx.Message}");
            }
            catch (Exception ex)
            {
                return (false, $"Unexpected error during print: {ex.Message}");
            }
            finally
            {
                // Ensure document is closed on failure
                try { doc?.Close(); } catch { }
            }
        }

        // NEW: Generate success HTML response
        private string GenerateSuccessHtml(string partNumber, string drawingNumber, int printQuantity)
        {
            return $@"
<!DOCTYPE html>
<html>
<head>
    <title>Print Status - Success</title>
    <style>
        body {{ 
            font-family: Arial, sans-serif; 
            margin: 50px; 
            background-color: #f0f8ff;
        }}
        .container {{
            max-width: 600px;
            margin: 0 auto;
            background: white;
            padding: 30px;
            border-radius: 10px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }}
        .success {{ 
            color: #28a745; 
            font-size: 24px;
            margin-bottom: 20px;
        }}
        .details {{
            background: #f8f9fa;
            padding: 15px;
            border-radius: 5px;
            margin: 20px 0;
        }}
        .field {{
            margin: 10px 0;
            padding: 5px 0;
            border-bottom: 1px solid #dee2e6;
        }}
        .field:last-child {{
            border-bottom: none;
        }}
        .label {{
            font-weight: bold;
            color: #495057;
        }}
        .value {{
            color: #212529;
        }}
        .footer {{
            text-align: center;
            margin-top: 30px;
            color: #6c757d;
            font-size: 14px;
        }}
    </style>
</head>
<body>
    <div class='container'>
        <h2 class='success'>✓ Print Successful!</h2>
        <div class='details'>
            <div class='field'>
                <span class='label'>Part Number:</span> 
                <span class='value'>{partNumber}</span>
            </div>
            <div class='field'>
                <span class='label'>Drawing Number:</span> 
                <span class='value'>{drawingNumber}</span>
            </div>
            <div class='field'>
                <span class='label'>Quantity Printed:</span> 
                <span class='value'>{printQuantity}</span>
            </div>
        </div>
        <p><em>Label(s) have been sent to the Brother PT-P900W printer successfully.</em></p>
        <div class='footer'>
            <p>This window will close automatically in 3 seconds...</p>
        </div>
    </div>
    <script>
        // Auto-close window after 3 seconds
        setTimeout(function() {{
            try {{
                window.close();
            }} catch(e) {{
                // If can't close window, show message
                document.querySelector('.footer p').innerHTML = 'You can close this window now.';
            }}
        }}, 3000);
    </script>
</body>
</html>";
        }

        // NEW: Generate error HTML response
        private string GenerateErrorHtml(string errorMessage)
        {
            return $@"
<!DOCTYPE html>
<html>
<head>
    <title>Print Status - Error</title>
    <style>
        body {{ 
            font-family: Arial, sans-serif; 
            margin: 50px; 
            background-color: #fff5f5;
        }}
        .container {{
            max-width: 600px;
            margin: 0 auto;
            background: white;
            padding: 30px;
            border-radius: 10px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }}
        .error {{ 
            color: #dc3545; 
            font-size: 24px;
            margin-bottom: 20px;
        }}
        .error-details {{
            background: #f8d7da;
            color: #721c24;
            padding: 15px;
            border-radius: 5px;
            margin: 20px 0;
            border: 1px solid #f5c6cb;
        }}
        .footer {{
            text-align: center;
            margin-top: 30px;
            color: #6c757d;
            font-size: 14px;
        }}
    </style>
</head>
<body>
    <div class='container'>
        <h2 class='error'>✗ Print Failed!</h2>
        <div class='error-details'>
            <strong>Error Details:</strong><br>
            {errorMessage}
        </div>
        <p><em>Please check your printer connection and try again, or contact IT support.</em></p>
        <div class='footer'>
            <p>This window will close automatically in 5 seconds...</p>
        </div>
    </div>
    <script>
        // Auto-close window after 5 seconds for errors
        setTimeout(function() {{
            try {{
                window.close();
            }} catch(e) {{
                document.querySelector('.footer p').innerHTML = 'You can close this window now.';
            }}
        }}, 5000);
    </script>
</body>
</html>";
        }
    }

    // PrintRequest class (unchanged)
    public class PrintRequest
    {
        public string partNumber { get; set; }
        public string drawingNumber { get; set; }
        public int printQuantity { get; set; }
    }
}