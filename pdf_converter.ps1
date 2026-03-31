# Create Word application object
$word = New-Object -ComObject Word.Application
$word.Visible = $false

# Set paths
$folderPath = "YourSourceFolderPath"
$outputFolderPath = "YourDestinationFolderPath"

# Create output folder if it doesn't exist
if (!(Test-Path $outputFolderPath)) {
    New-Item -ItemType Directory -Path $outputFolderPath -Force | Out-Null
    Write-Host "Created output folder: $outputFolderPath"
}

# Get all .docx files
$files = Get-ChildItem -Path $folderPath -Filter *.docx

if ($files.Count -eq 0) {
    Write-Host "No .docx files found in $folderPath"
    $word.Quit()
    return
}

Write-Host "Found $($files.Count) .docx files to convert"

# Process each file
foreach ($file in $files) {
    try {
        Write-Host "Processing: $($file.Name)"
        
        # Open the document
        $doc = $word.Documents.Open($file.FullName)
        
        # Create PDF filename and path
        $pdfFilename = [System.IO.Path]::ChangeExtension($file.Name, ".pdf")
        $outputPath = Join-Path -Path $outputFolderPath -ChildPath $pdfFilename
        
        # Save as PDF 
        $outputPathString = [string]$outputPath
        $format = 17  # wdFormatPDF
        
        $doc.SaveAs([ref]$outputPathString, [ref]$format)
        
        Write-Host "  -> Converted to: $pdfFilename"
        
        # Close document
        $doc.Close([ref]$false)
        
    } catch {
        Write-Host "  ERROR processing $($file.Name): $($_.Exception.Message)" -ForegroundColor Red
    }
}

# Quit Word application
$word.Quit()

# Clean up COM object
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
[System.GC]::Collect()
[System.GC]::WaitForPendingFinalizers()

Write-Host "`nConversion completed!"