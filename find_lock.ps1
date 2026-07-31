$ErrorActionPreference = 'Stop'
$filePath = "C:\Users\qaelectrode2\Documents\QA Sample Check\scans.xlsx"

$signature = @'
[DllImport("kernel32.dll", SetLastError = true)]
public static extern IntPtr CreateFile(
    string lpFileName,
    uint dwDesiredAccess,
    uint dwShareMode,
    IntPtr lpSecurityAttributes,
    uint dwCreationDisposition,
    uint dwFlagsAndAttributes,
    IntPtr hTemplateFile);

[DllImport("kernel32.dll", SetLastError = true)]
public static extern bool CloseHandle(IntPtr hObject);

[DllImport("kernel32.dll")]
public static extern uint GetLastError();
'@

$kernel32 = Add-Type -MemberDefinition $signature -Name "Kernel32" -Namespace "Win32" -PassThru

$handle = $kernel32::CreateFile(
    $filePath,
    0x80000000, # GENERIC_READ
    0, # No sharing
    [IntPtr]::Zero,
    3, # OPEN_EXISTING
    0,
    [IntPtr]::Zero
)

if ($handle -eq [IntPtr](-1)) {
    $errorCode = $kernel32::GetLastError()
    if ($errorCode -eq 32) { # ERROR_SHARING_VIOLATION
        Write-Host "File is locked. Checking processes..."
        # Use openfiles to find the process (requires admin, but let's try)
        openfiles /query /v /fo csv | ConvertFrom-Csv | Where-Object { $_.'Open File (Path\File)' -like "*scans.xlsx*" }
    }
    else {
        Write-Host "Error opening file: $errorCode"
    }
}
else {
    $kernel32::CloseHandle($handle)
    Write-Host "File is not locked!"
}
