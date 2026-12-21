# Wait-BeforeExit (ITAT.Global.Core): the end-of-run pause never waits when there is no keyboard
BeforeAll {
    Import-Module (Join-Path $PSScriptRoot '../Helpers/ToolkitSandbox.psm1') -Force
    $sandbox = New-ToolkitSandbox -path $TestDrive
}

Describe 'Wait-BeforeExit' {
    It '-pause with input redirected returns at once, without the key prompt (5.1''s ReadKey waits forever in a hidden console)' {
        # A child of this shell with no window and its input closed, as the test runner starts scripts
        $modulePath = Join-Path $sandbox 'Modules/ITAT.Global.Core'
        $childCode = "Import-Module '$($modulePath -replace "'", "''")'; Wait-BeforeExit -pause; 'returned'"
        $encoded = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($childCode))
        $startInfo = [System.Diagnostics.ProcessStartInfo]::new([Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)
        $startInfo.Arguments = "-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -OutputFormat Text -EncodedCommand $encoded"
        $startInfo.UseShellExecute = $false
        $startInfo.CreateNoWindow = $true
        $startInfo.RedirectStandardInput = $true
        $startInfo.RedirectStandardOutput = $true
        $process = [System.Diagnostics.Process]::Start($startInfo)
        $process.StandardInput.Close()
        $outputRead = $process.StandardOutput.ReadToEndAsync()
        $finished = $process.WaitForExit(30000)
        if (-not $finished) { $process.Kill(); $process.WaitForExit() }
        $output = $outputRead.Result
        $process.Dispose()

        $finished | Should -BeTrue -Because 'a pause with no keyboard must not wait'
        $output | Should -Match 'returned'
        $output | Should -Not -Match 'Press any key'
    }
}
