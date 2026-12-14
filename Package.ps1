$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    foreach ($rid in 'win-x86','win-x64') {
        dotnet build 'iDesk plus.csproj' -c Release -r $rid -v:q
        if ($LASTEXITCODE -ne 0) { throw "Build failed: $rid" }
        $dir = "bin\Release\net10.0-windows\$rid"
        (Get-Content Register.ps1 -Raw).Replace("[string]`$Runtime = 'win-x64'", "[string]`$Runtime = '$rid'") | Set-Content "$dir\Register.ps1"
        Compress-Archive -Path "$dir\*" -DestinationPath "bin\Release\iDesk plus-$rid.zip" -Force
    }
} finally { Pop-Location }
