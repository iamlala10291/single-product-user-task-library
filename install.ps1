$ErrorActionPreference = "Stop"
$SkillName = "single-product-user-task-library"
$SrcDir = Split-Path -Parent $MyInvocation.MyCommand.Path

$Targets = @(
    Join-Path $HOME ".agents\skills\$SkillName"
    Join-Path $HOME ".codex\skills\$SkillName"
)

foreach ($Dest in $Targets) {
    $Parent = Split-Path -Parent $Dest
    if (!(Test-Path $Parent)) { New-Item -ItemType Directory -Path $Parent -Force | Out-Null }
    if ($SrcDir -eq $Dest) {
        Write-Host "Already in place: $Dest"
        continue
    }
    if (Test-Path $Dest) { Remove-Item -Recurse -Force $Dest }
    Copy-Item -Recurse -Force $SrcDir $Dest
    $GitDir = Join-Path $Dest ".git"
    if (Test-Path $GitDir) { Remove-Item -Recurse -Force $GitDir }
    Write-Host "Installed $SkillName -> $Dest"
}

Write-Host "Done! Restart your AI assistant to trigger '$SkillName'."
