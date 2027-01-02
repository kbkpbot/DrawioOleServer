function Get-SampleDiagram([string]$root) {
  $candidates = @(Get-ChildItem $root -Filter '*.drawio' -ErrorAction SilentlyContinue)
  if ($candidates.Count -eq 0) {
    $fixture = Join-Path $root 'fixtures\sample.drawio'
    if (Test-Path $fixture) { return $fixture }
    throw 'No .drawio sample found in repository root or fixtures\sample.drawio'
  }
  # Prefer filenames with a single dot: WPS "Create from file" fails on extra dots.
  $safe = @($candidates | Where-Object { $_.BaseName -notmatch '\.' } | Select-Object -First 1)
  if ($safe.Count -gt 0) { return $safe[0].FullName }
  return $candidates[0].FullName
}
