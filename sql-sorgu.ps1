# Yazgaç - SQL Server sorgu betiği
# Girdi: stdin'den base64 kodlu UTF-8 JSON  { connectionString, mode: 'query'|'test'|'tables', command, timeout, maxRows }
# Çıktı: ilk satır JSON başlık {"columns":[{"name","type"}]}, sonra her satır sekmeyle ayrılmış alanlar
#        (\\ \t \n \r \1 kaçışları), en sonda "\u0001END {"rows":N,"truncated":bool}".
# Hata: stderr'e {"error": "..."} ve çıkış kodu 1.
# Windows kimlik doğrulaması (Integrated Security=SSPI) için ek sürücü gerekmez: .NET Framework yeterlidir.

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$out = [Console]::Out

function Write-Fail([string]$msg) {
  $obj = @{ error = $msg }
  [Console]::Error.Write((ConvertTo-Json -Compress -InputObject $obj))
  exit 1
}

function Format-Value($v, $inv) {
  if ($v -is [string]) { return $v }
  if ($v -is [DateTime]) {
    if ($v.TimeOfDay -eq [TimeSpan]::Zero) { return $v.ToString('dd.MM.yyyy', $inv) }
    return $v.ToString('dd.MM.yyyy HH:mm:ss', $inv)
  }
  if ($v -is [bool]) { if ($v) { return 'DOĞRU' } else { return 'YANLIŞ' } }
  if ($v -is [byte[]]) { return '(ikili veri)' }
  if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) {
    return ([Convert]::ToDecimal($v)).ToString($inv)
  }
  if ($v -is [IFormattable]) { return $v.ToString($null, $inv) }
  return [string]$v
}

function Escape-Field([string]$s) {
  return $s.Replace('\', '\\').Replace("`t", '\t').Replace("`n", '\n').Replace("`r", '\r').Replace([string][char]1, '\1')
}

try {
  $raw = [Console]::In.ReadToEnd()
  $json = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($raw.Trim()))
  $req = ConvertFrom-Json $json
} catch {
  Write-Fail ("İstek okunamadı: " + $_.Exception.Message)
}

$cn = $null
try {
  $cn = New-Object System.Data.SqlClient.SqlConnection($req.connectionString)
  $cn.Open()

  if ($req.mode -eq 'test') {
    $cmd = $cn.CreateCommand()
    $cmd.CommandText = 'SELECT @@VERSION'
    $ver = [string]$cmd.ExecuteScalar()
    $first = ($ver -split "`n")[0].Trim()
    $out.WriteLine((ConvertTo-Json -Compress -InputObject @{ ok = $true; version = $first; database = $cn.Database; server = $cn.DataSource }))
    exit 0
  }

  $cmd = $cn.CreateCommand()
  if ($req.mode -eq 'tables') {
    $cmd.CommandText = "SELECT TABLE_SCHEMA, TABLE_NAME, TABLE_TYPE FROM INFORMATION_SCHEMA.TABLES ORDER BY TABLE_SCHEMA, TABLE_NAME"
  } else {
    $cmd.CommandText = [string]$req.command
  }
  $timeout = 120
  if ($req.timeout) { $timeout = [int]$req.timeout }
  $cmd.CommandTimeout = $timeout
  $maxRows = 0
  if ($req.maxRows) { $maxRows = [int]$req.maxRows }

  $rd = $cmd.ExecuteReader()
  $n = $rd.FieldCount
  $cols = New-Object System.Collections.ArrayList
  for ($i = 0; $i -lt $n; $i++) {
    [void]$cols.Add(@{ name = $rd.GetName($i); type = $rd.GetDataTypeName($i) })
  }
  $out.WriteLine((ConvertTo-Json -Compress -Depth 4 -InputObject @{ columns = $cols.ToArray() }))

  $inv = [System.Globalization.CultureInfo]::InvariantCulture
  $sb = New-Object System.Text.StringBuilder
  $count = 0
  $truncated = $false
  while ($rd.Read()) {
    if ($maxRows -gt 0 -and $count -ge $maxRows) { $truncated = $true; break }
    [void]$sb.Clear()
    for ($i = 0; $i -lt $n; $i++) {
      if ($i -gt 0) { [void]$sb.Append("`t") }
      if ($rd.IsDBNull($i)) { continue }
      $s = Format-Value $rd.GetValue($i) $inv
      [void]$sb.Append((Escape-Field $s))
    }
    $out.WriteLine($sb.ToString())
    $count++
  }
  $rd.Close()
  $trailer = @{ rows = $count; truncated = $truncated }
  $out.WriteLine(([string][char]1) + 'END ' + (ConvertTo-Json -Compress -InputObject $trailer))
  $out.Flush()
  exit 0
} catch {
  $e = $_.Exception
  while ($e.InnerException -and -not ($e -is [System.Data.SqlClient.SqlException])) { $e = $e.InnerException }
  Write-Fail $e.Message
} finally {
  if ($cn) { $cn.Dispose() }
}
