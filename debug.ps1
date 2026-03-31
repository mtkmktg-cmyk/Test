$env:PGPASSWORD = 'postgres'
$env:PGCLIENTENCODING = 'SJIS'
$PSQL = 'C:\Program Files\PostgreSQL\18\bin\psql.exe'

Write-Host '=== Tab separator ==='
$r = & $PSQL -h localhost -p 5432 -U postgres -d Test --no-align --tuples-only -F "`t" -c 'SELECT customer_id,name FROM customers;' 2>&1
foreach ($line in $r) {
    $s = $line -as [string]
    $cols = $s -split "`t"
    Write-Host ("COLS=" + $cols.Count + " RAW=[" + $s + "]")
}

Write-Host '=== Pipe separator ==='
$r2 = & $PSQL -h localhost -p 5432 -U postgres -d Test --no-align --tuples-only -F '|' -c 'SELECT customer_id,name,short_name FROM customers;' 2>&1
foreach ($line in $r2) { Write-Host ("LINE: [" + ($line -as [string]) + "]") }

Write-Host '=== ILIKE search ==='
$kw = 'テスト'
$r3 = & $PSQL -h localhost -p 5432 -U postgres -d Test --no-align --tuples-only -F '|' -c "SELECT customer_id,name FROM customers WHERE name ILIKE '%$kw%';" 2>&1
foreach ($line in $r3) { Write-Host ("SEARCH: [" + ($line -as [string]) + "]") }
