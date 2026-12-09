# Original fictional training database. Run on Windows with Microsoft Access installed.
$ErrorActionPreference = 'Stop'
$path = Join-Path $PSScriptRoot 'OperationChoir-Starter.accdb'
if (Test-Path $path) { throw 'Starter already exists. Rename or move it before running again.' }
$a = New-Object -ComObject Access.Application
try {
$a.NewCurrentDatabase($path)
$db = $a.CurrentDb()
$ddl = @(
'CREATE TABLE tblCompYear (YearID LONG CONSTRAINT PKYear PRIMARY KEY, CompYear LONG)',
'CREATE TABLE tblSchool (SchoolID TEXT(10) CONSTRAINT PKSchool PRIMARY KEY, SchoolName TEXT(100))',
'CREATE TABLE tblJudge (JudgeID COUNTER CONSTRAINT PKJudge PRIMARY KEY, JudgeSurname TEXT(50), JudgeForename TEXT(50), JudgePostcode TEXT(7))',
'CREATE TABLE tblReg (RegID LONG CONSTRAINT PKReg PRIMARY KEY, YearID LONG, SchoolID TEXT(10), Comments MEMO, CONSTRAINT FKYear FOREIGN KEY (YearID) REFERENCES tblCompYear (YearID), CONSTRAINT FKSchool FOREIGN KEY (SchoolID) REFERENCES tblSchool (SchoolID))',
'CREATE TABLE tblFinal (RegID LONG, JudgeID LONG, Points LONG, CONSTRAINT PKFinal PRIMARY KEY (RegID, JudgeID), CONSTRAINT FKReg FOREIGN KEY (RegID) REFERENCES tblReg (RegID), CONSTRAINT FKJudge FOREIGN KEY (JudgeID) REFERENCES tblJudge (JudgeID))'
)
foreach ($q in $ddl) { $db.Execute($q,128) }
$source = Get-Content (Join-Path $PSScriptRoot 'starter.sql') -Raw
foreach ($line in ($source -split '[\r\n]+')) {
if ($line -match '^INSERT INTO (\w+) VALUES (.*);$') {
$t=$Matches[1]; $rows=$Matches[2]
foreach ($row in ($rows -split '\),\(')) {
$v=$row.Trim('(',')')
$db.Execute("INSERT INTO $t VALUES ($v)",128)
}
}
}
Write-Host "Created $path"
} finally { $a.CloseCurrentDatabase(); $a.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($a) }
