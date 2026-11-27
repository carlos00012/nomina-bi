# Crea el DSN de ODBC para consultar MySQL desde Excel.
# Ejecutar como administrador si se desea un DSN de sistema:
#   powershell -ExecutionPolicy Bypass -File scripts\crear_dsn.ps1 -Sistema

param(
    [string]$Nombre = "conexion_nomina_octavo",
    [string]$Servidor = "127.0.0.1",
    [string]$BaseDatos = "nomina_octavo",
    [string]$Usuario = "root",
    [string]$Clave = "root",
    [switch]$Sistema
)

$driver = (Get-OdbcDriver | Where-Object { $_.Name -like "MySQL ODBC*" } | Select-Object -First 1).Name
if (-not $driver) {
    Write-Error "No se encontro el driver MySQL ODBC. Instala mysql-connector-odbc."
    exit 1
}

$scope = if ($Sistema) { "Machine" } else { "User" }

Write-Host "Creando DSN '$Nombre' ($scope) con '$driver'..." -ForegroundColor Cyan
Add-OdbcDsn -Name $Nombre -DriverName $driver -DsnType $scope -Platform "64-bit" -SetPropertyValue @(
    "Server=$Servidor",
    "Database=$BaseDatos",
    "User=$Usuario",
    "Password=$Clave",
    "Port=3306",
    "Option=3"
) -ErrorAction Stop

Write-Host "Listo. Verifica con: Get-OdbcDsn -Name $Nombre" -ForegroundColor Green
