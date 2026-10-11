[System.Reflection.Assembly]::LoadFrom("D:\Program Files\Computers and Structures\SAP2000 26\CSiAPIv1.dll") | Out-Null
$sap = [System.Runtime.InteropServices.Marshal]::GetActiveObject("CSI.SAP2000.API.SapObject")
$num = 0
[string[]]$names = @()
$sap.SapModel.LoadCases.GetNameList([ref]$num, [ref]$names)
Write-Output "Cases: $num"
Write-Output ($names -join ", ")
$numC = 0
[string[]]$cnames = @()
$sap.SapModel.RespCombo.GetNameList([ref]$numC, [ref]$cnames)
Write-Output "Combos: $numC"
Write-Output ($cnames -join ", ")
