$computers = Get-Content -Path "C:\temp\list.txt"

foreach ($computer in $computers) {
    $Memory = [Math]::Round((Get-WmiObject -Class win32_computersystem -ComputerName localhost).TotalPhysicalMemory/1Gb)
    
    $Props = @{"Host Name" = "$computer" ;"RAM"= $Memory}
    $Mydata = New-Object -TypeName psobject -Property $Props
    $MyData
    $MYdata | Export-Csv "output-excel1.csv" -Append -NoClobber
}