Connect-MgGraph -Scopes "DeviceManagementApps.Read.All","Group.Read.All"
$apps = Get-MgDeviceAppManagementMobileApp -All
$appAssignments = @{}

foreach ($app in $apps) {
    $assignments = Get-MgDeviceAppManagementMobileAppAssignment -MobileAppId $app.Id
    
    $assignmentList = @()
    foreach ($assignment in $assignments) {
        $groupId = $null
        if ($assignment.Target.GroupId) {
            $groupId = $assignment.Target.GroupId
        } elseif ($assignment.Target.AdditionalProperties.groupId) {
            $groupId = $assignment.Target.AdditionalProperties.groupId
        }
        
        $groupName = if ($groupId) {
            try {
                (Get-MgGroup -GroupId $groupId -ErrorAction Stop).DisplayName
            } catch {
                "Group Not Found ($groupId)"
            }
        } else {
            "All Users / All Devices"
        }
        
        $assignmentList += [PSCustomObject]@{
            Intent = $assignment.Intent
            GroupName = $groupName
            IncludeExclude = $assignment.Target.'@odata.type'
        }
    }
    
    # Store in hashtable by app name
    if (-not $appAssignments.ContainsKey($app.DisplayName)) {
        $appAssignments[$app.DisplayName] = [PSCustomObject]@{
            AppName = $app.DisplayName
            CreatedDateTime = $app.CreatedDateTime
            Assignments = $assignmentList
        }
    } else {
        # Merge assignments if app name already exists
        $appAssignments[$app.DisplayName].Assignments += $assignmentList
    }
}

# Build final output
$excelData = @()
foreach ($appName in $appAssignments.Keys | Sort-Object) {
    $app = $appAssignments[$appName]
    
    if ($app.Assignments.Count -eq 0) {
        $excelData += [PSCustomObject]@{
            AppName         = $app.AppName
            CreatedDateTime = $app.CreatedDateTime
            AssignmentCount = 0
            Assignments     = "No Assignments"
        }
    } else {
        # Combine intent and group as paired lines
        $assignmentStrings = $app.Assignments | ForEach-Object { 
            "$($_.Intent) -> $($_.GroupName)" 
        }
        $allAssignments = $assignmentStrings -join "`n"
        
        $excelData += [PSCustomObject]@{
            AppName         = $app.AppName
            CreatedDateTime = $app.CreatedDateTime
            AssignmentCount = $app.Assignments.Count
            Assignments     = $allAssignments
        }
    }
}


$filePath = ".\Intune-App-Assignments.xlsx"

$excelData | Export-Excel -Path $filePath `
    -AutoSize `
    -FreezeTopRow `
    -BoldTopRow `
    -TableName "IntuneApps" `
    -TableStyle "Medium2" `
    -WorksheetName "App Assignments" `
    -AutoFilter


$excel = Open-ExcelPackage -Path $filePath
$worksheet = $excel.Workbook.Worksheets["App Assignments"]


$assignmentsColumn = $worksheet.Dimension.End.Column
for ($row = 2; $row -le $worksheet.Dimension.End.Row; $row++) {
    $cell = $worksheet.Cells[$row, $assignmentsColumn]
    $cell.Style.WrapText = $true
    
    
    $lineCount = ([regex]::Matches($cell.Text, "`n")).Count + 1
    $minHeight = $lineCount * 15
    if ($worksheet.Row($row).Height -lt $minHeight) {
        $worksheet.Row($row).Height = $minHeight
    }
}


$worksheet.Column($assignmentsColumn).Width = 80

Close-ExcelPackage $excel -Show

Write-Host "Excel file created: $filePath" -ForegroundColor Green