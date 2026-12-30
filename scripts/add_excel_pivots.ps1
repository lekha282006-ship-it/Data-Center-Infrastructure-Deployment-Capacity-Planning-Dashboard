param(
    [string]$ProjectRoot = (Split-Path -Parent $PSScriptRoot)
)

$ErrorActionPreference = "Stop"
$workbookPath = Join-Path $ProjectRoot "Data_Center_Infrastructure_Management.xlsx"
if (-not (Test-Path -LiteralPath $workbookPath)) {
    throw "The workbook does not exist: $workbookPath"
}

$definitions = @(
    @{ Sheet = "Master Project Schedule"; Table = "tblProjectSchedule"; Range = "A4:P67" },
    @{ Sheet = "Budget Tracker"; Table = "tblBudget"; Range = "A4:I76" },
    @{ Sheet = "Resource Tracker"; Table = "tblResources"; Range = "A4:H16" },
    @{ Sheet = "Risk Register"; Table = "tblRisks"; Range = "A4:L26" },
    @{ Sheet = "Procurement Tracker"; Table = "tblProcurement"; Range = "A4:K25" },
    @{ Sheet = "Capacity Planning"; Table = "tblCapacity"; Range = "A4:Q6" },
    @{ Sheet = "Milestone Tracker"; Table = "tblMilestones"; Range = "A4:I18" },
    @{ Sheet = "Issue and Escalation Log"; Table = "tblIssues"; Range = "A4:J18" },
    @{ Sheet = "Testing and Commissioning"; Table = "tblCommissioning"; Range = "A4:K20" },
    @{ Sheet = "Correction of Errors (COE)"; Table = "tblCOE"; Range = "A4:I10" }
)

$excel = $null
$workbook = $null
$completed = $false
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false
    $workbook = $excel.Workbooks.Open($workbookPath, 0, $false)
    $excel.Calculation = -4105

    if (@($workbook.Worksheets | Where-Object { $_.Name -eq "Pivot Tables" }).Count -gt 0) {
        throw "The workbook already contains Pivot Tables. Run generate_project.py first to create a clean workbook."
    }

    foreach ($definition in $definitions) {
        $sheet = $workbook.Worksheets.Item($definition.Sheet)
        if ($sheet.ListObjects.Count -gt 0) {
            throw "The sheet '$($definition.Sheet)' already has a table. Run generate_project.py first."
        }
        $table = $sheet.ListObjects.Add(1, $sheet.Range($definition.Range), $null, 1)
        $table.Name = $definition.Table
        $table.TableStyle = "TableStyleMedium2"
    }

    $overview = $workbook.Worksheets.Item("Project Overview")
    $overview.Range("A5").Formula = "=IFERROR(AVERAGE(tblProjectSchedule[Completion Percentage]),0)"
    $overview.Range("D5").Formula = "=SUM(tblBudget[Planned Budget])/10000000"
    $overview.Range("G5").Formula = "=SUM(tblBudget[Actual Expenditure])/10000000"
    $overview.Range("J5").Formula = "=SUM(tblBudget[Budget Variance])/10000000"
    $overview.Range("M5").Formula = "=SUM(tblCapacity[Operational Racks])"
    $overview.Range("L9").Formula = "=COUNTA(tblProjectSchedule[Task ID])"
    $overview.Range("L10").Formula = "=COUNTIF(tblProjectSchedule[Task Status],""Delayed"")"
    $overview.Range("L11").Formula = "=COUNTIFS(tblRisks[Severity],""Critical"",tblRisks[Current Status],""<>Resolved"")+COUNTIFS(tblRisks[Severity],""High"",tblRisks[Current Status],""<>Resolved"")"
    $overview.Range("L12").Formula = "=COUNTIF(tblMilestones[Milestone Status],""Completed"")"
    $overview.Range("L13").Formula = "=SUM(tblBudget[Forecast Final Cost])/10000000"
    $overview.Range("L14").Formula = "=MAX(tblMilestones[Forecast Date])"
    $overview.Range("M17").Formula = "=IF(ABS(SUM(tblBudget[Planned Budget])-400000000)<1,""PASS"",""CHECK"")"
    $overview.Range("M18").Formula = "=IF(COUNTA(tblProjectSchedule[Task ID])=SUMPRODUCT(1/COUNTIF(tblProjectSchedule[Task ID],tblProjectSchedule[Task ID])),""PASS"",""CHECK"")"
    $overview.Range("M19").Formula = "=IF(SUM(tblCapacity[Operational Racks])<=SUM(tblCapacity[Commissioned Racks]),""PASS"",""CHECK"")"
    $overview.Range("M20").Formula = "=IF(SUM(tblCapacity[Commissioned Racks])<=SUM(tblCapacity[Installed Racks]),""PASS"",""CHECK"")"

    $dashboard = $workbook.Worksheets.Item("Executive Dashboard")
    $scheduleZone = "tblProjectSchedule[Availability Zone]"
    $scheduleDepartment = "tblProjectSchedule[Responsible Department]"
    $scheduleCompletion = "tblProjectSchedule[Completion Percentage]"
    $scheduleStatus = "tblProjectSchedule[Task Status]"
    $dashboardCompletionFormula = "=IFERROR(SUMIFS($scheduleCompletion,$scheduleZone,IF(`$B`$4=""All"",""*"",`$B`$4),$scheduleDepartment,IF(`$E`$4=""All"",""*"",`$E`$4))/COUNTIFS($scheduleZone,IF(`$B`$4=""All"",""*"",`$B`$4),$scheduleDepartment,IF(`$E`$4=""All"",""*"",`$E`$4)),0)"
    $dashboard.Range("A7").Formula2 = $dashboardCompletionFormula
    $dashboard.Range("C7").Formula2 = "=COUNTIFS($scheduleZone,IF(`$B`$4=""All"",""*"",`$B`$4),$scheduleDepartment,IF(`$E`$4=""All"",""*"",`$E`$4))"
    $dashboard.Range("E7").Formula2 = "=COUNTIFS($scheduleZone,IF(`$B`$4=""All"",""*"",`$B`$4),$scheduleDepartment,IF(`$E`$4=""All"",""*"",`$E`$4),$scheduleStatus,""Delayed"")"
    $dashboard.Range("A10").Formula = "=COUNTIFS(tblRisks[Severity],""Critical"",tblRisks[Current Status],""<>Resolved"")+COUNTIFS(tblRisks[Severity],""High"",tblRisks[Current Status],""<>Resolved"")"
    $dashboard.Range("C10").Formula = "=SUM(tblBudget[Forecast Final Cost])/10000000"
    $dashboard.Range("E10").Formula = "=SUM(tblCapacity[Operational Racks])"
    for ($row = 15; $row -le 26; $row++) {
        $dashboard.Range("B$($row)").Formula = "=IFERROR(AVERAGEIF(tblProjectSchedule[Responsible Department],A$($row),tblProjectSchedule[Completion Percentage]),0)"
    }
    for ($row = 32; $row -le 37; $row++) {
        $dashboard.Range("B$($row)").Formula = "=SUMIFS(tblBudget[Planned Budget],tblBudget[Month],A$($row))/10000000"
        $dashboard.Range("C$($row)").Formula = "=SUMIFS(tblBudget[Actual Expenditure],tblBudget[Month],A$($row))/10000000"
    }

    $gantt = $workbook.Worksheets.Item("Gantt Chart")
    $ganttFields = @(
        "Task ID", "Availability Zone", "Project Phase", "Task Name",
        "Responsible Department", "Task Status", "Planned Start Date",
        "Planned End Date", "Actual Start Date", "Actual Completion Date",
        "Forecast Completion Date", "Completion Percentage", "Dependencies"
    )
    for ($row = 68; $row -le 104; $row++) {
        $taskIndex = $row - 4
        for ($column = 1; $column -le $ganttFields.Count; $column++) {
            $field = $ganttFields[$column - 1]
            $formula = '=IFERROR(INDEX(tblProjectSchedule[{0}],ROWS($A$5:$A{1})),"")' -f $field, $row
            $null = ($gantt.Cells.Item($row, $column).Formula2 = $formula)
        }
    }
    $ganttGrid = $gantt.Range("N5:AM104")
    $ganttGrid.FormatConditions.Delete()
    $plannedGanttRule = $ganttGrid.FormatConditions.Add(2, [System.Type]::Missing, '=N5="Planned"')
    $plannedGanttRule.Interior.Color = 0x00F2E1D9
    $actualGanttRule = $ganttGrid.FormatConditions.Add(2, [System.Type]::Missing, '=N5="Actual"')
    $actualGanttRule.Interior.Color = 0x0047AD70

    $null = $excel.CalculateFullRebuild()
    $calculationDeadline = (Get-Date).AddSeconds(30)
    while ($excel.CalculationState -eq 1 -and (Get-Date) -lt $calculationDeadline) {
        Start-Sleep -Milliseconds 150
    }
    if ($excel.CalculationState -eq 1) {
        throw "Excel remained in the calculating state past the 30-second deadline."
    }

    $pivotSheet = $workbook.Worksheets.Add()
    $pivotSheet.Name = "Pivot Tables"
    $pivotSheet.Cells.Item(1, 1).Value2 = "EXCEL PIVOTTABLES | SYNTHETIC PORTFOLIO"
    $pivotSheet.Cells.Item(1, 1).Font.Bold = $true
    $pivotSheet.Cells.Item(1, 1).Font.Size = 16
    $pivotSheet.Cells.Item(1, 1).Font.Color = 0x5D3617
    $pivotSheet.Cells.Item(2, 1).Value2 = "Refresh data with Data > Refresh All. Slicers on the Executive Dashboard filter these live Excel PivotTables."
    $pivotSheet.Cells.Item(2, 1).Font.Italic = $true

    $scheduleSheet = $workbook.Worksheets.Item("Master Project Schedule")
    $scheduleSource = "tblProjectSchedule"
    $scheduleCache = $workbook.PivotCaches().Create(1, $scheduleSource, 5)
    $phasePivot = $scheduleCache.CreatePivotTable($pivotSheet.Range("A4"), "pvtPhaseProgress")
    $phaseField = $phasePivot.PivotFields("Project Phase")
    $null = ($phaseField.Orientation = 1)
    $null = ($phaseField.Position = 1)
    $phaseAverage = $phasePivot.AddDataField($phasePivot.PivotFields("Completion Percentage"), "Average Completion", -4106)
    $null = ($phaseAverage.NumberFormat = "0%")
    $phaseTaskCount = $phasePivot.AddDataField($phasePivot.PivotFields("Task ID"), "Task Count", -4112)
    $null = ($phaseTaskCount.NumberFormat = "0")
    $null = ($phasePivot.TableStyle2 = "PivotStyleMedium2")
    $null = $phasePivot.RefreshTable()

    $budgetSheet = $workbook.Worksheets.Item("Budget Tracker")
    $budgetSource = "tblBudget"
    $budgetCache = $workbook.PivotCaches().Create(1, $budgetSource, 5)
    $budgetPivot = $budgetCache.CreatePivotTable($pivotSheet.Range("G4"), "pvtDepartmentSpend")
    $departmentField = $budgetPivot.PivotFields("Department")
    $null = ($departmentField.Orientation = 1)
    $null = ($departmentField.Position = 1)
    $plannedSpend = $budgetPivot.AddDataField($budgetPivot.PivotFields("Planned Budget"), "Planned Budget INR", -4157)
    $null = ($plannedSpend.NumberFormat = """₹""#,##0")
    $actualSpend = $budgetPivot.AddDataField($budgetPivot.PivotFields("Actual Expenditure"), "Actual Spend INR", -4157)
    $null = ($actualSpend.NumberFormat = """₹""#,##0")
    $null = ($budgetPivot.TableStyle2 = "PivotStyleMedium2")
    $null = $budgetPivot.RefreshTable()

    $riskSheet = $workbook.Worksheets.Item("Risk Register")
    $riskSource = "tblRisks"
    $riskCache = $workbook.PivotCaches().Create(1, $riskSource, 5)
    $riskPivot = $riskCache.CreatePivotTable($pivotSheet.Range("A24"), "pvtRiskSeverity")
    $severityField = $riskPivot.PivotFields("Severity")
    $null = ($severityField.Orientation = 1)
    $null = ($severityField.Position = 1)
    $riskCountField = $riskPivot.AddDataField($riskPivot.PivotFields("Risk ID"), "Risk Count", -4112)
    $null = ($riskCountField.NumberFormat = "0")
    $null = ($riskPivot.TableStyle2 = "PivotStyleMedium2")
    $null = $riskPivot.RefreshTable()

    $dashboard = $workbook.Worksheets.Item("Executive Dashboard")
    $missing = [System.Type]::Missing
    $zoneSlicerCache = $workbook.SlicerCaches.Add2($phasePivot, "Availability Zone")
    $null = $zoneSlicerCache.Slicers.Add($dashboard, $missing, "Slicer_Schedule_Zone", "Schedule AZ", 90, 1250, 160, 120)
    $phaseSlicerCache = $workbook.SlicerCaches.Add2($phasePivot, "Project Phase")
    $null = $phaseSlicerCache.Slicers.Add($dashboard, $missing, "Slicer_Project_Phase", "Project phase", 230, 1250, 210, 220)
    $departmentSlicerCache = $workbook.SlicerCaches.Add2($budgetPivot, "Department")
    $null = $departmentSlicerCache.Slicers.Add($dashboard, $missing, "Slicer_Department", "Finance department", 470, 1250, 180, 200)

    $pivotSheet.Columns("A:M").AutoFit()
    $null = $overview.Activate()
    $null = $overview.Range("A1").Select()
    $null = $excel.CalculateFullRebuild()
    $workbook.Save()

    $taskCount = $workbook.Worksheets.Item("Master Project Schedule").ListObjects.Item("tblProjectSchedule").ListRows.Count
    $riskCount = $workbook.Worksheets.Item("Risk Register").ListObjects.Item("tblRisks").ListRows.Count
    $pivotCount = @($pivotSheet.PivotTables()).Count
    $slicerCount = @($workbook.SlicerCaches).Count
    if ($taskCount -ne 63 -or $riskCount -ne 22 -or $pivotCount -ne 3 -or $slicerCount -ne 3) {
        throw "Excel enhancement validation failed (tasks=$taskCount risks=$riskCount pivots=$pivotCount slicers=$slicerCount)."
    }

    $completed = $true
    Write-Output "Excel-native tables, PivotTables and slicers created."
    Write-Output "Validated $taskCount schedule rows, $riskCount risks, $pivotCount PivotTables and $slicerCount slicers."
    Write-Output "Project completion: $($dashboard.Range('A7').Text); forecast final cost: $($dashboard.Range('C10').Text)."
}
finally {
    if ($workbook) {
        $workbook.Close($completed)
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($workbook) | Out-Null
    }
    if ($excel) {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
