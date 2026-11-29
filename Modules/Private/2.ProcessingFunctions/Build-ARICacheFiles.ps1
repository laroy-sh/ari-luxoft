<#
.Synopsis
Module responsible for creating the local cache files for the report.

.DESCRIPTION
This module receives the job names for the Azure Resources that were processed previously and creates the local cache files that will be used to build the Excel report.

.Link
https://github.com/microsoft/ARI/Modules/Private/2.ProcessingFunctions/Build-ARICacheFiles.ps1

.COMPONENT
This PowerShell Module is part of Azure Resource Inventory (ARI).

.NOTES
Version: 3.6.0
First Release Date: 15th Oct, 2024
Authors: Claudio Merola
#>

function Build-ARICacheFiles {
    Param($DefaultPath, $JobNames)

    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Checking Cache Folder.')

    $Lops = $JobNames.count
    $Counter = 0

    Foreach ($Job in $JobNames)
        {
            $c = (($ReportCounter / $Lops) * 100)
            $c = [math]::Round($c)
            Write-Progress -Id 1 -activity "Building Cache Files" -Status "$c% Complete." -PercentComplete $c

            $NewJobName = ($Job -replace 'ResourceJob_','')
            # Luxoft fork: a category whose job failed or raised errors is recorded as a gap in the report.
            $JobObject = Get-Job -Name $Job -ErrorAction SilentlyContinue
            if ($JobObject)
                {
                    $JobErrors = @(@($JobObject.ChildJobs | ForEach-Object { $_.Error }) + @($JobObject.Error) | Where-Object { $_ })
                    if ($JobObject.State -eq 'Failed')
                        {
                            # A process job reports the reason on its child job, a thread job on itself.
                            $JobReason = [string]$JobObject.JobStateInfo.Reason.Message
                            if (!$JobReason -and $JobObject.ChildJobs.Count -gt 0) { $JobReason = [string]$JobObject.ChildJobs[0].JobStateInfo.Reason.Message }
                            Add-ARICoverageEntry -Status 'Failed' -Area 'Processing' -Target $NewJobName -Detail ('The processing job failed, so this category is missing from the report. ' + $JobReason)
                        }
                    elseif ($JobErrors.Count -gt 0)
                        {
                            Add-ARICoverageEntry -Status 'Partial' -Area 'Processing' -Target $NewJobName -Detail ([string]$JobErrors.Count + ' errors were raised while processing this category; rows or cells may be missing. First: ' + [string]$JobErrors[0])
                        }
                }
            # Luxoft fork: the errors of a job are shown, and were recorded above, but do not end the run, also not for
            # an operator or a pipeline whose session stops on every error (the pwsh shell of GitHub Actions does).
            $TempJob = Receive-Job -Name $Job -ErrorAction Continue
            if (![string]::IsNullOrEmpty($TempJob.values))
                {
                    $JobJSONName = ($NewJobName+'.json')
                    $JobFileName = Join-Path $DefaultPath 'ReportCache' $JobJSONName
                    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Creating Cache File: '+ $JobFileName)
                    $TempJob | ConvertTo-Json -Depth 40 | Out-File $JobFileName
                }
            Remove-Job -Name $Job
            Remove-Variable -Name TempJob

            $Counter++

        }
    Clear-ARIMemory
    Write-Debug ((get-date -Format 'yyyy-MM-dd_HH_mm_ss')+' - '+'Cache Files Created.')
}