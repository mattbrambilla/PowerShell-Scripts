<#
.SYNOPSIS
Exports room mailbox appointments from Microsoft Graph to a CSV file.

.DESCRIPTION
This script connects to Microsoft Graph, retrieves appointments from a room mailbox
calendar for a one-week period, and exports them in chronological order.

The room mailbox must be specified with the RoomMailbox parameter. The script
defaults to the current week, UTC timezone, and the system temporary folder.

.PARAMETER RoomMailbox
The email address of the room mailbox to query.
Example: room@example.com

.PARAMETER StartDate
The first date of the one-week period. The default is the current Monday.

.PARAMETER CsvPath
The complete destination path for the exported CSV file.
The default is RoomCalendar.csv in the system temporary folder.

.PARAMETER TimeZone
The timezone used for the Microsoft Graph calendar view.
The default is UTC.

.EXAMPLE
.\Export-ExchangeRoomCalendarAppointments.ps1 -RoomMailbox "room@example.com"

.EXAMPLE
.\Export-ExchangeRoomCalendarAppointments.ps1 `
    -RoomMailbox "room@example.com" `
    -StartDate "2026-12-14" `
    -CsvPath "C:\Temp\RoomCalendar.csv" `
    -TimeZone "UTC"
#>

#Requires -Modules Microsoft.Graph.Authentication

param(
    [Parameter(Mandatory)]
    [string]$RoomMailbox,

    [datetime]$StartDate = (Get-Date).Date.AddDays(
        -(((([int](Get-Date).DayOfWeek) + 6) % 7))
    ),

    [string]$CsvPath = (Join-Path ([System.IO.Path]::GetTempPath()) "RoomCalendar.csv"),

    [string]$TimeZone = "UTC"
)

# ==========================================
# CONFIGURATION
# ==========================================

# Start date of the week
# End date (exclusive)
$EndDate = $StartDate.AddDays(7)

# ==========================================
# MICROSOFT GRAPH CONNECTION
# ==========================================

Import-Module Microsoft.Graph.Authentication

Connect-MgGraph -Scopes "Calendars.Read.Shared"

# ==========================================
# RETRIEVE APPOINTMENTS
# ==========================================

$StartDateString = [uri]::EscapeDataString(
    $StartDate.ToString("yyyy-MM-ddTHH:mm:sszzz")
)
$EndDateString = [uri]::EscapeDataString(
    $EndDate.ToString("yyyy-MM-ddTHH:mm:sszzz")
)

$Uri = "https://graph.microsoft.com/v1.0/users/$RoomMailbox/calendarView?startDateTime=$StartDateString&endDateTime=$EndDateString"

$Headers = @{
    Prefer = "outlook.timezone=`"$TimeZone`""
}

$Appointments = @()

do {

    $Response = Invoke-MgGraphRequest `
        -Method GET `
        -Uri $Uri `
        -Headers $Headers `
        -ErrorAction Stop

    $Appointments += $Response.value

    $Uri = $Response.'@odata.nextLink'

} while ($Uri)

# ==========================================
# PROCESSING
# ==========================================

$Results = foreach ($Event in $Appointments) {

    $Start = [datetime]::Parse(
        $Event.start.dateTime,
        [Globalization.CultureInfo]::InvariantCulture
    )
    $End = [datetime]::Parse(
        $Event.end.dateTime,
        [Globalization.CultureInfo]::InvariantCulture
    )

    [PSCustomObject]@{
        Date        = $Start.ToString("yyyy-MM-dd")
        StartTime   = $Start.ToString("HH:mm")
        EndTime     = $End.ToString("HH:mm")
        EventTitle  = $Event.subject
        Organizer   = $Event.organizer.emailAddress.name
    }
}

# ==========================================
# SORTING AND EXPORT
# ==========================================

$Results |
    Sort-Object `
        @{Expression = {
            [datetime]::ParseExact(
                $_.Date,
                "yyyy-MM-dd",
                $null
            )
        }},
        StartTime |
    Export-Csv `
        -Path $CsvPath `
        -NoTypeInformation `
        -Encoding UTF8

Write-Host "Export completed: $CsvPath" -ForegroundColor Green