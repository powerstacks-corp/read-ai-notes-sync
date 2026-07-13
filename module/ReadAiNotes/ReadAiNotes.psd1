@{
    RootModule        = 'ReadAiNotes.psm1'
    ModuleVersion     = '0.1.0'
    GUID              = 'b7e6d4a2-9c31-4f58-9a10-6f2c1e8d4a77'
    Author            = 'PowerStacks'
    Description       = 'Helpers for the Read.AI to OneNote sync runbook: customer derivation, Microsoft Graph / OneNote writes, Read.AI REST client, and HTML rendering.'
    PowerShellVersion = '7.0'
    FunctionsToExport = @(
        'Get-OrgNameFromDomain','Format-SectionName','Resolve-Customer',
        'Get-MeetingId','Get-MeetingStartIso','Get-MeetingPageTitle',
        'Get-GraphTokenMI','Get-GraphTokenSecret','Invoke-Graph',
        'Get-OrCreateSection','Find-ExistingPage','New-OneNotePage',
        'Get-ReadAiMeetings','Get-ReadAiMeeting','ConvertTo-MeetingHtml'
    )
    CmdletsToExport   = @()
    VariablesToExport = @()
    AliasesToExport   = @()
}
