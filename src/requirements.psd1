@{
    # No external PowerShell modules are required. Microsoft Graph and OneNote are
    # called directly with Invoke-RestMethod to keep cold starts fast. If you later
    # add modules here, set "managedDependency": { "enabled": true } in host.json.
}
