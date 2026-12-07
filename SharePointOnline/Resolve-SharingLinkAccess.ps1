#Requires -Version 5.1
#Requires -Modules @{ ModuleName = 'Microsoft.Graph.Authentication'; ModuleVersion = '2.0.0' }

<#
.SYNOPSIS
    Resolves a SharePoint or OneDrive sharing link to the item behind it and reports who can
    reach that item, without opening the link.
.DESCRIPTION
    Someone forwards a sharing link and asks who can open it. Opening the link in a browser
    uses the link, and an investigator should not become one of the people who used it. This
    script asks Microsoft Graph instead. GET /shares/{encoded URL} returns the item and the
    link's own permission. Graph redeems a link only when the request carries a Prefer header,
    and this script never sends one.

    For the item it reads the permission list and writes one row per principal:

      - Direct grants and sharing links, with the people named on each link. The link that was
        submitted is marked.
      - "Anyone" links, organization-wide links, Everyone except external users, guests and
        groups, each with a risk label that follows how wide the audience is. An expired link
        is listed as expired, because it no longer works.
      - Whether a permission is set on the item or inherited, and the folder it comes from.
      - The members of Entra groups, with -ExpandGroups.
      - Permissions set separately on the items inside a folder, with -IncludeChildren.

    It prints a table, writes an HTML report and a CSV, and returns the rows as objects.

    Use an app registration to investigate content you do not own. An app that holds the
    Sites.Read.All application permission and signs in with a certificate (-ClientId and
    -CertificateThumbprint) resolves any link in the tenant and gets the item's complete
    permission list. Without -ClientId the script signs in as you, which is enough for content
    you own. For other content Graph may refuse the request (an admin role by itself does not
    give access to content), and Microsoft documents that a caller who is not an owner receives
    only the sharing permissions that apply to them. The script warns when it cannot confirm
    that the list is complete.

    Limits:
      - Graph does not list the members of a SharePoint group (a site's Owners, Members and
        Visitors), so each of those stays one row.
      - Permissions say who can open the item, not who did. That is a question for the audit log.
      - The script signs in to the global Graph endpoint, so GCC High, DoD and 21Vianet tenants
        are not supported.
      - Naming an application, and telling a directory role from a security group, needs a
        session that can read the directory. Without one those rows show what SharePoint returned.
.PARAMETER Url
    One or more sharing links, or addresses of files or folders as the browser shows them.
    Accepts pipeline input.
.PARAMETER TenantId
    The tenant to sign in to, as its id or a verified domain. Normally left out: the script
    derives it from the URL's host (contoso.sharepoint.com and contoso-my.sharepoint.com give
    contoso.onmicrosoft.com). The sign-in is pinned to that tenant and scoped to this
    PowerShell process.
.PARAMETER ClientId
    Application (client) id of an app registration that holds the Sites.Read.All application
    permission. Use it with -CertificateThumbprint. Directory.Read.All on the same app lets the
    report name applications and directory roles, and is what -ExpandGroups was tested with.
.PARAMETER CertificateThumbprint
    Thumbprint of that app's certificate, installed in Cert:\CurrentUser\My.
.PARAMETER UserPrincipalName
    Pre-fills the account on the interactive sign-in. A hint, not a lock. Not used with -ClientId.
.PARAMETER ExpandGroups
    List the people in each Entra group that has access: its transitive members, or its owners
    when the grant is to a Microsoft 365 group's owners. A directory role is not expanded. When
    signing in as a user, this adds GroupMember.Read.All and User.Read.All to the Sites.Read.All
    and Files.Read.All the script always asks for.
.PARAMETER MaxGroupMembers
    Most members to list per group. Default 200. A longer group is marked as cut short.
.PARAMETER IncludeChildren
    When the URL resolves to a folder, also report the permissions set on the items directly
    inside it and not on the folder itself, such as a sharing link created for one file.
.PARAMETER MaxChildren
    Most items to check inside the folder. Default 50.
.PARAMETER GridView
    Also open the rows in Out-GridView (Windows only).
.PARAMETER OutputFolder
    Where the HTML report and the CSV go. Defaults to a SharingLinkAccess folder on the desktop.
.PARAMETER NoOpen
    Do not open the HTML report when the run finishes.
.EXAMPLE
    .\Resolve-SharingLinkAccess.ps1 -Url 'https://contoso.sharepoint.com/:f:/s/Finance/EhR0cHM6Ly9leGFtcGxl' -ClientId 00001111-aaaa-2222-bbbb-3333cccc4444 -CertificateThumbprint 0123456789ABCDEF0123456789ABCDEF01234567

    Resolves the link as the app and reports everyone who can reach the folder it points to.
.EXAMPLE
    .\Resolve-SharingLinkAccess.ps1 'https://contoso-my.sharepoint.com/personal/adele_contoso_com/Documents/Budget' -UserPrincipalName adele@contoso.com -IncludeChildren -GridView

    Signs in as the folder's owner, adds the permissions set on individual items in the folder,
    and opens the rows in a grid.
.EXAMPLE
    Get-Content .\links.txt | .\Resolve-SharingLinkAccess.ps1 -ClientId $appId -CertificateThumbprint $thumbprint -ExpandGroups -NoOpen

    One report for several links, with Entra groups expanded to their members.
.LINK
    https://github.com/Mike-Crowley/Public-Scripts
.LINK
    https://learn.microsoft.com/graph/api/shares-get
.LINK
    https://learn.microsoft.com/graph/api/driveitem-list-permissions
.NOTES
    Tested in December 2026 in a commercial tenant, with Microsoft.Graph.Authentication 2.42.0
    on PowerShell 7.7 and 2.41.2 on Windows PowerShell 5.1, as an app and as a signed-in user.
    Author: Mike Crowley, https://mikecrowley.us
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
    [Alias('SharingUrl', 'SharingLink', 'WebUrl')]
    [string[]]$Url,
    [string]$TenantId,
    [string]$ClientId,
    [string]$CertificateThumbprint,
    [string]$UserPrincipalName,
    [switch]$ExpandGroups,
    [ValidateRange(1, 5000)][int]$MaxGroupMembers = 200,
    [switch]$IncludeChildren,
    [ValidateRange(1, 500)][int]$MaxChildren = 50,
    [switch]$GridView,
    [string]$OutputFolder = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'SharingLinkAccess'),
    [switch]$NoOpen
)

begin {
    $ErrorActionPreference = 'Stop'
    $urlList = [System.Collections.Generic.List[string]]::new()
    $riskRank = @{ Critical = 5; High = 4; Medium = 3; Low = 2; Info = 1 }
    $personTypes = 'User', 'Guest', 'External (email code)'
    $audienceTypes = 'Anyone', 'Organization', 'Everyone', 'Everyone except external users'
    $groupCache = @{}
    $directoryCache = @{}

    #region Helpers
    function HtmlEnc { param($Value) [System.Net.WebUtility]::HtmlEncode("$Value") }

    # The form Graph wants a URL in: https://learn.microsoft.com/graph/api/shares-get#encoding-sharing-urls
    function ConvertTo-ShareToken {
        param([string]$Value)
        'u!' + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($Value)).TrimEnd('=').Replace('/', '_').Replace('+', '-')
    }

    # contoso.sharepoint.com and contoso-my.sharepoint.com belong to the tenant that owns
    # contoso.onmicrosoft.com, and Connect-MgGraph -TenantId accepts any verified domain, so the
    # derived name is all the sign-in needs.
    function Get-TenantDomainFromUrl {
        param([string]$Value)
        if ($Value -match '^https://([a-z0-9-]+?)(-my|-admin)?\.sharepoint\.com([/:?#]|$)') { "$($Matches[1]).onmicrosoft.com".ToLowerInvariant() }
    }

    # The first $Max entries of a collection across its pages, and whether more exist.
    function Get-GraphFirst {
        param([string]$Uri, [int]$Max = [int]::MaxValue)
        $items = [System.Collections.Generic.List[object]]::new()
        while ($Uri -and $items.Count -le $Max) {
            $page = Invoke-MgGraphRequest -Uri $Uri -OutputType PSObject
            foreach ($entry in $page.value) { $items.Add($entry) }
            $Uri = $page.'@odata.nextLink'
        }
        [pscustomobject]@{ Items = @($items | Select-Object -First $Max); More = ($items.Count -gt $Max -or [bool]$Uri) }
    }

    # Graph's own error code and message. The SDK's error text is the whole HTTP exchange, and the
    # JSON body inside it is the part that says what went wrong.
    function Get-GraphError {
        param($ErrorRecord)
        $text = "$($ErrorRecord.ErrorDetails.Message)"
        if (-not $text) { $text = "$($ErrorRecord.Exception.Message)" }
        $result = [pscustomobject]@{ Status = [int]$ErrorRecord.Exception.Response.StatusCode; Code = ''; Message = $text }
        if ($text -match '(?s)\{\s*"error"\s*:.*\}') {
            try {
                $body = $Matches[0] | ConvertFrom-Json
                $result.Code = "$($body.error.code)"
                $result.Message = "$($body.error.message)"
            }
            catch { $result.Code = '' }
        }
        $result
    }

    # GET requests for collections, sent through $batch 20 at a time. Returns one object per URL, in
    # order: Status and, for a 200, Value with every page. Graph throttles inside a batch request by
    # request: a throttled one comes back 429 with its own Retry-After while its neighbours succeed,
    # so only those are sent again.
    function Invoke-GraphBatch {
        param([string[]]$Urls)
        $results = New-Object object[] $Urls.Count
        $pending = [System.Collections.Generic.List[int]]::new()
        for ($i = 0; $i -lt $Urls.Count; $i++) { $pending.Add($i) }
        for ($attempt = 1; $pending.Count -gt 0 -and $attempt -le 5; $attempt++) {
            $again = [System.Collections.Generic.List[int]]::new()
            $wait = 1
            for ($start = 0; $start -lt $pending.Count; $start += 20) {
                $chunk = $pending.GetRange($start, [Math]::Min(20, $pending.Count - $start))
                $requests = @(foreach ($index in $chunk) { @{ id = "$index"; method = 'GET'; url = $Urls[$index] } })
                $params = @{
                    Method      = 'POST'
                    Uri         = 'v1.0/$batch'
                    Body        = (@{ requests = $requests } | ConvertTo-Json -Depth 4)
                    ContentType = 'application/json'
                    OutputType  = 'PSObject'
                }
                foreach ($response in (Invoke-MgGraphRequest @params).responses) {
                    $index = [int]$response.id
                    $value = @()
                    if ($response.status -eq 200) {
                        if ($response.body.value) { $value = @($response.body.value) }
                        if ($response.body.'@odata.nextLink') { $value += (Get-GraphFirst -Uri $response.body.'@odata.nextLink').Items }
                    }
                    elseif ($response.status -in 429, 503, 504) {
                        $again.Add($index)
                        $wait = [Math]::Max($wait, [int]$response.headers.'Retry-After')
                    }
                    $results[$index] = [pscustomobject]@{ Status = [int]$response.status; Value = $value; Error = "$($response.body.error.code)" }
                }
            }
            $pending = $again
            if ($pending.Count -gt 0 -and $attempt -lt 5) { Start-Sleep -Seconds $wait }
        }
        $results
    }

    # A Graph date as UTC, or nothing when there is none. Microsoft documents DateTime.MinValue in
    # expirationDateTime as "no expiration".
    function ConvertTo-UtcDate {
        param($Value)
        if ($Value -is [datetime] -and $Value.Year -gt 1) { $Value.ToUniversalTime() }
    }

    function Get-AccessLabel {
        param([string[]]$Roles)
        $labels = foreach ($role in $Roles) {
            switch ($role) {
                'read' { 'Can view' }
                'write' { 'Can edit' }
                'owner' { 'Owner' }
                'restrictedView' { 'Restricted view' }
                default { $role }
            }
        }
        @($labels | Select-Object -Unique) -join ', '
    }

    # The audience a link opens the item to, beyond the people named on it.
    function Get-LinkAudience {
        param([string]$Scope)
        switch ($Scope) {
            'anonymous' { [pscustomobject]@{ Name = 'Anyone with the link'; Type = 'Anyone'; Identifier = ''; External = $true; DirectoryId = ''; Notes = 'Works without signing in.' } }
            'organization' { [pscustomobject]@{ Name = 'Everyone in the organization'; Type = 'Organization'; Identifier = ''; External = $false; DirectoryId = ''; Notes = 'Works for any account in the tenant that has the URL.' } }
        }
    }

    # Names the principal in one identity set. The facet Graph filled in (user, group, siteGroup,
    # application) says most of it. The SharePoint claim in siteUser.loginName adds what the facets
    # leave out: a guest has '#ext#' in it, the tenant-wide audiences are claims with no directory
    # object behind them, and a Microsoft 365 group claim that ends in '_o' means the group's
    # owners only. Each claim form below was read from a production tenant in December 2026,
    # except three that follow Microsoft's documentation: Everyone, the email-code guest, and a
    # Microsoft 365 group claim without '_o'.
    function Get-PrincipalInfo {
        param($Identity, [string]$SiteUrl)
        $login = "$($Identity.siteUser.loginName)"
        $principal = [pscustomobject]@{ Name = "$($Identity.siteUser.displayName)"; Type = 'Unrecognized'; Identifier = ''; External = $false; DirectoryId = ''; Notes = '' }
        if ($Identity.siteGroup) {
            $principal.Name = "$($Identity.siteGroup.displayName)"
            $principal.Type = 'SharePoint group'
            $principal.Notes = "Graph does not list a SharePoint group's members."
            if ($SiteUrl) { $principal.Notes += " See $SiteUrl/_layouts/15/people.aspx?MembershipGroupId=$($Identity.siteGroup.id)" }
        }
        elseif ($Identity.group) {
            $principal.Name = "$($Identity.group.displayName)"
            $principal.DirectoryId = "$($Identity.group.id)"
            $principal.Identifier = if ($Identity.group.email) { "$($Identity.group.email)" } else { $principal.DirectoryId }
            # SharePoint uses the tenant claim for a security group and for a directory role alike, and
            # Graph presents both as a group. Resolve-DirectoryPrincipal settles which, when it can.
            $principal.Type = if ($login -match 'federateddirectoryclaimprovider\|.*_o$') { 'Microsoft 365 group owners' }
            elseif ($login -match 'federateddirectoryclaimprovider') { 'Microsoft 365 group' }
            elseif ($login -match '^c:0t\.c\|tenant\|') { 'Entra group or role' }
            else { 'Group' }
        }
        elseif ($Identity.application) {
            $principal.Name = if ($Identity.application.displayName) { "$($Identity.application.displayName)" } else { 'Application' }
            $principal.Type = 'Application'
            $principal.Identifier = "$($Identity.application.id)"
        }
        elseif ($login -match 'spo-grid-all-users') {
            $principal.Type = 'Everyone except external users'
            $principal.Notes = 'Every member account in the tenant.'
        }
        elseif ($login -eq 'c:0(.s|true') {
            $principal.Type = 'Everyone'
            $principal.Notes = 'Every account in the tenant, guests included.'
        }
        elseif ($Identity.user -or $login -match '^i:0#\.f\|membership\|') {
            if ($Identity.user.displayName) { $principal.Name = "$($Identity.user.displayName)" }
            $email = if ($Identity.user.email) { "$($Identity.user.email)" } else { "$($Identity.siteUser.email)" }
            $principal.Identifier = if ($email) { $email } else { (($login -split '\|')[-1] -split '#')[-1] }
            if ("$($Identity.user.id)" -match '^[0-9a-f-]{36}$') { $principal.DirectoryId = "$($Identity.user.id)" }
            $principal.Type = if ($login -match '#ext#') { 'Guest' } elseif ($login -match 'urn(:|%3a)spo(:|%3a)guest#') { 'External (email code)' } else { 'User' }
            $principal.External = $principal.Type -ne 'User'
        }
        else {
            $principal.Identifier = $login
            $principal.Notes = 'A SharePoint claim this script does not recognize, shown as SharePoint returned it.'
        }
        $principal
    }

    # Risk follows the size of the audience first and edit rights second. An expired link grants
    # nothing, so its rows are Info whatever they name.
    function Get-AccessRisk {
        param($Row)
        if ($Row.Expired) { return 'Info' }
        $edit = $Row.CanEdit
        switch ($Row.PrincipalType) {
            'Anyone' { return 'Critical' }
            { $_ -in 'Everyone', 'Everyone except external users' } { if ($edit) { return 'Critical' } return 'High' }
            'Organization' { if ($edit) { return 'High' } return 'Medium' }
        }
        if ($Row.External) { if ($edit) { return 'High' } return 'Medium' }
        if ($Row.PrincipalType -in 'Application', 'Directory role') { return 'Low' }
        # A group stands for a number of people the row cannot show.
        if ($Row.PrincipalType -match 'group|Unrecognized') { if ($edit) { return 'Medium' } return 'Low' }
        'Info'
    }

    # One permission becomes one row per principal it names. A "people with existing access" link
    # grants nothing (every item carries one), so it produces no row.
    function ConvertTo-AccessRow {
        param($Permission, [string]$ItemName, [string]$ItemUrl, [string]$SiteUrl, [hashtable]$Sources = @{}, $Submitted, [datetime]$Now)
        $link = $Permission.link
        if ($link.scope -eq 'existingAccess') { return }
        $roles = @($Permission.roles)
        $expires = ConvertTo-UtcDate -Value $Permission.expirationDateTime
        $expired = $null -ne $expires -and $expires -lt $Now.ToUniversalTime()
        $isSubmitted = $null -ne $Submitted -and $Submitted.id -eq $Permission.id

        $principals = [System.Collections.Generic.List[object]]::new()
        foreach ($audience in Get-LinkAudience -Scope $link.scope) { $principals.Add($audience) }
        # A direct grant names its principal in grantedToV2. A link names its people in
        # grantedToIdentitiesV2, the plural one. The older grantedTo and grantedToIdentities are
        # not read: Microsoft announced their removal in March 2025.
        foreach ($identity in @($Permission.grantedToV2) + @($Permission.grantedToIdentitiesV2)) {
            if ($identity) { $principals.Add((Get-PrincipalInfo -Identity $identity -SiteUrl $SiteUrl)) }
        }
        if (-not $principals.Count) {
            $principals.Add([pscustomobject]@{ Name = '(no one named)'; Type = 'None'; Identifier = ''; External = $false; DirectoryId = ''; Notes = 'Graph returned this permission without naming anyone.' })
        }

        foreach ($principal in $principals) {
            $notes = @($principal.Notes)
            if ($expired) { $notes = @("Expired $($expires.ToString('yyyy-MM-dd')), so the link no longer works.") + $notes }
            $row = [pscustomobject]@{
                Item          = $ItemName
                ItemUrl       = $ItemUrl
                Risk          = ''
                Principal     = $principal.Name
                Identifier    = $principal.Identifier
                PrincipalType = $principal.Type
                External      = $principal.External
                ViaGroup      = ''
                Access        = "$(Get-AccessLabel -Roles $roles)$(if ($link.preventsDownload) { ', download blocked' })"
                CanEdit       = @($roles | Where-Object { $_ -notin 'read', 'restrictedView' }).Count -gt 0
                Grant         = $(switch ("$($link.scope)") { '' { 'Direct grant' } 'anonymous' { 'Link: anyone' } 'organization' { 'Link: organization' } 'users' { 'Link: specific people' } default { "Link: $_" } })
                SubmittedLink = $isSubmitted
                Inherited     = $null -ne $Permission.inheritedFrom
                InheritedFrom = "$($Sources["$($Permission.id)"])"
                Expires       = $(if ($expires) { $expires.ToString('yyyy-MM-ddTHH:mm:ssZ') } else { '' })
                Expired       = $expired
                Roles         = $roles -join ', '
                LinkUrl       = $(if ($isSubmitted -and $Submitted.link.webUrl) { "$($Submitted.link.webUrl)" } else { "$($link.webUrl)" })
                PermissionId  = "$($Permission.id)"
                DirectoryId   = $principal.DirectoryId
                SiteUrl       = $SiteUrl
                Notes         = @($notes | Where-Object { $_ }) -join ' '
            }
            $row.Risk = Get-AccessRisk -Row $row
            $row
        }
    }

    # Graph marks an inherited permission with an empty inheritedFrom and does not say where it was
    # set. A permission keeps its id down the folder tree, so the nearest folder above the item
    # that holds the same id without inheritedFrom is where it was set. Returns id -> folder name.
    function Get-InheritanceSource {
        param([string]$DriveId, [string]$ParentPath)
        $names = @(($ParentPath -replace '^.*?root:', '').Trim('/') -split '/' | Where-Object { $_ } | ForEach-Object { [uri]::UnescapeDataString($_) })
        $folders = @([pscustomobject]@{ Name = 'the library root'; Url = "/drives/$DriveId/root/permissions" })
        for ($i = 0; $i -lt $names.Count; $i++) {
            $path = @($names[0..$i] | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/'
            $folders += [pscustomobject]@{ Name = $names[$i]; Url = "/drives/$DriveId/root:/${path}:/permissions" }
        }
        $responses = @(Invoke-GraphBatch -Urls @($folders | ForEach-Object Url))
        $sources = @{}
        # Root first, so a folder nearer the item replaces one above it.
        for ($i = 0; $i -lt $folders.Count; $i++) {
            foreach ($permission in $responses[$i].Value) {
                if ($null -eq $permission.inheritedFrom) { $sources["$($permission.id)"] = $folders[$i].Name }
            }
        }
        $sources
    }

    # The users in '<group id>/transitiveMembers' or '<group id>/owners', read once per run.
    function Get-GroupMember {
        param([string]$Path, [int]$Max)
        if (-not $groupCache.ContainsKey($Path)) {
            $uri = "v1.0/groups/$Path/microsoft.graph.user?`$select=id,displayName,userPrincipalName,mail,userType&`$top=999"
            try { $groupCache[$Path] = Get-GraphFirst -Uri $uri -Max $Max }
            catch { $groupCache[$Path] = [pscustomobject]@{ Items = @(); More = $false; Error = (Get-GraphError -ErrorRecord $_).Message } }
        }
        $groupCache[$Path]
    }

    # Passes every row through and follows each Entra group row with one row per person in it:
    # the group's transitive members, or its owners when SharePoint granted access to the owners only.
    function Add-GroupMemberRow {
        param([object[]]$Rows, [int]$Max)
        foreach ($row in $Rows) {
            $row
            if (-not $row.DirectoryId -or $row.PrincipalType -notlike '*group*') { continue }
            $relation = if ($row.PrincipalType -like '*owners') { 'owners' } else { 'transitiveMembers' }
            $people = Get-GroupMember -Path "$($row.DirectoryId)/$relation" -Max $Max
            $extra = if ($people.Error) { "Its members could not be read: $($people.Error)" }
            elseif ($people.More) { "Only the first $Max people are listed." }
            elseif (-not $people.Items.Count) { 'It has no people in it.' }
            else { "$($people.Items.Count) people listed below." }
            $row.Notes = "$($row.Notes) $extra".Trim()
            foreach ($person in $people.Items) {
                $member = $row.PSObject.Copy()
                $member.Principal = "$($person.displayName)"
                $member.Identifier = if ($person.mail) { "$($person.mail)" } else { "$($person.userPrincipalName)" }
                $member.External = "$($person.userType)" -eq 'Guest' -or "$($person.userPrincipalName)" -match '#EXT#'
                $member.PrincipalType = if ($member.External) { 'Guest' } else { 'User' }
                $member.ViaGroup = $row.Principal
                $member.DirectoryId = "$($person.id)"
                $member.Notes = ''
                $member.Risk = Get-AccessRisk -Row $member
                $member
            }
        }
    }

    # Two kinds of principal need the directory to be named properly. A permission names an
    # application by its app id alone. And a tenant claim is a directory role when the directory
    # has a role with that id (200), a group when it does not (404). A session that may not read
    # the directory gets another status, and the row stays as SharePoint described it.
    function Resolve-DirectoryPrincipal {
        param($Row)
        $uri = switch ($Row.PrincipalType) {
            'Application' { "v1.0/servicePrincipals(appId='$($Row.Identifier)')?`$select=displayName" }
            'Entra group or role' { "v1.0/directoryRoles/$($Row.DirectoryId)?`$select=displayName" }
            default { return }
        }
        if (-not $directoryCache.ContainsKey($uri)) {
            try { $directoryCache[$uri] = [pscustomobject]@{ Status = 200; Name = "$((Invoke-MgGraphRequest -Uri $uri -OutputType PSObject).displayName)" } }
            catch { $directoryCache[$uri] = [pscustomobject]@{ Status = (Get-GraphError -ErrorRecord $_).Status; Name = '' } }
        }
        $found = $directoryCache[$uri]
        if ($Row.PrincipalType -eq 'Application') {
            if ($found.Name) { $Row.Principal = $found.Name }
        }
        elseif ($found.Status -eq 200) {
            # SharePoint shows a role under its old name (Company Administrator); the directory's
            # current one (Global Administrator) goes beside it.
            $Row.PrincipalType = 'Directory role'
            $Row.Identifier = $found.Name
            $Row.Notes = 'Every account that holds this directory role.'
        }
        elseif ($found.Status -eq 404) { $Row.PrincipalType = 'Entra group' }
        $Row.Risk = Get-AccessRisk -Row $Row
    }

    function ConvertTo-RowHtml {
        param($Row, [switch]$WithItem)
        $who = "<strong>$(HtmlEnc $Row.Principal)</strong>"
        if ($Row.Identifier -and $Row.Identifier -ne $Row.Principal) { $who += "<div class='sub'>$(HtmlEnc $Row.Identifier)</div>" }
        if ($Row.ViaGroup) { $who += "<div class='via'>in $(HtmlEnc $Row.ViaGroup)</div>" }
        if ($Row.External -and $Row.PrincipalType -in $personTypes) { $who += "<div class='flags'>External</div>" }
        $grant = HtmlEnc $Row.Grant
        if ($Row.SubmittedLink) { $grant += " <span class='tag'>the submitted link</span>" }
        $from = if (-not $Row.Inherited) { 'Set on this item' } elseif ($Row.InheritedFrom) { "Inherited from $($Row.InheritedFrom)" } else { 'Inherited from the site or library' }
        $grant += "<div class='sub'>$(HtmlEnc $from)</div>"
        $access = HtmlEnc $Row.Access
        if ($Row.Expires) { $access += "<div class='sub when'>$(if ($Row.Expired) { 'Expired' } else { 'Expires' }) $($Row.Expires.Substring(0, 10))</div>" }
        $item = if ($WithItem) { "<td>$(HtmlEnc $Row.Item)</td>" } else { '' }
        "<tr>$item<td>$who</td><td>$(HtmlEnc $Row.PrincipalType)</td><td>$grant</td><td>$access</td><td data-v='$($riskRank[$Row.Risk])'><span class='badge r-$($Row.Risk.ToLower())'>$($Row.Risk)</span></td><td class='note-cell'>$(HtmlEnc $Row.Notes)</td></tr>"
    }
    #endregion Helpers
}

process {
    foreach ($entry in $Url) { if ("$entry".Trim()) { $urlList.Add("$entry".Trim()) } }
}

end {
    $targets = @($urlList | Select-Object -Unique)
    if (-not $targets) { throw 'No URL was supplied.' }
    if (($ClientId -or $CertificateThumbprint) -and -not ($ClientId -and $CertificateThumbprint)) { throw 'Signing in as an app needs -ClientId and -CertificateThumbprint together.' }
    $now = Get-Date

    #region Sign-in
    if (-not $TenantId) {
        $derived = @($targets | ForEach-Object { Get-TenantDomainFromUrl -Value $_ } | Select-Object -Unique)
        if (-not $derived) { throw "Could not tell the tenant from '$($targets[0])': its host is not <name>.sharepoint.com. Pass -TenantId." }
        $TenantId = $derived[0]
        if ($derived.Count -gt 1) { Write-Warning "The URLs name $($derived.Count) SharePoint tenants ($($derived -join ', ')). Signing in to $TenantId only; a URL from another tenant will not resolve." }
    }
    $appOnly = [bool]$ClientId
    $connect = @{
        TenantId     = $TenantId
        ContextScope = 'Process'
        NoWelcome    = $true
    }
    if ($appOnly) {
        $connect.ClientId = $ClientId
        $connect.CertificateThumbprint = $CertificateThumbprint
    }
    else {
        $connect.Scopes = @('Sites.Read.All', 'Files.Read.All')
        if ($ExpandGroups) { $connect.Scopes += 'GroupMember.Read.All', 'User.Read.All' }
        # -LoginHint arrived in Microsoft.Graph.Authentication 2.39.0; older builds show the account picker.
        if ($UserPrincipalName -and (Get-Command Connect-MgGraph).Parameters.ContainsKey('LoginHint')) { $connect.LoginHint = $UserPrincipalName }
    }
    try {
        Connect-MgGraph @connect -ErrorAction Stop
    }
    catch {
        # The Windows sign-in broker attaches its prompt to the host's window. An embedded terminal
        # has none, and MSAL reports that as a missing window handle, which does not suggest the fix.
        if (-not $appOnly -and "$_" -match 'window handle') {
            throw "Interactive sign-in needs a console window and this host ($($Host.Name)) has none. Run the script in a PowerShell console window, or sign in as an app with -ClientId and -CertificateThumbprint. ($_)"
        }
        throw "Microsoft Graph sign-in failed: $_"
    }
    $context = Get-MgContext
    # An app's token lists its application permissions here. Without a SharePoint one every call
    # below returns a 403 that does not say why.
    if ($appOnly -and -not (@($context.Scopes) -match '^(Sites|Files)\.')) {
        throw "The app $ClientId holds no SharePoint permission in $TenantId. Grant it the Sites.Read.All application permission with admin consent, wait a few minutes for new tokens to carry it, then run again."
    }
    $signedInAs = if ($appOnly) { "app $($context.AppName) ($($context.ClientId))" } else { "$($context.Account)" }
    Write-Host "Signed in to $TenantId as $signedInAs"
    #endregion Sign-in

    #region Resolve and read
    $select = 'id,name,webUrl,folder,file,lastModifiedDateTime,lastModifiedBy,parentReference,sharepointIds'
    $reports = [System.Collections.Generic.List[object]]::new()
    foreach ($target in $targets) {
        Write-Host "Resolving $target"
        try {
            # One request for the item and for the permission the URL itself represents. No Prefer
            # header, so nothing is redeemed.
            $share = Invoke-MgGraphRequest -Uri "v1.0/shares/$(ConvertTo-ShareToken -Value $target)?`$expand=driveItem(`$select=$select),permission" -OutputType PSObject
        }
        catch {
            $problem = Get-GraphError -ErrorRecord $_
            $why = switch ($problem.Status) {
                404 { ' There is no such sharing link. It was deleted, or the URL is incomplete.' }
                403 { " Graph refused. The link has expired or was removed, or the URL is not an item in this tenant$(if (-not $appOnly) { ", or $signedInAs has no access to the item (an admin role by itself does not give access to content; sign in as an app with -ClientId and -CertificateThumbprint)" })." }
                default { if ($problem.Message -match 'redirect') { ' If the tenant renamed its SharePoint domain, replace the old host name in the URL with the current one.' } }
            }
            Write-Warning "Could not resolve $target.$why Graph said: $("$($problem.Status) $($problem.Code) $($problem.Message)".Trim())"
            continue
        }
        $item = $share.driveItem
        $submitted = $share.permission
        $driveId = "$($item.parentReference.driveId)"
        $siteUrl = "$($item.sharepointIds.siteUrl)".TrimEnd('/')
        # A library's root item is named "root", so it is shown as the library and its site, taken
        # from the last part of each address.
        $name = if ($item.parentReference.path) { "$($item.name)" } else { "$([uri]::UnescapeDataString(([uri]"$($item.webUrl)").Segments[-1]).Trim('/')) (library root, $(($siteUrl -split '/')[-1]))" }
        Write-Host "  $(if ($item.folder) { 'Folder' } else { 'File' }) '$name' at $([uri]::UnescapeDataString("$($item.webUrl)"))"

        $permissions = @((Get-GraphFirst -Uri "v1.0/drives/$driveId/items/$($item.id)/permissions").Items)
        $grants = @($permissions | Where-Object { $_.link.scope -ne 'existingAccess' })
        $sources = @{}
        if ($item.parentReference.path -and @($grants | Where-Object { $null -ne $_.inheritedFrom }).Count) {
            $sources = Get-InheritanceSource -DriveId $driveId -ParentPath $item.parentReference.path
        }
        $rowArgs = @{
            ItemName  = $name
            ItemUrl   = "$($item.webUrl)"
            SiteUrl   = $siteUrl
            Sources   = $sources
            Submitted = $submitted
            Now       = $now
        }
        $rows = @($grants | ForEach-Object { ConvertTo-AccessRow -Permission $_ @rowArgs })

        $childRows = @()
        $childNote = ''
        if ($IncludeChildren -and $item.folder) {
            $children = Get-GraphFirst -Uri "v1.0/drives/$driveId/items/$($item.id)/children?`$select=id,name,webUrl&`$top=200" -Max $MaxChildren
            $onFolder = @($permissions | ForEach-Object id)
            $responses = @(Invoke-GraphBatch -Urls @($children.Items | ForEach-Object { "/drives/$driveId/items/$($_.id)/permissions" }))
            $unread = 0
            for ($i = 0; $i -lt $children.Items.Count; $i++) {
                if ($responses[$i].Status -ne 200) { $unread++; continue }
                # The child's own permissions: not inherited, and not a copy of one the folder holds.
                $own = @($responses[$i].Value | Where-Object { $null -eq $_.inheritedFrom -and $_.link.scope -ne 'existingAccess' -and $onFolder -notcontains $_.id })
                $childArgs = @{
                    ItemName = "$($children.Items[$i].name)"
                    ItemUrl  = "$($children.Items[$i].webUrl)"
                    SiteUrl  = $siteUrl
                    Now      = $now
                }
                $childRows += @($own | ForEach-Object { ConvertTo-AccessRow -Permission $_ @childArgs })
            }
            $childNote = "Checked $($children.Items.Count - $unread) item(s) directly inside the folder$(if ($children.More) { ", the first $MaxChildren of more" })$(if ($unread) { "; $unread could not be read" })."
        }

        foreach ($row in @($rows) + @($childRows)) { Resolve-DirectoryPrincipal -Row $row }
        if ($ExpandGroups) {
            $rows = @(Add-GroupMemberRow -Rows $rows -Max $MaxGroupMembers)
            $childRows = @(Add-GroupMemberRow -Rows $childRows -Max $MaxGroupMembers)
        }

        # Graph gives the full list to an app with Sites.Read.All and to the item's owner. A signed-in
        # user who is named as an owner is the one case a delegated run can confirm.
        $complete = $appOnly -or [bool](@($permissions | Where-Object { $_.roles -contains 'owner' -and "$($_.grantedToV2.siteUser.loginName)" -like "*|$($context.Account)" }).Count)
        if (-not $complete) { Write-Warning "  Could not confirm this list is complete: $signedInAs is not named as an owner of '$name', and Graph returns the full list only to an owner. Sign in as an app (-ClientId, -CertificateThumbprint) to be sure." }

        $submittedAs = if ($submitted.link.scope -and $submitted.link.scope -ne 'existingAccess') { "A sharing link for $(switch ("$($submitted.link.scope)") { 'anonymous' { 'anyone' } 'organization' { 'the organization' } 'users' { 'specific people' } default { $_ } }) ($($submitted.link.type))" }
        else { 'An address, or a link for people with existing access. It grants nothing by itself.' }
        $reports.Add([pscustomobject]@{
                Input       = $target
                Name        = $name
                Item        = $item
                SubmittedAs = $submittedAs
                Complete    = $complete
                Rows        = @($rows | Sort-Object @{ Expression = { $riskRank[$_.Risk] }; Descending = $true }, Principal)
                ChildRows   = @($childRows | Sort-Object Item, @{ Expression = { $riskRank[$_.Risk] }; Descending = $true }, Principal)
                ChildNote   = $childNote
            })
    }
    if (-not $reports.Count) { throw 'None of the URLs resolved, so there is nothing to report.' }
    $all = @($reports | ForEach-Object { $_.Rows + $_.ChildRows } | Sort-Object @{ Expression = { $riskRank[$_.Risk] }; Descending = $true }, Item, Principal)
    #endregion Resolve and read

    #region Report
    $sections = foreach ($report in $reports) {
        $rows = $report.Rows
        $live = @($rows | Where-Object { -not $_.Expired })
        $people = @($live | Where-Object { $_.PrincipalType -in $personTypes } | ForEach-Object Identifier | Select-Object -Unique)
        $external = @($live | Where-Object { $_.External -and $_.PrincipalType -in $personTypes } | ForEach-Object Identifier | Select-Object -Unique)
        $links = @($live | Where-Object { $_.Grant -like 'Link:*' } | ForEach-Object PermissionId | Select-Object -Unique)
        $wide = @($live | Where-Object { $_.PrincipalType -in $audienceTypes })
        $childItems = @($report.ChildRows | ForEach-Object Item | Select-Object -Unique)
        $report | Add-Member -NotePropertyName Summary -NotePropertyValue "$($rows.Count) row(s): $($people.Count) people ($($external.Count) external), $($links.Count) working link(s), $($wide.Count) grant(s) to the whole organization or wider"

        $rowsHtml = if ($rows) { @($rows | ForEach-Object { ConvertTo-RowHtml -Row $_ }) -join "`n" } else { "<tr><td colspan='6' class='empty'>No one but people with existing access.</td></tr>" }
        # A filter box and sortable headers only help once the table is long.
        $long = $rows.Count -ge 15
        $index = $reports.IndexOf($report)
        $modified = ConvertTo-UtcDate -Value $report.Item.lastModifiedDateTime
        $childHtml = if (-not $report.Item.folder) { '' }
        elseif (-not $IncludeChildren) { "<h3>Inside the folder</h3><p class='note'>Not checked. Run with <code>-IncludeChildren</code> to list permissions set on individual items in this folder.</p>" }
        elseif (-not $report.ChildRows) { "<h3>Inside the folder</h3><p class='note'>$(HtmlEnc $report.ChildNote) None has a permission of its own.</p>" }
        else { "<h3>Inside the folder: $($childItems.Count) item(s) with permissions of their own</h3><p class='note'>$(HtmlEnc $report.ChildNote)</p><table class='sortable'><thead><tr><th>Item</th><th>Principal</th><th>Type</th><th>Granted by</th><th>Access</th><th>Risk</th><th>Notes</th></tr></thead><tbody>$(@($report.ChildRows | ForEach-Object { ConvertTo-RowHtml -Row $_ -WithItem }) -join "`n")</tbody></table>" }
        @"
<section class="card">
  <h2>$(HtmlEnc $report.Name)</h2>
  <div class="kv"><span>Submitted</span><code>$(HtmlEnc $report.Input)</code></div>
  <div class="kv"><span>The URL is</span>$(HtmlEnc $report.SubmittedAs)</div>
  <div class="kv"><span>Resolves to</span><code>$(HtmlEnc ([uri]::UnescapeDataString("$($report.Item.webUrl)")))</code></div>
  <div class="kv"><span>Item</span>$(if ($report.Item.folder) { 'Folder' } else { 'File' })$(if ($modified) { ", last modified $($modified.ToLocalTime().ToString('yyyy-MM-dd'))" })$(if ($report.Item.lastModifiedBy.user.displayName) { " by $(HtmlEnc $report.Item.lastModifiedBy.user.displayName)" })</div>
  $(if (-not $report.Complete) { "<div class='banner warn'><strong>This list may be incomplete.</strong> $(HtmlEnc $signedInAs) is not named as an owner of this item, and Microsoft Graph returns the full permission list only to an owner. Run the script as an app (<code>-ClientId</code>, <code>-CertificateThumbprint</code>) to be sure.</div>" })
  <div class="tiles">
    <div class="tile"><div class="num">$($people.Count)</div><div class="lbl">People named</div></div>
    <div class="tile"><div class="num">$($external.Count)</div><div class="lbl">External people</div></div>
    <div class="tile"><div class="num">$($links.Count)</div><div class="lbl">Working links</div></div>
    <div class="tile"><div class="num">$($wide.Count)</div><div class="lbl">Organization or wider</div></div>
    <div class="tile"><div class="num">$(@($rows | Where-Object Expired | ForEach-Object PermissionId | Select-Object -Unique).Count)</div><div class="lbl">Expired links</div></div>
  </div>
  <h3>Who can reach this</h3>
  $(if ($long) { "<input class='tfilter' data-target='tbl$index' type='search' placeholder='Filter...'>" })
  <table id="tbl$index"$(if ($long) { " class='sortable'" })>
    <thead><tr><th>Principal</th><th>Type</th><th>Granted by</th><th>Access</th><th>Risk</th><th>Notes</th></tr></thead>
    <tbody>
$rowsHtml
    </tbody>
  </table>
  $childHtml
</section>
"@
    }
    $critical = @($all | Where-Object { $_.Risk -eq 'Critical' }).Count
    $html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Sharing link access - $(HtmlEnc $reports[0].Name)</title>
<style>
  :root { --ink:#1a1f2b; --sub:#5b6474; --line:#e3e7ee; --card:#ffffff; --bg:#f4f6f9; --accent:#1f4e79; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:'Segoe UI',system-ui,sans-serif; background:var(--bg); color:var(--ink); font-size:14px; }
  header { background:linear-gradient(120deg,#16324f,#1f4e79); color:#fff; padding:28px 36px; }
  header h1 { margin:0 0 6px; font-size:22px; font-weight:600; }
  header .meta { color:#c8d6e5; font-size:13px; }
  main { max-width:1500px; margin:0 auto; padding:24px 36px 60px; }
  code { font-family:Consolas,monospace; background:var(--bg); padding:2px 6px; border-radius:4px; word-break:break-all; font-size:12px; }
  .banner { border-radius:8px; padding:14px 18px; margin:0 0 20px; }
  .banner.warn { background:#fff7ed; border:1px solid #fdba74; border-left:5px solid #ea580c; margin-top:14px; }
  .banner.crit { background:#fef2f2; border:1px solid #fca5a5; border-left:5px solid #b3261e; }
  .banner.info { background:#eff6ff; border:1px solid #93c5fd; border-left:5px solid #1f4e79; }
  .tiles { display:flex; gap:14px; flex-wrap:wrap; margin:16px 0 24px; }
  .tile { background:var(--bg); border:1px solid var(--line); border-radius:10px; padding:12px 18px; min-width:140px; }
  .tile .num { font-size:24px; font-weight:700; }
  .tile .lbl { color:var(--sub); font-size:12px; text-transform:uppercase; letter-spacing:.04em; }
  section.card, section.guide { background:var(--card); border:1px solid var(--line); border-radius:10px; padding:20px 24px 26px; margin:0 0 26px; }
  h2 { font-size:18px; margin:0 0 12px; color:var(--accent); }
  h3 { font-size:15px; margin:26px 0 8px; color:var(--accent); }
  .kv { display:flex; gap:12px; margin:4px 0; font-size:13px; align-items:baseline; }
  .kv span { color:var(--sub); min-width:110px; flex:none; }
  table { width:100%; border-collapse:collapse; background:var(--card); border:1px solid var(--line); }
  th { text-align:left; background:#eef2f7; padding:9px 12px; font-size:12px; text-transform:uppercase; letter-spacing:.03em; color:var(--sub); border-bottom:1px solid var(--line); }
  td { padding:10px 12px; border-bottom:1px solid var(--line); vertical-align:top; }
  tr:last-child td { border-bottom:none; }
  .sub { color:var(--sub); font-size:12px; margin-top:2px; word-break:break-all; }
  .when { white-space:nowrap; }
  .via { color:var(--accent); font-size:12px; margin-top:2px; }
  .flags { margin-top:4px; font-size:12px; color:#9a3412; }
  .tag { display:inline-block; padding:1px 7px; border-radius:4px; font-size:11px; background:#1f4e79; color:#fff; }
  .note-cell { max-width:420px; color:var(--sub); font-size:12px; }
  .note { color:var(--sub); font-size:13px; margin:8px 0; }
  .empty { text-align:center; color:var(--sub); padding:22px; }
  .badge { display:inline-block; padding:2px 9px; border-radius:999px; font-size:12px; font-weight:600; }
  .r-critical { background:#b3261e; color:#fff; }
  .r-high { background:#b45309; color:#fff; }
  .r-medium { background:#fcd34d; color:#402c00; }
  .r-low, .r-info { background:#dbeafe; color:#1e3a5f; }
  table.sortable thead th { cursor:pointer; user-select:none; white-space:nowrap; }
  table.sortable thead th:hover { background:#e2e9f2; }
  th.s-asc::after { content:' \25B2'; font-size:9px; }
  th.s-desc::after { content:' \25BC'; font-size:9px; }
  .tfilter { margin:0 0 8px; padding:7px 12px; border:1px solid var(--line); border-radius:8px; width:300px; font:inherit; font-size:13px; }
  section.guide li { margin:7px 0; }
</style>
</head>
<body>
<header>
  <h1>Sharing Link Access Report</h1>
  <div class="meta">$(HtmlEnc $TenantId) &middot; $($reports.Count) item(s) &middot; Generated $($now.ToString('yyyy-MM-dd HH:mm')) &middot; Signed in as $(HtmlEnc $signedInAs) &middot; Read-only</div>
</header>
<main>
<div class="banner $(if ($critical) { 'crit' } else { 'info' })">
  $(if ($critical) { "<strong>$critical critical grant(s).</strong> " })Each URL was resolved through Microsoft Graph and was not opened or redeemed, so running this report added no one to any permission list.
</div>
$($sections -join "`n")
<section class="guide">
<h2>How to read this</h2>
<ul>
  <li><strong>Risk</strong> follows the size of the audience, then edit rights. Critical: a working Anyone link, or edit rights for everyone in the tenant. High: view rights for everyone in the tenant, an organization-wide link with edit rights, or an external person with edit rights. Medium: an organization-wide link with view rights, an external person with view rights, or a group with edit rights. Low: a group with view rights, a directory role, or an application. Info: a named member of the tenant, or an expired link.</li>
  <li>An <strong>organization-wide link</strong> works for any account in the tenant that has the URL. It gets one row for that audience and one for each person Graph lists on the link.</li>
  <li>An <strong>expired link</strong> stays on the item until someone removes it, and no longer works. Expiry dates are UTC, as in the CSV.</li>
  <li><strong>Granted by</strong> says whether a permission is a direct grant or comes from a sharing link, and whether it is set on this item or inherited from a folder above it. An inherited permission is removed where it was set.</li>
  <li>Graph does not list the members of a <strong>SharePoint group</strong>, so each one is a single row. Entra groups are listed with their members when the script runs with <code>-ExpandGroups</code>.</li>
  <li>This is who <strong>can</strong> open the item. Who did open it is in the audit log.</li>
</ul>
</section>
</main>
<script>
(function () {
  function cellVal(row, idx) {
    var cell = row.cells[idx];
    if (!cell) { return ''; }
    if (cell.hasAttribute('data-v')) { return parseFloat(cell.getAttribute('data-v')); }
    return cell.textContent.trim().toLowerCase();
  }
  document.querySelectorAll('table.sortable thead th').forEach(function (th) {
    th.addEventListener('click', function () {
      var table = th.closest('table');
      var tbody = table.tBodies[0];
      var idx = Array.prototype.indexOf.call(th.parentNode.children, th);
      var dir = th.dataset.dir === 'desc' ? 'asc' : 'desc';
      table.querySelectorAll('thead th').forEach(function (h) { delete h.dataset.dir; h.classList.remove('s-asc', 's-desc'); });
      th.dataset.dir = dir;
      th.classList.add(dir === 'asc' ? 's-asc' : 's-desc');
      var rows = Array.prototype.slice.call(tbody.rows);
      rows.sort(function (a, b) {
        var va = cellVal(a, idx), vb = cellVal(b, idx);
        if (typeof va === 'number' && typeof vb === 'number') { return dir === 'asc' ? va - vb : vb - va; }
        return dir === 'asc' ? String(va).localeCompare(String(vb)) : String(vb).localeCompare(String(va));
      });
      rows.forEach(function (r) { tbody.appendChild(r); });
    });
  });
  document.querySelectorAll('input.tfilter').forEach(function (inp) {
    inp.addEventListener('input', function () {
      var q = inp.value.toLowerCase();
      Array.prototype.forEach.call(document.getElementById(inp.dataset.target).tBodies[0].rows, function (r) {
        r.style.display = r.textContent.toLowerCase().indexOf(q) === -1 ? 'none' : '';
      });
    });
  });
})();
</script>
</body>
</html>
"@

    $OutputFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)
    $null = [System.IO.Directory]::CreateDirectory($OutputFolder)
    $safeName = "$($reports[0].Name)" -replace '[^A-Za-z0-9]+', ''
    if (-not $safeName) { $safeName = 'item' }
    if ($reports.Count -gt 1) { $safeName += "-plus$($reports.Count - 1)" }
    $basePath = Join-Path $OutputFolder "SharingLinkAccess_${safeName}_$($now.ToString('yyyyMMdd_HHmmss'))"
    [System.IO.File]::WriteAllText("$basePath.html", $html, [System.Text.UTF8Encoding]::new($true))
    if ($all) {
        # Windows PowerShell adds a type header unless told not to, and PowerShell 7 warns about that
        # switch. Each edition also names UTF-8 with the byte-order mark Excel needs differently.
        $csv = @{ LiteralPath = "$basePath.csv"; Encoding = 'utf8BOM' }
        if ($PSVersionTable.PSVersion.Major -lt 6) { $csv.Encoding = 'UTF8'; $csv.NoTypeInformation = $true }
        $all | Export-Csv @csv
    }
    #endregion Report

    #region Console
    # The usual case is one link and a handful of principals, so the console answers the question
    # by itself and the report is the record.
    foreach ($report in $reports) {
        Write-Host ''
        Write-Host "$($report.Name): who can reach this" -ForegroundColor Cyan
        Write-Host "  The URL is: $($report.SubmittedAs)"
        # An expired link would otherwise read as live access in a table that has no expiry column.
        $columns = @('Risk', @{ Name = 'Access'; Expression = { "$($_.Access)$(if ($_.Expired) { ' (expired)' })" } }, 'Principal', 'PrincipalType', 'Grant')
        if ($report.Rows | Where-Object ViaGroup) { $columns += 'ViaGroup' }
        if ($report.Rows) {
            $table = ($report.Rows | Select-Object -First 40 | Format-Table -Property $columns -AutoSize | Out-String -Width 220).Trim()
            foreach ($line in $table -split "`r?`n") { Write-Host "  $line" }
            if ($report.Rows.Count -gt 40) { Write-Host "  ... and $($report.Rows.Count - 40) more row(s) in the report." }
        }
        Write-Host "  $($report.Summary)"
        if ($report.ChildNote) { Write-Host "  $($report.ChildNote) Items with permissions of their own: $(@($report.ChildRows | ForEach-Object Item | Select-Object -Unique).Count)." }
    }
    Write-Host ''
    Write-Host "Report saved to: $basePath.html" -ForegroundColor Green
    if ($all) { Write-Host "Rows saved to:   $basePath.csv" -ForegroundColor Green }

    if ($GridView) {
        if (Get-Command Out-GridView -ErrorAction SilentlyContinue) { $all | Out-GridView -Title "Sharing link access: $($all.Count) row(s) across $($reports.Count) item(s)" }
        else { Write-Warning 'Out-GridView is not available on this platform.' }
    }
    if (-not $NoOpen) { Invoke-Item -LiteralPath "$basePath.html" }
    #endregion Console

    $all
}
