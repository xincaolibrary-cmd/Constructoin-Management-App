param(
    [int]$LookbackDays = 14,
    [switch]$Force
)

$ErrorActionPreference = "Stop"

$Today = Get-Date
$LogPath = Join-Path $PSScriptRoot "daily-email-action-reminder.log"
$HtmlPath = Join-Path $PSScriptRoot "project-delivery-todo.html"
$EmailLinkFolder = Join-Path $PSScriptRoot "project-delivery-email-links"
$EmailPreviewFolder = Join-Path $PSScriptRoot "project-delivery-email-previews"

function Write-ReminderLog {
    param([string]$Message)
    Add-Content -LiteralPath $LogPath -Value ("{0} {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss zzz"), $Message)
}

function HtmlEncode {
    param([AllowNull()][string]$Text)
    if ($null -eq $Text) { return "" }
    return [System.Net.WebUtility]::HtmlEncode($Text)
}

function ShortText {
    param([AllowNull()][string]$Text, [int]$Max = 260)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $clean = ($Text -replace "\s+", " ").Trim()
    if ($clean.Length -le $Max) { return $clean }
    return $clean.Substring(0, $Max - 3) + "..."
}

function Get-LocalOutlookLink {
    param($MailItem)
    try {
        if ([string]::IsNullOrWhiteSpace($MailItem.EntryID)) { return "" }
        return "outlook:$($MailItem.EntryID)"
    } catch {
        return ""
    }
}

function Get-Sha256Hex {
    param([string]$Text)
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Text)
    $hash = [System.Security.Cryptography.SHA256]::Create().ComputeHash($bytes)
    return (($hash | ForEach-Object { $_.ToString("x2") }) -join "")
}

function Get-FileUri {
    param([string]$Path)
    return ([System.Uri]$Path).AbsoluteUri
}

function Save-MailMessageLink {
    param($MailItem, [string]$ItemId)
    try {
        if (-not (Test-Path -LiteralPath $EmailLinkFolder)) {
            New-Item -ItemType Directory -Path $EmailLinkFolder | Out-Null
        }
        $hash = Get-Sha256Hex $ItemId
        $path = Join-Path $EmailLinkFolder "$hash.msg"
        if (-not (Test-Path -LiteralPath $path)) {
            $MailItem.SaveAs($path, 3)
        }
        return Get-FileUri $path
    } catch {
        return Get-LocalOutlookLink $MailItem
    }
}

function Save-MailPreviewPage {
    param($MailItem, [string]$ItemId, [string]$MsgFileUri)
    try {
        if (-not (Test-Path -LiteralPath $EmailPreviewFolder)) {
            New-Item -ItemType Directory -Path $EmailPreviewFolder | Out-Null
        }
        $hash = Get-Sha256Hex $ItemId
        $path = Join-Path $EmailPreviewFolder "$hash.html"
        $subject = HtmlEncode ([string]$MailItem.Subject)
        $sender = HtmlEncode ([string]$MailItem.SenderName)
        $to = HtmlEncode ([string]$MailItem.To)
        $cc = HtmlEncode ([string]$MailItem.CC)
        $received = ""
        try { $received = HtmlEncode ($MailItem.ReceivedTime.ToString("yyyy-MM-dd HH:mm")) } catch {}
        $bodyHtml = [string]$MailItem.HTMLBody
        if ([string]::IsNullOrWhiteSpace($bodyHtml)) {
            $bodyHtml = "<pre>" + (HtmlEncode ([string]$MailItem.Body)) + "</pre>"
        }
        $msgLink = ""
        if (-not [string]::IsNullOrWhiteSpace($MsgFileUri)) {
            $safeMsg = HtmlEncode $MsgFileUri
            $msgLink = "<a href='$safeMsg' target='_blank' rel='noopener'>Open saved .msg in Outlook</a>"
        }
        $preview = @"
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>$subject</title>
  <style>
    body { margin: 0; font-family: Arial, sans-serif; color: #1f2328; background: #fff; }
    header { padding: 16px 20px; border-bottom: 1px solid #d0d7de; background: #f6f8fa; }
    h1 { margin: 0 0 10px; font-size: 20px; }
    .meta { display: grid; gap: 4px; font-size: 13px; color: #57606a; }
    .actions { margin-top: 10px; }
    .body { padding: 20px; }
    a { color: #0969da; }
    img { max-width: 100%; height: auto; }
    table { max-width: 100%; }
  </style>
</head>
<body>
  <header>
    <h1>$subject</h1>
    <div class="meta">
      <div><b>From:</b> $sender</div>
      <div><b>To:</b> $to</div>
      <div><b>CC:</b> $cc</div>
      <div><b>Received:</b> $received</div>
    </div>
    <div class="actions">$msgLink</div>
  </header>
  <main class="body">
    $bodyHtml
  </main>
</body>
</html>
"@
        Set-Content -LiteralPath $path -Value $preview -Encoding UTF8
        return Get-FileUri $path
    } catch {
        return $MsgFileUri
    }
}

function Get-ItemId {
    param($MailItem)
    try {
        if (-not [string]::IsNullOrWhiteSpace($MailItem.EntryID)) { return [string]$MailItem.EntryID }
    } catch {}
    $fallback = "{0}|{1}|{2}" -f $MailItem.Subject, $MailItem.SenderName, $MailItem.CreationTime
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($fallback)
    $hash = [System.Security.Cryptography.SHA256]::Create().ComputeHash($bytes)
    return [Convert]::ToBase64String($hash)
}

function Test-MailIsFlagged {
    param($MailItem)
    try {
        # Outlook OlFlagStatus: 0 = no flag, 1 = completed, 2 = marked/flagged.
        if ($MailItem.FlagStatus -eq 2) { return $true }
        if (-not [string]::IsNullOrWhiteSpace([string]$MailItem.FlagRequest)) { return $true }
    } catch {}
    return $false
}

function Add-MailFolderRecursive {
    param(
        [System.Collections.Generic.List[object]]$List,
        $Folder,
        [string]$NamePrefix,
        [string]$TimeField
    )
    $folderName = if ([string]::IsNullOrWhiteSpace($NamePrefix)) { [string]$Folder.Name } else { "$NamePrefix/$($Folder.Name)" }
    $List.Add([pscustomobject]@{
        Name = $folderName
        Folder = $Folder
        TimeField = $TimeField
    })

    foreach ($child in $Folder.Folders) {
        Add-MailFolderRecursive $List $child $folderName $TimeField
    }
}

function Get-ProjectName {
    param([string]$Text)
    $patterns = @(
        "Willavale",
        "Blue Grass|Bluegrass",
        "Forest Glen",
        "Wunghnu",
        "BESS",
        "Solar Farm",
        "El Molino",
        "Contessa",
        "Bell Solar",
        "Rosebud",
        "Goulburn",
        "Aconex",
        "Alfresco|ALFRESCO",
        "Tesla|Enerven"
    )
    foreach ($pattern in $patterns) {
        if ($Text -match $pattern) {
            $value = $Matches[0]
            if ($value -match "Bluegrass") { return "Blue Grass" }
            if ($value -match "Alfresco") { return "ALFRESCO" }
            return $value
        }
    }
    return "Unassigned"
}

function Get-Priority {
    param([string]$Text)
    $lower = $Text.ToLowerInvariant()
    if ($lower -match "safety|incident|high-potential|hpi|fire|thermal|environmental breach|major quality|regulatory|non-compliance|grid connection|cod delay|critical commissioning") {
        return @{ Rank = 1; Label = "Priority 1 - Safety and Major Project Risks"; Urgency = "Critical"; Reason = "Safety, compliance, grid, COD, quality, or commissioning risk detected." }
    }
    if ($lower -match "variation|eot|extension of time|liquidated damages|\\bld\\b|contract dispute|payment claim|budget overrun|insurance|warranty|procurement cost") {
        return @{ Rank = 2; Label = "Priority 2 - Commercial Exposure"; Urgency = "High"; Reason = "Commercial exposure keyword detected." }
    }
    if ($lower -match "please approve|please confirm|decision required|awaiting client response|for your review and approval|can you advise|please provide direction|approval|confirm|advise|direction") {
        return @{ Rank = 3; Label = "Priority 3 - Decisions Required by Me"; Urgency = "High"; Reason = "Approval, confirmation, direction, or client decision appears required." }
    }
    if ($lower -match "late deliverable|missed milestone|poor resourcing|overdue|quality concern|procurement delay|engineering delay|commissioning delay|delay|behind schedule") {
        return @{ Rank = 4; Label = "Priority 4 - Contractor Performance Issues"; Urgency = "Medium"; Reason = "Delay, quality, resourcing, or contractor performance issue detected." }
    }
    if ($lower -match "meeting|workshop|progress meeting|site coordination|interface meeting|close-out meeting|teams meeting|invitation") {
        return @{ Rank = 5; Label = "Priority 5 - Meetings and Coordination"; Urgency = "Medium"; Reason = "Meeting, workshop, coordination, or close-out activity detected." }
    }
    if ($lower -match "drawing|report|datasheet|test record|inspection report|fat|sat|document|technical submission|weekly report|monthly report") {
        return @{ Rank = 6; Label = "Priority 6 - Technical Information Only"; Urgency = "Low"; Reason = "Technical document or information-only item detected." }
    }
    if ($lower -match "marketing|newsletter|promotion|survey|feedback|generic announcement|unsubscribe") {
        return @{ Rank = 7; Label = "Priority 7 - Noise"; Urgency = "Low"; Reason = "Low-value or non-project email detected." }
    }
    return @{ Rank = 6; Label = "Priority 6 - Technical Information Only"; Urgency = "Low"; Reason = "No explicit action keyword detected; treated as information unless reviewed." }
}

function Get-ActionType {
    param([string]$Text, [string]$FolderName)
    $lower = $Text.ToLowerInvariant()
    if ($lower -match "please approve|approval|for your review and approval") { return "Approve" }
    if ($lower -match "please confirm|confirm|decision required") { return "Confirm" }
    if ($lower -match "review|advise|provide direction|can you advise") { return "Review / advise" }
    if ($lower -match "respond|reply|awaiting client response") { return "Respond" }
    if ($FolderName -eq "Sent" -and $lower -match "please|could you|can you|provide|send|share|update|reschedule|resolve") { return "Follow up" }
    if ($lower -match "meeting|workshop|invitation|teams meeting") { return "Attend / coordinate" }
    if ($lower -match "report|drawing|datasheet|inspection|technical submission|document") { return "File / review info" }
    if ($lower -match "marketing|newsletter|promotion|survey|feedback") { return "Ignore / low value" }
    return "Review"
}

function Get-DueDate {
    param([string]$Text)
    $patterns = @(
        "due (today|tomorrow|this week)",
        "by ([A-Za-z]+day)",
        "by (\\d{1,2}[/-]\\d{1,2}[/-]\\d{2,4})",
        "by (\\d{1,2} [A-Za-z]+ \\d{4})",
        "before (\\d{1,2} [A-Za-z]+ \\d{4})",
        "no later than ([^.\\r\\n,;]+)"
    )
    foreach ($pattern in $patterns) {
        if ($Text -match $pattern) { return $Matches[1] }
    }
    return "Not stated"
}

function New-TriageItem {
    param($MailItem, [string]$FolderName, [datetime]$Time)
    $subjectText = [string]$MailItem.Subject
    $body = [string]$MailItem.Body
    $preview = ShortText $body 320
    $combined = (($subjectText + " " + $preview) -replace "\s+", " ").Trim()
    $priority = Get-Priority $combined
    $actionType = Get-ActionType $combined $FolderName
    $sender = if ($FolderName -eq "Sent") { "Xin Cao" } else { [string]$MailItem.SenderName }
    $to = ShortText ([string]$MailItem.To) 140
    $project = Get-ProjectName $combined
    $due = Get-DueDate $combined
    $source = "{0}; {1}; {2}" -f $sender, $subjectText, $Time.ToString("yyyy-MM-dd HH:mm")
    $itemId = Get-ItemId $MailItem
    $msgLink = Save-MailMessageLink $MailItem $itemId
    $emailLink = Save-MailPreviewPage $MailItem $itemId $msgLink

    $requiredAction = switch ($actionType) {
        "Approve" { "Review and approve, reject, or request changes." }
        "Confirm" { "Confirm position or requested details." }
        "Review / advise" { "Review the email and provide direction or advice." }
        "Respond" { "Prepare and send a response." }
        "Follow up" { "Follow up with the recipient if no response has been received." }
        "Attend / coordinate" { "Attend, forward, or coordinate as required." }
        "File / review info" { "File for project record and review if relevant." }
        "Ignore / low value" { "No action unless you want to review manually." }
        default { "Review and decide next action." }
    }

    [pscustomobject]@{
        ItemId = $itemId
        Subject = ShortText $subjectText 180
        Sender = $sender
        From = $sender
        To = $to
        Project = $project
        PriorityRank = [int]$priority.Rank
        Priority = [string]$priority.Label
        Urgency = [string]$priority.Urgency
        Reason = [string]$priority.Reason
        ActionType = $actionType
        RequiredAction = $requiredAction
        DueDate = $due
        SuggestedResponse = if ($priority.Rank -le 3) { "Acknowledge receipt and provide decision, confirmation, or next-step timing." } else { "No response required unless the item affects delivery, cost, safety, or schedule." }
        SourceEmail = $source
        OriginalEmailLink = $emailLink
        OutlookMessageLink = $msgLink
        Evidence = $preview
        ReceivedOrSent = $Time.ToString("yyyy-MM-dd HH:mm")
        Folder = $FolderName
    }
}

function ConvertTo-EmailTableHtml {
    param([object[]]$Rows)
    if ($Rows.Count -eq 0) { return "<p>No actionable project delivery items found.</p>" }
    $html = "<table border='1' cellpadding='5' cellspacing='0' style='border-collapse:collapse;font-family:Arial,sans-serif;font-size:9pt;'>"
    $html += "<tr style='background:#f2f2f2;'><th>Priority</th><th>Urgency</th><th>Project</th><th>Subject</th><th>From</th><th>To</th><th>Action</th><th>Due</th><th>Original email</th><th>Reason</th></tr>"
    foreach ($row in $Rows) {
        $linkHtml = "Link unavailable"
        if (-not [string]::IsNullOrWhiteSpace($row.OriginalEmailLink)) {
            $safeLink = HtmlEncode $row.OriginalEmailLink
            $linkHtml = "<a href='$safeLink' target='_blank' rel='noopener'>Open</a>"
        }
        $html += "<tr>"
        $html += "<td>$(HtmlEncode $row.Priority)</td>"
        $html += "<td>$(HtmlEncode $row.Urgency)</td>"
        $html += "<td>$(HtmlEncode $row.Project)</td>"
        $html += "<td>$(HtmlEncode $row.Subject)</td>"
        $html += "<td>$(HtmlEncode $row.From)</td>"
        $html += "<td>$(HtmlEncode $row.To)</td>"
        $html += "<td>$(HtmlEncode $row.RequiredAction)</td>"
        $html += "<td>$(HtmlEncode $row.DueDate)</td>"
        $html += "<td>$linkHtml</td>"
        $html += "<td>$(HtmlEncode $row.Reason)</td>"
        $html += "</tr>"
    }
    $html += "</table>"
    return $html
}

function Write-TodoHtml {
    param([object[]]$Rows, [string]$ScanWindow, [string]$Path)
    $json = @($Rows) | ConvertTo-Json -Depth 5 -Compress
    if ([string]::IsNullOrWhiteSpace($json)) { $json = "[]" }

    $template = @'
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Daily To-Do List</title>
  <style>
    :root { color-scheme: light; --border:#d0d7de; --muted:#57606a; --bg:#f6f8fa; --text:#1f2328; --accent:#0969da; }
    * { box-sizing: border-box; }
    body { margin: 0; font-family: Arial, sans-serif; color: var(--text); background: white; }
    header { padding: 18px 22px; border-bottom: 1px solid var(--border); background: var(--bg); }
    h1 { margin: 0 0 6px; font-size: 22px; }
    .meta { color: var(--muted); font-size: 13px; }
    main { padding: 18px 22px 28px; }
    .filters { display: grid; grid-template-columns: repeat(6, minmax(150px, 1fr)); gap: 10px; margin-bottom: 14px; align-items: end; }
    label { display: grid; gap: 4px; font-size: 12px; font-weight: 700; color: #3b434b; }
    select, input { min-height: 34px; border: 1px solid var(--border); border-radius: 6px; padding: 6px 8px; background: white; font-size: 13px; }
    .status-select, .priority-select, .urgency-select { min-width: 108px; width: 100%; font-size: 12px; font-weight: 700; }
    .project-input { width: 100%; min-height: 30px; border: 1px solid var(--border); border-radius: 6px; padding: 5px 7px; font-size: 12px; }
    .priority-select.priority-1, .badge-priority-1 { background: rgb(238, 0, 0); border-color: rgb(238, 0, 0); color: #fff; }
    .priority-select.priority-2, .badge-priority-2 { background: rgb(219, 43, 23); border-color: rgb(219, 43, 23); color: #fff; }
    .priority-select.priority-3, .badge-priority-3 { background: rgb(199, 86, 46); border-color: rgb(199, 86, 46); color: #fff; }
    .priority-select.priority-4, .badge-priority-4 { background: rgb(180, 130, 70); border-color: rgb(180, 130, 70); color: #111; }
    .priority-select.priority-5, .badge-priority-5 { background: rgb(160, 173, 93); border-color: rgb(160, 173, 93); color: #111; }
    .priority-select.priority-6, .badge-priority-6 { background: rgb(141, 216, 116); border-color: rgb(141, 216, 116); color: #111; }
    .priority-select.priority-7, .badge-priority-7 { background: #e7f6e2; border-color: rgb(141, 216, 116); color: #1f4d1d; }
    .urgency-select.urgency-critical, .badge-urgency-critical { background: #ffebe9; border-color: #cf222e; color: #82071e; }
    .urgency-select.urgency-high, .badge-urgency-high { background: #fff1cc; border-color: #bf8700; color: #7d4e00; }
    .urgency-select.urgency-medium, .badge-urgency-medium { background: #ddf4ff; border-color: #0969da; color: #0550ae; }
    .urgency-select.urgency-low, .badge-urgency-low { background: #dafbe1; border-color: #1a7f37; color: #116329; }
    .action-from-me { background: #fff1cc; border-left: 4px solid #bf8700; font-weight: 700; }
    .action-from-me::before { content: "Xin action: "; color: #7d4e00; }
    .summary { display: flex; gap: 8px; flex-wrap: wrap; margin: 10px 0 14px; }
    .pill { border: 1px solid var(--border); border-radius: 999px; padding: 5px 9px; font-size: 12px; background: #fff; }
    .table-wrap { width: 100%; overflow-x: auto; border: 1px solid var(--border); }
    table { width: 100%; min-width: 1520px; border-collapse: collapse; table-layout: fixed; font-size: 12px; }
    th, td { border: 1px solid var(--border); padding: 7px; vertical-align: top; overflow-wrap: anywhere; }
    th { position: sticky; top: 0; background: #f2f4f7; z-index: 1; text-align: left; }
    tr[data-rank="1"] { background: #fff1f0; }
    tr[data-rank="2"] { background: #fff8e6; }
    tr[data-rank="3"] { background: #eef6ff; }
    .priority { font-weight: 700; }
    .empty { padding: 28px; text-align: center; color: var(--muted); border: 1px dashed var(--border); display: none; }
    a { color: var(--accent); }
    @media (max-width: 1100px) { .filters { grid-template-columns: repeat(2, minmax(150px, 1fr)); } table { font-size: 12px; } }
  </style>
</head>
<body>
  <header>
    <h1>Daily To-Do List</h1>
    <div class="meta">Generated: __GENERATED__ | Scan window: __SCAN_WINDOW__</div>
  </header>
  <main>
    <section class="filters" aria-label="Filters">
      <label>Action<select id="actionFilter"><option value="">All actions</option></select></label>
      <label>Priority<select id="priorityFilter"><option value="">All priorities</option></select></label>
      <label>Project<select id="projectFilter"><option value="">All projects</option></select></label>
      <label>From<select id="fromFilter"><option value="">All senders</option></select></label>
      <label>To<select id="toFilter"><option value="">All recipients</option></select></label>
      <label>Due by<select id="dueFilter"><option value="">All due dates</option></select></label>
      <label>Status<select id="statusFilter"><option value="__active">Active only</option><option value="">All statuses</option><option value="Not started">Not started</option><option value="In Progress">In Progress</option><option value="On Hold">On Hold</option><option value="Completed">Completed</option></select></label>
      <label>Urgency<select id="urgencyFilter"><option value="">All urgency</option></select></label>
      <label>Search<input id="searchFilter" type="search" placeholder="Subject, reason, evidence"></label>
    </section>
    <section class="summary" id="summary"></section>
    <div class="empty" id="empty">No items match the selected filters.</div>
    <div class="table-wrap">
    <table aria-label="Project delivery to-do list">
      <thead>
        <tr>
          <th style="width:120px;">Status</th>
          <th style="width:185px;">Priority</th>
          <th style="width:105px;">Urgency</th>
          <th style="width:135px;">Project</th>
          <th style="width:120px;">Date</th>
          <th style="width:220px;">Subject</th>
          <th style="width:130px;">From</th>
          <th style="width:150px;">To</th>
          <th style="width:165px;">Action</th>
          <th style="width:400px;">Reason / evidence</th>
          <th style="width:85px;">Email</th>
        </tr>
      </thead>
      <tbody id="todoBody"></tbody>
    </table>
    </div>
  </main>
  <script>
    const rows = __ROWS_JSON__;
    const oldCompletedStorageKey = "projectDeliveryInboxTodo.completedItemIds.v1";
    const statusStorageKey = "projectDeliveryInboxTodo.itemStatus.v1";
    const priorityStorageKey = "projectDeliveryInboxTodo.itemPriority.v1";
    const urgencyStorageKey = "projectDeliveryInboxTodo.itemUrgency.v1";
    const projectStorageKey = "projectDeliveryInboxTodo.itemProject.v1";
    const statusOptions = ["Not started", "In Progress", "On Hold", "Completed"];
    const priorityOptions = [
      "Priority 1 - Safety and Major Project Risks",
      "Priority 2 - Commercial Exposure",
      "Priority 3 - Decisions Required by Me",
      "Priority 4 - Contractor Performance Issues",
      "Priority 5 - Meetings and Coordination",
      "Priority 6 - Technical Information Only",
      "Priority 7 - Noise"
    ];
    const urgencyOptions = ["Critical", "High", "Medium", "Low"];
    const statusMap = JSON.parse(localStorage.getItem(statusStorageKey) || "{}");
    const priorityMap = JSON.parse(localStorage.getItem(priorityStorageKey) || "{}");
    const urgencyMap = JSON.parse(localStorage.getItem(urgencyStorageKey) || "{}");
    const projectMap = JSON.parse(localStorage.getItem(projectStorageKey) || "{}");
    for (const id of JSON.parse(localStorage.getItem(oldCompletedStorageKey) || "[]")) {
      if (!statusMap[id]) statusMap[id] = "Completed";
    }
    localStorage.setItem(statusStorageKey, JSON.stringify(statusMap));
    const filterIds = ["actionFilter","priorityFilter","projectFilter","fromFilter","toFilter","dueFilter","urgencyFilter"];
    const keys = {
      actionFilter: "ActionType",
      priorityFilter: "Priority",
      projectFilter: "Project",
      fromFilter: "From",
      toFilter: "To",
      dueFilter: "DueDate",
      urgencyFilter: "Urgency"
    };

    function text(value) { return value == null ? "" : String(value); }
    function escapeHtml(value) {
      return text(value).replace(/[&<>"']/g, c => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" }[c]));
    }
    function uniqueValues(key) {
      if (key === "Project") {
        return [...new Set(rows.map(r => getProject(r)).filter(Boolean))].sort((a,b) => a.localeCompare(b));
      }
      return [...new Set(rows.map(r => text(r[key])).filter(Boolean))].sort((a,b) => a.localeCompare(b));
    }
    function getStatus(row) {
      return statusMap[text(row.ItemId)] || "Not started";
    }
    function getPriority(row) {
      return priorityMap[text(row.ItemId)] || row.Priority || priorityOptions[5];
    }
    function getPriorityRank(row) {
      const match = getPriority(row).match(/Priority\s+(\d+)/);
      return match ? Number(match[1]) : Number(row.PriorityRank || 99);
    }
    function getUrgency(row) {
      return urgencyMap[text(row.ItemId)] || row.Urgency || "Low";
    }
    function getProject(row) {
      return projectMap[text(row.ItemId)] || row.Project || "Unassigned";
    }
    function slug(value) {
      return text(value).toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");
    }
    function saveStatus(itemId, value) {
      statusMap[itemId] = value;
      localStorage.setItem(statusStorageKey, JSON.stringify(statusMap));
    }
    function savePriority(itemId, value) {
      priorityMap[itemId] = value;
      localStorage.setItem(priorityStorageKey, JSON.stringify(priorityMap));
    }
    function saveUrgency(itemId, value) {
      urgencyMap[itemId] = value;
      localStorage.setItem(urgencyStorageKey, JSON.stringify(urgencyMap));
    }
    function saveProject(itemId, value) {
      if (value.trim()) {
        projectMap[itemId] = value.trim();
      } else {
        delete projectMap[itemId];
      }
      localStorage.setItem(projectStorageKey, JSON.stringify(projectMap));
    }
    function isActionFromMe(row) {
      const content = [row.Subject, row.Evidence, row.SourceEmail].map(text).join(" ").toLowerCase();
      const directlyMentionsXin =
        /\bhi\s+xin\b/.test(content) ||
        /\bhello\s+xin\b/.test(content) ||
        /\bdear\s+xin\b/.test(content) ||
        /\b@?xin\s+cao\b/.test(content) ||
        /mailto:xin\.cao@x-elio\.com/.test(content);
      const requestsAction =
        /please\s+(approve|confirm|review|advise|provide|send|share|check|complete|respond|reply|download|let me know)/.test(content) ||
        /\b(can|could|would)\s+you\s+(please\s+)?(approve|confirm|review|advise|provide|send|share|check|complete|respond|reply|download|let me know)/.test(content) ||
        /\b(action|required|decision required|awaiting client response|for your review and approval)\b/.test(content);
      return directlyMentionsXin && requestsAction;
    }
    function populateFilters() {
      for (const id of filterIds) {
        const select = document.getElementById(id);
        const values = id === "priorityFilter" ? priorityOptions : id === "urgencyFilter" ? urgencyOptions : uniqueValues(keys[id]);
        for (const value of values) {
          const option = document.createElement("option");
          option.value = value;
          option.textContent = value;
          select.appendChild(option);
        }
        select.addEventListener("change", render);
      }
      document.getElementById("searchFilter").addEventListener("input", render);
      document.getElementById("statusFilter").addEventListener("change", render);
    }
    function rowMatches(row) {
      const statusFilter = document.getElementById("statusFilter").value;
      const status = getStatus(row);
      if (statusFilter === "__active" && status === "Completed") return false;
      if (statusFilter && statusFilter !== "__active" && status !== statusFilter) return false;
      for (const id of filterIds) {
        const selected = document.getElementById(id).value;
        const value = id === "priorityFilter" ? getPriority(row) : id === "urgencyFilter" ? getUrgency(row) : id === "projectFilter" ? getProject(row) : text(row[keys[id]]);
        if (selected && value !== selected) return false;
      }
      const q = document.getElementById("searchFilter").value.trim().toLowerCase();
      if (!q) return true;
      return [row.Subject, row.Reason, row.RequiredAction, row.Evidence, row.SourceEmail].some(v => text(v).toLowerCase().includes(q));
    }
    function renderSummary(filtered) {
      const counts = {};
      for (const row of filtered) {
        const urgency = getUrgency(row);
        counts[urgency] = (counts[urgency] || 0) + 1;
      }
      const completedCount = rows.filter(row => getStatus(row) === "Completed").length;
      const activeCount = rows.length - completedCount;
      const summary = document.getElementById("summary");
      summary.innerHTML = "";
      const total = document.createElement("span");
      total.className = "pill";
      total.textContent = `${filtered.length} visible / ${activeCount} active / ${completedCount} completed`;
      summary.appendChild(total);
      for (const label of ["Critical","High","Medium","Low"]) {
        const pill = document.createElement("span");
        pill.className = "pill";
        pill.textContent = `${label}: ${counts[label] || 0}`;
        summary.appendChild(pill);
      }
    }
    function render() {
      const filtered = rows.filter(rowMatches).sort((a,b) => (getPriorityRank(a) - getPriorityRank(b)) || text(a.ReceivedOrSent).localeCompare(text(b.ReceivedOrSent)));
      const body = document.getElementById("todoBody");
      body.innerHTML = filtered.map(row => {
        const link = row.OriginalEmailLink ? `<a href="${escapeHtml(row.OriginalEmailLink)}" target="_blank" rel="noopener">Open</a>` : "Unavailable";
        const status = getStatus(row);
        const priority = getPriority(row);
        const urgency = getUrgency(row);
        const project = getProject(row);
        const statusSelect = `<select class="status-select" data-status-id="${escapeHtml(row.ItemId)}">${statusOptions.map(option => `<option value="${escapeHtml(option)}"${option === status ? " selected" : ""}>${escapeHtml(option)}</option>`).join("")}</select>`;
        const priorityClass = `priority-${getPriorityRank(row)}`;
        const urgencyClass = `urgency-${slug(urgency)}`;
        const actionClass = isActionFromMe(row) ? " class=\"action-from-me\"" : "";
        const prioritySelect = `<select class="priority-select ${priorityClass}" data-priority-id="${escapeHtml(row.ItemId)}">${priorityOptions.map(option => `<option value="${escapeHtml(option)}"${option === priority ? " selected" : ""}>${escapeHtml(option)}</option>`).join("")}</select>`;
        const urgencySelect = `<select class="urgency-select ${urgencyClass}" data-urgency-id="${escapeHtml(row.ItemId)}">${urgencyOptions.map(option => `<option value="${escapeHtml(option)}"${option === urgency ? " selected" : ""}>${escapeHtml(option)}</option>`).join("")}</select>`;
        const projectCell = text(row.Project) === "Unassigned" ? `<input class="project-input" data-project-id="${escapeHtml(row.ItemId)}" value="${escapeHtml(project === "Unassigned" ? "" : project)}" placeholder="Project name">` : escapeHtml(project);
        return `<tr data-rank="${escapeHtml(getPriorityRank(row))}">
          <td>${statusSelect}</td>
          <td>${prioritySelect}</td>
          <td>${urgencySelect}</td>
          <td>${projectCell}</td>
          <td>${escapeHtml(row.ReceivedOrSent)}</td>
          <td>${escapeHtml(row.Subject)}</td>
          <td>${escapeHtml(row.From)}</td>
          <td>${escapeHtml(row.To)}</td>
          <td${actionClass}>${escapeHtml(row.RequiredAction)}</td>
          <td><b>${escapeHtml(row.Reason)}</b><br>${escapeHtml(row.Evidence)}</td>
          <td>${link}</td>
        </tr>`;
      }).join("");
      body.querySelectorAll("[data-status-id]").forEach(select => {
        select.addEventListener("change", event => {
          saveStatus(event.target.getAttribute("data-status-id"), event.target.value);
          render();
        });
      });
      body.querySelectorAll("[data-priority-id]").forEach(select => {
        select.addEventListener("change", event => {
          savePriority(event.target.getAttribute("data-priority-id"), event.target.value);
          render();
        });
      });
      body.querySelectorAll("[data-urgency-id]").forEach(select => {
        select.addEventListener("change", event => {
          saveUrgency(event.target.getAttribute("data-urgency-id"), event.target.value);
          render();
        });
      });
      body.querySelectorAll("[data-project-id]").forEach(input => {
        input.addEventListener("change", event => {
          saveProject(event.target.getAttribute("data-project-id"), event.target.value);
          render();
        });
      });
      document.getElementById("empty").style.display = filtered.length ? "none" : "block";
      renderSummary(filtered);
    }
    populateFilters();
    render();
  </script>
</body>
</html>
'@

    $html = $template.Replace("__GENERATED__", (HtmlEncode (Get-Date -Format "yyyy-MM-dd HH:mm:ss zzz")))
    $html = $html.Replace("__SCAN_WINDOW__", (HtmlEncode $ScanWindow))
    $html = $html.Replace("__ROWS_JSON__", $json)
    Set-Content -LiteralPath $Path -Value $html -Encoding UTF8
}

try {
    Write-ReminderLog "Run started. Force=$Force LookbackDays=$LookbackDays"

    $outlook = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace("MAPI")
    $sentFolder = $namespace.GetDefaultFolder(5)

    $allItems = New-Object System.Collections.Generic.List[object]
    $since = $Today.AddDays(-1 * $LookbackDays)
    $folders = New-Object System.Collections.Generic.List[object]
    Add-MailFolderRecursive $folders ($namespace.GetDefaultFolder(6)) "" "ReceivedTime"
    $folders.Add([pscustomobject]@{
        Name = "Sent"
        Folder = $sentFolder
        TimeField = "SentOn"
    })

    foreach ($folderInfo in $folders) {
        $items = $folderInfo.Folder.Items
        $items.Sort(("[" + $folderInfo.TimeField + "]"), $true)
        $limit = [Math]::Min($items.Count, 180)

        for ($i = 1; $i -le $limit; $i++) {
            $mail = $items.Item($i)
            if ($null -eq $mail -or $mail.MessageClass -notlike "IPM.Note*") { continue }

            $time = if ($folderInfo.Name -eq "Sent") { $mail.SentOn } else { $mail.ReceivedTime }
            if ($time -lt $since) { continue }

            $subjectText = [string]$mail.Subject
            if ($subjectText -like "[TEST] Daily Email Action Reminder*") { continue }
            if ($subjectText -like "Daily Email Action Reminder*") { continue }
            if (-not (Test-MailIsFlagged $mail)) { continue }

            $triageItem = New-TriageItem $mail ([string]$folderInfo.Name) $time
            $allItems.Add($triageItem)
        }
    }

    $rows = @($allItems | Sort-Object PriorityRank, Urgency, Project, ReceivedOrSent)
    $scanWindow = "{0} to {1}" -f $since.ToString("yyyy-MM-dd HH:mm"), $Today.ToString("yyyy-MM-dd HH:mm")
    Write-TodoHtml $rows $scanWindow $HtmlPath

    $criticalCount = @($rows | Where-Object { $_.Urgency -eq "Critical" }).Count
    $p1Count = @($rows | Where-Object { $_.PriorityRank -eq 1 }).Count
    Write-ReminderLog "HTML to-do list updated. Folders=$($folders.Count) Items=$($rows.Count) Critical=$criticalCount Priority1=$p1Count Html=$HtmlPath"
} catch {
    Write-ReminderLog "ERROR $($_.Exception.Message)"
    throw
}
