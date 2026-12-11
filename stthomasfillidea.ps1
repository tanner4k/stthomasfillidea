<#
.SYNOPSIS
    stthomasfillidea - One-shot University of St. Thomas IDEA Course Evaluation auto-filler for Windows.

.DESCRIPTION
    Zero-dependency Windows PowerShell (5.1 & 7+) script using native .NET ClientWebSocket +
    Chrome DevTools Protocol (CDP) to fill all pending course evaluations on
    stthomas.campuslabs.com/eval-home/ in parallel background tabs.

    Connection order:
      1. Already-running Chrome (144+ chrome://inspect/#remote-debugging via DevToolsActivePort)
      2. Already-running Edge (edge://inspect/#remote-debugging via DevToolsActivePort)
      3. Existing CDP endpoint on 127.0.0.1:9222 (or -Port)
      4. Auto-launches Chrome/Edge with an isolated persistent profile so no flags are needed
#>
[CmdletBinding()]
param(
    [Alias("Edit")]
    [switch]$All,
    [switch]$NoComments,
    [switch]$Sequential,
    [Alias("Test")]
    [switch]$DryRun,
    [int]$Port = 0,
    [Alias("h")]
    [switch]$Help
)

$ErrorActionPreference = "Stop"

$EvalHomeUrl    = "https://stthomas.campuslabs.com/eval-home/"
$EvalHomePrefix = "https://stthomas.campuslabs.com/eval-home"

if ($Help) {
    @"
usage: stthomasfillidea.ps1 [-All] [-NoComments] [-Sequential] [-DryRun] [-Port <n>] [-Help]

Auto-fill and complete University of St. Thomas IDEA course evaluations in
Chrome/Edge with highest ratings (all 5s, neutral for coursework amount) and
brief generic comments.

options:
  -All, -Edit       Also include evaluations under Submitted (Edit Evaluation)
  -NoComments       Leave optional comment textareas blank (still fills required)
  -Sequential       Process one course evaluation at a time instead of parallel
  -DryRun, -Test    Verify page-0 fill logic without saving or submitting
  -Port <n>         Connect to a specific local CDP port (default: auto-detect)
  -Help, -h         Show this help message and exit
"@ | Write-Host
    exit 0
}

# ---------------------------------------------------------------------------
# Shared DOM JS payloads (identical logic to macOS JXA version)
# ---------------------------------------------------------------------------

$JsScrapeHome = @'
(() => {
  if (document._stfOld || document.readyState === 'loading') {
    return JSON.stringify({ ready: false });
  }
  const url = location.href;
  if (/login\.microsoftonline\.com|duosecurity\.com|shibboleth|idp\.|sso\.|saml|\/adfs\/|\/signout|\/login/i.test(url)) {
    return JSON.stringify({ ready: true, authRequired: true, url });
  }
  if (!url.includes('stthomas.campuslabs.com/eval-home')) {
    return JSON.stringify({ ready: true, wrongPage: true, url });
  }
  if (!document.getElementById('evaluation-listing')) {
    return JSON.stringify({ ready: false, url });
  }
  const grab = (panelSel, panelName) => {
    const rows = Array.from(document.querySelectorAll(panelSel + ' tbody tr'));
    const out = [];
    for (const tr of rows) {
      const a = tr.querySelector('a.evaluation-link');
      if (!a || !a.href) continue;
      const num = tr.querySelector('.evaluation-coursenumber')?.innerText.trim().replace(/\s+/g, ' ') || '';
      const title = tr.querySelector('.evaluation-coursetitle')?.innerText.trim().replace(/\s+/g, ' ') || '';
      const faculty = tr.querySelector('.evaluation-faculty')?.innerText.trim().replace(/\s+/g, ' ') || '';
      const status = a.innerText.trim().replace(/\s+/g, ' ');
      out.push({ panel: panelName, num, title, faculty, status, href: a.href });
    }
    return out;
  };
  return JSON.stringify({
    ready: true,
    url,
    current: grab('#panel-0', 'current'),
    submitted: grab('#panel-1', 'submitted')
  });
})();
'@

function Get-StepJs {
    param([bool]$FillOptionalComments, [bool]$IsDryRun)
    $tpl = @'
(() => {
  if (document.readyState === 'loading') {
    return JSON.stringify({ status: 'DOM_LOADING' });
  }

  const FILL_OPTIONAL_COMMENTS = __FILL_COMMENTS__;
  const DRY_RUN = __DRY_RUN__;
  const url = location.href;

  if (!url || url === 'about:blank' || url.includes('StartEvaluation')) {
    return JSON.stringify({ status: 'DOM_LOADING' });
  }

  if (/login\.microsoftonline\.com|duosecurity\.com|shibboleth|idp\.|sso\.|saml|\/adfs\/|\/signout|\/login/i.test(url)) {
    return JSON.stringify({ status: 'AUTH_REQUIRED', url });
  }

  const isComplete =
    url.includes('/eval/Completion') ||
    !!document.querySelector('form#evaluationForm[action*="CompleteEvaluation"]') ||
    Array.from(document.querySelectorAll('h2')).some(h => /survey complete/i.test(h.innerText));
  if (isComplete) {
    return JSON.stringify({ status: 'COMPLETE', url });
  }

  if (url.includes('/eval-home') && !url.includes('StartEvaluation')) {
    return JSON.stringify({ status: 'AT_HOME', url });
  }

  const form = document.getElementById('postForm') || document.querySelector('form');
  if (!form) {
    return JSON.stringify({ status: 'NO_FORM', url, readyState: document.readyState });
  }
  if (!document.getElementById('postForm') && !form.querySelector('input[type="radio"], input[type="checkbox"], select, textarea, button')) {
    return JSON.stringify({ status: 'DOM_LOADING' });
  }

  const isSubmitting =
    !!form._submitted ||
    Array.from(form.querySelectorAll('.dummy-button')).some(b => b.style.display === 'inline');
  if (!DRY_RUN && isSubmitting) {
    return JSON.stringify({ status: 'WAITING_NAV' });
  }

  const curPage = form.querySelector('input[name="CurrentPage"]')?.value ?? '';
  const pageId = form.querySelector('input[name="PageId"]')?.value ?? '';
  const sig = url + '|' + curPage + '|' + pageId;

  const errEl = document.getElementById('error-summary');
  const prevErr = errEl ? errEl.innerText.trim() : '';

  const GENERIC_COMMENTS = [
    'Great class overall and a helpful instructor.',
    'Good course, everything was clear and well organized.',
    'Enjoyed the class and learned a lot.',
    'Well-structured course with clear expectations.',
    'Solid class overall, no complaints.',
    'Very good course and great teaching.',
    'Clear explanations and a well-run class overall.',
    'Great experience in this course.'
  ];

  const NA_RE = /^(n\/?a|not applicable|does not apply|no opinion|no basis|unable to (judge|evaluate|rate)|cannot (judge|evaluate)|prefer not to|do not know|don'?t know|unsure|none of the above|other\b)/i;
  const HIGH_RE = /^(5\b|strongly agree|almost always|exceptional|definitely true|excellent|very (high|good|effective|satisfied|well|much)|always\b|yes\b)/i;
  const LOW_RE = /^(1\b|strongly disagree|hardly ever|no apparent|definitely false|very poor|poor\b|very (low|dissatisfied|little)|not at all|never\b|no\b)/i;
  const NEUTRAL_QUESTION_RE = /\b(amount of coursework|amount of reading|amount of work|course ?workload|workload)\b/i;
  const NEUTRAL_OPTION_RE = /^(about average|average|neutral|in between|moderate|neither|appropriate|just right)/i;

  const getQuestionText = (el, scope) => {
    if (scope) {
      const legend = scope.querySelector('legend');
      if (legend) return legend.innerText.trim().replace(/\s+/g, ' ');
      if (scope.tagName === 'TR') {
        const firstCell = scope.querySelector('th, td');
        if (firstCell) return firstCell.innerText.trim().replace(/\s+/g, ' ');
      }
    }
    if (el && el.id) {
      const l = document.querySelector('label[for="' + CSS.escape(el.id) + '"]');
      if (l) return l.innerText.trim().replace(/\s+/g, ' ');
    }
    const item = el?.closest?.('.form-item');
    if (item) {
      const hdr = item.querySelector('legend, label, .question__text');
      if (hdr) return hdr.innerText.trim().replace(/\s+/g, ' ');
    }
    return (el?.getAttribute?.('aria-label') || '').trim().replace(/\s+/g, ' ');
  };

  const getLabel = (inp, scope) => {
    if (inp.id) {
      const l = (scope || document).querySelector('label[for="' + CSS.escape(inp.id) + '"]');
      if (l) return l.innerText.trim().replace(/\s+/g, ' ');
    }
    const wrap = inp.closest('label');
    if (wrap) return wrap.innerText.trim().replace(/\s+/g, ' ');
    const ariaLbl = inp.getAttribute('aria-label');
    if (ariaLbl) return ariaLbl.trim().replace(/\s+/g, ' ');
    const labelledBy = inp.getAttribute('aria-labelledby');
    if (labelledBy) {
      const parts = labelledBy.split(/\s+/).map(id => document.getElementById(id)?.innerText.trim()).filter(Boolean);
      if (parts.length) return parts.join(' ').replace(/\s+/g, ' ');
    }
    const td = inp.closest('td');
    if (td) {
      const table = td.closest('table');
      const headerRow = table?.querySelector('thead tr');
      if (headerRow && headerRow.children[td.cellIndex]) {
        const hdr = headerRow.children[td.cellIndex].innerText.trim().replace(/\s+/g, ' ');
        if (hdr) return hdr;
      }
    }
    return (inp.value || '').trim();
  };

  const pickOption = (items, questionText) => {
    if (!items.length) return null;
    const valid = items.filter(it => !NA_RE.test(it.label));
    const pool = valid.length ? valid : items;
    if (questionText && NEUTRAL_QUESTION_RE.test(questionText)) {
      const exactNeutral = pool.find(it => NEUTRAL_OPTION_RE.test(it.label));
      if (exactNeutral) return exactNeutral;
      return pool[Math.floor((pool.length - 1) / 2)];
    }
    if (pool.length >= 2) {
      const firstLbl = pool[0].label;
      const lastLbl = pool[pool.length - 1].label;
      if (HIGH_RE.test(firstLbl) && LOW_RE.test(lastLbl)) {
        return pool[0];
      }
    }
    return pool[pool.length - 1];
  };

  const pickComment = () => GENERIC_COMMENTS[Math.floor(Math.random() * GENERIC_COMMENTS.length)];

  let radiosFilled = 0;
  let checkboxesFilled = 0;
  let selectsFilled = 0;
  let textsFilled = 0;
  const selectedLabels = [];

  const radioGroups = new Map();
  for (const r of form.querySelectorAll('input[type="radio"]:not(:disabled)')) {
    if (!r.name) continue;
    if (!radioGroups.has(r.name)) radioGroups.set(r.name, []);
    radioGroups.get(r.name).push(r);
  }
  for (const [, radios] of radioGroups.entries()) {
    const scope = radios[0].closest('fieldset') || radios[0].closest('tr') || form;
    const qText = getQuestionText(radios[0], scope);
    const items = radios.map(r => ({ el: r, label: getLabel(r, scope) }));
    const chosen = pickOption(items, qText);
    if (chosen) {
      chosen.el.click();
      if (!chosen.el.checked) {
        chosen.el.checked = true;
        chosen.el.dispatchEvent(new Event('change', { bubbles: true }));
      }
      radiosFilled++;
      selectedLabels.push(chosen.label);
    }
  }

  for (const fs of form.querySelectorAll('fieldset')) {
    const boxes = Array.from(fs.querySelectorAll('input[type="checkbox"]:not(:disabled)'));
    if (!boxes.length) continue;
    const isReq = fs.getAttribute('aria-required') === 'true' || boxes.some(b => b.required);
    if (!isReq) continue;
    if (boxes.some(b => b.checked)) continue;
    const qText = getQuestionText(boxes[0], fs);
    const items = boxes.map(b => ({ el: b, label: getLabel(b, fs) }));
    const chosen = pickOption(items, qText);
    if (chosen) {
      chosen.el.click();
      if (!chosen.el.checked) {
        chosen.el.checked = true;
        chosen.el.dispatchEvent(new Event('change', { bubbles: true }));
      }
      checkboxesFilled++;
    }
  }

  for (const sel of form.querySelectorAll('select:not(:disabled)')) {
    const opts = Array.from(sel.options).filter(o => !o.disabled && o.value !== '' && !/^(select|choose|--)/i.test(o.text.trim()));
    if (!opts.length) continue;
    const qText = getQuestionText(sel, sel.closest('fieldset'));
    const items = opts.map(o => ({ el: o, label: o.text.trim() }));
    const chosen = pickOption(items, qText);
    if (chosen) {
      sel.value = chosen.el.value;
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      selectsFilled++;
    }
  }

  for (const ta of form.querySelectorAll('textarea:not(:disabled)')) {
    const isReq = ta.required || ta.getAttribute('aria-required') === 'true' || !!ta.closest('[aria-required="true"]');
    if (!FILL_OPTIONAL_COMMENTS && !isReq) continue;
    let txt = pickComment();
    if (ta.maxLength && ta.maxLength > 0 && txt.length > ta.maxLength) {
      txt = txt.slice(0, ta.maxLength);
    }
    ta.value = txt;
    ta.dispatchEvent(new Event('input', { bubbles: true }));
    ta.dispatchEvent(new KeyboardEvent('keyup', { bubbles: true }));
    ta.dispatchEvent(new Event('change', { bubbles: true }));
    textsFilled++;
  }
  for (const inp of form.querySelectorAll('input[type="text"]:not(:disabled), input[type="number"]:not(:disabled)')) {
    if (inp.classList.contains('form-item__input_addon')) continue;
    const isReq = inp.required || inp.getAttribute('aria-required') === 'true' || !!inp.closest('[aria-required="true"]');
    if (!isReq) continue;
    inp.value = inp.type === 'number' ? (inp.max || '5') : pickComment();
    inp.dispatchEvent(new Event('input', { bubbles: true }));
    inp.dispatchEvent(new Event('change', { bubbles: true }));
    textsFilled++;
  }

  let uncheckedGroups = 0;
  for (const [, radios] of radioGroups.entries()) {
    if (!radios.some(r => r.checked)) uncheckedGroups++;
  }

  const btns = Array.from(form.querySelectorAll('button, input[type="submit"]')).filter(b => {
    if (b.disabled || b.classList.contains('dummy-button')) return false;
    if (window.getComputedStyle(b).display === 'none') return false;
    const val = (b.value || '').toLowerCase();
    if (val === 'previous' || val === 'exit' || val === 'back' || val === 'cancel') return false;
    return true;
  });
  const nextBtn =
    btns.find(b => ['next', 'submit', 'finish', 'complete'].includes((b.value || '').toLowerCase())) ||
    btns.find(b => b.classList.contains('btn-primary')) ||
    btns.find(b => /^(save and continue|continue|next|submit|finish)/i.test((b.innerText || b.value || '').trim()));

  if (DRY_RUN) {
    for (const r of form.querySelectorAll('input[type="radio"]:checked, input[type="checkbox"]:checked')) {
      r.checked = false;
    }
    for (const ta of form.querySelectorAll('textarea')) {
      ta.value = '';
    }
    return JSON.stringify({
      status: 'DRY_RUN_OK',
      sig,
      curPage,
      radiosFilled,
      radioGroupCount: radioGroups.size,
      uncheckedGroups,
      checkboxesFilled,
      selectsFilled,
      textsFilled,
      sampleLabels: Array.from(new Set(selectedLabels)).slice(0, 5),
      nextButtonText: nextBtn ? (nextBtn.innerText || nextBtn.value || '').trim() : null
    });
  }

  if (!nextBtn) {
    return JSON.stringify({ status: 'NO_NEXT_BTN', sig, curPage });
  }

  form._submitted = true;
  nextBtn.click();

  return JSON.stringify({
    status: 'ADVANCED',
    sig,
    curPage,
    radiosFilled,
    radioGroupCount: radioGroups.size,
    uncheckedGroups,
    checkboxesFilled,
    selectsFilled,
    textsFilled,
    prevErr: prevErr ? prevErr.slice(0, 200) : '',
    nextButtonText: (nextBtn.innerText || nextBtn.value || '').trim()
  });
})();
'@
    return $tpl.Replace('__FILL_COMMENTS__', $(if ($FillOptionalComments) { 'true' } else { 'false' })).Replace('__DRY_RUN__', $(if ($IsDryRun) { 'true' } else { 'false' }))
}

# ---------------------------------------------------------------------------
# Native .NET ClientWebSocket CDP client (PS 5.1 & PS 7+ compatible)
# ---------------------------------------------------------------------------

$script:CdpWs = $null
$script:CdpNextId = 1
$script:CdpRecvBuf = New-Object byte[] 65536

function Wait-TaskInterruptible {
    param(
        [Parameter(Mandatory)][System.Threading.Tasks.Task]$Task,
        [Parameter(Mandatory)][System.Threading.CancellationTokenSource]$Cts
    )
    while (-not $Task.Wait(25)) {
        if ($Cts.IsCancellationRequested) {
            throw "Operation timed out."
        }
    }
}

function Connect-CdpWebSocket {
    param([string]$WsUrl, [int]$TimeoutMs = 15000)
    $ws = New-Object System.Net.WebSockets.ClientWebSocket
    $cts = New-Object System.Threading.CancellationTokenSource($TimeoutMs)
    try {
        $uri = New-Object System.Uri($WsUrl)
        $t = $ws.ConnectAsync($uri, $cts.Token)
        Wait-TaskInterruptible -Task $t -Cts $cts
        $t.GetAwaiter().GetResult() | Out-Null
        return $ws
    } catch {
        $ws.Dispose()
        throw
    } finally {
        $cts.Dispose()
    }
}

function Close-CdpWebSocket {
    if ($null -ne $script:CdpWs) {
        try {
            if ($script:CdpWs.State -eq [System.Net.WebSockets.WebSocketState]::Open) {
                $cts = New-Object System.Threading.CancellationTokenSource(2000)
                try {
                    $script:CdpWs.CloseAsync([System.Net.WebSockets.WebSocketCloseStatus]::NormalClosure, "done", $cts.Token).GetAwaiter().GetResult() | Out-Null
                } finally {
                    $cts.Dispose()
                }
            }
        } catch {}
        try { $script:CdpWs.Dispose() } catch {}
        $script:CdpWs = $null
    }
}

function Send-Cdp {
    param(
        [Parameter(Mandatory)][string]$Method,
        [hashtable]$Params = @{},
        [string]$SessionId = "",
        [int]$TimeoutMs = 15000
    )
    $id = $script:CdpNextId++
    $payload = [ordered]@{ id = $id; method = $Method }
    if ($Params.Count -gt 0) { $payload.params = $Params }
    if (-not [string]::IsNullOrEmpty($SessionId)) { $payload.sessionId = $SessionId }

    $json = $payload | ConvertTo-Json -Depth 10 -Compress
    $sendBytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $sendSeg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(,$sendBytes)

    $cts = New-Object System.Threading.CancellationTokenSource($TimeoutMs)
    try {
        $sendTask = $script:CdpWs.SendAsync($sendSeg, [System.Net.WebSockets.WebSocketMessageType]::Text, $true, $cts.Token)
        Wait-TaskInterruptible -Task $sendTask -Cts $cts
        $sendTask.GetAwaiter().GetResult() | Out-Null

        while ($true) {
            $ms = New-Object System.IO.MemoryStream
            try {
                do {
                    $recvSeg = New-Object 'System.ArraySegment[byte]' -ArgumentList @(,$script:CdpRecvBuf)
                    $recvTask = $script:CdpWs.ReceiveAsync($recvSeg, $cts.Token)
                    Wait-TaskInterruptible -Task $recvTask -Cts $cts
                    $res = $recvTask.GetAwaiter().GetResult()
                    if ($res.MessageType -eq [System.Net.WebSockets.WebSocketMessageType]::Close) {
                        throw "Chrome closed the CDP WebSocket connection."
                    }
                    if ($res.Count -gt 0) {
                        $ms.Write($script:CdpRecvBuf, 0, $res.Count)
                    }
                } while (-not $res.EndOfMessage)

                $text = [System.Text.Encoding]::UTF8.GetString($ms.ToArray())
            } finally {
                $ms.Dispose()
            }

            if ([string]::IsNullOrWhiteSpace($text)) { continue }
            $msg = $text | ConvertFrom-Json
            if ($null -ne $msg.id -and ([int]$msg.id -eq $id)) {
                if ($null -ne $msg.error) {
                    throw "CDP error ($Method): $($msg.error.message)"
                }
                return $msg.result
            }
        }
    } finally {
        $cts.Dispose()
    }
}

function Invoke-CdpEval {
    param([string]$SessionId, [string]$Expression, [int]$TimeoutMs = 10000)
    $res = Send-Cdp -Method "Runtime.evaluate" -SessionId $SessionId -TimeoutMs $TimeoutMs -Params @{
        expression    = $Expression
        returnByValue = $true
    }
    if ($null -ne $res.exceptionDetails) {
        throw "JS exception: $($res.exceptionDetails.text)"
    }
    if ($null -ne $res.result -and $null -ne $res.result.value) {
        return [string]$res.result.value
    }
    return ""
}

# ---------------------------------------------------------------------------
# Browser discovery / connection / auto-launch
# ---------------------------------------------------------------------------

function Read-DevToolsActivePort {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $null }
    try {
        $lines = @(Get-Content -LiteralPath $Path -ErrorAction Stop | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })
        if ($lines.Count -ge 2) {
            $p = $lines[0].Trim()
            $wsPath = $lines[1].Trim()
            if ($p -match '^\d+$' -and $wsPath.StartsWith('/')) {
                return "ws://127.0.0.1:$p$wsPath"
            }
        }
    } catch {}
    return $null
}

function Get-HttpCdpWsUrl {
    param([int]$PortNum)
    try {
        $ver = Invoke-RestMethod -Uri "http://127.0.0.1:$PortNum/json/version" -TimeoutSec 2 -ErrorAction Stop
        if ($ver.webSocketDebuggerUrl) { return [string]$ver.webSocketDebuggerUrl }
    } catch {}
    return $null
}

function Find-BrowserExecutable {
    $candidates = @(
        "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
        "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
        "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe",
        "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
        "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
    )
    foreach ($p in $candidates) {
        if ($p -and (Test-Path -LiteralPath $p)) { return $p }
    }
    return $null
}

function Connect-Browser {
    param([int]$ExplicitPort)

    # 1. Explicit -Port
    if ($ExplicitPort -gt 0) {
        $wsUrl = Get-HttpCdpWsUrl -PortNum $ExplicitPort
        if (-not $wsUrl) { throw "No Chrome/Edge CDP endpoint responding on 127.0.0.1:$ExplicitPort." }
        $script:CdpWs = Connect-CdpWebSocket -WsUrl $wsUrl -TimeoutMs 10000
        return @{ launched = $false; mode = "port:$ExplicitPort" }
    }

    # 2. Chrome 144+ / Edge default profile DevToolsActivePort (chrome://inspect/#remote-debugging)
    $activePortFiles = @(
        "$env:LOCALAPPDATA\Google\Chrome\User Data\DevToolsActivePort",
        "$env:LOCALAPPDATA\Microsoft\Edge\User Data\DevToolsActivePort"
    )
    foreach ($f in $activePortFiles) {
        $wsUrl = Read-DevToolsActivePort -Path $f
        if ($wsUrl) {
            try {
                Write-Host "Connecting to running browser (click 'Allow' in browser if prompted)..." -ForegroundColor DarkGray
                $script:CdpWs = Connect-CdpWebSocket -WsUrl $wsUrl -TimeoutMs 60000
                return @{ launched = $false; mode = "DevToolsActivePort" }
            } catch {}
        }
    }

    # 3. Already-open CDP on port 9222
    $ws9222 = Get-HttpCdpWsUrl -PortNum 9222
    if ($ws9222) {
        try {
            $script:CdpWs = Connect-CdpWebSocket -WsUrl $ws9222 -TimeoutMs 10000
            return @{ launched = $false; mode = "port:9222" }
        } catch {}
    }

    # 4. Already-open persistent stthomasfillidea profile
    $profileDir = "$env:LOCALAPPDATA\stthomasfillidea-profile"
    $profPortFile = Join-Path $profileDir "DevToolsActivePort"
    $wsProf = Read-DevToolsActivePort -Path $profPortFile
    if ($wsProf) {
        try {
            $script:CdpWs = Connect-CdpWebSocket -WsUrl $wsProf -TimeoutMs 5000
            return @{ launched = $false; mode = "profile" }
        } catch {}
    }

    # 5. Auto-launch Chrome/Edge with isolated persistent profile
    $exe = Find-BrowserExecutable
    if (-not $exe) {
        throw "Could not find Chrome or Edge. Install Chrome or enable chrome://inspect/#remote-debugging."
    }
    if (-not (Test-Path -LiteralPath $profileDir)) {
        New-Item -ItemType Directory -Path $profileDir -Force | Out-Null
    }
    if (Test-Path -LiteralPath $profPortFile) {
        Remove-Item -LiteralPath $profPortFile -Force -ErrorAction SilentlyContinue
    }

    Write-Host "Launching browser (tip: enable chrome://inspect/#remote-debugging to use your main Chrome directly)..." -ForegroundColor DarkGray
    Start-Process -FilePath $exe -ArgumentList @(
        "--remote-debugging-port=0",
        "--user-data-dir=`"$profileDir`"",
        "--no-first-run",
        "--no-default-browser-check",
        $EvalHomeUrl
    ) | Out-Null

    $deadline = [DateTime]::UtcNow.AddSeconds(20)
    while ([DateTime]::UtcNow -lt $deadline) {
        $wsUrl = Read-DevToolsActivePort -Path $profPortFile
        if ($wsUrl) {
            try {
                $script:CdpWs = Connect-CdpWebSocket -WsUrl $wsUrl -TimeoutMs 5000
                return @{ launched = $true; mode = "launched" }
            } catch {}
        }
        Start-Sleep -Milliseconds 100
    }
    throw "Timed out waiting for browser remote debugging socket."
}

# ---------------------------------------------------------------------------
# Eval-home discovery, reload, and parallel worker runner
# ---------------------------------------------------------------------------

function Find-OrOpenHomeTarget {
    $targetsRes = Send-Cdp -Method "Target.getTargets"
    $pages = @($targetsRes.targetInfos | Where-Object { $_.type -eq "page" })

    foreach ($p in $pages) {
        if ([string]$p.url -like "$EvalHomePrefix*") {
            $att = Send-Cdp -Method "Target.attachToTarget" -Params @{ targetId = $p.targetId; flatten = $true }
            return @{ targetId = $p.targetId; sessionId = $att.sessionId; created = $false }
        }
    }

    # If we just launched and there is an initial tab navigating to login/eval-home, reuse it
    foreach ($p in $pages) {
        if ([string]$p.url -match 'campuslabs\.com|login\.microsoftonline\.com|stthomas\.edu') {
            $att = Send-Cdp -Method "Target.attachToTarget" -Params @{ targetId = $p.targetId; flatten = $true }
            return @{ targetId = $p.targetId; sessionId = $att.sessionId; created = $true }
        }
    }

    $created = Send-Cdp -Method "Target.createTarget" -Params @{ url = $EvalHomeUrl }
    $att = Send-Cdp -Method "Target.attachToTarget" -Params @{ targetId = $created.targetId; flatten = $true }
    return @{ targetId = $created.targetId; sessionId = $att.sessionId; created = $true }
}

function Reload-AndScrapeHome {
    param([string]$TargetId, [string]$SessionId, [bool]$DoReload, [bool]$WaitForLogin, [int]$TimeoutSec = 20)

    $curSession = $SessionId
    if ($DoReload) {
        try { Invoke-CdpEval -SessionId $curSession -Expression "document._stfOld = true;" | Out-Null } catch {}
        Send-Cdp -Method "Page.reload" -SessionId $curSession | Out-Null
        Start-Sleep -Milliseconds 80
    }

    $maxWait = if ($WaitForLogin) { 180 } else { $TimeoutSec }
    $deadline = [DateTime]::UtcNow.AddSeconds($maxWait)
    $notifiedLogin = $false

    while ([DateTime]::UtcNow -lt $deadline) {
        try {
            $raw = Invoke-CdpEval -SessionId $curSession -Expression $JsScrapeHome
            if (-not [string]::IsNullOrWhiteSpace($raw)) {
                $data = $raw | ConvertFrom-Json
                if ($data.ready) {
                    if (($data.authRequired -or $data.wrongPage) -and $WaitForLogin) {
                        if (-not $notifiedLogin) {
                            Write-Host "Waiting for St. Thomas sign-in in the browser window..." -ForegroundColor Yellow
                            $notifiedLogin = $true
                        }
                        Start-Sleep -Milliseconds 300
                        continue
                    }
                    return @{ data = $data; sessionId = $curSession }
                }
            }
        } catch {
            # Re-attach if a cross-origin SSO/Duo redirect swapped the CDP session
            if ($TargetId) {
                try {
                    $reatt = Send-Cdp -Method "Target.attachToTarget" -Params @{ targetId = $TargetId; flatten = $true } -TimeoutMs 2000
                    $curSession = $reatt.sessionId
                } catch {}
            }
        }
        Start-Sleep -Milliseconds 50
    }
    throw "Timed out waiting for eval-home to load."
}

function Format-CourseLabel {
    param($Course)
    if ($Course.num -and $Course.title) { return "$($Course.num) - $($Course.title)" }
    if ($Course.title) { return [string]$Course.title }
    if ($Course.num) { return [string]$Course.num }
    return [string]$Course.href
}

function Close-TargetSafe {
    param([string]$TargetId)
    if ([string]::IsNullOrEmpty($TargetId)) { return }
    try { Send-Cdp -Method "Target.closeTarget" -Params @{ targetId = $TargetId } -TimeoutMs 3000 | Out-Null } catch {}
}

function Invoke-CourseBatch {
    param(
        [array]$Courses,
        [bool]$FillComments,
        [bool]$IsDryRun,
        [bool]$IsParallel
    )
    $stepJs = Get-StepJs -FillOptionalComments $FillComments -IsDryRun $IsDryRun
    $succeeded = New-Object System.Collections.ArrayList
    $failed    = New-Object System.Collections.ArrayList

    $batches = New-Object System.Collections.ArrayList
    if ($IsParallel) {
        [void]$batches.Add(@($Courses))
    } else {
        foreach ($c in $Courses) {
            [void]$batches.Add(@($c))
        }
    }

    foreach ($batch in $batches) {
        $workers = New-Object System.Collections.ArrayList
        $openedTargetIds = New-Object System.Collections.ArrayList

        try {
            $startUtc = [DateTime]::UtcNow
            foreach ($c in $batch) {
                $cr = Send-Cdp -Method "Target.createTarget" -Params @{
                    url        = [string]$c.href
                    background = $true
                }
                [void]$openedTargetIds.Add($cr.targetId)
                $att = Send-Cdp -Method "Target.attachToTarget" -Params @{
                    targetId = $cr.targetId
                    flatten  = $true
                }
                [void]$workers.Add([PSCustomObject]@{
                    course        = $c
                    targetId      = $cr.targetId
                    sessionId     = $att.sessionId
                    pagesDone     = 0
                    radios        = 0
                    texts         = 0
                    lastProgress  = $startUtc
                    sameSigErrors = 0
                    done          = $false
                    ok            = $false
                    error         = ""
                })
            }

            $deadline = [DateTime]::UtcNow.AddSeconds([Math]::Max(60, 25 * $batch.Count))
            while ([DateTime]::UtcNow -lt $deadline) {
                $activeCount = 0
                $now = [DateTime]::UtcNow

                foreach ($st in $workers) {
                    if ($st.done) { continue }
                    $activeCount++

                    $raw = ""
                    try {
                        $raw = Invoke-CdpEval -SessionId $st.sessionId -Expression $stepJs -TimeoutMs 8000
                    } catch {
                        # Re-attach once if session was swapped, otherwise wait for navigation
                        if (($now - $st.lastProgress).TotalSeconds -gt 20) {
                            $st.done = $true
                            $st.error = $_.Exception.Message
                            Close-TargetSafe -TargetId $st.targetId
                        } else {
                            try {
                                $reatt = Send-Cdp -Method "Target.attachToTarget" -Params @{ targetId = $st.targetId; flatten = $true } -TimeoutMs 2000
                                $st.sessionId = $reatt.sessionId
                            } catch {}
                        }
                        continue
                    }

                    if ([string]::IsNullOrWhiteSpace($raw)) { continue }
                    $data = $null
                    try { $data = $raw | ConvertFrom-Json } catch { continue }

                    $status = [string]$data.status
                    $label  = Format-CourseLabel -Course $st.course

                    if ($status -eq "DOM_LOADING" -or $status -eq "WAITING_NAV") {
                        if (($now - $st.lastProgress).TotalSeconds -gt 20) {
                            $st.done = $true
                            $st.error = if ($status -eq "DOM_LOADING") { "Timed out waiting for page load" } else { "Stuck waiting for page navigation" }
                            Close-TargetSafe -TargetId $st.targetId
                        }
                        continue
                    }

                    if ($status -eq "DRY_RUN_OK") {
                        $st.done = $true
                        $unchecked = [int]$data.uncheckedGroups
                        $hasInputs = ([int]$data.radioGroupCount -gt 0) -or ([int]$data.textsFilled -gt 0)
                        $hasNext   = -not [string]::IsNullOrEmpty([string]$data.nextButtonText)
                        $st.ok = ($unchecked -eq 0) -and $hasInputs -and $hasNext
                        if (-not $st.ok) {
                            $st.error = "Dry-run check failed (unchecked=$unchecked, radios=$($data.radioGroupCount), next=$($data.nextButtonText))"
                        }
                        Close-TargetSafe -TargetId $st.targetId
                        if ($st.ok) {
                            $samples = (@($data.sampleLabels) -join ", ")
                            Write-Host "  [OK] $label [dry-run page $($data.curPage): $($data.radiosFilled)/$($data.radioGroupCount) radios -> '$samples', unchecked=$unchecked, next='$($data.nextButtonText)', reset clean]" -ForegroundColor Green
                        }
                    } elseif ($status -eq "COMPLETE" -or $status -eq "AT_HOME") {
                        $st.done = $true
                        $st.ok   = $true
                        Close-TargetSafe -TargetId $st.targetId
                        $commentPart = if ($st.texts -gt 0) { ", $($st.texts) comment" } else { "" }
                        Write-Host "  [OK] $label ($($st.pagesDone) pages, $($st.radios) ratings$commentPart)" -ForegroundColor Green
                    } elseif ($status -eq "ADVANCED") {
                        if (-not [string]::IsNullOrEmpty([string]$data.prevErr)) {
                            $st.sameSigErrors++
                            if ($st.sameSigErrors -ge 2) {
                                $st.done = $true
                                $st.error = "Validation error on page $($data.curPage): $($data.prevErr)"
                                Close-TargetSafe -TargetId $st.targetId
                                continue
                            }
                        } else {
                            $st.sameSigErrors = 0
                        }
                        $st.pagesDone++
                        $st.radios += [int]$data.radiosFilled
                        $st.texts  += [int]$data.textsFilled
                        $st.lastProgress = $now
                        if ($st.pagesDone -gt 30) {
                            $st.done = $true
                            $st.error = "Exceeded 30-page safety limit"
                            Close-TargetSafe -TargetId $st.targetId
                        }
                    } elseif ($status -eq "AUTH_REQUIRED") {
                        $st.done = $true
                        $st.error = "Session expired / sign-in required"
                        Close-TargetSafe -TargetId $st.targetId
                    } elseif ($status -eq "NO_FORM") {
                        if (($now - $st.lastProgress).TotalSeconds -gt 10) {
                            $st.done = $true
                            $st.error = "No form found on $($data.url)"
                            Close-TargetSafe -TargetId $st.targetId
                        }
                    } else {
                        $st.done = $true
                        $st.error = "Unexpected state ($status)"
                        Close-TargetSafe -TargetId $st.targetId
                    }
                }

                if ($activeCount -eq 0) { break }
                Start-Sleep -Milliseconds 50
            }

            foreach ($st in $workers) {
                if (-not $st.done) {
                    $st.done = $true
                    $st.error = "Global timeout reached"
                }
            }
        } finally {
            foreach ($tid in $openedTargetIds) {
                Close-TargetSafe -TargetId $tid
            }
        }

        foreach ($st in $workers) {
            if ($st.ok) {
                [void]$succeeded.Add($st.course)
            } else {
                $reason = if ($st.error) { $st.error } else { "Unknown error" }
                Write-Host "  [FAIL] $(Format-CourseLabel -Course $st.course) ($reason)" -ForegroundColor Red
                [void]$failed.Add([PSCustomObject]@{ course = $st.course; reason = $reason })
            }
        }
    }

    return @{
        succeeded = @($succeeded.ToArray())
        failed    = @($failed.ToArray())
    }
}

# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------

$sw = [System.Diagnostics.Stopwatch]::StartNew()
$exitCode = 0

try {
    $conn = Connect-Browser -ExplicitPort $Port
    $homeTarget = Find-OrOpenHomeTarget
    $homeScrape = Reload-AndScrapeHome -TargetId $homeTarget.targetId -SessionId $homeTarget.sessionId -DoReload (-not $homeTarget.created) -WaitForLogin $conn.launched
    $homeTarget.sessionId = $homeScrape.sessionId
    $homeData = $homeScrape.data

    if ($homeData.authRequired -or $homeData.wrongPage) {
        Write-Host "Sign-in required: browser landed on $($homeData.url)" -ForegroundColor Yellow
        Write-Host "Please sign in to $EvalHomeUrl in Chrome, then re-run stthomasfillidea." -ForegroundColor Yellow
        $exitCode = 1
    } else {
        $currentCourses   = @($homeData.current)
        $submittedCourses = @($homeData.submitted)
        $targets = New-Object System.Collections.ArrayList
        $seen = @{}

        foreach ($c in $currentCourses) {
            if ($c -and $c.href -and -not $seen.ContainsKey($c.href)) {
                [void]$targets.Add($c)
                $seen[$c.href] = $true
            }
        }
        if ($All) {
            foreach ($c in $submittedCourses) {
                if ($c -and $c.href -and -not $seen.ContainsKey($c.href)) {
                    [void]$targets.Add($c)
                    $seen[$c.href] = $true
                }
            }
        }

        if ($targets.Count -eq 0) {
            Write-Host "No pending course evaluations found in Current." -ForegroundColor Green
            if ($submittedCourses.Count -gt 0 -and -not $All) {
                Write-Host "($($submittedCourses.Count) evaluation(s) are under Submitted/Edit. Run with -All to refill them too.)" -ForegroundColor DarkGray
            }
        } else {
            $modeStr = if ($DryRun) { "DRY RUN (no save/submit)" } elseif ($Sequential) { "sequential" } else { "parallel" }
            Write-Host "stthomasfillidea - $($targets.Count) course evaluation(s) [$modeStr]" -ForegroundColor Cyan

            $res = Invoke-CourseBatch -Courses @($targets.ToArray()) -FillComments (-not $NoComments) -IsDryRun ([bool]$DryRun) -IsParallel (-not $Sequential)
            $succeeded = @($res.succeeded)
            $failed    = @($res.failed)

            if ($failed.Count -gt 0 -and -not $Sequential -and -not $DryRun) {
                Write-Host "Retrying $($failed.Count) failed evaluation(s) sequentially..." -ForegroundColor Yellow
                $retryCourses = @($failed | ForEach-Object { $_.course })
                $retryRes = Invoke-CourseBatch -Courses $retryCourses -FillComments (-not $NoComments) -IsDryRun $false -IsParallel $false
                $succeeded = @($succeeded) + @($retryRes.succeeded)
                $failed    = @($retryRes.failed)
            }

            if (-not $DryRun) {
                try { Reload-AndScrapeHome -TargetId $homeTarget.targetId -SessionId $homeTarget.sessionId -DoReload $true -WaitForLogin $false -TimeoutSec 15 | Out-Null } catch {}
            }

            $elapsed = [Math]::Round($sw.Elapsed.TotalSeconds, 2)
            if ($failed.Count -eq 0) {
                $verb = if ($DryRun) { "Verified" } else { "Completed" }
                Write-Host "$verb $($succeeded.Count)/$($targets.Count) evaluation(s) in ${elapsed}s." -ForegroundColor Green
                if ($submittedCourses.Count -gt 0 -and -not $All -and -not $DryRun) {
                    Write-Host "Note: $($submittedCourses.Count) evaluation(s) were already under Submitted (Edit Evaluation). Run with -All to refill those as well." -ForegroundColor DarkGray
                }
            } else {
                Write-Host "Finished in ${elapsed}s: $($succeeded.Count) succeeded, $($failed.Count) failed." -ForegroundColor Yellow
                $exitCode = 1
            }
        }
    }
} catch {
    Write-Host "Error: $($_.Exception.Message)" -ForegroundColor Red
    $exitCode = 1
} finally {
    Close-CdpWebSocket
}

exit $exitCode
