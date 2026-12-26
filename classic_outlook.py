"""Open archived copies and live tasks in classic Outlook on Windows."""
import json
import os
from pathlib import Path
import subprocess
from tempfile import NamedTemporaryFile, gettempdir
import time

from importers import clean

# The exported path is supplied separately as an environment variable.
OPEN_TASK = r"""
$ErrorActionPreference = 'Stop'
try {
    $outlook = New-Object -ComObject Outlook.Application
    $session = $outlook.GetNamespace('MAPI')
    $task = $session.OpenSharedItem($env:OUTLOOK_DASHBOARD_TASK_PATH)
    if ($task.Class -ne 48) { exit 2 }
    $task.Display($false)
    exit 0
} catch {
    exit 1
}
"""

LIVE_TASK = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$inputData = [Console]::In.ReadToEnd() | ConvertFrom-Json

function CategoryList($task) {
    $separator = (Get-Culture).TextInfo.ListSeparator
    try {
        $separator = (Get-ItemProperty -LiteralPath 'HKCU:\Control Panel\International' -Name sList).sList
    } catch {}
    @(([string]$task.Categories).Split([string[]]@($separator), [StringSplitOptions]::RemoveEmptyEntries) |
        ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

function TaskDate($value) {
    if ($null -ne $value -and $value.Year -ge 1900 -and $value.Year -lt 4000) {
        $value.ToString('s')
    } else { '' }
}

function DescribeTask($task, $storeId) {
    [ordered]@{
        entry_id = [string]$task.EntryID
        store_id = [string]$storeId
        subject = [string]$task.Subject
        folder = [string]$task.Parent.FolderPath
        categories = @(CategoryList $task)
        created = TaskDate $task.CreationTime
        modified = TaskDate $task.LastModificationTime
        due = TaskDate $task.DueDate
        status = [int]$task.Status
    }
}

function StorePathState($store) {
    try {
        $path = [string]$store.FilePath
    } catch {
        return 'unknown'
    }
    if ($path.EndsWith('.pst', [StringComparison]::OrdinalIgnoreCase)) {
        try {
            if (Test-Path -LiteralPath $path -PathType Leaf -ErrorAction Stop) { return 'available' }
        } catch {}
        return 'offline_pst'
    }
    return 'available'
}

function FindTasks($session, $title) {
    $result = [Collections.Generic.List[object]]::new()
    $partial = $false
    $offlinePsts = 0
    $filter = "[Subject] = '" + $title.Replace("'", "''") + "'"
    foreach ($store in $session.Stores) {
        $pathState = StorePathState $store
        if ($pathState -ne 'available') {
            if ($pathState -eq 'offline_pst') { $offlinePsts++ }
            $partial = $true
            continue
        }
        $deleted = ''
        try { $deleted = [string]$store.GetDefaultFolder(3).EntryID } catch {}
        try { $root = $store.GetRootFolder() } catch { $partial = $true; continue }
        $folders = [Collections.Generic.Queue[object]]::new()
        $folders.Enqueue($root)
        while ($folders.Count -gt 0) {
            $folder = $folders.Dequeue()
            try {
                if ($deleted -and $folder.EntryID -eq $deleted) { continue }
                foreach ($child in $folder.Folders) { $folders.Enqueue($child) }
                if ($folder.DefaultItemType -ne 3) { continue }
                $matches = $folder.Items.Restrict($filter)
                foreach ($task in $matches) {
                    if ($task.Class -eq 48 -and $task.EntryID -and ([string]$task.Subject).Trim() -ieq $title) {
                        $result.Add((DescribeTask $task $store.StoreID))
                        if ($result.Count -ge 60) {
                            return @{ candidates = @($result.ToArray()); partial = $true; offline_psts = $offlinePsts }
                        }
                    }
                }
            } catch { $partial = $true }
        }
    }
    return @{ candidates = @($result.ToArray()); partial = $partial; offline_psts = $offlinePsts }
}

try {
    $outlook = New-Object -ComObject Outlook.Application
    $session = $outlook.GetNamespace('MAPI')
    if ($inputData.action -eq 'find') {
        $reply = FindTasks $session $inputData.subject
    } else {
        $pathState = 'unknown'
        foreach ($store in $session.Stores) {
            if ($store.StoreID -eq $inputData.store_id) {
                $pathState = StorePathState $store
                break
            }
        }
        if ($pathState -ne 'available') {
            @{ missing = $true; offline_pst = ($pathState -eq 'offline_pst') } | ConvertTo-Json -Compress
            exit 0
        }
        $task = $null
        try { $task = $session.GetItemFromID($inputData.entry_id, $inputData.store_id) } catch {}
        if ($null -eq $task -or $task.Class -ne 48 -or
            ($inputData.expected_subject -and ([string]$task.Subject).Trim() -ine $inputData.expected_subject)) {
            $reply = @{ missing = $true }
        } else {
            $reply = DescribeTask $task $inputData.store_id
            if ($inputData.action -eq 'open') {
                $task.Display($false)
            } else {
                $body = [string]$task.Body
                $reply.body_truncated = $body.Length -gt 240000
                $reply.body = $body.Substring(0, [Math]::Min($body.Length, 240000))
                $reply.attachments = [int]$task.Attachments.Count
            }
        }
    }
    $reply | ConvertTo-Json -Depth 5 -Compress
    exit 0
} catch {
    exit 1
}
"""


def supported():
    return os.name == "nt"


def powershell_command(script):
    path = (Path(os.environ.get("SystemRoot", r"C:\Windows")) /
            "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe")
    return [str(path), "-NoProfile", "-NonInteractive", "-STA", "-Command", script]


def live_task(action, **fields):
    if not supported():
        raise ValueError("Live Outlook tasks require running the dashboard on your Windows computer.")
    try:
        result = subprocess.run(
            powershell_command(LIVE_TASK), input=json.dumps({"action": action, **fields}).encode("ascii"),
            stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), timeout=65,
        )
        if result.returncode != 0:
            raise ValueError("Could not connect to classic Outlook. Start it under your usual Windows account and try again.")
        reply = json.loads(result.stdout.decode("utf-8-sig"))
        if "body" in reply:
            reply["body"] = clean(reply["body"])
        return reply
    except subprocess.TimeoutExpired as exc:
        raise ValueError("Classic Outlook did not respond in time. Check it for an Outlook Data File or sign-in prompt, dismiss the prompt, and retry.") from exc
    except OSError as exc:
        raise ValueError("Windows could not start the classic Outlook connection.") from exc


def launch_task(message):
    if not supported():
        raise ValueError("Direct opening requires running the dashboard on a Windows computer with classic Outlook.")
    temp_dir = Path(gettempdir()) / "Outlook2027Dashboard"
    temp_dir.mkdir(exist_ok=True)
    for item in temp_dir.glob("task-*.msg"):
        try:
            if item.stat().st_mtime < time.time() - 86400:
                item.unlink()
        except OSError:
            # Outlook may keep a source file open while its task window is displayed.
            pass

    with NamedTemporaryFile(dir=temp_dir, prefix="task-", suffix=".msg", delete=False) as temp:
        path = Path(temp.name)
        temp.write(message)
    try:
        result = subprocess.run(
            powershell_command(OPEN_TASK),
            env=os.environ | {"OUTLOOK_DASHBOARD_TASK_PATH": str(path)},
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0), timeout=45,
        )
        if result.returncode != 0:
            raise ValueError("Classic Outlook could not open this task. Open classic Outlook under your usual Windows account and try again.")
    except subprocess.TimeoutExpired as exc:
        raise ValueError("Classic Outlook did not respond in time. Check Outlook for a sign-in or setup prompt.") from exc
    except OSError as exc:
        raise ValueError("Windows could not start the classic Outlook connection.") from exc
    finally:
        try:
            path.unlink()
        except OSError:
            pass
