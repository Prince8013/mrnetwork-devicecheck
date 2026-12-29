<#
  ===========================================================================
   MrNetwork-DeviceCheck.ps1  ·  فحص جهاز Mr Network  ·  الإصدار 1.0
  ===========================================================================
   بيقرا عتاد الجهاز من ويندوز نفسه (CIM/WMI + Storage + PnP) وبيكتب تقرير
   HTML عربي RTL جاهز للعميل، وفيه حكم واحد: الجهاز ينفع لأدوات الاستوديو؟

   - بيشتغل أوفلاين بالكامل: مفيش أي اتصال بالإنترنت ولا أي بيانات بتطلع منه.
   - مش محتاج صلاحيات أدمن (الأدمن بيدي تفاصيل أكتر زي حرارة القرص).
   - مش بيثبّت أي حاجة ومش بيعدّل أي إعداد في الجهاز. قراءة بس.

   التشغيل:
     .\RUN-DeviceCheck.cmd                     فحص عادي
     powershell -ExecutionPolicy Bypass -File .\MrNetwork-DeviceCheck.ps1
     .\MrNetwork-DeviceCheck.ps1 -Sample       تقرير ببيانات نموذج (للشكل بس)

   حقوق النشر (c) 2026 المهندس أحمد حمدي — كل الحقوق محفوظة.
   الاستخدام بمقتضى LICENSE-AR.md / LICENSE-EN.md. مشروع ملكية خاصة.
  ===========================================================================
#>

#Requires -Version 5.1
[CmdletBinding()]
param(
    [switch]$Sample,          # يولّد التقرير ببيانات نموذج معلَّمة بوضوح (مش قراءة حقيقية)
    [string]$OutDir,          # مكان حفظ التقرير (افتراضي: سطح المكتب)
    [switch]$NoOpen           # متفتحش التقرير في المتصفح بعد ما يخلص
)

$ErrorActionPreference = 'Continue'
$ProgressPreference    = 'SilentlyContinue'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$ToolName    = 'MrNetwork-DeviceCheck'
$ToolVersion = '1.0'
$NA          = 'مش متاح'

# ===========================================================================
#  1) خط الأساس — الأرقام اللي الحكم بيتحسب عليها
#     عدّل الأرقام هنا لو حابب تشدد أو تسهّل الشروط، والباقي بيتظبط لوحده.
# ===========================================================================
$Baseline = @{
    OsMinBuild    = 19041   # ويندوز 10 نسخة 2004 أو أحدث / ويندوز 11
    CoresOk       = 4       # عدد أنوية المعالج المطلوب
    CoresWarn     = 2
    RamOkGB       = 16      # الرام المطلوبة
    RamWarnGB     = 8
    DdrOk         = @('DDR4', 'DDR5')
    DdrWarn       = @('DDR3')
    FreeOkGB      = 50      # مساحة فاضية على قرص النظام
    FreeWarnGB    = 20
    RefreshOkHz   = 60      # تحديث الشاشة
    LinkOkMbps    = 100     # سرعة وصلة الشبكة
    LinkWarnMbps  = 10
    MinScoreYes   = 85      # درجة الجاهزية اللي فوقها "جاهز"
    MinScoreCond  = 60      # أقل من كده "مش جاهز"
}

# ===========================================================================
#  2) أدوات مساعدة
# ===========================================================================
$Script:Notes = New-Object System.Collections.ArrayList   # ملاحظات فنية لو حاجة اتقفلت

function Add-Note {
    param([string]$Text)
    [void]$Script:Notes.Add($Text)
}

function Esc {
    param($v)
    if ($null -eq $v) { return '' }
    $s = [string]$v
    $s = $s.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
    return $s
}

function Txt {
    param($v)
    if ($null -eq $v) { return $NA }
    $s = ([string]$v).Trim()
    if ($s.Length -eq 0) { return $NA }
    return (Esc $s)
}

function Ltr {
    param($v)
    $t = Txt $v
    if ($t -eq $NA) { return $NA }
    return ('<span class="ltr">' + $t + '</span>')
}

function NumOrNA {
    param($v, [int]$dec = 0)
    if ($null -eq $v) { return $NA }
    try {
        $d = [double]$v
        if ([double]::IsNaN($d)) { return $NA }
        return $d.ToString('N' + $dec, [System.Globalization.CultureInfo]::InvariantCulture)
    } catch { return $NA }
}

function BytesToGB {
    param($bytes, [int]$dec = 0)
    if ($null -eq $bytes) { return $null }
    try {
        $b = [double]$bytes
        if ($b -le 0) { return $null }
        return [math]::Round($b / 1GB, $dec)
    } catch { return $null }
}

function Get-DdrName {
    param($code)
    if ($null -eq $code) { return $null }
    switch ([int]$code) {
        20 { return 'DDR' }
        21 { return 'DDR2' }
        22 { return 'DDR2 FB-DIMM' }
        24 { return 'DDR3' }
        26 { return 'DDR4' }
        27 { return 'LPDDR' }
        28 { return 'LPDDR2' }
        29 { return 'LPDDR3' }
        34 { return 'DDR5' }
        35 { return 'LPDDR5' }
        default { return $null }
    }
}

function Convert-LinkSpeedToMbps {
    param($s)
    if ([string]::IsNullOrWhiteSpace([string]$s)) { return $null }
    $str = [string]$s
    if ($str -match '([\d\.,]+)\s*(Gbps|Mbps|Kbps|bps)') {
        $num = [double]::Parse(($matches[1] -replace ',', '.'), [System.Globalization.CultureInfo]::InvariantCulture)
        switch ($matches[2]) {
            'Gbps' { return [math]::Round($num * 1000, 0) }
            'Mbps' { return [math]::Round($num, 0) }
            'Kbps' { return [math]::Round($num / 1000, 1) }
            'bps'  { return [math]::Round($num / 1000000, 1) }
        }
    }
    return $null
}

function Get-ProblemMeaning {
    param($code)
    if ($null -eq $code) { return $null }
    switch ([int]$code) {
        1  { return 'الجهاز مش متظبط صح' }
        3  { return 'الدرايفر تالف أو الذاكرة مضروبة' }
        10 { return 'الجهاز مش قادر يبدأ' }
        12 { return 'مش فاضي موارد للجهاز' }
        14 { return 'محتاج إعادة تشغيل' }
        18 { return 'الدرايفر محتاج إعادة تثبيت' }
        19 { return 'سجل الويندوز فيه مشكلة للجهاز' }
        21 { return 'الويندوز بيشيل الجهاز' }
        22 { return 'الجهاز متوقف يدويًا' }
        24 { return 'الجهاز مش موجود / متشال' }
        28 { return 'الدرايفر مش متثبت' }
        31 { return 'الويندوز مش قادر يحمّل الدرايفر' }
        32 { return 'خدمة الدرايفر مش شغالة' }
        37 { return 'الويندوز مش قادر يهيّئ الدرايفر' }
        43 { return 'الجهاز بلّغ عن فشل' }
        45 { return 'الجهاز مش موصول دلوقتي' }
        default { return $null }
    }
}

# ===========================================================================
#  3) قراءة العتاد
#     كل قراءة معزولة في try/catch — أي حاجة تفشل بتتكتب "مش متاح" مش رقم مخترع.
# ===========================================================================

function Get-SystemPart {
    $o = [ordered]@{
        HostName = $env:COMPUTERNAME; Manufacturer = $null; Model = $null
        OsName = $null; OsBuild = $null; OsArch = $null; OsVersion = $null
        Uptime = $null; Bios = $null; Cpu = $null; Cores = $null; Threads = $null; ClockGHz = $null
    }
    try {
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $o.OsName    = $os.Caption
        $o.OsBuild   = $os.BuildNumber
        $o.OsVersion = $os.Version
        $o.OsArch    = $os.OSArchitecture
        try {
            $up = (Get-Date) - $os.LastBootUpTime
            $o.Uptime = [math]::Round($up.TotalHours, 1)
        } catch { }
    } catch { Add-Note 'Win32_OperatingSystem: مقروءش' }

    try {
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $o.Manufacturer = $cs.Manufacturer
        $o.Model        = $cs.Model
    } catch { Add-Note 'Win32_ComputerSystem: مقروءش' }

    try {
        $bios = Get-CimInstance -ClassName Win32_BIOS -ErrorAction Stop
        $o.Bios = $bios.SMBIOSBIOSVersion
    } catch { }

    try {
        $cpu = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop)
        if ($cpu.Count -gt 0) {
            $c = $cpu[0]
            $o.Cpu    = ($c.Name -replace '\s+', ' ').Trim()
            $o.Cores  = $c.NumberOfCores
            $o.Threads = $c.NumberOfLogicalProcessors
            if ($c.MaxClockSpeed) { $o.ClockGHz = [math]::Round([double]$c.MaxClockSpeed / 1000, 2) }
        }
    } catch { Add-Note 'Win32_Processor: مقروءش' }

    return $o
}

function Get-RamPart {
    $r = [ordered]@{
        TotalGB = $null; SlotsTotal = $null; SlotsUsed = 0; MaxGB = $null
        Modules = @(); EmptySlots = @(); Generations = @(); SpeedsDiffer = $false; SpeedKnown = $false
    }

    try {
        $mods = @(Get-CimInstance -ClassName Win32_PhysicalMemory -ErrorAction Stop)
        foreach ($m in $mods) {
            $gen = Get-DdrName $m.SMBIOSMemoryType
            if (-not $gen) { $gen = Get-DdrName $m.MemoryType }
            $conf = $m.ConfiguredClockSpeed
            if (-not $conf -or [int]$conf -le 0) { $conf = $null }
            $rated = $m.Speed
            if (-not $rated -or [int]$rated -le 0) { $rated = $null }
            $r.Modules += [ordered]@{
                Slot       = $m.DeviceLocator
                Bank       = $m.BankLabel
                SizeGB     = (BytesToGB $m.Capacity 0)
                Generation = $gen
                Configured = $conf
                Rated      = $rated
                Maker      = $m.Manufacturer
                PartNumber = (([string]$m.PartNumber).Trim())
            }
            if ($gen -and ($r.Generations -notcontains $gen)) { $r.Generations += $gen }
        }
        $r.SlotsUsed = $r.Modules.Count
        $sum = 0
        foreach ($m in $r.Modules) { if ($m.SizeGB) { $sum += $m.SizeGB } }
        if ($sum -gt 0) { $r.TotalGB = $sum }
    } catch { Add-Note 'Win32_PhysicalMemory: مقروءش' }

    try {
        $arrs = @(Get-CimInstance -ClassName Win32_PhysicalMemoryArray -ErrorAction Stop)
        $slots = 0; $maxKb = 0
        foreach ($a in $arrs) {
            if ($a.MemoryDevices) { $slots += [int]$a.MemoryDevices }
            if ($a.MaxCapacityEx) { $maxKb += [double]$a.MaxCapacityEx }
            elseif ($a.MaxCapacity) { $maxKb += [double]$a.MaxCapacity }
        }
        if ($slots -gt 0) { $r.SlotsTotal = $slots }
        if ($maxKb -gt 0) { $r.MaxGB = [math]::Round($maxKb / 1MB, 0) }
    } catch { }

    if ($null -eq $r.TotalGB) {
        try {
            $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
            $r.TotalGB = BytesToGB $cs.TotalPhysicalMemory 0
        } catch { }
    }

    if ($r.SlotsTotal -and $r.SlotsTotal -gt $r.SlotsUsed) {
        for ($i = $r.SlotsUsed; $i -lt $r.SlotsTotal; $i++) { $r.EmptySlots += ($i + 1) }
    }

    # هل كل الشرائح شغالة على سرعتها المسجّلة؟
    $known = 0; $differ = 0
    foreach ($m in $r.Modules) {
        if ($m.Configured -and $m.Rated) {
            $known++
            if ([int]$m.Configured -lt [int]$m.Rated) { $differ++ }
        }
    }
    if ($known -gt 0) { $r.SpeedKnown = $true }
    if ($differ -gt 0) { $r.SpeedsDiffer = $true }

    return $r
}

function Get-DiskPart {
    $result = [ordered]@{ Disks = @(); SysDiskIndex = $null }

    # قرص النظام
    try {
        $sysLetter = $env:SystemDrive.TrimEnd(':')
        $part = Get-Partition -DriveLetter $sysLetter -ErrorAction Stop
        $result.SysDiskIndex = [int]$part.DiskNumber
    } catch { Add-Note 'Get-Partition: رقم قرص النظام مقروءش' }

    $phys = @()
    try { $phys = @(Get-PhysicalDisk -ErrorAction Stop) } catch { Add-Note 'Get-PhysicalDisk: مش متاح على الجهاز ده' }

    foreach ($p in $phys) {
        $bus = ''
        try { $bus = [string]$p.BusType } catch { }
        $media = ''
        try { $media = [string]$p.MediaType } catch { }
        $health = ''
        try { $health = [string]$p.HealthStatus } catch { }

        $kind = $null
        if ($media -eq 'SSD' -and $bus -eq 'NVMe') { $kind = 'SSD NVMe' }
        elseif ($media -eq 'SSD') { $kind = 'SSD' }
        elseif ($media -eq 'HDD') { $kind = 'HDD' }
        elseif ($bus -eq 'USB') { $kind = 'خارجي USB' }
        elseif ($media -eq 'Unspecified' -or $media -eq '') { $kind = $null }
        else { $kind = $media }

        $item = [ordered]@{
            Index = $null; Model = $p.FriendlyName; Kind = $kind; Bus = $bus
            SizeGB = (BytesToGB $p.Size 0); Health = $health
            Hours = $null; TempC = $null; Wear = $null; IsSystem = $false; Smart = $false
        }
        try { if ($null -ne $p.DeviceId) { $item.Index = [int]$p.DeviceId } } catch { }

        try {
            $rel = $p | Get-StorageReliabilityCounter -ErrorAction Stop
            if ($rel) {
                if ($null -ne $rel.PowerOnHours -and [int]$rel.PowerOnHours -gt 0) { $item.Hours = [int]$rel.PowerOnHours; $item.Smart = $true }
                if ($null -ne $rel.Temperature -and [int]$rel.Temperature -gt 0) { $item.TempC = [int]$rel.Temperature; $item.Smart = $true }
                if ($null -ne $rel.Wear -and [int]$rel.Wear -ge 0) { $item.Wear = [int]$rel.Wear; $item.Smart = $true }
            }
        } catch { }

        if ($null -ne $result.SysDiskIndex -and $null -ne $item.Index -and $item.Index -eq $result.SysDiskIndex) {
            $item.IsSystem = $true
        }
        $result.Disks += $item
    }

    # لو Storage مش موجود (نادر): نرجع لـ Win32_DiskDrive
    if ($result.Disks.Count -eq 0) {
        try {
            $dd = @(Get-CimInstance -ClassName Win32_DiskDrive -ErrorAction Stop)
            foreach ($d in $dd) {
                $iface = [string]$d.InterfaceType
                $kind = $null
                if ($d.Model -match 'NVMe') { $kind = 'SSD NVMe' }
                elseif ($iface -eq 'USB') { $kind = 'خارجي USB' }
                $result.Disks += [ordered]@{
                    Index = $d.Index; Model = $d.Model; Kind = $kind; Bus = $iface
                    SizeGB = (BytesToGB $d.Size 0); Health = $d.Status
                    Hours = $null; TempC = $null; Wear = $null
                    IsSystem = ($null -ne $result.SysDiskIndex -and $d.Index -eq $result.SysDiskIndex); Smart = $false
                }
            }
        } catch { Add-Note 'Win32_DiskDrive: مقروءش' }
    }

    if ($result.Disks.Count -gt 0 -and $null -eq $result.SysDiskIndex) {
        foreach ($d in $result.Disks) { if ($d.IsSystem) { $result.SysDiskIndex = $d.Index } }
    }

    return $result
}

function Get-VolumePart {
    $v = @()
    try {
        $ld = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction Stop)
        foreach ($d in $ld) {
            $sizeGB = BytesToGB $d.Size 0
            $freeGB = BytesToGB $d.FreeSpace 0
            $pct = $null
            if ($sizeGB -and $freeGB -and $sizeGB -gt 0) { $pct = [math]::Round(100 * $freeGB / $sizeGB, 0) }
            $v += [ordered]@{
                Letter = $d.DeviceID; Label = $d.VolumeName
                SizeGB = $sizeGB; FreeGB = $freeGB; FreePct = $pct
                IsSystem = ($d.DeviceID -eq $env:SystemDrive)
            }
        }
    } catch { Add-Note 'Win32_LogicalDisk: مقروءش' }
    return $v
}

function Get-DisplayPart {
    $list = @()
    try {
        $vc = @(Get-CimInstance -ClassName Win32_VideoController -ErrorAction Stop)
        foreach ($c in $vc) {
            $res = $null
            if ($c.CurrentHorizontalResolution -and $c.CurrentVerticalResolution) {
                $res = [string]$c.CurrentHorizontalResolution + '×' + [string]$c.CurrentVerticalResolution
            }
            $cur = $null
            if ($c.CurrentRefreshRate -and [int]$c.CurrentRefreshRate -gt 0) { $cur = [int]$c.CurrentRefreshRate }
            $max = $null
            if ($c.MaxRefreshRate -and [int]$c.MaxRefreshRate -gt 0 -and [int]$c.MaxRefreshRate -le 1000) { $max = [int]$c.MaxRefreshRate }
            $list += [ordered]@{
                Name = $c.Name; Res = $res; HzCur = $cur; HzMax = $max
                Driver = $c.DriverVersion; DriverDate = $c.DriverDate; Status = $c.Status
            }
        }
    } catch { Add-Note 'Win32_VideoController: مقروءش' }
    return $list
}

function Get-NetworkPart {
    $list = @()
    try {
        $na = @(Get-NetAdapter -Physical -ErrorAction Stop)
        foreach ($a in $na) {
            $mbps = Convert-LinkSpeedToMbps $a.LinkSpeed
            $type = 'سلكي'
            if ($a.PhysicalMediaType -match '802\.11' -or $a.InterfaceDescription -match 'Wi-?Fi|Wireless|WLAN') { $type = 'واي فاي' }
            $list += [ordered]@{
                Name = $a.Name; Desc = $a.InterfaceDescription; Type = $type
                Status = [string]$a.Status; SpeedText = [string]$a.LinkSpeed; Mbps = $mbps
                Mac = $a.MacAddress
            }
        }
    } catch {
        Add-Note 'Get-NetAdapter: مش متاح، جرّبنا Win32_NetworkAdapter'
        try {
            $wa = @(Get-CimInstance -ClassName Win32_NetworkAdapter -Filter 'PhysicalAdapter=True' -ErrorAction Stop)
            foreach ($a in $wa) {
                $mbps = $null
                if ($a.Speed -and [double]$a.Speed -gt 0) { $mbps = [math]::Round([double]$a.Speed / 1000000, 0) }
                $st = 'معطل'
                if ($a.NetEnabled) { $st = 'شغال' }
                $list += [ordered]@{
                    Name = $a.NetConnectionID; Desc = $a.Name; Type = 'شبكة'
                    Status = $st; SpeedText = $null; Mbps = $mbps; Mac = $a.MACAddress
                }
            }
        } catch { Add-Note 'Win32_NetworkAdapter: مقروءش' }
    }
    return $list
}

function Get-DriverPart {
    $bad = @(); $unknown = 0; $read = $false
    try {
        $pnp = @(Get-CimInstance -ClassName Win32_PnPEntity -Filter 'ConfigManagerErrorCode <> 0' -ErrorAction Stop)
        $read = $true
        foreach ($p in $pnp) {
            $code = $p.ConfigManagerErrorCode
            if ($null -eq $code -or [int]$code -eq 0) { continue }
            $bad += [ordered]@{
                Name = $p.Name; Class = $p.PNPClass; Code = $code
                Meaning = (Get-ProblemMeaning $code); Status = $p.Status
            }
        }
    } catch { Add-Note 'Win32_PnPEntity: مقروءش' }

    try {
        $unk = @(Get-PnpDevice -PresentOnly -Status 'Unknown' -ErrorAction Stop)
        $unknown = $unk.Count
    } catch { }

    return [ordered]@{ Bad = $bad; UnknownCount = $unknown; Read = $read }
}

function Get-PortPart {
    $r = [ordered]@{ Controllers = @(); UsbDevices = @(); UsbCount = 0; ComPorts = @() }
    try {
        $ctrls = @(Get-CimInstance -ClassName Win32_USBController -ErrorAction Stop)
        foreach ($c in $ctrls) {
            $n = [string]$c.Name
            $ver = 'USB'
            if ($n -match 'USB4|USB 4') { $ver = 'USB4' }
            elseif ($n -match '3\.2|3\.1|xHCI|eXtensible') { $ver = 'USB 3.x' }
            elseif ($n -match '2\.0|EHCI|Enhanced') { $ver = 'USB 2.0' }
            $r.Controllers += [ordered]@{ Name = $n; Ver = $ver }
        }
    } catch { Add-Note 'Win32_USBController: مقروءش' }

    try {
        $devs = @(Get-PnpDevice -PresentOnly -ErrorAction Stop | Where-Object {
            $_.Class -eq 'USB' -or $_.Class -eq 'USBDevice' -or $_.Class -eq 'HIDClass' -or $_.Class -eq 'Bluetooth'
        })
        $names = @()
        foreach ($d in $devs) {
            if ($d.FriendlyName -and $d.FriendlyName.Trim().Length -gt 0) { $names += $d.FriendlyName.Trim() }
        }
        $names = @($names | Sort-Object -Unique)
        $r.UsbCount = $devs.Count
        $r.UsbDevices = $names
    } catch { Add-Note 'Get-PnpDevice: قائمة الأجهزة الموصولة مقروءتش' }

    try {
        $ports = @(Get-CimInstance -ClassName Win32_SerialPort -ErrorAction Stop)
        foreach ($p in $ports) { $r.ComPorts += ($p.DeviceID + ' — ' + $p.Description) }
    } catch { }

    return $r
}

function Get-RealData {
    $d = [ordered]@{}
    $d.System   = Get-SystemPart
    $d.Ram      = Get-RamPart
    $disk       = Get-DiskPart
    $d.Disks    = @($disk.Disks)
    $d.Volumes  = @(Get-VolumePart)
    $d.Displays = @(Get-DisplayPart)
    $d.Networks = @(Get-NetworkPart)
    $d.Drivers  = Get-DriverPart
    $d.Ports    = Get-PortPart
    $d.IsSample = $false
    return $d
}

# ===========================================================================
#  4) بيانات النموذج — للشكل والتدريب بس، وبتتكتب عليها كلمة "نموذج" في كل صفحة
# ===========================================================================
function Get-SampleData {
    $d = [ordered]@{ IsSample = $true }
    $d.System = [ordered]@{
        HostName = 'SAMPLE-PC'; Manufacturer = 'Dell Inc.'; Model = 'Latitude 5410'
        OsName = 'Microsoft Windows 10 Pro'; OsBuild = '19045'; OsArch = '64-bit'
        OsVersion = '10.0.19045'; Uptime = 6.4; Bios = '1.9.3'
        Cpu = 'Intel(R) Core(TM) i5-1135G7 @ 2.40GHz'; Cores = 4; Threads = 8; ClockGHz = 2.4
    }
    $d.Ram = [ordered]@{
        TotalGB = 8; SlotsTotal = 2; SlotsUsed = 1; MaxGB = 64
        Modules = @(
            [ordered]@{ Slot = 'DIMM A'; Bank = 'BANK 0'; SizeGB = 8; Generation = 'DDR4'; Configured = 2666; Rated = 3200; Maker = 'Samsung'; PartNumber = 'M471A1K43DB1-CWE' }
        )
        EmptySlots = @(2); Generations = @('DDR4'); SpeedsDiffer = $true; SpeedKnown = $true
    }
    $d.Disks = @(
        [ordered]@{ Index = 0; Model = 'KBG40ZNS256G NVMe KIOXIA 256GB'; Kind = 'SSD NVMe'; Bus = 'NVMe'; SizeGB = 238; Health = 'Healthy'; Hours = 1240; TempC = 32; Wear = 3; IsSystem = $true; Smart = $true }
    )
    $d.Volumes = @(
        [ordered]@{ Letter = 'C:'; Label = 'Windows'; SizeGB = 237; FreeGB = 38; FreePct = 16; IsSystem = $true }
    )
    $d.Displays = @(
        [ordered]@{ Name = 'Intel(R) Iris(R) Xe Graphics'; Res = '1920×1080'; HzCur = 60; HzMax = 144; Driver = '31.0.101.4502'; DriverDate = '2023-11-08'; Status = 'OK' }
    )
    $d.Networks = @(
        [ordered]@{ Name = 'Wi-Fi'; Desc = 'Intel(R) Wi-Fi 6 AX201 160MHz'; Type = 'واي فاي'; Status = 'Up'; SpeedText = '866.7 Mbps'; Mbps = 867; Mac = '3C:58:C2:11:4A:9F' }
    )
    $d.Drivers = [ordered]@{
        Bad = @(
            [ordered]@{ Name = 'Bluetooth Device (RFCOMM Protocol TTY)'; Class = 'Bluetooth'; Code = 10; Meaning = 'الجهاز مش قادر يبدأ'; Status = 'Error' }
        )
        UnknownCount = 3
        Read = $true
    }
    $d.Ports = [ordered]@{
        Controllers = @(
            [ordered]@{ Name = 'Intel(R) USB 3.1 eXtensible Host Controller - 1.10 (Microsoft)'; Ver = 'USB 3.x' }
        )
        UsbDevices = @('USB Composite Device', 'Logitech USB Optical Mouse', 'Dell KB216 Wired Keyboard', 'Integrated Webcam', 'Generic USB Hub', 'USB Mass Storage Device', 'HP LaserJet M15w', 'Realtek USB GbE Family Controller')
        UsbCount = 8
        ComPorts = @('COM3 — Intel(R) Active Management Technology - SOL')
    }
    return $d
}

# ===========================================================================
#  5) التقييم — بنود واضحة، كل بند له وزن، والمجموع 100
# ===========================================================================
function New-Check {
    param($Label, $Found, $Target, $State, [int]$Max, $Advice)
    $points = 0
    switch ($State) {
        'ok'   { $points = $Max }
        'warn' { $points = [math]::Round($Max * 0.5, 0) }
        'na'   { $points = 0 }
        default { $points = 0 }
    }
    return [ordered]@{
        Label = $Label; Found = $Found; Target = $Target
        State = $State; Max = $Max; Points = $points; Advice = $Advice
    }
}

function Get-Assessment {
    param($d)

    $checks = New-Object System.Collections.ArrayList
    $B = $Baseline

    # ---- 1. نظام التشغيل
    $osState = 'na'; $osFound = $NA; $osAdvice = $null
    $arch = [string]$d.System.OsArch
    $build = $null
    if ($d.System.OsBuild) { try { $build = [int]$d.System.OsBuild } catch { } }
    $archTxt = $NA
    if ($arch -match '64') { $archTxt = '64 بت' }
    elseif ($arch -match '32') { $archTxt = '32 بت' }
    $osFound = ((Txt $d.System.OsName) + ' · بناء ' + (Txt $d.System.OsBuild) + ' · ' + $archTxt)
    if ($build -ne $null) {
        if ($arch -notmatch '64') { $osState = 'err'; $osAdvice = 'الويندوز 32-بت. أدوات الاستوديو محتاجة ويندوز 64-بت. لازم تثبيت نسخة 64-بت.' }
        elseif ($build -lt 10240) { $osState = 'err'; $osAdvice = 'الويندوز قديم جدًا. لازم ترقية لويندوز 10 نسخة 2004 أو ويندوز 11.' }
        elseif ($build -lt $B.OsMinBuild) { $osState = 'warn'; $osAdvice = ('الويندوز أقدم من المطلوب (بناء ' + $build + ' والمطلوب ' + $B.OsMinBuild + '). حدّث الويندوز من Settings > Update & Security.') }
        else { $osState = 'ok' }
    }
    [void]$checks.Add((New-Check 'نظام التشغيل' $osFound 'ويندوز 10 (بناء 19041+) أو ويندوز 11 · 64-بت' $osState 12 $osAdvice))

    # ---- 2. المعالج
    $coreState = 'na'; $coreAdvice = $null
    $cores = $d.System.Cores
    if ($null -eq $cores) { $cores = $d.System.Threads }
    $coreFound = (Txt $cores) + ' نواة'
    if ($d.System.Threads) { $coreFound = (Txt $cores) + ' نواة · ' + (Txt $d.System.Threads) + ' مسار' }
    if ($null -ne $cores) {
        if ([int]$cores -ge $B.CoresOk) { $coreState = 'ok' }
        elseif ([int]$cores -ge $B.CoresWarn) { $coreState = 'warn'; $coreAdvice = ('المعالج ' + $cores + ' نواة. الأدوات بتشتغل أحسن على ' + $B.CoresOk + ' أنوية.') }
        else { $coreState = 'err'; $coreAdvice = 'المعالج ضعيف جدًا لتشغيل أدوات الاستوديو.' }
    }
    [void]$checks.Add((New-Check 'المعالج' $coreFound ($B.CoresOk.ToString() + ' أنوية على الأقل') $coreState 10 $coreAdvice))

    # ---- 3. الرام
    $ramState = 'na'; $ramAdvice = $null
    $ramFound = $NA
    if ($null -ne $d.Ram.TotalGB) {
        $ramFound = (Txt $d.Ram.TotalGB) + ' جيجا'
        if ([double]$d.Ram.TotalGB -ge $B.RamOkGB) { $ramState = 'ok' }
        elseif ([double]$d.Ram.TotalGB -ge $B.RamWarnGB) {
            $ramState = 'warn'
            $add = ($B.RamOkGB - [double]$d.Ram.TotalGB)
            $ramAdvice = ('الرام ' + $d.Ram.TotalGB + ' جيجا، والمطلوب ' + $B.RamOkGB + '. محتاج ' + $add + ' جيجا زيادة.')
            if ($d.Ram.EmptySlots -and $d.Ram.EmptySlots.Count -gt 0) {
                $ramAdvice += (' فيه سلوت فاضي (رقم ' + ($d.Ram.EmptySlots -join ' و ') + ')، فالتزويد سهل.')
            } else {
                $ramAdvice += ' مفيش سلوت فاضي، فالمطلوب تبديل الشرائح بشرائح أكبر.'
            }
        }
        else { $ramState = 'err'; $ramAdvice = ('الرام ' + $d.Ram.TotalGB + ' جيجا — أقل من الحد اللي الأدوات بتشتغل عليه.') }
    }
    [void]$checks.Add((New-Check 'الرام' $ramFound ($B.RamOkGB.ToString() + ' جيجا على الأقل') $ramState 20 $ramAdvice))

    # ---- 4. جيل الرام
    $genState = 'na'; $genAdvice = $null
    $genFound = $NA
    if ($d.Ram.Generations -and $d.Ram.Generations.Count -gt 0) {
        $genFound = ($d.Ram.Generations -join ' + ')
        $ok = $true; $warn = $false
        foreach ($g in $d.Ram.Generations) {
            if ($B.DdrOk -notcontains $g) { $ok = $false }
            if ($B.DdrWarn -contains $g) { $warn = $true }
        }
        if ($ok) { $genState = 'ok' }
        elseif ($warn) { $genState = 'warn'; $genAdvice = ('الرام ' + $genFound + '. الأدوات بتحتاج DDR4 أو DDR5 عشان السرعة.') }
        else { $genState = 'err'; $genAdvice = ('الرام ' + $genFound + ' — قديمة جدًا لأدوات الاستوديو.') }
    }
    [void]$checks.Add((New-Check 'جيل الرام' $genFound 'DDR4 أو DDR5' $genState 8 $genAdvice))

    # ---- 5. سرعة الرام (الشغالة مقابل المسجّلة)
    $spdState = 'na'; $spdAdvice = $null; $spdFound = $NA
    if ($d.Ram.SpeedKnown) {
        $pairs = @()
        foreach ($m in $d.Ram.Modules) {
            if ($m.Configured -and $m.Rated) {
                $pairs += ('شغالة ' + (Txt $m.Configured) + ' · مسجّلة ' + (Txt $m.Rated))
            }
        }
        if ($pairs.Count -gt 0) { $spdFound = (($pairs -join ' · ') + ' ميجاهرتز') }
        if ($d.Ram.SpeedsDiffer) {
            $spdState = 'warn'
            $spdAdvice = 'الرام شغالة أبطأ من سرعتها المسجّلة. فعّل XMP/DOCP من الـBIOS، أو راجع إن الشرائح متوافقة مع اللوحة.'
        } else { $spdState = 'ok' }
    }
    [void]$checks.Add((New-Check 'سرعة الرام' $spdFound 'السرعة الشغالة = المسجّلة' $spdState 7 $spdAdvice))

    # ---- 6. قرص النظام SSD
    $ssdState = 'na'; $ssdAdvice = $null; $ssdFound = $NA
    $sysDisk = $null
    foreach ($disk in $d.Disks) { if ($disk.IsSystem) { $sysDisk = $disk } }
    if ($null -eq $sysDisk -and $d.Disks.Count -eq 1) { $sysDisk = $d.Disks[0] }
    if ($null -ne $sysDisk) {
        $ssdFound = (Txt $sysDisk.Kind)
        if ($sysDisk.Model) { $ssdFound = $ssdFound + ' — ' + (Txt $sysDisk.Model) }
        if ($sysDisk.Kind -match 'SSD') { $ssdState = 'ok' }
        elseif ($sysDisk.Kind -match 'HDD') { $ssdState = 'err'; $ssdAdvice = 'قرص النظام HDD. أدوات الاستوديو بتحتاج SSD — الفرق في السرعة هنا هو الفرق بين أداة بتفتح في ثانية وأداة بتعلّ.' }
        elseif ($null -eq $sysDisk.Kind) { $ssdState = 'na' }
        else { $ssdState = 'warn'; $ssdAdvice = ('قرص النظام نوعه ' + $sysDisk.Kind + ' — الأفضل SSD داخلي.') }
    }
    [void]$checks.Add((New-Check 'قرص النظام' $ssdFound 'SSD (NVMe أو SATA)' $ssdState 15 $ssdAdvice))

    # ---- 7. المساحة الفاضية على قرص النظام
    $freeState = 'na'; $freeAdvice = $null; $freeFound = $NA
    $sysVol = $null
    foreach ($v in $d.Volumes) { if ($v.IsSystem) { $sysVol = $v } }
    if ($null -ne $sysVol -and $null -ne $sysVol.FreeGB) {
        $freeFound = ((Txt $sysVol.FreeGB) + ' جيجا فاضية من ' + (Txt $sysVol.SizeGB) + ' على ' + (Txt $sysVol.Letter))
        if ([double]$sysVol.FreeGB -ge $Baseline.FreeOkGB) { $freeState = 'ok' }
        elseif ([double]$sysVol.FreeGB -ge $Baseline.FreeWarnGB) { $freeState = 'warn'; $freeAdvice = ('فاضل ' + $sysVol.FreeGB + ' جيجا على ' + $sysVol.Letter + '. سيب ' + $Baseline.FreeOkGB + ' جيجا على الأقل — موديلات الأدوات بتاخد مساحة.') }
        else { $freeState = 'err'; $freeAdvice = ('فاضل ' + $sysVol.FreeGB + ' جيجا بس على ' + $sysVol.Letter + '. لازم مساحة تتفرّغ أو قرص أكبر قبل التركيب.') }
    }
    [void]$checks.Add((New-Check 'مساحة قرص النظام' $freeFound ($Baseline.FreeOkGB.ToString() + ' جيجا فاضية على الأقل') $freeState 10 $freeAdvice))

    # ---- 8. صحة القرص (SMART)
    $hlState = 'na'; $hlAdvice = $null; $hlFound = $NA
    $hlParts = @(); $anyWarn = $false; $anyErr = $false
    foreach ($disk in $d.Disks) {
        if ($disk.Health) {
            $hlParts += (Get-HealthAr $disk.Health)
            if ($disk.Health -match 'Unhealthy|Failed') { $anyErr = $true }
            elseif ($disk.Health -match 'Warning') { $anyWarn = $true }
        }
    }
    if ($hlParts.Count -gt 0) {
        $hlFound = ($hlParts -join ' · ')
        if ($anyErr) { $hlState = 'err'; $hlAdvice = 'قرص فيه تحذير صحة خطير. اعمل نسخة احتياطية فورًا وبدّله قبل أي تركيب.' }
        elseif ($anyWarn) { $hlState = 'warn'; $hlAdvice = 'صحة قرص فيها تحذير. خد نسخة احتياطية وراقب القرص.' }
        else { $hlState = 'ok' }
    }
    [void]$checks.Add((New-Check 'صحة القرص (SMART)' $hlFound 'Healthy' $hlState 8 $hlAdvice))

    # ---- 9. تحديث الشاشة
    $hzState = 'na'; $hzAdvice = $null; $hzFound = $NA
    $bestHz = $null
    foreach ($disp in $d.Displays) {
        if ($null -ne $disp.HzCur) { if ($null -eq $bestHz -or $disp.HzCur -gt $bestHz) { $bestHz = $disp.HzCur } }
    }
    if ($null -ne $bestHz) {
        $hzFound = (Txt $bestHz) + ' هرتز'
        $maxHz = $null
        foreach ($disp in $d.Displays) { if ($disp.HzMax -and ($null -eq $maxHz -or $disp.HzMax -gt $maxHz)) { $maxHz = $disp.HzMax } }
        if ($maxHz) { $hzFound = $hzFound + ' (أقصى ' + $maxHz + ')' }
        if ([int]$bestHz -ge $Baseline.RefreshOkHz) { $hzState = 'ok' }
        else { $hzState = 'warn'; $hzAdvice = ('الشاشة شغالة ' + $bestHz + ' هرتز. راجع إعداد التحديث في Windows وكابل الشاشة.') }
        if ($maxHz -and [int]$bestHz -lt [int]$maxHz -and $hzState -eq 'ok') {
            $hzAdvice = ('الشاشة بتشغل ' + $bestHz + ' هرتز من أصل ' + $maxHz + '. اظبط التحديث من Settings > Display > Advanced لتحسين الراحة أثناء الشغل.')
        }
    }
    [void]$checks.Add((New-Check 'تحديث الشاشة' $hzFound ($Baseline.RefreshOkHz.ToString() + ' هرتز على الأقل') $hzState 4 $hzAdvice))

    # ---- 10. الشبكة
    $netState = 'na'; $netAdvice = $null; $netFound = $NA
    $bestMbps = $null; $upCount = 0
    foreach ($n in $d.Networks) {
        if ($n.Status -eq 'Up' -or $n.Status -eq 'شغال') { $upCount++ }
        if ($null -ne $n.Mbps -and $n.Status -match 'Up|شغال') {
            if ($null -eq $bestMbps -or $n.Mbps -gt $bestMbps) { $bestMbps = $n.Mbps }
        }
    }
    if ($upCount -gt 0 -and $null -ne $bestMbps) {
        $netFound = (Txt $bestMbps) + ' ميجابت/ث'
        if ([double]$bestMbps -ge $Baseline.LinkOkMbps) { $netState = 'ok' }
        elseif ([double]$bestMbps -ge $Baseline.LinkWarnMbps) { $netState = 'warn'; $netAdvice = ('وصلة الشبكة ' + $bestMbps + ' ميجابت/ث. كفاية للتحميل، بس التحديثات والتفعيل هياخدوا وقت.') }
        else { $netState = 'warn'; $netAdvice = 'وصلة الشبكة بطيئة جدًا. الأدوات بتشتغل أوفلاين، بس التحديثات هتتعذّب.' }
    } elseif ($d.Networks.Count -gt 0) {
        $netState = 'warn'; $netFound = 'مفيش كارت شغال'; $netAdvice = 'مفيش كارت شبكة شغال دلوقتي. الأدوات بتشتغل أوفلاين، بس التفعيل والتحديثات محتاجين نت.'
    }
    [void]$checks.Add((New-Check 'الشبكة' $netFound ($Baseline.LinkOkMbps.ToString() + ' ميجابت/ث على الأقل') $netState 3 $netAdvice))

    # ---- 11. الدرايفرات
    $drvState = 'na'; $drvAdvice = $null; $drvFound = $NA
    $badCount = 0
    if ($d.Drivers -and $null -ne $d.Drivers.Bad) { $badCount = $d.Drivers.Bad.Count }
    if ($d.Drivers -ne $null -and $d.Drivers.Read) {
        $drvFound = (Txt $badCount) + ' جهاز فيه مشكلة درايفر'
        if ($badCount -eq 0) { $drvState = 'ok' }
        elseif ($badCount -le 2) {
            $drvState = 'warn'
            $names = @()
            foreach ($b in $d.Drivers.Bad) { if ($b.Name) { $names += $b.Name } }
            $drvAdvice = ('أجهزة بدرايفر فيه مشكلة: ' + ($names -join ' · ') + '. حدّث الدرايفر من Device Manager أو من موقع الشركة المصنّعة.')
        }
        else {
            $drvState = 'err'
            $drvAdvice = ('فيه ' + $badCount + ' جهاز بدرايفر فيه مشكلة. الجهاز محتاج تسطيب درايفرات من الأول قبل التركيب.')
        }
    }
    [void]$checks.Add((New-Check 'الدرايفرات' $drvFound 'مفيش جهاز بدرايفر فيه مشكلة' $drvState 3 $drvAdvice))

    # ---- الدرجة والحكم
    $maxAvail = 0; $earned = 0; $errCount = 0; $warnCount = 0; $naCount = 0
    foreach ($c in $checks) {
        if ($c.State -eq 'na') { $naCount++; continue }
        $maxAvail += $c.Max
        $earned += $c.Points
        if ($c.State -eq 'err') { $errCount++ }
        if ($c.State -eq 'warn') { $warnCount++ }
    }

    $score = $null
    if ($maxAvail -gt 0) { $score = [int][math]::Round(100 * $earned / $maxAvail, 0) }

    # لو مقدرناش نقرا نص أوزان الفحص، الحكم مينفعش يبقى "جاهز"
    $incomplete = $false
    if ($maxAvail -lt 60) { $incomplete = $true }

    $verdict = 'no'
    if ($incomplete) { $verdict = 'unknown' }
    elseif ($null -eq $score) { $verdict = 'no' }
    elseif ($errCount -gt 0) { $verdict = 'no' }
    elseif ($score -ge $Baseline.MinScoreYes) { $verdict = 'yes' }
    elseif ($score -ge $Baseline.MinScoreCond) { $verdict = 'cond' }
    else { $verdict = 'no' }

    return [ordered]@{
        Checks = $checks; Score = $score; Verdict = $verdict
        ErrCount = $errCount; WarnCount = $warnCount; NaCount = $naCount
        Earned = $earned; MaxAvail = $maxAvail; Incomplete = $incomplete
    }
}

# ===========================================================================
#  6) التقرير — HTML عربي RTL بهوية Mr Network، ملف واحد مستقل
# ===========================================================================

function Get-ReportCss {
    return @'
@font-face{font-family:'Tajawal';font-style:normal;font-weight:400;src:url(data:font/woff2;base64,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) format('woff2');unicode-range:U+0600-06FF,U+0750-077F,U+0870-0891,U+0897-08E1,U+08E3-08FF,U+200C-200E,U+2010-2011,U+204F,U+2E41,U+FB50-FDFF,U+FE70-FE74,U+FE76-FEFC}
@font-face{font-family:'Tajawal';font-style:normal;font-weight:400;src:url(data:font/woff2;base64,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) format('woff2');unicode-range:U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD}
@font-face{font-family:'Tajawal';font-style:normal;font-weight:700;src:url(data:font/woff2;base64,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) format('woff2');unicode-range:U+0600-06FF,U+0750-077F,U+0870-0891,U+0897-08E1,U+08E3-08FF,U+200C-200E,U+2010-2011,U+204F,U+2E41,U+FB50-FDFF,U+FE70-FE74,U+FE76-FEFC}
@font-face{font-family:'Tajawal';font-style:normal;font-weight:700;src:url(data:font/woff2;base64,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) format('woff2');unicode-range:U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD}
@font-face{font-family:'Tajawal';font-style:normal;font-weight:800;src:url(data:font/woff2;base64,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) format('woff2');unicode-range:U+0600-06FF,U+0750-077F,U+0870-0891,U+0897-08E1,U+08E3-08FF,U+200C-200E,U+2010-2011,U+204F,U+2E41,U+FB50-FDFF,U+FE70-FE74,U+FE76-FEFC}
@font-face{font-family:'Tajawal';font-style:normal;font-weight:800;src:url(data:font/woff2;base64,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) format('woff2');unicode-range:U+0000-00FF,U+0131,U+0152-0153,U+02BB-02BC,U+02C6,U+02DA,U+02DC,U+0304,U+0308,U+0329,U+2000-206F,U+20AC,U+2122,U+2191,U+2193,U+2212,U+2215,U+FEFF,U+FFFD}

:root{
  --ink:#080B11;--bg:#0B0F17;--panel:#111827;--panel2:#161F2F;--line:#22304A;
  --gold:#C98A4B;--gold2:#9C6535;--gold-soft:rgba(201,138,75,.14);
  --text:#EDF1F7;--muted:#93A0B4;--ok:#3FB950;--warn:#E3B341;--err:#F85149;
}
*{box-sizing:border-box}
html,body{margin:0;padding:0}
body{
  background:
    radial-gradient(1100px 560px at 85% -8%, rgba(201,138,75,.13), transparent 62%),
    radial-gradient(900px 520px at 0% 6%, rgba(43,89,140,.18), transparent 58%),
    var(--bg);
  color:var(--text);
  font-family:'Tajawal','Segoe UI',Tahoma,system-ui,sans-serif;
  line-height:1.7;font-size:15.5px;
  -webkit-font-smoothing:antialiased;
  padding-bottom:40px;
}
body.sample::before{
  content:'نموذج';position:fixed;top:50%;left:50%;transform:translate(-50%,-50%) rotate(-16deg);
  font-size:190px;font-weight:800;color:rgba(227,179,65,.045);letter-spacing:8px;
  pointer-events:none;z-index:0;white-space:nowrap;
}
.wrap{max-width:1140px;margin:0 auto;padding:0 24px;position:relative;z-index:1}
h1,h2,h3,h4{margin:0;line-height:1.35;font-weight:800;letter-spacing:-.2px}
p{margin:0}
.ltr{direction:ltr;unicode-bidi:embed;display:inline-block}
.muted{color:var(--muted)}
.small{font-size:13px}
.mono{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;font-size:13px;direction:ltr;unicode-bidi:embed}

/* ---------- header ---------- */
.top{border-bottom:1px solid rgba(34,48,74,.8);background:linear-gradient(180deg,rgba(8,11,17,.94),rgba(8,11,17,.55));backdrop-filter:blur(10px)}
.trow{display:flex;align-items:center;gap:14px;height:76px}
.logo{width:38px;height:38px;flex:0 0 auto}
.bname{font-weight:800;font-size:19px;line-height:1.2}
.bname small{display:block;font-size:10.5px;font-weight:700;color:var(--muted);letter-spacing:1.2px;line-height:1.4}
.thead{margin-inline-start:auto;text-align:left;line-height:1.4}
.thead .t1{font-size:14.5px;font-weight:800;color:var(--gold)}
.thead .t2{font-size:12.5px;color:var(--muted)}

/* ---------- sample banner ---------- */
.samplebar{display:flex;align-items:center;gap:12px;justify-content:center;background:linear-gradient(90deg,#E3B341,#F3CE72);
  color:#241A05;font-weight:800;font-size:14.5px;padding:11px 16px;border-radius:12px;margin:18px 0 0;border:1px solid #F3CE72}
.samplebar span{font-weight:700}

/* ---------- verdict ---------- */
.verdict{display:flex;gap:30px;align-items:center;margin:24px 0 0;padding:26px 28px;border-radius:20px;
  border:1px solid var(--line);background:radial-gradient(760px 300px at 92% -30%, rgba(201,138,75,.16), transparent 62%),linear-gradient(180deg,#131C2B,#0C121C)}
.verdict.v-yes{border-color:rgba(63,185,80,.35);box-shadow:inset 0 0 0 1px rgba(63,185,80,.08)}
.verdict.v-cond{border-color:rgba(227,179,65,.38);box-shadow:inset 0 0 0 1px rgba(227,179,65,.08)}
.verdict.v-no{border-color:rgba(248,81,73,.38);box-shadow:inset 0 0 0 1px rgba(248,81,73,.08)}
.verdict.v-unknown{border-color:rgba(147,160,180,.38);box-shadow:inset 0 0 0 1px rgba(147,160,180,.08)}
.ring{width:132px;height:132px;flex:0 0 auto}
.ringnum{font-family:'Tajawal',sans-serif;font-size:34px;font-weight:800;fill:var(--text)}
.ringsub{font-family:'Tajawal',sans-serif;font-size:11px;font-weight:700;fill:#93A0B4}
.vbody{flex:1 1 auto;min-width:0}
.vq{font-size:14px;font-weight:700;color:var(--muted);margin-bottom:6px}
.va{font-size:31px;font-weight:800;line-height:1.32;margin-bottom:10px}
.vd{font-size:15px;color:#C3CEDE;max-width:66ch}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin-top:16px}
.chip{font-size:12.5px;font-weight:700;color:#C6D2E4;background:#0F1725;border:1px solid var(--line);padding:5px 11px;border-radius:999px}
.chip b{color:var(--gold);font-weight:800}

/* ---------- fix list ---------- */
.fixes{margin-top:18px;display:grid;gap:10px}
@media(min-width:900px){.fixes{grid-template-columns:1fr 1fr}}
.fix{display:flex;gap:12px;align-items:flex-start;background:linear-gradient(180deg,#131B28,#0F1622);
  border:1px solid var(--line);border-inline-start:3px solid var(--warn);border-radius:12px;padding:13px 16px}
.fix.err{border-inline-start-color:var(--err)}
.fix .ico{flex:0 0 auto;width:26px;height:26px;border-radius:50%;display:grid;place-items:center;font-size:13px;font-weight:800;background:rgba(227,179,65,.16);color:#E3B341;border:1px solid rgba(227,179,65,.4)}
.fix.err .ico{background:rgba(248,81,73,.16);color:#FF9492;border-color:rgba(248,81,73,.45)}
.fix.ok{border-inline-start-color:#3FB950}
.fix.ok .ico{background:rgba(63,185,80,.16);color:#7EE787;border-color:rgba(63,185,80,.45)}
.fix .ft{font-weight:800;font-size:14.5px;margin-bottom:2px}
.fix .fd{font-size:13.5px;color:#B9C4D4}
.fix .fb{font-size:12px;font-weight:800;color:var(--muted);margin-top:6px}

/* ---------- cards ---------- */
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(206px,1fr));gap:13px;margin-top:14px}
.card{background:linear-gradient(180deg,var(--panel),#0D141F);border:1px solid var(--line);border-radius:15px;padding:16px 17px}
.card .ct{display:flex;align-items:center;gap:8px;font-size:12.5px;font-weight:800;color:var(--gold);margin-bottom:11px;letter-spacing:.2px}
.card .row{display:flex;justify-content:space-between;gap:10px;padding:5px 0;border-bottom:1px dashed rgba(34,48,74,.55);font-size:13.5px}
.card .row:last-child{border-bottom:0}
.card .k{color:var(--muted)}
.card .v{font-weight:700;text-align:left;font-size:13.5px;overflow-wrap:anywhere}
.bar{height:6px;background:#1B2436;border-radius:99px;overflow:hidden;margin-top:9px}
.bar>i{display:block;height:100%;border-radius:99px;background:linear-gradient(90deg,var(--gold2),var(--gold))}
.bar>i.ok{background:linear-gradient(90deg,#2E8F3F,var(--ok))}
.bar>i.warn{background:linear-gradient(90deg,#9C7B1F,var(--warn))}
.bar>i.err{background:linear-gradient(90deg,#A32D28,var(--err))}

/* ---------- sections & tables ---------- */
.sec{margin-top:34px}
.sec h2{font-size:19px;display:flex;align-items:center;gap:10px;margin-bottom:4px}
.sec h2::before{content:'';width:5px;height:19px;border-radius:3px;background:var(--gold);display:block}
.sec .sub{font-size:13px;color:var(--muted);margin-bottom:12px}
.tblwrap{border:1px solid var(--line);border-radius:14px;overflow:hidden;background:#0E1521}
table{width:100%;border-collapse:collapse;font-size:13.5px}
th{background:#141D2C;color:#B9C4D4;font-weight:800;font-size:12.5px;text-align:right;padding:10px 13px;border-bottom:1px solid var(--line);white-space:nowrap}
td{padding:10px 13px;border-bottom:1px solid rgba(34,48,74,.5);vertical-align:middle}
tr:last-child td{border-bottom:0}
tr:nth-child(even) td{background:rgba(22,31,47,.32)}
.b{display:inline-flex;align-items:center;gap:5px;font-size:12px;font-weight:800;padding:2px 9px;border-radius:999px;border:1px solid;white-space:nowrap}
.b-ok{color:#7EE787;border-color:rgba(63,185,80,.45);background:rgba(63,185,80,.12)}
.b-warn{color:#F0CC6B;border-color:rgba(227,179,65,.45);background:rgba(227,179,65,.12)}
.b-err{color:#FF9492;border-color:rgba(248,81,73,.45);background:rgba(248,81,73,.12)}
.b-na{color:#9AA7BA;border-color:rgba(147,160,180,.35);background:rgba(147,160,180,.1)}
.b-gold{color:var(--gold);border-color:rgba(201,138,75,.45);background:var(--gold-soft)}
.dots{display:flex;flex-wrap:wrap;gap:6px;margin-top:6px}
.dot{font-size:12px;background:#101827;border:1px solid var(--line);border-radius:8px;padding:3px 9px;color:#C3CEDE}
details.notes{margin-top:26px;border:1px solid var(--line);border-radius:12px;background:#0D141F;padding:0 16px}
details.notes summary{cursor:pointer;padding:12px 0;font-weight:800;font-size:13.5px;color:var(--muted)}
details.notes ul{margin:0 0 12px;padding-inline-start:20px;font-size:13px;color:#B9C4D4}

/* ---------- CTA ---------- */
.cta{margin-top:26px;display:flex;align-items:center;gap:20px;justify-content:space-between;flex-wrap:wrap;
  border:1px solid rgba(201,138,75,.35);background:linear-gradient(90deg,rgba(201,138,75,.12),rgba(201,138,75,.03));
  border-radius:16px;padding:18px 22px}
.cta .ctat{font-weight:800;font-size:15px;color:var(--gold);margin-bottom:3px}
.cta .ctad{font-size:13.5px;color:#C3CEDE;max-width:70ch}
.cta .ctab{font-weight:800;font-size:14px;background:var(--gold);color:#1A1206;padding:10px 18px;border-radius:11px;white-space:nowrap;text-decoration:none}

/* ---------- footer ---------- */
footer{margin-top:38px;border-top:1px solid var(--line);padding-top:22px}
.fgrid{display:flex;gap:24px;justify-content:space-between;flex-wrap:wrap;align-items:flex-start}
.fbrand{display:flex;gap:11px;align-items:center}
.fbrand .logo{width:32px;height:32px}
.fname{font-weight:800;font-size:16px}
.fname small{display:block;font-size:10px;letter-spacing:1px;color:var(--muted);font-weight:700}
.fine{font-size:12.5px;color:var(--muted);margin-top:8px;max-width:38ch}
.credit{font-size:13px;color:#B9C4D4;text-align:left;line-height:1.9}
.credit b{color:var(--text)}
.credit a{color:var(--gold);text-decoration:none}
.legal{margin-top:18px;font-size:11.5px;color:#6E7A8C;border-top:1px dashed rgba(34,48,74,.7);padding-top:12px;line-height:1.8}
@media print{
  body{background:#fff;color:#111;padding:0}
  body.sample::before{display:none}
  .top,.verdict,.card,.tblwrap,details.notes{background:#fff!important;border-color:#D6DEE9!important}
  .va,.bname,.fname,.credit b{color:#111!important}
  .vd,.muted,.credit,.sec .sub,th{color:#3A4658!important}
  th{background:#EEF2F7!important}
  tr:nth-child(even) td{background:#F7F9FC!important}
  td,th{border-color:#DDE4EE!important}
  .chip{background:#F2F5FA!important;border-color:#DDE4EE!important;color:#33415A!important}
  *{-webkit-print-color-adjust:exact;print-color-adjust:exact}
}
'@
}

function Get-StateBadge {
    param($s)
    switch ($s) {
        'ok'   { return '<span class="b b-ok">تمام</span>' }
        'warn' { return '<span class="b b-warn">تحتاج تحسين</span>' }
        'err'  { return '<span class="b b-err">مانعة</span>' }
        default { return '<span class="b b-na">مش متاح</span>' }
    }
}

function Get-HealthBadge {
    param($h)
    if ([string]::IsNullOrWhiteSpace([string]$h)) { return '<span class="b b-na">مش متاح</span>' }
    $ar = Esc (Get-HealthAr $h)
    if ($h -match 'Unhealthy|Failed') { return ('<span class="b b-err">' + $ar + '</span>') }
    if ($h -match 'Warning') { return ('<span class="b b-warn">' + $ar + '</span>') }
    if ($h -match 'Healthy|OK') { return ('<span class="b b-ok">' + $ar + '</span>') }
    return ('<span class="b b-na">' + (Esc $h) + '</span>')
}

function Get-HealthAr {
    param($h)
    if ([string]::IsNullOrWhiteSpace([string]$h)) { return $NA }
    if ($h -match 'Unhealthy|Failed') { return 'تالفة' }
    if ($h -match 'Warning') { return 'تحذير' }
    if ($h -match 'Healthy|OK') { return 'سليمة' }
    return [string]$h
}

function Get-VerdictText {
    param($verdict, $score, $errCount, $warnCount)
    $fixes = $errCount + $warnCount
    switch ($verdict) {
        'yes' {
            return @{
                Answer = 'أيوه — الجهاز ده ينفع'
                Detail = ('كل المتطلبات الأساسية موجودة، ودرجة الجاهزية ' + $score + ' من 100. مفيش حاجة مانعة للتركيب.')
                Color  = '#3FB950'
            }
        }
        'cond' {
            $word = 'حاجات'
            if ($fixes -eq 1) { $word = 'حاجة واحدة' }
            elseif ($fixes -eq 2) { $word = 'حاجتين' }
            return @{
                Answer = ('ينفع، بس بعد إصلاح ' + $fixes + ' ' + $word)
                Detail = ('الأساسيات موجودة، ودرجة الجاهزية ' + $score + ' من 100. قائمة الإصلاح تحت بتقول إيه الناقص بالظبط، وبعدها الجهاز يبقى جاهز.')
                Color  = '#E3B341'
            }
        }
        'unknown' {
            return @{
                Answer = 'مش قادر أفحص الجهاز'
                Detail = ('مقدرناش نقرا بيانات كفاية من الجهاز. الحكم مينفعش يتقال على قراءة ناقصة، ومش هنخترع أرقام. شغّل الأداة على ويندوز 10 أو 11 وكرر المحاولة.')
                Color  = '#93A0B4'
            }
        }
        default {
            $word = 'حاجة'
            if ($fixes -gt 2) { $word = 'حاجات' }
            if ($fixes -eq 2) { $word = 'حاجتين' }
            return @{
                Answer = 'لأ — مش جاهز دلوقتي'
                Detail = ('فيه ' + $fixes + ' ' + $word + ' لازم تتصلح قبل التركيب، ودرجة الجاهزية ' + $score + ' من 100. قائمة الإصلاح تحت مرتّبة بالأهم.')
                Color  = '#F85149'
            }
        }
    }
}
function New-HtmlReport {
    param($d, $a, [string]$Path)

    $isSample = $false
    if ($d.IsSample) { $isSample = $true }
    $now      = Get-Date
    $stamp    = $now.ToString('yyyy-MM-dd HH:mm')
    $reportId = ('MN-' + $now.ToString('yyMMdd') + '-' + (Get-Random -Minimum 1000 -Maximum 9999))
    if ($isSample) { $reportId = 'MN-SAMPLE' }

    $v = Get-VerdictText $a.Verdict $a.Score $a.ErrCount $a.WarnCount
    $vColor = $v.Color

    # درجة الحكم على الرينج
    $scoreTxt = '—'
    $dashOff  = 326.73
    if ($null -ne $a.Score) {
        $scoreTxt = [string]$a.Score
        $dashOff  = [math]::Round(326.73 * (1 - ($a.Score / 100)), 1)
    }

    $b = New-Object System.Text.StringBuilder

    # ---------- head ----------
    [void]$b.AppendLine('<!doctype html>')
    [void]$b.AppendLine('<html lang="ar" dir="rtl">')
    [void]$b.AppendLine('<head>')
    [void]$b.AppendLine('<meta charset="utf-8">')
    [void]$b.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    $title = 'تقرير فحص جهاز — Mr Network'
    if ($isSample) { $title = 'تقرير فحص جهاز (نموذج) — Mr Network' }
    [void]$b.AppendLine('<title>' + (Esc $title) + '</title>')
    [void]$b.AppendLine('<meta name="generator" content="MrNetwork-DeviceCheck ' + $ToolVersion + '">')
    [void]$b.AppendLine('<style>')
    [void]$b.AppendLine('@@CSS@@')
    [void]$b.AppendLine('</style>')
    [void]$b.AppendLine('</head>')
    if ($isSample) { [void]$b.AppendLine('<body class="sample">') } else { [void]$b.AppendLine('<body>') }

    $logoSvg = '<svg class="logo" viewBox="0 0 64 64" fill="none" aria-hidden="true"><path d="M32 5 55.4 18.5v27L32 59 8.6 45.5v-27z" stroke="#C98A4B" stroke-width="3" stroke-linejoin="round"/><circle cx="32" cy="23" r="5.2" fill="#C98A4B"/><circle cx="20.5" cy="42" r="5.2" fill="#C98A4B"/><circle cx="43.5" cy="42" r="5.2" fill="#C98A4B"/><path d="M32 23 20.5 42M32 23l11.5 19M20.5 42h23" stroke="#C98A4B" stroke-width="2.4" stroke-linecap="round"/></svg>'

    # ---------- header ----------
    [void]$b.AppendLine('<div class="top"><div class="wrap trow">')
    [void]$b.AppendLine($logoSvg)
    [void]$b.AppendLine('<div class="bname">مستر نيتورك<small>MR NETWORK · DEVICE CHECK</small></div>')
    [void]$b.AppendLine('<div class="thead"><div class="t1">تقرير فحص جهاز</div><div class="t2">' + (Esc $stamp) + ' · ' + (Esc $reportId) + '</div></div>')
    [void]$b.AppendLine('</div></div>')

    [void]$b.AppendLine('<div class="wrap">')

    if ($isSample) {
        [void]$b.AppendLine('<div class="samplebar">⚠ <span>بيانات نموذج — مش قراءة حقيقية من جهاز.</span> الشكل والترتيب حقيقيين، والأرقام اللي جوه من جهاز افتراضي عشان تشوف التقرير قبل ما تشغّله.</div>')
    }

    # ---------- verdict ----------
    [void]$b.AppendLine('<div class="verdict v-' + $a.Verdict + '">')
    [void]$b.AppendLine('<svg class="ring" viewBox="0 0 120 120">')
    [void]$b.AppendLine('<circle cx="60" cy="60" r="52" fill="none" stroke="#1B2436" stroke-width="9"/>')
    [void]$b.AppendLine('<circle cx="60" cy="60" r="52" fill="none" stroke="' + $vColor + '" stroke-width="9" stroke-linecap="round" stroke-dasharray="326.7" stroke-dashoffset="' + $dashOff + '" transform="rotate(-90 60 60)"/>')
    [void]$b.AppendLine('<text x="60" y="62" text-anchor="middle" class="ringnum">' + $scoreTxt + '</text>')
    [void]$b.AppendLine('<text x="60" y="82" text-anchor="middle" class="ringsub">من 100</text>')
    [void]$b.AppendLine('</svg>')
    [void]$b.AppendLine('<div class="vbody">')
    [void]$b.AppendLine('<div class="vq">الجهاز ده ينفع نركّب عليه أدوات الاستوديو؟</div>')
    [void]$b.AppendLine('<div class="va">' + (Esc $v.Answer) + '</div>')
    [void]$b.AppendLine('<div class="vd">' + (Esc $v.Detail) + '</div>')

    $devName = ''
    if ($d.System.Manufacturer -and $d.System.Model) { $devName = ([string]$d.System.Manufacturer + ' ' + [string]$d.System.Model) }
    elseif ($d.System.Model) { $devName = [string]$d.System.Model }
    $ramChip = 'رام مش متاح'
    if ($null -ne $d.Ram.TotalGB) { $ramChip = 'رام ' + (Txt $d.Ram.TotalGB) + ' جيجا' }
    $diskChip = 'قرص مش متاح'
    if ($d.Disks.Count -gt 0) {
        $diskChip = 'قرص ' + (Txt $d.Disks.Count)
        if ($d.Disks[0].Kind) { $diskChip = (Txt $d.Disks[0].Kind) }
    }

    [void]$b.AppendLine('<div class="chips">')
    [void]$b.AppendLine('<span class="chip">الجهاز: <b>' + (Txt $d.System.HostName) + '</b></span>')
    if ($devName) { [void]$b.AppendLine('<span class="chip">' + (Txt $devName) + '</span>') }
    [void]$b.AppendLine('<span class="chip">' + (Txt $d.System.OsName) + '</span>')
    [void]$b.AppendLine('<span class="chip">' + $ramChip + '</span>')
    [void]$b.AppendLine('<span class="chip">' + $diskChip + '</span>')
    if ($d.System.Cores) { [void]$b.AppendLine('<span class="chip">' + (Txt $d.System.Cores) + ' أنوية</span>') }
    [void]$b.AppendLine('</div>')
    [void]$b.AppendLine('</div></div>')

    # ---------- fix list ----------
    $fixes = @()
    foreach ($c in $a.Checks) { if ($c.State -eq 'err' -or $c.State -eq 'warn') { $fixes += $c } }
    $fixes = @($fixes | Sort-Object -Property @{ Expression = { if ($_.State -eq 'err') { 0 } else { 1 } } })

    [void]$b.AppendLine('<div class="sec"><h2>قائمة الإصلاح</h2>')
    if ($a.Incomplete) {
        [void]$b.AppendLine('<div class="sub">الفحص نفسه ناقص، فالحكم مش محسوب. التفاصيل تحت.</div>')
    } elseif ($fixes.Count -eq 0) {
        [void]$b.AppendLine('<div class="sub">مفيش حاجة محتاجة إصلاح. الجهاز جاهز زي ما هو.</div>')
    } else {
        [void]$b.AppendLine('<div class="sub">اللي محتاج يتظبط قبل التركيب — الأهم الأول.</div>')
    }
    [void]$b.AppendLine('<div class="fixes">')
    if ($a.Incomplete) {
        [void]$b.AppendLine('<div class="fix err"><span class="ico">✕</span><div><div class="ft">الفحص ناقص — مقدرناش نقرا أغلب بيانات الجهاز</div>')
        [void]$b.AppendLine('<div class="fd">اتقرا ' + (Txt $a.MaxAvail) + ' من 100 من بنود الفحص بس. غالبًا الأداة اشتغلت على نظام غير ويندوز، أو الويندوز مقفول الصلاحيات. شغّلها على ويندوز 10 أو 11 وكرر المحاولة.</div></div></div>')
    } elseif ($fixes.Count -eq 0) {
        [void]$b.AppendLine('<div class="fix ok"><span class="ico">✔</span><div><div class="ft">الجهاز مستوفي كل بنود الفحص</div><div class="fd">مفيش حاجة محتاجة إصلاح قبل التركيب.</div></div></div>')
    }
    foreach ($c in $fixes) {
        $cls = 'fix'
        $icon = '<span class="ico">!</span>'
        if ($c.State -eq 'err') { $cls = 'fix err'; $icon = '<span class="ico">✕</span>' }
        [void]$b.AppendLine('<div class="' + $cls + '">')
        [void]$b.AppendLine($icon)
        [void]$b.AppendLine('<div><div class="ft">' + (Esc $c.Label) + '</div>')
        [void]$b.AppendLine('<div class="fd">' + (Esc $c.Found) + '</div>')
        if ($c.Advice) { [void]$b.AppendLine('<div class="fd">' + (Esc $c.Advice) + '</div>') }
        [void]$b.AppendLine('<div class="fb">المطلوب: ' + (Esc $c.Target) + '</div></div>')
        [void]$b.AppendLine('</div>')
    }
    [void]$b.AppendLine('</div></div>')

    # ---------- spec cards ----------
    [void]$b.AppendLine('<div class="sec"><h2>الجهاز في نظرة</h2><div class="sub">اللي اتقرا من الجهاز نفسه.</div>')
    [void]$b.AppendLine('<div class="cards">')

    # المعالج
    [void]$b.AppendLine('<div class="card"><div class="ct">المعالج</div>')
    [void]$b.AppendLine('<div class="row"><span class="k">الموديل</span><span class="v">' + (Txt $d.System.Cpu) + '</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">الأنوية</span><span class="v">' + (Txt $d.System.Cores) + ' نواة · ' + (Txt $d.System.Threads) + ' مسار</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">التردد</span><span class="v">' + (Txt $d.System.ClockGHz) + ' جيجاهرتز</span></div>')
    [void]$b.AppendLine('</div>')

    # الرام
    [void]$b.AppendLine('<div class="card"><div class="ct">الرام</div>')
    [void]$b.AppendLine('<div class="row"><span class="k">الإجمالي</span><span class="v">' + (Txt $d.Ram.TotalGB) + ' جيجا</span></div>')
    $slotsTxt = $NA
    if ($null -ne $d.Ram.SlotsTotal) { $slotsTxt = (Txt $d.Ram.SlotsUsed) + ' من ' + (Txt $d.Ram.SlotsTotal) }
    elseif ($null -ne $d.Ram.SlotsUsed) { $slotsTxt = (Txt $d.Ram.SlotsUsed) + ' شرائح' }
    [void]$b.AppendLine('<div class="row"><span class="k">الشرائح</span><span class="v">' + $slotsTxt + '</span></div>')
    $genTxt = $NA
    if ($d.Ram.Generations -and $d.Ram.Generations.Count -gt 0) { $genTxt = ($d.Ram.Generations -join ' + ') }
    [void]$b.AppendLine('<div class="row"><span class="k">النوع</span><span class="v">' + (Txt $genTxt) + '</span></div>')
    $spdTxt = $NA
    if ($d.Ram.Modules.Count -gt 0 -and $d.Ram.Modules[0].Configured) { $spdTxt = (Txt $d.Ram.Modules[0].Configured) + ' ميجاهرتز' }
    [void]$b.AppendLine('<div class="row"><span class="k">السرعة</span><span class="v">' + $spdTxt + '</span></div>')
    [void]$b.AppendLine('</div>')

    # التخزين
    [void]$b.AppendLine('<div class="card"><div class="ct">التخزين</div>')
    $sysKind = $NA
    if ($d.Disks.Count -gt 0 -and $d.Disks[0].Kind) { $sysKind = $d.Disks[0].Kind }
    foreach ($disk in $d.Disks) { if ($disk.IsSystem -and $disk.Kind) { $sysKind = $disk.Kind } }
    [void]$b.AppendLine('<div class="row"><span class="k">قرص النظام</span><span class="v">' + (Txt $sysKind) + '</span></div>')
    $volFree = $NA; $volPct = 0; $volCls = 'err'
    foreach ($vol in $d.Volumes) {
        if ($vol.IsSystem) {
            $volFree = (Txt $vol.FreeGB) + ' جيجا فاضية'
            if ($null -ne $vol.FreePct) { $volPct = [int]$vol.FreePct }
            $volCls = 'err'
            if ($volPct -ge 25) { $volCls = 'ok' } elseif ($volPct -ge 12) { $volCls = 'warn' }
        }
    }
    [void]$b.AppendLine('<div class="row"><span class="k">المساحة</span><span class="v">' + $volFree + '</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">الأقراص</span><span class="v">' + (Txt $d.Disks.Count) + '</span></div>')
    [void]$b.AppendLine('<div class="bar"><i class="' + $volCls + '" style="width:' + $volPct + '%"></i></div>')
    [void]$b.AppendLine('</div>')

    # الشاشة
    [void]$b.AppendLine('<div class="card"><div class="ct">الشاشة</div>')
    $hzTxt = $NA; $resTxt = $NA; $gpuTxt = $NA
    if ($d.Displays.Count -gt 0) {
        $gpuTxt = $d.Displays[0].Name
        $resTxt = $d.Displays[0].Res
        if ($d.Displays[0].HzCur) {
            $hzTxt = (Txt $d.Displays[0].HzCur) + ' هرتز'
            if ($d.Displays[0].HzMax) { $hzTxt = $hzTxt + ' من ' + $d.Displays[0].HzMax }
        }
    }
    [void]$b.AppendLine('<div class="row"><span class="k">الكارت</span><span class="v">' + (Txt $gpuTxt) + '</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">الدقة</span><span class="v">' + (Txt $resTxt) + '</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">التحديث</span><span class="v">' + $hzTxt + '</span></div>')
    [void]$b.AppendLine('</div>')

    # الشبكة
    [void]$b.AppendLine('<div class="card"><div class="ct">الشبكة</div>')
    $netName = $NA; $netSpeed = $NA; $netStatus = $NA; $netType = $NA
    if ($d.Networks.Count -gt 0) {
        $netName = $d.Networks[0].Name
        $netSpeed = $d.Networks[0].SpeedText
        $netStatus = $d.Networks[0].Status
        $netType = $d.Networks[0].Type
    }
    [void]$b.AppendLine('<div class="row"><span class="k">الكارت</span><span class="v">' + (Txt $netName) + '</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">النوع</span><span class="v">' + (Txt $netType) + '</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">السرعة</span><span class="v">' + (Txt $netSpeed) + '</span></div>')
    [void]$b.AppendLine('<div class="row"><span class="k">الحالة</span><span class="v">' + (Txt $netStatus) + '</span></div>')
    [void]$b.AppendLine('</div>')

    [void]$b.AppendLine('</div></div>')

    # ---------- RAM detail ----------
    [void]$b.AppendLine('<div class="sec"><h2>الرام بالتفصيل</h2>')
    $slotLine = ('سلوتس: ' + (Txt $d.Ram.SlotsUsed) + ' مشغول من ' + (Txt $d.Ram.SlotsTotal))
    if ($d.Ram.EmptySlots -and $d.Ram.EmptySlots.Count -gt 0) { $slotLine = $slotLine + ' · فاضي: ' + ($d.Ram.EmptySlots -join '، ') }
    if ($d.Ram.MaxGB) { $slotLine = $slotLine + ' · أقصى دعم للوحة: ' + $d.Ram.MaxGB + ' جيجا' }
    [void]$b.AppendLine('<div class="sub">' + (Esc $slotLine) + '</div>')
    [void]$b.AppendLine('<div class="tblwrap"><table><thead><tr><th>السلوت</th><th>الحجم</th><th>النوع</th><th>سرعة شغالة</th><th>سرعة مسجّلة</th><th>الشركة</th><th>الموديل</th></tr></thead><tbody>')
    if ($d.Ram.Modules.Count -eq 0) {
        [void]$b.AppendLine('<tr><td colspan="7" class="muted">مش متاح — مقدرناش نقرا شرائح الرام.</td></tr>')
    }
    foreach ($m in $d.Ram.Modules) {
        $speedFlag = ''
        if ($m.Configured -and $m.Rated -and [int]$m.Configured -lt [int]$m.Rated) { $speedFlag = ' <span class="b b-warn">أبطأ</span>' }
        [void]$b.AppendLine('<tr><td>' + (Txt $m.Slot) + '</td><td>' + (Txt $m.SizeGB) + ' جيجا</td><td>' + (Txt $m.Generation) + '</td><td>' + (Txt $m.Configured) + ' ميجاهرتز' + $speedFlag + '</td><td>' + (Txt $m.Rated) + ' ميجاهرتز</td><td>' + (Txt $m.Maker) + '</td><td>' + (Ltr $m.PartNumber) + '</td></tr>')
    }
    [void]$b.AppendLine('</tbody></table></div></div>')

    # ---------- Storage detail ----------
    [void]$b.AppendLine('<div class="sec"><h2>التخزين والصحة</h2><div class="sub">نوع القرص وصحته وساعات تشغيله.</div>')
    [void]$b.AppendLine('<div class="tblwrap"><table><thead><tr><th>القرص</th><th>النوع</th><th>السعة</th><th>الصحة</th><th>ساعات التشغيل</th><th>الحرارة</th><th>التآكل</th></tr></thead><tbody>')
    if ($d.Disks.Count -eq 0) {
        [void]$b.AppendLine('<tr><td colspan="7" class="muted">مش متاح — مقدرناش نقرا الأقراص.</td></tr>')
    }
    foreach ($disk in $d.Disks) {
        $sysMark = ''
        if ($disk.IsSystem) { $sysMark = ' <span class="b b-gold">النظام</span>' }
        $hoursTxt = $NA
        if ($null -ne $disk.Hours) { $hoursTxt = (Txt $disk.Hours) + ' ساعة' }
        $tempTxt = $NA
        if ($null -ne $disk.TempC) { $tempTxt = (Txt $disk.TempC) + '°' }
        $wearTxt = $NA
        if ($null -ne $disk.Wear) { $wearTxt = (Txt $disk.Wear) + '%' }
        [void]$b.AppendLine('<tr><td>' + (Txt $disk.Model) + $sysMark + '</td><td>' + (Txt $disk.Kind) + '</td><td>' + (Txt $disk.SizeGB) + ' جيجا</td><td>' + (Get-HealthBadge $disk.Health) + '</td><td>' + $hoursTxt + '</td><td>' + $tempTxt + '</td><td>' + $wearTxt + '</td></tr>')
    }
    [void]$b.AppendLine('</tbody></table></div>')

    if ($d.Volumes.Count -gt 0) {
        [void]$b.AppendLine('<div class="tblwrap" style="margin-top:12px"><table><thead><tr><th>الدرايف</th><th>الاسم</th><th>الإجمالي</th><th>الفاضي</th><th>نسبة الفاضي</th></tr></thead><tbody>')
        foreach ($vol in $d.Volumes) {
            $pct = 0
            if ($null -ne $vol.FreePct) { $pct = [int]$vol.FreePct }
            $barCls = 'err'
            if ($pct -ge 25) { $barCls = 'ok' } elseif ($pct -ge 12) { $barCls = 'warn' }
            [void]$b.AppendLine('<tr><td>' + (Txt $vol.Letter) + '</td><td>' + (Txt $vol.Label) + '</td><td>' + (Txt $vol.SizeGB) + ' جيجا</td><td>' + (Txt $vol.FreeGB) + ' جيجا</td><td style="min-width:140px">' + (Txt $vol.FreePct) + '%<div class="bar"><i class="' + $barCls + '" style="width:' + $pct + '%"></i></div></td></tr>')
        }
        [void]$b.AppendLine('</tbody></table></div>')
    }
    [void]$b.AppendLine('</div>')

    # ---------- Display detail ----------
    [void]$b.AppendLine('<div class="sec"><h2>الشاشة والكارت</h2><div class="sub">التحديث الشغال مقابل أقصى تحديث بيدعمه الكارت.</div>')
    [void]$b.AppendLine('<div class="tblwrap"><table><thead><tr><th>الكارت</th><th>الدقة</th><th>التحديث الشغال</th><th>أقصى تحديث</th><th>إصدار الدرايفر</th></tr></thead><tbody>')
    if ($d.Displays.Count -eq 0) {
        [void]$b.AppendLine('<tr><td colspan="5" class="muted">مش متاح — مقدرناش نقرا كارت الشاشة.</td></tr>')
    }
    foreach ($disp in $d.Displays) {
        $curTxt = $NA; $maxTxt = $NA
        if ($disp.HzCur) { $curTxt = (Txt $disp.HzCur) + ' هرتز' }
        if ($disp.HzMax) { $maxTxt = (Txt $disp.HzMax) + ' هرتز' }
        [void]$b.AppendLine('<tr><td>' + (Txt $disp.Name) + '</td><td>' + (Ltr $disp.Res) + '</td><td>' + $curTxt + '</td><td>' + $maxTxt + '</td><td>' + (Ltr $disp.Driver) + '</td></tr>')
    }
    [void]$b.AppendLine('</tbody></table></div></div>')

    # ---------- Network detail ----------
    [void]$b.AppendLine('<div class="sec"><h2>الشبكة</h2><div class="sub">كروت الشبكة وسرعة الوصلة.</div>')
    [void]$b.AppendLine('<div class="tblwrap"><table><thead><tr><th>الكارت</th><th>الوصف</th><th>النوع</th><th>الحالة</th><th>السرعة</th><th>الماك</th></tr></thead><tbody>')
    if ($d.Networks.Count -eq 0) {
        [void]$b.AppendLine('<tr><td colspan="6" class="muted">مش متاح — مقدرناش نقرا كروت الشبكة.</td></tr>')
    }
    foreach ($net in $d.Networks) {
        $spd = $net.SpeedText
        if (-not $spd -and $net.Mbps) { $spd = (Txt $net.Mbps) + ' ميجابت/ث' }
        [void]$b.AppendLine('<tr><td>' + (Txt $net.Name) + '</td><td>' + (Txt $net.Desc) + '</td><td>' + (Txt $net.Type) + '</td><td>' + (Txt $net.Status) + '</td><td>' + (Txt $spd) + '</td><td>' + (Ltr $net.Mac) + '</td></tr>')
    }
    [void]$b.AppendLine('</tbody></table></div></div>')

    # ---------- Drivers ----------
    [void]$b.AppendLine('<div class="sec"><h2>الدرايفرات والأجهزة</h2><div class="sub">أي جهاز ويندوز مش قادر يشغّله، وكل اللي موصول بالجهاز.</div>')
    [void]$b.AppendLine('<div class="tblwrap"><table><thead><tr><th>الجهاز</th><th>النوع</th><th>كود المشكلة</th><th>المعنى</th></tr></thead><tbody>')
    $badCount = 0
    if ($d.Drivers -and $d.Drivers.Bad) { $badCount = $d.Drivers.Bad.Count }
    if ($badCount -eq 0) {
        [void]$b.AppendLine('<tr><td colspan="4" class="muted">مفيش جهاز بدرايفر فيه مشكلة. كل حاجة متسطبة.</td></tr>')
    }
    foreach ($bad in $d.Drivers.Bad) {
        $mean = $bad.Meaning
        if (-not $mean) { $mean = 'مش متاح' }
        [void]$b.AppendLine('<tr><td>' + (Txt $bad.Name) + '</td><td>' + (Txt $bad.Class) + '</td><td>' + (Txt $bad.Code) + '</td><td>' + (Txt $mean) + '</td></tr>')
    }
    [void]$b.AppendLine('</tbody></table></div>')

    # المنافذ
    $ctrlLine = $NA
    if ($d.Ports.Controllers.Count -gt 0) {
        $ctrlParts = @()
        foreach ($ctrl in $d.Ports.Controllers) { $ctrlParts += $ctrl.Ver }
        $ctrlLine = (($ctrlParts | Sort-Object -Unique) -join ' · ')
    }
    [void]$b.AppendLine('<div class="cards" style="margin-top:12px;grid-template-columns:1fr;max-width:620px">')
    [void]$b.AppendLine('<div class="card"><div class="ct">المنافذ</div>')
    [void]$b.AppendLine('<div class="row"><span class="k">إصدارات USB</span><span class="v">' + (Txt $ctrlLine) + '</span></div>')
    $usbTxt = $NA
    if ($null -ne $d.Ports.UsbCount) {
        $usbTxt = (Txt $d.Ports.UsbCount) + ' أجهزة'
        if ([int]$d.Ports.UsbCount -eq 1) { $usbTxt = 'جهاز واحد' }
        if ([int]$d.Ports.UsbCount -eq 0) { $usbTxt = 'مفيش' }
    }
    [void]$b.AppendLine('<div class="row"><span class="k">أجهزة موصولة</span><span class="v">' + $usbTxt + '</span></div>')
    $comTxt = 'مفيش'
    if ($d.Ports.ComPorts.Count -gt 0) { $comTxt = (Txt $d.Ports.ComPorts.Count) + ' منفذ' }
    [void]$b.AppendLine('<div class="row"><span class="k">منافذ تسلسلية (COM)</span><span class="v">' + $comTxt + '</span></div>')
    [void]$b.AppendLine('</div></div>')

    if ($d.Ports.UsbDevices.Count -gt 0) {
        [void]$b.AppendLine('<div class="dots">')
        $i = 0
        foreach ($dev in $d.Ports.UsbDevices) {
            if ($i -ge 16) { break }
            [void]$b.AppendLine('<span class="dot">' + (Esc $dev) + '</span>')
            $i++
        }
        if ($d.Ports.UsbDevices.Count -gt 16) {
            [void]$b.AppendLine('<span class="dot">+ ' + ($d.Ports.UsbDevices.Count - 16) + ' كمان</span>')
        }
        [void]$b.AppendLine('</div>')
    }
    [void]$b.AppendLine('</div>')

    # ---------- checks table ----------
    [void]$b.AppendLine('<div class="sec"><h2>إزاي طلع الحكم</h2>')
    $readCount = $a.Checks.Count - $a.NaCount
    $scoreLine = ('اتقرا ' + $readCount + ' بند من ' + $a.Checks.Count)
    if ($a.NaCount -gt 0) { $scoreLine = $scoreLine + ' · ' + $a.NaCount + ' بند مش متاح على الجهاز ده واتشال من الحساب' }
    if ($null -ne $a.Score) { $scoreLine = $scoreLine + ' · الدرجة النهائية ' + $a.Score + ' من 100' }
    [void]$b.AppendLine('<div class="sub">' + (Esc $scoreLine) + '. البنود اللي مش متاحة بتتكتب "مش متاح" ومش بتتحسب — مفيش رقم مخترع.</div>')
    [void]$b.AppendLine('<div class="tblwrap"><table><thead><tr><th>البند</th><th>اللي لقيناه</th><th>المطلوب</th><th>الحالة</th><th>النقاط</th></tr></thead><tbody>')
    foreach ($c in $a.Checks) {
        $pts = (Txt $c.Points) + ' من ' + (Txt $c.Max)
        if ($c.State -eq 'na') { $pts = '—' }
        [void]$b.AppendLine('<tr><td>' + (Esc $c.Label) + '</td><td>' + (Esc $c.Found) + '</td><td class="muted">' + (Esc $c.Target) + '</td><td>' + (Get-StateBadge $c.State) + '</td><td>' + $pts + '</td></tr>')
    }
    [void]$b.AppendLine('</tbody></table></div></div>')

    # ---------- technical notes ----------
    if ($Script:Notes.Count -gt 0) {
        [void]$b.AppendLine('<details class="notes"><summary>ملاحظات فنية (للدعم — مش جزء من الحكم)</summary><ul>')
        foreach ($n in $Script:Notes) { [void]$b.AppendLine('<li>' + (Esc $n) + '</li>') }
        [void]$b.AppendLine('</ul></details>')
    }

    # ---------- CTA ----------
    $ctaText = 'الجهاز محتاج شغل قبل التركيب. ابعت التقرير وأنا أقولك يتصلح إزاي، أو نركّب على جهاز تاني.'
    if ($a.Verdict -eq 'yes') { $ctaText = 'الجهاز جاهز. الخطوة الجاية التركيب والتظبيط على بياناتك وتدريب الفريق.' }
    elseif ($a.Verdict -eq 'cond') { $ctaText = 'الجهاز ينفع بعد الإصلاح. ابعت التقرير وأنا أقولك يتصلح إيه بالظبط وإيه اللي مش مستاهل.' }
    elseif ($a.Verdict -eq 'unknown') { $ctaText = 'الفحص مكتملش. شغّل الأداة على ويندوز 10 أو 11 تاني، ولو نفس الحكاية ابعت التقرير وأنا أتابع معاك.' }
    [void]$b.AppendLine('<div class="cta"><div><div class="ctat">الخطوة الجاية</div><div class="ctad">' + (Esc $ctaText) + '</div></div>')
    [void]$b.AppendLine('<a class="ctab" href="https://wa.me/201008013940">واتساب 01008013940</a></div>')

    # ---------- footer ----------
    [void]$b.AppendLine('<footer><div class="fgrid">')
    [void]$b.AppendLine('<div><div class="fbrand">' + $logoSvg + '<div class="fname">مستر نيتورك<small>MR NETWORK · AI STUDIO</small></div></div>')
    [void]$b.AppendLine('<div class="fine">أدوات بتشتغل على جهازك. مفيش بيانات بتطلع برة. التقرير ده اتولد على الجهاز نفسه، والسكربت اللي عمله مش بيفتح أي اتصال بالإنترنت.</div></div>')
    [void]$b.AppendLine('<div class="credit">تصميم وتنفيذ <b>المهندس أحمد حمدي</b><br>')
    [void]$b.AppendLine('واتساب: <a href="https://wa.me/201008013940">01008013940</a> · <a href="tel:+201274011228">01274011228</a><br>')
    [void]$b.AppendLine('البريد: <a href="mailto:Ahmed.Hamdi01008013@gmail.com">Ahmed.Hamdi01008013@gmail.com</a></div>')
    [void]$b.AppendLine('</div>')
    [void]$b.AppendLine('<div class="legal">© 2026 المهندس أحمد حمدي — كل الحقوق محفوظة. برنامج ملكية خاصة؛ الاستخدام أو التوزيع أو التعديل بمقتضى <span class="ltr">LICENSE-AR.md</span> / <span class="ltr">LICENSE-EN.md</span>. · تقرير رقم ' + (Esc $reportId) + ' · أداة ' + $ToolName + ' v' + $ToolVersion + '</div>')
    [void]$b.AppendLine('</footer>')

    [void]$b.AppendLine('</div>')   # wrap
    [void]$b.AppendLine('</body></html>')

    $html = $b.ToString()
    $html = $html.Replace('@@CSS@@', (Get-ReportCss))

    $dir = Split-Path -Parent $Path
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $enc = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $html, $enc)

    return $Path
}

# ===========================================================================
#  7) التشغيل
# ===========================================================================
function Write-Line {
    param([string]$Text, [string]$Color = 'Gray')
    try { Write-Host $Text -ForegroundColor $Color } catch { Write-Host $Text }
}

try {
    Write-Line ''
    Write-Line '  ============================================================' 'DarkYellow'
    Write-Line ('    فحص جهاز Mr Network  ·  MrNetwork-DeviceCheck v' + $ToolVersion) 'DarkYellow'
    Write-Line '  ============================================================' 'DarkYellow'
    Write-Line ''

    if ($Sample) {
        Write-Line '  تشغيل بنمط النموذج: التقرير هيطلع ببيانات نموذج معلَّمة، مش قراءة من الجهاز.' 'Yellow'
    } else {
        Write-Line '  بيقرا عتاد الجهاز... (ثواني)' 'Gray'
    }

    $data = $null
    if ($Sample) { $data = Get-SampleData } else { $data = Get-RealData }

    Write-Line '  بيحسب الحكم...' 'Gray'
    $assessment = Get-Assessment $data

    # مكان التقرير
    $targetDir = $OutDir
    if ([string]::IsNullOrWhiteSpace($targetDir)) {
        try { $targetDir = [Environment]::GetFolderPath('Desktop') } catch { }
        if ([string]::IsNullOrWhiteSpace($targetDir) -or -not (Test-Path $targetDir)) {
            try { $targetDir = $PSScriptRoot } catch { }
        }
        if ([string]::IsNullOrWhiteSpace($targetDir)) { $targetDir = $env:TEMP }
    }

    $stampName = (Get-Date).ToString('yyyy-MM-dd_HHmm')
    $fileName = 'MrNetwork-DeviceCheck-' + $stampName + '.html'
    if ($Sample) { $fileName = 'MrNetwork-DeviceCheck-SAMPLE-' + $stampName + '.html' }
    $fullPath = Join-Path $targetDir $fileName

    Write-Line '  بيكتب التقرير...' 'Gray'
    $written = New-HtmlReport -d $data -a $assessment -Path $fullPath

    # ملخص على الشاشة
    $fixCount = $assessment.ErrCount + $assessment.WarnCount
    $fixWord = 'حاجات'
    if ($fixCount -eq 1) { $fixWord = 'حاجة واحدة' }
    elseif ($fixCount -eq 2) { $fixWord = 'حاجتين' }
    $verdictText = 'مش جاهز دلوقتي'
    $verdictColor = 'Red'
    if ($assessment.Verdict -eq 'yes') { $verdictText = 'جاهز للتركيب'; $verdictColor = 'Green' }
    elseif ($assessment.Verdict -eq 'cond') { $verdictText = 'ينفع بعد إصلاح ' + $fixCount + ' ' + $fixWord; $verdictColor = 'Yellow' }
    elseif ($assessment.Verdict -eq 'unknown') { $verdictText = 'مقدرناش نقرا الجهاز'; $verdictColor = 'DarkGray' }
    elseif ($fixCount -gt 0) { $verdictText = 'مش جاهز — ' + $fixCount + ' ' + $fixWord + ' لازم تتصلح' }

    Write-Line ''
    Write-Line '  ------------------------------------------------------------' 'DarkGray'
    Write-Line ('   الحكم: ' + $verdictText) $verdictColor
    if ($null -ne $assessment.Score) { Write-Line ('   الدرجة: ' + $assessment.Score + ' من 100') 'Gray' }
    Write-Line '  ------------------------------------------------------------' 'DarkGray'
    if ($assessment.ErrCount -gt 0 -or $assessment.WarnCount -gt 0) {
        Write-Line '   محتاج إصلاح:' 'Gray'
        foreach ($c in $assessment.Checks) {
            if ($c.State -eq 'err') { Write-Line ('     ✕ ' + $c.Label) 'Red' }
            elseif ($c.State -eq 'warn') { Write-Line ('     ! ' + $c.Label) 'Yellow' }
        }
        Write-Line ''
    }
    Write-Line ('   التقرير: ' + $written) 'Cyan'
    Write-Line ''

    if (-not $NoOpen) {
        try { Start-Process $written } catch { Write-Line '   (مقدرناش نفتح المتصفح لوحده — افتح الملف من المسار اللي فوق)' 'DarkGray' }
    }

    exit 0
}
catch {
    Write-Line ''
    Write-Line ('  حصلت مشكلة والأداة وقفت: ' + $_.Exception.Message) 'Red'
    Write-Line ('  السطر: ' + $_.InvocationInfo.ScriptLineNumber) 'DarkGray'
    Write-Line ''
    exit 1
}
