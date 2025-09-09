$varScriptChannel="Monthly" # 'SemiAnnual' is semi-annual enterprise; 'monthly' is current :: affects installation and version strings for updates
$varOverride=$null #set this to $null outside of extreme circumstances

<# office 365 updater/installer :: generic :: build 38/seagull, december 2024
   user variables: usrOverride 
   s/a variables:  usrO365(Edition/Channel/LangID/Exclusion/CompanyName)

   this script, like all datto RMM Component scripts unless otherwise explicitly stated, is the copyrighted property of Datto, Inc.;
   it may not be shared, sold, or distributed beyond the Datto RMM product, whole or in part, even with modifications applied, for 
   any reason. this includes on reddit, on discord, or as part of other RMM tools. PCSM is the one exception to this rule.
   	
   the moment you edit this script it becomes your own risk and support will not provide assistance with it.#>


write-host "Software: Microsoft Office 365 :: $varScriptChannel Channel"
write-host "========================================================="

########################################### FUNCTION HUT ###########################################

#add tls 1.2 switchover here instead, for compatibility
[Net.ServicePointManager]::SecurityProtocol = [Enum]::ToObject([Net.SecurityProtocolType], 3072)

#proxy not-a-function code, build 3/seagull :: copyright datto, inc.
if (([IntPtr]::size) -eq 4) {
    [xml]$varPlatXML= get-content "$env:ProgramFiles\CentraStage\CagService.exe.config" -ea 0
} else {
    [xml]$varPlatXML= get-content "${env:ProgramFiles(x86)}\CentraStage\CagService.exe.config" -ea 0
}
try {
    $script:varProxyLoc= ($varPlatXML.configuration.applicationSettings."CentraStage.Cag.Core.AppSettings".setting | ? {$_.Name -eq 'ProxyIp'}).value
    $script:varProxyPort=($varPlatXML.configuration.applicationSettings."CentraStage.Cag.Core.AppSettings".setting | ? {$_.Name -eq 'ProxyPort'}).value
    if ($($varPlatXML.configuration.applicationSettings."CentraStage.Cag.Core.AppSettings".setting | ? {$_.Name -eq 'ProxyType'}).value -gt 0) {
        if ($script:varProxyLoc -and $script:varProxyPort) {
            $useProxy=$true
        }
    }
} catch {
    $host.ui.WriteErrorLine(": NOTICE: Device appears to be configured to use a proxy server, but settings could not be read.")
}

function downloadFile { #downloadFile, build 32/seagull :: copyright datto, inc. :: MODIFIED VERSION; tls 1.2 happens on line 20

    param (
        [parameter(mandatory=$false)]$url,
        [parameter(mandatory=$false)]$whitelist,
        [parameter(mandatory=$false)]$filename,
        [parameter(mandatory=$false,ValueFromPipeline=$true)]$pipe
    )

    function setUserAgent {
        $script:WebClient = New-Object System.Net.WebClient
    	$script:webClient.UseDefaultCredentials = $true
        $script:webClient.Headers.Add("X-FORMS_BASED_AUTH_ACCEPTED", "f")
        $script:webClient.Headers.Add([System.Net.HttpRequestHeader]::UserAgent, 'Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.2; .NET CLR 1.0.3705;)');
    }

    if (!$url) {$url=$pipe}
    if (!$whitelist) {$whitelist="the required web addresses."}
	if (!$filename) {$filename=$url.split('/')[-1]}
	
	write-host "- Downloading: $url"

	if ($useProxy) {
        setUserAgent
        write-host ": Proxy location: $script:varProxyLoc`:$script:varProxyPort"
	    $script:WebClient.Proxy = New-Object System.Net.WebProxy("$script:varProxyLoc`:$script:varProxyPort",$true)
	    $script:WebClient.DownloadFile("$url","$filename")
		if (!(test-path $filename)) {$useProxy=$false}
    }

	if (!$useProxy) {
		setUserAgent #do it again so we can fallback if proxy fails
		$script:webClient.DownloadFile("$url","$filename")
	} 

    if (!(test-path $filename)) {
        write-host "- ERROR: File $filename could not be downloaded."
        write-host "  Please ensure you are whitelisting $whitelist."
        write-host "- Operations cannot continue; exiting."
        exit 1
    } else {
        write-host "- Downloaded:  $filename"
    }
}

function downloadString ($tempHost) { #downloadString, build 3/seagull :: copyright datto, inc.
    $tempWebClient = New-Object System.Net.WebClient
    $tempwebClient.UseDefaultCredentials = $true
    $tempwebClient.Headers.Add("X-FORMS_BASED_AUTH_ACCEPTED", "f")
    $tempwebClient.Headers.Add([System.Net.HttpRequestHeader]::UserAgent, 'Mozilla/4.0 (compatible; MSIE 6.0; Windows NT 5.2; .NET CLR 1.0.3705;)');
    if ($useProxy) {
        $tempWebClient.Proxy = New-Object System.Net.WebProxy("$script:varProxyLoc`:$script:varProxyPort",$true)
    }
    return $tempWebClient.DownloadString("$tempHost")
}

function verifyPackage ($file, $certificate, $thumbprint, $name, $url) {
    $varChain = New-Object -TypeName System.Security.Cryptography.X509Certificates.X509Chain
    try {
        $varChain.Build((Get-AuthenticodeSignature -FilePath "$file").SignerCertificate) | out-null
    } catch [System.Management.Automation.MethodInvocationException] {
        write-host "- ERROR: $name installer did not contain a valid digital certificate."
        write-host "  This could suggest a change in the way $name is packaged; it could"
        write-host "  also suggest tampering in the connection chain."
        write-host "- Please ensure $url is whitelisted and try again."
       write-host "  If this issue persists across different devices, please file a support ticket."
    }

    $varIntermediate=($varChain.ChainElements | ForEach-Object {$_.Certificate} | Where-Object {$_.Subject -match "$certificate"}).Thumbprint

    if ($varIntermediate -ne $thumbprint) {
        write-host "- ERROR: $file did not pass verification checks for its digital signature."
        write-host "  This could suggest that the certificate used to sign the $name installer"
        write-host "  has changed; it could also suggest tampering in the connection chain."
        write-host `r
        if ($varIntermediate) {
            write-host ": We received: $varIntermediate"
            write-host "  We expected: $thumbprint"
            write-host "  Please report this issue."
        }
        write-host "- Installation cannot continue. Exiting."
        exit 1
    } else {
        write-host "- Digital Signature verification passed."
    }
}

function installOffice {
    write-host "- Microsoft Office was not detected on this device."

    #check to make sure one isn't underway RIGHT NOW
    if (!(test-path "C:\Windows\Temp\OfficeInstall\setup.exe" -ErrorAction SilentlyContinue)) {
        mkdir "C:\Windows\Temp\OfficeInstall" -Force | Out-Null
    } else {
        if ($env:usrOverride -notmatch 'true') {
            write-host "! ERROR: The file `"C:\Windows\Temp\OfficeInstall\setup.exe`" already exists."
            write-host "  The Component has been programmed to abort on this condition as it suggests"
            write-host "  that an Office 365 installation is already underway."
            write-host ": If you are using Software Management, it may be trying to install Office 365"
            write-host "  twice because the first installation has not yet concluded."
            write-host "  Time should resolve this; wait an hour and see if the issue persists."
            write-host ": If you are not using Software Management or wish to override this check,"
            write-host "  re-run the Component manually against the device with usrOverride set to TRUE."
            exit 1
        } else {
            write-host "- An existing Office installation attempt has been detected, but the Override"
            write-host "  switch has been set to TRUE. A fresh installation will be attempted."
        }
    }

    [xml]$varConfigFile=Get-Content "C:\Windows\Temp\OfficeInstall\DRMMConfig.xml" -ErrorAction SilentlyContinue
    #is there a predefined XML already?
    if ($varConfigFile) {
        write-host "- Pre-defined XML from Office 365 Config Component detected."
        write-host "  Deployment parameters are:"
        #load XML -- strictly for readout and verification purposes
        $varEdition=$varConfigFile.Configuration.Add.Product.ID
        if ($varConfigFile.Configuration.Add.OfficeClientEdition) {$varArch=$varConfigFile.Configuration.Add.OfficeClientEdition}
        $varScriptChannel=$varConfigFile.Configuration.Add.Channel
        $varLangID=$varConfigFile.Configuration.Add.Product.Language.ID -as [string] -replace (" ",",")
        $varExclusion=$varConfigFile.Configuration.Add.Product.ExcludeApp.ID -as [string] -replace (" ",",")
        $varCompanyName=$varConfigFile.Configuration.AppSettings.Setup.Value
    } else {
        write-host "- No pre-defined XML from Office 365 Config Component detected."
        if (($env:usrO365Edition -as [string]).length -ge 4) {
            write-host ": Using values from usrO365* Site/Account Variables, which are:"
            #define from variables
            $varEdition=$env:usrO365Edition
            #varScriptChannel is set at the beginning
            $varLangID=$env:usrO365LangID
            $varExclusion=$env:usrO365Exclusion
            $varCompanyName=$env:usrO365CompanyName
            if ($env:usrO365Arch) {$varArch=$env:usrO365Arch}
        } else {
        write-host "- No Site- or Account-level usrO365* variables detected."
        write-host ": Using default deployment parameters, which are:"
            #define defaults
            $varEdition='O365ProPlusRetail' #enterprise
            #varScriptChannel is set at the beginning
            $varLangID='en-us' #english
            $varExclusion='Lync,OneDrive,OneNote,Bing'
        }

        #is company name variable blank?
        if (($varCompanyName -as [string]).Length -lt 2) {$varCompanyName=$env:CS_PROFILE_NAME}
        if (($varCompanyName -as [string]).Length -lt 2) {$varCompanyName="Company"} #if there's STILL no data

        #convert language and exclusion IDs into arrays
        $arrLangID=$varLangID.split(',') -as [array]
        $arrExclID=$varExclusion.split(',') -as [array]

        [xml]$varConfig = New-Object System.Xml.XmlDocument
        $varConfigRoot = $varConfig.CreateNode("element","Configuration",$null)

        #configuration:/info
        $xConfigInfo = $varConfig.CreateNode("element","Info",$null)
        $xConfigInfo.SetAttribute("Description","Datto RMM auto-generated Office 365 deployment XML")
        $varConfigRoot.AppendChild($xConfigInfo) | out-null

        #configuration:/add
        $xConfigAdd = $varConfig.CreateNode("element","Add",$null)
        $xConfigAdd.SetAttribute("OfficeClientEdition","$varArch")
        $xConfigAdd.SetAttribute("Channel","$varScriptChannel")
        $xConfigAdd.SetAttribute("MigrateArch","TRUE")
        $varConfigRoot.AppendChild($xConfigAdd) | out-null

        #configuration:/add/product
        $xConfigAddProduct = $varConfig.CreateNode("element","Product",$null)
        $xConfigAddProduct.SetAttribute("ID","$varEdition")
        $xConfigAdd.AppendChild($xConfigAddProduct) | out-null

        #configuration:/add/product/language
        foreach ($iteration in $arrLangID) {
            if ($iteration -notmatch 'MatchOS') {
                $xConfigAddProductLang = $varConfig.CreateNode("element","Language",$null)
                $xConfigAddProductLang.SetAttribute("ID","$iteration")
                $xConfigAddProduct.AppendChild($xConfigAddProductLang) | out-null
            }
        }
        $xConfigAddProductLang = $varConfig.CreateNode("element","Language",$null)
        $xConfigAddProductLang.SetAttribute("ID","MatchOS")
        $xConfigAddProduct.AppendChild($xConfigAddProductLang) | out-null

        #configuration:/add/product/excludeApp
        foreach ($iteration in $arrExclID) {
            $xConfigAddProductExc = $varConfig.CreateNode("element","ExcludeApp",$null)
            $xConfigAddProductExc.SetAttribute("ID","$iteration")
            $xConfigAddProduct.AppendChild($xConfigAddProductExc) | out-null
        }

        #configuration:/property :: various
        function writeProperty ($name, $value) {
            $xConfigProperty = $varConfig.CreateNode("element","Property",$null)
            $xConfigProperty.SetAttribute("Name","$name")
            $xConfigProperty.SetAttribute("Value","$value")
            $varConfigRoot.AppendChild($xConfigProperty) | out-null
        }

        writeProperty SharedComputerLicensing 0
        writeProperty PinIconsToTaskbar FALSE
        writeProperty SCLCacheOverride 0
        writeProperty AUTOACTIVATE 0
        writeProperty FORCEAPPSHUTDOWN FALSE
        writeProperty DeviceBasedLicensing 0

        #two others
        $xConfigProperty = $varConfig.CreateNode("element","Updates",$null)
        $xConfigProperty.SetAttribute("Enabled","TRUE")
        $varConfigRoot.AppendChild($xConfigProperty) | out-null
        $xConfigProperty = $varConfig.CreateNode("element","RemoveMSI",$null)
        $varConfigRoot.AppendChild($xConfigProperty) | out-null

        #configuration:/AppSettings/Setup
        $xConfigAppSet = $varConfig.CreateNode("element","AppSettings",$null)
        $varConfigRoot.AppendChild($xConfigAppSet) | out-null
        $xConfigAppSetSet = $varConfig.CreateNode("element","Setup",$null)
        $xConfigAppSetSet.SetAttribute("Name","Company")
        $xConfigAppSetSet.SetAttribute("Value","$varCompanyName")
        $xConfigAppSet.AppendChild($xConfigAppSetSet) | out-null

        #configuration:/display & logging
        $xConfigDisplay = $varConfig.CreateNode("element","Display",$null)
        $xConfigDisplay.SetAttribute("Level","None")
        $xConfigDisplay.SetAttribute("AcceptEULA","TRUE")
        $varConfigRoot.AppendChild($xConfigDisplay) | out-null
        $xConfigLogging = $varConfig.CreateNode("element","Logging",$null)
        $xConfigLogging.SetAttribute("Level","Standard")
        $xConfigLogging.SetAttribute("Path","C:\Windows\Temp\OfficeInstall")
        $varConfigRoot.AppendChild($xConfigLogging) | out-null

        #closeout
        $varConfig.AppendChild($varConfigRoot) | out-null
        $varConfig.Save("C:\Windows\Temp\OfficeInstall\DRMMConfig.xml")
    }

    write-host ": Edition:     $varEdition"
    write-host ": Bitness:     $varArch-bit"
    write-host ": Channel:     $varScriptChannel"
    write-host ": Lang ID/s:   $varLangID"
    write-host ": Exclusion/s: $varExclusion"
    write-host ": Company:     $varCompanyName"
    write-host "========================================================="

    ########################################### INSTALLER GO ###########################################

    #download the microsoft page for the ODT so we always get the latest version
    downloadFile "https://www.microsoft.com/en-us/download/details.aspx?id=49117" "www.microsoft.com" "ODTLink.html"
    $varLink=(get-content ODTLink.html).split('"') | select-string 'exe' | select-string 'download.microsoft.com' | select-object -first 1
    downloadFile $varLink "https://download.microsoft.com" "ODTool.exe"
    verifyPackage "ODTool.exe" "Microsoft Code Signing PCA 2010" "8BFE3107712B3C886B1C96AAEC89984914DC9B6B" "Microsoft Office Deployment Tool" "https://download.microsoft.com"

    #run it
    write-host "- Running Office Deployment Tool with pre-configured parameters..."
    start-process "ODTool.exe" -ArgumentList "/extract:`"C:\Windows\Temp\OfficeInstall`" /log:`"C:\Windows\Temp\OfficeInstall\OfficeInstall.log`" /quiet /norestart" -Wait

    $host.ui.WriteErrorLine("==========================")
    $host.ui.WriteErrorLine("- A bug in Microsoft's Office Deployment tool may cause `"Access Denied`" errors to appear below this message.")
    $host.ui.WriteErrorLine("  It appears to be something to do with replacing installations of Office 2013.")
    $host.ui.WriteErrorLine("  Please report issues to Microsoft. Tool logs are in C:\Windows\Temp\OfficeInstall\OfficeInstall.log.")
    $host.ui.WriteErrorLine("  :: This message is not an error :: If no issues arise during deployment, this message can be disregarded.")
    $host.ui.WriteErrorLine("==========================")

    while (!(test-path "C:\Windows\Temp\OfficeInstall\Setup.exe" -ErrorAction SilentlyContinue)) {
        $counter++
        if ($counter -eq 5) {
            write-host "! ERROR: Could not locate setup.exe. Please attend to the device directly."
            exit 1
        }
        start-sleep -seconds 120
    }

    start-process "C:\Windows\Temp\OfficeInstall\setup.exe" -argumentlist "/configure `"C:\Windows\Temp\OfficeInstall\DRMMConfig.xml`"" -Wait
    write-host "- Microsoft Office 365 setup has been initiated."
    write-host "  It may take a long time for visible signs to show on the endpoint."
}

########################################### SCRIPT HOUSE ###########################################

#furnish some information
if ([intptr]::Size -eq '4') {$varArch='32'} else {$varArch='64'}
if (($varCompanyName -as [string]).Length -le 1) {$varCompanyName=$env:CS_PROFILE_NAME}
if (!$env:usrOverride) {$varRunType="Software Management"} else {$varRunType="this Component"}

#throw out pre 8.1
if (([int]$(get-wmiObject win32_operatingSystem).buildNumber) -lt 9600) {
    write-host "! ERROR: The Office Deployment Tool, which this Component leverages, is only"
    write-host "  compatible with Windows 8.1 onward."
    write-host "  Execution cannot continue -- exiting."
    exit 1
}

#check i: is office installed
if (!(test-path "$env:CommonProgramFiles\Microsoft Shared\ClickToRun\OfficeC2RClient.exe")) {
    #no click-to-run client installed. make double-super-safety sure office isn't present.
    $varOfficeCheck=(Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -Name O365ProPlusRetail.MediaType -ErrorAction SilentlyContinue)."O365ProPlusRetail.MediaType"
    if ($varOfficeCheck) {
        if ($env:usrOverride -notmatch 'true') {
            write-host "! ERROR: Traces of an incomplete Office 365 installation were detected."
            write-host "  In order to reduce the risk of a software clash, the script has been halted."
            write-host ": For reference, the file `'OfficeC2RClient.exe`', which the script uses to push"
            write-host "  updates through, was NOT found, but the Office 365 key `'O365ProPlusRetail.MediaType`' was."
            write-host ": Please ensure Office 365 is either fully installed or fully uninstalled before"
            write-host "  re-running the installer/updater on this device."
            write-host ": If you are not using Software Management or wish to override this check,"
            write-host "  re-run the Component manually against the device with usrOverride set to TRUE."
            exit 1
        } else {
            write-host "- An existing Office installation has been detected, but the Override"
            write-host "  switch has been set to TRUE. A fresh installation will be attempted."
        }
    }
    installOffice
    exit
}

#check ii: can we update this type of office channel
$arrChannel=@{
	"492350f6-3a01-4f97-b9c0-c7c6ddf67d60"=[PSCustomObject]@{Channel="Current (`"Monthly`")";Internal="Monthly";ID=0}
	"64256afe-f5d9-4f86-8936-8840a6a4f5be"=[PSCustomObject]@{Channel="Current Preview (`"Monthly Targeted`"/`"Insiders`")";Internal="Insiders";ID=1}
	"7ffbc6bf-bc32-4f92-8982-f9dd17fd3114"=[PSCustomObject]@{Channel="Semi-Annual Enterprise (`"SemiAnnual`")";Internal="SemiAnnual";ID=0}
	"b8f9b850-328d-4355-9145-c59439a0c4cf"=[PSCustomObject]@{Channel="Semi-Annual Enterprise Preview (`"Targeted`")";Internal="Targeted";ID=1}
    "55336b82-a18d-4dd6-b5f6-9e5095c314a6"=[PSCustomObject]@{Channel="Monthly Enterprise";Internal="Monthly Enterprise";ID=1}
    "5440fd1f-7ecb-4221-8110-145efaa6372f"=[PSCustomObject]@{Channel="Beta";Internal="Insider Fast";ID=1}
    "f2e724c1-748f-4b47-8fb8-8e0d210e9208"=[PSCustomObject]@{Channel="LTSC";Internal="LTSC";ID=1}
    "2e148de9-61c8-4051-b103-4af54baffbb4"=[PSCustomObject]@{Channel="LTSC Preview";Internal="LTSC Preview";ID=1}
}

try {
    $varLocalChannel=((Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -Name "UpdateChannel" -ErrorAction stop).UpdateChannel).split('/')[-1]
    write-host ": Using UpdateChannel Registry value."
} catch {
    $varLocalChannel=((Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -Name "CDNBaseUrl" -ErrorAction SilentlyContinue).CDNBaseURL).split('/')[-1]
    write-host ": Using CDNBaseURL Registry value."
}

if ($arrChannel[$varLocalChannel]) {
    write-host "- Detected Office 365 installation of channel type:" $arrChannel[$varLocalChannel].Channel
    if ($arrChannel[$varLocalChannel].Internal -eq $varScriptChannel) {
        write-host ": Component and channel configuration match. Proceeding to update."
    } elseif ($arrChannel[$varLocalChannel].ID -eq 1) {
        write-host "! ERROR: Office channel configuration is not supported by $varRunType."
        write-host "  $varRunType only supports Semi-Annual Enterprise and Current channels."
        write-host "  The " $arrChannel[$varLocalChannel].Channel "channel is not supported."
        write-host "- Cannot continue: exiting."
        exit 1
    } else {
        write-host "! ERROR: Component and channel configuration do not match."
        write-host "  This means the SemiAnnual (Semi-Annual Ent) Component is being run on a device with"
        write-host "  Office 365 configured on the Current channel, or vice versa."
        write-host "  Please use the correct Component for your systems' Office channel."
        exit 1
    }
} else {
    write-host "! ERROR: Could not detect current channel of Office 365 installation."
    write-host "  This may signal a broken Office 365 installation, or that the installation"
    write-host "  is not compatible with being updated by Software Management."
    write-host ": Installation cannot continue; aborting."
    exit 1
}

#check iii: get latest office version (don't say i never do anything nice for you)
if (!$varOverride) {
    $varLatestVerJSON=downloadString "https://clients.config.office.net/releases/v1.0/OfficeReleases" | convertFrom-json
    if ($varScriptChannel -eq 'Monthly') {
        #monthly
        $varLatestVer=($varLatestVerJSON | ? {$_.channel -eq 'Monthly'}).latestVersion
    } else {
        #semi-annual
        $varLatestVer=($varLatestVerJSON | ? {$_.channel -eq 'SAC'}).latestVersion
    }
} else {
    $varLatestVer=$varOverride
}

if (!$varLatestVer) {
    write-host "! ERROR: Could not ascertain latest Office version."
    write-host "  Please ensure https://clients.config.office.net is allowlisted."
    write-host "  Cannot proceed - exiting."
    exit 1
}

#check iv: does the software even need an update (component runs)
$varUpgrade=0
$varOfficeVer = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration" -Name "VersionToReport" -ErrorAction SilentlyContinue).VersionToReport
if ($varOfficeVer) {
    write-host "- Current Office version: $varOfficeVer"
    #improved logic by jim d., datto labs
    if ([int]$varLatestVer.split('.')[-2] -gt [int]$varOfficeVer.split('.')[-2]) {
        $varUpgrade=1
    } elseif ([int]$varLatestVer.split('.')[-2] -eq [int]$varOfficeVer.split('.')[-2]) {
        if ([int]$varLatestVer.split('.')[-1] -gt [int]$varOfficeVer.split('.')[-1]) {
            $varUpgrade=1
        }
    }
} else {
    write-host "! ERROR: Could not detect current Office 365 version."
    write-host "  Please report this issue."
    write-host ": Installation cannot continue; exiting."
    exit 1
}

if ($varUpgrade -eq 0) {
    write-host ": Latest version according to script: $varLatestVer"
    write-host "  This version of Office does not need to be updated."
    write-host "  If you believe this to be false, please contact support."
    exit
}

@"
: Updating to version $varLatestVer.
  Logged-in user will be prompted to update if an Office program is running.
  If no user is logged-in, updates will occur automatically.
-----------------------------------------------
: General advisory (not an error):
  Office must be licensed with an active subscription in order to update.
  If Office does not appear to be updating after running this Component,
  consider checking the status of its licence before contacting Support.
  (This message is programmed to always appear following an update run)
"@ | write-host

start-process "C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe"  -Argumentlist "/update USER", "displaylevel=True" -wait
