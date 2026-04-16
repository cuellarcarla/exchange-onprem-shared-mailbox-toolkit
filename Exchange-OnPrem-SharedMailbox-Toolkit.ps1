# ============================================================
# ON-PREM - GESTIÓ BÚSTIES COMPARTIDES DE SERVEI
# Diagnòstic, delegació i denegació de permisos
#  - Exchange On-Premises + Export CSV complet
# ============================================================

# ---- DIFERÈNCIES CLAU RESPECTE A EXO ----
#
#  PERMÍS          EXO                              ON-PREM
#  FullAccess      Add-MailboxPermission            Add-MailboxPermission           (igual)
#  Send As         Add-RecipientPermission          Get-Mailbox | Add-ADPermission  (CANVIA)
#  Send on Behalf  Set-Mailbox -GrantSendOnBehalf   Set-Mailbox -GrantSendOnBehalf  (igual)

# ---- NOTES ----
# -ErrorAction Stop             --> Si el comando falla, PARA i envia l'error al catch.
# -ErrorAction SilentlyContinue --> Si el comando falla, CONTINUA sense mostrar res.
# Export-Csv usa ; com a delimitador per compatibilitat amb Excel en català/espanyol

## ============================================================
## RUTES ESTÀNDARD - LOGS I EXPORTS
## ============================================================

$BasePath    = "C:\Temp\OnPrem"
$LogsPath    = Join-Path $BasePath "Logs"
$ExportsPath = Join-Path $BasePath "Exports"

foreach ($path in @($BasePath, $LogsPath, $ExportsPath)) {
    if (-not (Test-Path $path)) {
        New-Item -ItemType Directory -Path $path -Force | Out-Null
    }
}

# ---- FUNCIONS AUXILIARS ----

function Show-EstatActual {
    param($bustia, $usuari)
    Write-Host "`n  [ESTAT ACTUAL] Permisos de $usuari sobre $bustia" -ForegroundColor DarkCyan

    $fa = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    if ($fa) {
        Write-Host "  FullAccess    : $($fa.AccessRights) | AutoMapping: $($fa.AutoMapping)" -ForegroundColor White
    } else {
        Write-Host "  FullAccess    : [---] Sense permís" -ForegroundColor Gray
    }

    $sa = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
          Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
          Where-Object { $_.ExtendedRights -like "*Send-As*" }
    if ($sa) {
        Write-Host "  Send As       : $($sa.ExtendedRights)" -ForegroundColor White
    } else {
        Write-Host "  Send As       : [---] Sense permís" -ForegroundColor Gray
    }

    $aliasUsuari = (Get-Mailbox -Identity $usuari -ErrorAction SilentlyContinue).Alias
    $sob = (Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue).GrantSendOnBehalfTo
    if ($sob -contains $aliasUsuari) {
        Write-Host "  Send on Behalf: [OK] Té permís" -ForegroundColor White
    } else {
        Write-Host "  Send on Behalf: [---] Sense permís" -ForegroundColor Gray
    }
}

# Resol tota la info d'un usuari a partir de DOMINI\usuari, alias o email
# Retorna objecte amb tots els camps útils per al CSV
function Resolve-UserInfo {
    param($identitat)

    $result = [PSCustomObject]@{
        Email_Matricula  = "no resolt"
        Email_Personal   = "no resolt"
        DisplayName      = "no resolt"
        RecipientType    = "no resolt"
        Manager          = "no resolt"
        Manager_Email    = "no resolt"
    }

    try {
        # Intentem primer Get-Mailbox (usuaris amb bústia)
        $mb = Get-Mailbox -Identity $identitat -ErrorAction Stop
        $result.Email_Matricula = $mb.UserPrincipalName
        $result.Email_Personal  = $mb.PrimarySmtpAddress
        $result.DisplayName     = $mb.DisplayName
        $result.RecipientType   = $mb.RecipientTypeDetails

        # Obtenim el Manager via Get-User
        try {
            $u = Get-User -Identity $identitat -ErrorAction Stop
            if ($u.Manager) {
                $mgr = Get-Mailbox -Identity $u.Manager -ErrorAction SilentlyContinue
                if ($mgr) {
                    $result.Manager       = $mgr.DisplayName
                    $result.Manager_Email = $mgr.PrimarySmtpAddress
                } else {
                    # Manager sense bústia, intentem Get-User
                    $mgrU = Get-User -Identity $u.Manager -ErrorAction SilentlyContinue
                    $result.Manager       = if ($mgrU) { $mgrU.DisplayName } else { $u.Manager }
                    $result.Manager_Email = if ($mgrU) { $mgrU.WindowsEmailAddress } else { "no resolt" }
                }
            }
        } catch { }

    } catch {
        # Segon intent: Get-User (comptes sense bústia activa)
        try {
            $u = Get-User -Identity $identitat -ErrorAction Stop
            $result.Email_Matricula = $u.UserPrincipalName
            $result.Email_Personal  = $u.WindowsEmailAddress
            $result.DisplayName     = $u.DisplayName
            $result.RecipientType   = $u.RecipientTypeDetails

            if ($u.Manager) {
                $mgrU = Get-User -Identity $u.Manager -ErrorAction SilentlyContinue
                $result.Manager       = if ($mgrU) { $mgrU.DisplayName } else { $u.Manager }
                $result.Manager_Email = if ($mgrU) { $mgrU.WindowsEmailAddress } else { "no resolt" }
            }
        } catch { }
    }

    return $result
}

# Construeix una fila completa per al CSV
# FIX: Usem hashtable + [PSCustomObject] NOU cada cop, mai modificar propietats d'objectes existents
function New-FilaCSV {
    param(
        $bustia,
        $dominiUsuari,
        $info,
        $teFullAccess,
        $autoMapping,
        $teSendAs,
        $teSendOnBehalf,
        $dataExport
    )

    return [PSCustomObject]@{
        Data_Export      = $dataExport
        Bustia           = $bustia
        Domini_Usuari    = $dominiUsuari
        Email_Matricula  = $info.Email_Matricula
        Email_Personal   = $info.Email_Personal
        DisplayName      = $info.DisplayName
        RecipientType    = $info.RecipientType
        Manager          = $info.Manager
        Manager_Email    = $info.Manager_Email
        FullAccess       = if ($teFullAccess) { "SI" } else { "NO" }
        AutoMapping      = $autoMapping
        SendAs           = if ($teSendAs) { "SI" } else { "NO" }
        SendOnBehalf     = if ($teSendOnBehalf) { "SI" } else { "NO" }
    }
}

# ---- OPCIONS DEL MENÚ ----

# Opció 1: Diagnòstic complet de la bústia (tots els usuaris) + Export CSV
function Opcio-DiagnosticBustia {
    $bustia      = Read-Host "`nIntrodueix la bústia compartida"
    $csvFileName = "export_ONPREM_bustia_$((Get-Date).ToString('yyyyMMdd_HHmm')).csv"
    $csv         = Join-Path $ExportsPath $csvFileName
    $dataExport = Get-Date -Format 'dd/MM/yyyy HH:mm'


    Write-Host "`n===== ESTAT DE LA BÚSTIA =====" -ForegroundColor Cyan
    Get-Mailbox -Identity $bustia | Select DisplayName, Alias, PrimarySmtpAddress, RecipientTypeDetails, HiddenFromAddressListsEnabled

    # Usem ArrayList per poder afegir i modificar files fàcilment
    $exportData = [System.Collections.ArrayList]::new()
    # Hashtable auxiliar per accedir ràpidament per Domini_Usuari
    $indexUsuaris = @{}

    # ----------------------------------------------------------------
    # FULLACCESS
    # ----------------------------------------------------------------
    Write-Host "`n===== FULLACCESS - Llista completa =====" -ForegroundColor Yellow
    $fa = Get-MailboxPermission -Identity $bustia | Where-Object {
        $_.AccessRights -like "*FullAccess*" -and
        $_.User -notlike "NT AUTHORITY*" -and
        $_.User -notlike "S-1-5*" -and
        $_.IsInherited -eq $false
    }
    if ($fa) {
        Write-Host ">>> Total FullAccess: $($fa.Count)" -ForegroundColor Green

        foreach ($entry in $fa) {
            $info    = Resolve-UserInfo -identitat $entry.User
            $autoMap = if ($entry.AutoMapping -eq $true) { "SI" } elseif ($entry.AutoMapping -eq $false) { "NO" } else { "NO" }

            # Comprova Send As i Send on Behalf per aquest usuari
            $teSa  = $null -ne (Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                         Get-ADPermission -User $entry.User -ErrorAction SilentlyContinue |
                         Where-Object { $_.ExtendedRights -like "*Send-As*" })
            $aliasU = (Get-Mailbox -Identity $entry.User -ErrorAction SilentlyContinue).Alias
            $teSob  = (Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue).GrantSendOnBehalfTo -contains $aliasU

            $fila = New-FilaCSV -bustia $bustia -dominiUsuari $entry.User -info $info `
                                -teFullAccess $true -autoMapping $autoMap `
                                -teSendAs $teSa -teSendOnBehalf $teSob -dataExport $dataExport
            [void]$exportData.Add($fila)
            $indexUsuaris[$entry.User] = $fila
        }
    } else {
        Write-Host "  [---] Sense permisos FullAccess" -ForegroundColor Gray
    }

    # ----------------------------------------------------------------
    # SEND ON BEHALF
    # ----------------------------------------------------------------
    Write-Host "`n===== SEND ON BEHALF (En nom de) =====" -ForegroundColor Yellow
    $sob = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo
    if ($sob) {
        Write-Host ">>> Total Send on Behalf: $($sob.Count)" -ForegroundColor Green

        foreach ($sobEntry in $sob) {
            # Intentem resoldre l'alias a Domini\Usuari per comparar amb index
            $mbSob    = Get-Mailbox -Identity $sobEntry -ErrorAction SilentlyContinue
            $dominiU  = if ($mbSob) { "CORPPRO\$($mbSob.SamAccountName)" } else { $sobEntry }

            # Cerquem si ja existeix al index (va entrar per FullAccess)
            $clauExistent = $indexUsuaris.Keys | Where-Object { $_ -eq $dominiU -or $_ -like "*$($mbSob.SamAccountName)*" } | Select-Object -First 1

            if ($clauExistent) {
                # Ja existeix: creem una NOVA fila amb SendOnBehalf=SI i reemplacem
                $filaVella = $indexUsuaris[$clauExistent]
                $novaFila  = New-FilaCSV -bustia $bustia -dominiUsuari $filaVella.Domini_Usuari `
                                         -info ([PSCustomObject]@{
                                             Email_Matricula = $filaVella.Email_Matricula
                                             Email_Personal  = $filaVella.Email_Personal
                                             DisplayName     = $filaVella.DisplayName
                                             RecipientType   = $filaVella.RecipientType
                                             Manager         = $filaVella.Manager
                                             Manager_Email   = $filaVella.Manager_Email
                                         }) `
                                         -teFullAccess ($filaVella.FullAccess -eq "SI") `
                                         -autoMapping $filaVella.AutoMapping `
                                         -teSendAs ($filaVella.SendAs -eq "SI") `
                                         -teSendOnBehalf $true `
                                         -dataExport $dataExport
                $idx = $exportData.IndexOf($filaVella)
                $exportData[$idx] = $novaFila
                $indexUsuaris[$clauExistent] = $novaFila
            } else {
                # Usuari nou que només té SendOnBehalf
                $info    = Resolve-UserInfo -identitat $sobEntry
                $teSa    = $null -ne (Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                               Get-ADPermission -User $dominiU -ErrorAction SilentlyContinue |
                               Where-Object { $_.ExtendedRights -like "*Send-As*" })
                $teFa    = $null -ne (Get-MailboxPermission -Identity $bustia -User $dominiU -ErrorAction SilentlyContinue |
                               Where-Object { $_.AccessRights -like "*FullAccess*" })

                $fila = New-FilaCSV -bustia $bustia -dominiUsuari $dominiU -info $info `
                                    -teFullAccess $teFa -autoMapping "NO" `
                                    -teSendAs $teSa -teSendOnBehalf $true -dataExport $dataExport
                [void]$exportData.Add($fila)
                $indexUsuaris[$dominiU] = $fila
            }
        }
    } else {
        Write-Host "  [---] Sense permisos Send on Behalf" -ForegroundColor Gray
    }

    # ----------------------------------------------------------------
    # SEND AS
    # ----------------------------------------------------------------
    Write-Host "`n===== SEND AS (On-Prem: ADPermission) =====" -ForegroundColor Yellow
    $sa = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
          Get-ADPermission -ErrorAction SilentlyContinue |
          Where-Object {
              $_.ExtendedRights -like "*Send-As*" -and
              $_.User -notlike "NT AUTHORITY*" -and
              $_.User -notlike "S-1-5*" -and
              $_.IsInherited -eq $false
          }
    if ($sa) {
        Write-Host ">>> Total Send As: $($sa.Count)" -ForegroundColor Green

        foreach ($saEntry in $sa) {
            $clauExistent = $indexUsuaris.Keys | Where-Object { $_ -eq $saEntry.User } | Select-Object -First 1

            if ($clauExistent) {
                # Ja existeix: reemplacem amb SendAs=SI
                $filaVella = $indexUsuaris[$clauExistent]
                $novaFila  = New-FilaCSV -bustia $bustia -dominiUsuari $filaVella.Domini_Usuari `
                                         -info ([PSCustomObject]@{
                                             Email_Matricula = $filaVella.Email_Matricula
                                             Email_Personal  = $filaVella.Email_Personal
                                             DisplayName     = $filaVella.DisplayName
                                             RecipientType   = $filaVella.RecipientType
                                             Manager         = $filaVella.Manager
                                             Manager_Email   = $filaVella.Manager_Email
                                         }) `
                                         -teFullAccess ($filaVella.FullAccess -eq "SI") `
                                         -autoMapping $filaVella.AutoMapping `
                                         -teSendAs $true `
                                         -teSendOnBehalf ($filaVella.SendOnBehalf -eq "SI") `
                                         -dataExport $dataExport
                $idx = $exportData.IndexOf($filaVella)
                $exportData[$idx] = $novaFila
                $indexUsuaris[$clauExistent] = $novaFila
            } else {
                # Usuari nou que només té SendAs
                $info   = Resolve-UserInfo -identitat $saEntry.User
                $aliasU = (Get-Mailbox -Identity $saEntry.User -ErrorAction SilentlyContinue).Alias
                $teSob  = (Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue).GrantSendOnBehalfTo -contains $aliasU
                $teFa   = $null -ne (Get-MailboxPermission -Identity $bustia -User $saEntry.User -ErrorAction SilentlyContinue |
                              Where-Object { $_.AccessRights -like "*FullAccess*" })

                $fila = New-FilaCSV -bustia $bustia -dominiUsuari $saEntry.User -info $info `
                                    -teFullAccess $teFa -autoMapping "NO" `
                                    -teSendAs $true -teSendOnBehalf $teSob -dataExport $dataExport
                [void]$exportData.Add($fila)
                $indexUsuaris[$saEntry.User] = $fila
            }
        }
    } else {
        Write-Host "  [---] Sense permisos Send As" -ForegroundColor Gray
    }

    # ----------------------------------------------------------------
    # EXPORT CSV amb delimitador ; (compatible Excel català/espanyol)
    # ----------------------------------------------------------------
    if ($exportData.Count -gt 0) {
        $exportData | Sort-Object Domini_Usuari |
            Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8 -Delimiter ";"
        Write-Host "`n>>> CSV exportat a: $csv" -ForegroundColor Cyan
        Write-Host ">>> Total registres exportats: $($exportData.Count)" -ForegroundColor Green
    } else {
        Write-Host "`n  [---] Sense dades per exportar" -ForegroundColor Gray
    }
}

# Opció 2: Diagnòstic d'un usuari específic sobre una bústia + Export CSV
function Opcio-DiagnosticUsuari {
    $usuari     = Read-Host "`nIntrodueix l'usuari"
    $bustia     = Read-Host "Introdueix la bústia compartida"
    $csvFileName = "export_ONPREM_usuari_$((Get-Date).ToString('yyyyMMdd_HHmm')).csv"
    $csv         = Join-Path $ExportsPath $csvFileName
    $dataExport = Get-Date -Format 'dd/MM/yyyy HH:mm'


    Write-Host "`n===== ESTAT BÚSTIA =====" -ForegroundColor Cyan
    Get-Mailbox -Identity $bustia | Select DisplayName, Alias, PrimarySmtpAddress, RecipientTypeDetails, HiddenFromAddressListsEnabled

    Write-Host "`n===== ESTAT USUARI =====" -ForegroundColor Cyan
    Get-Mailbox -Identity $usuari | Select DisplayName, Alias, PrimarySmtpAddress, RecipientTypeDetails

    Write-Host "`n===== FULLACCESS =====" -ForegroundColor Yellow
    $fa = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    if ($fa) {
        $fa | Select User, AccessRights, AutoMapping | Format-Table -AutoSize
    } else {
        Write-Host "  [---] Sense permisos FullAccess" -ForegroundColor Gray
    }

    Write-Host "`n===== SEND AS (On-Prem: ADPermission) =====" -ForegroundColor Yellow
    $sa = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
          Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
          Where-Object { $_.ExtendedRights -like "*Send-As*" }
    if ($sa) {
        $sa | Select User, ExtendedRights, IsInherited | Format-Table -AutoSize
    } else {
        Write-Host "  [---] Sense permisos Send As" -ForegroundColor Gray
    }

    Write-Host "`n===== SEND ON BEHALF =====" -ForegroundColor Yellow
    $aliasUsuari = (Get-Mailbox -Identity $usuari -ErrorAction SilentlyContinue).Alias
    $sob         = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo
    $teSob       = $sob -contains $aliasUsuari
    if ($teSob) {
        Write-Host "  [OK] $usuari té Send on Behalf" -ForegroundColor Green
    } else {
        Write-Host "  [---] Sense permisos Send on Behalf" -ForegroundColor Gray
    }

    # Resolució info usuari i export
    $info    = Resolve-UserInfo -identitat $usuari
    $autoMap = if ($fa) { if ($fa.AutoMapping -eq $true) { "SI" } else { "NO" } } else { "NO" }

    $fila = New-FilaCSV -bustia $bustia -dominiUsuari $usuari -info $info `
                        -teFullAccess ($null -ne $fa) -autoMapping $autoMap `
                        -teSendAs ($null -ne $sa) -teSendOnBehalf $teSob -dataExport $dataExport

    $fila | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8 -Delimiter ";"
    Write-Host "`n>>> CSV exportat a: $csv" -ForegroundColor Cyan
}

# Opció 3: Delegar accés total (FullAccess + SendAs) - un usuari
function Opcio-DelegarAccesTotal-Usuari {
    $usuari = Read-Host "`nIntrodueix l'usuari"
    $bustia = Read-Host "Introdueix la bústia compartida"

    $logFileName = "log_ONPREM_AccesTotal_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    "============================================================" | Out-File $log -Append
    "ON-PREM - LOG EXECUCIÓ: $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Opció  : Delegar accés total (FullAccess + SendAs)" | Out-File $log -Append
    "Usuari : $usuari" | Out-File $log -Append
    "Bústia : $bustia" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    $faBefore = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $saBefore = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
                Where-Object { $_.ExtendedRights -like "*Send-As*" }
    "[ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendAs: $(if($saBefore){'SI'}else{'NO'})" | Out-File $log -Append

    Write-Host "`n--- ESTAT ABANS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN ---" -ForegroundColor DarkCyan
    Write-Host "  Add-MailboxPermission -Identity `"$bustia`" -User `"$usuari`" -AccessRights FullAccess -AutoMapping `$false" -ForegroundColor White
    Write-Host "  Get-Mailbox `"$bustia`" | Add-ADPermission -User `"$usuari`" -ExtendedRights `"Send As`" -InheritanceType All" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes l'acció? (S/N)"
    if ($confirm -ne "S") {
        Write-Host "Acció cancel·lada." -ForegroundColor Gray
        "Acció cancel·lada per l'usuari." | Out-File $log -Append
        return
    }

    try {
        Add-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -AutoMapping $false -ErrorAction Stop
        Write-Host "  [OK] FullAccess afegit: $usuari --> $bustia" -ForegroundColor Green
        "  [OK] FullAccess afegit: $usuari --> $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] FullAccess NO afegit: $usuari --> $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] FullAccess NO afegit: $usuari --> $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    try {
        Get-Mailbox -Identity $bustia -ErrorAction Stop |
            Add-ADPermission -User $usuari -ExtendedRights "Send As" -InheritanceType All -ErrorAction Stop
        Write-Host "  [OK] Send As afegit: $usuari --> $bustia" -ForegroundColor Green
        "  [OK] Send As afegit: $usuari --> $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] Send As NO afegit: $usuari --> $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] Send As NO afegit: $usuari --> $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    $faAfter = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $saAfter = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
               Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
               Where-Object { $_.ExtendedRights -like "*Send-As*" }
    "[DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendAs: $(if($saAfter){'SI'}else{'NO'})" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n--- ESTAT DESPRÉS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari
    Write-Host "`nLog guardat a: $log" -ForegroundColor Gray

    $revert = Read-Host "`nVols revertir els canvis? (S/N)"
    if ($revert -eq "S") {
        Write-Host "`nRevertint canvis..." -ForegroundColor DarkYellow
        "--- REVERT ---" | Out-File $log -Append

        try {
            Remove-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -Confirm:$false -ErrorAction Stop
            Write-Host "  [OK] FullAccess eliminat: $usuari <-- $bustia" -ForegroundColor Green
            "  [OK] FullAccess eliminat: $usuari <-- $bustia" | Out-File $log -Append
        } catch {
            Write-Host "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
        }

        try {
            Get-Mailbox -Identity $bustia -ErrorAction Stop |
                Remove-ADPermission -User $usuari -ExtendedRights "Send As" -InheritanceType All -Confirm:$false -ErrorAction Stop
            Write-Host "  [OK] Send As eliminat: $usuari <-- $bustia" -ForegroundColor Green
            "  [OK] Send As eliminat: $usuari <-- $bustia" | Out-File $log -Append
        } catch {
            Write-Host "  [ERROR] Send As NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] Send As NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
        }

        $faRevert = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
        $saRevert = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                    Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
                    Where-Object { $_.ExtendedRights -like "*Send-As*" }
        "[FINAL REVERT] FullAccess: $(if($faRevert){'SI'}else{'NO'}) | SendAs: $(if($saRevert){'SI'}else{'NO'})" | Out-File $log -Append
        "============================================================" | Out-File $log -Append

        Write-Host "`n--- ESTAT FINAL (després de revertir) ---" -ForegroundColor DarkYellow
        Show-EstatActual -bustia $bustia -usuari $usuari
    }
}

# Opció 4: Delegar en nom de (FullAccess + SendOnBehalf) - un usuari
function Opcio-DelegarEnNomDe-Usuari {
    $usuari = Read-Host "`nIntrodueix l'usuari"
    $bustia = Read-Host "Introdueix la bústia compartida"
    
    $logFileName = "log_ONPREM_EnNomDe_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    "============================================================" | Out-File $log -Append
    "ON-PREM - LOG EXECUCIÓ: $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Opció  : Delegar en nom de (FullAccess + SendOnBehalf)" | Out-File $log -Append
    "Usuari : $usuari" | Out-File $log -Append
    "Bústia : $bustia" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    $faBefore  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $alies     = (Get-Mailbox -Identity $usuari -ErrorAction SilentlyContinue).Alias
    $sobBefore = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo -contains $alies
    "[ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobBefore){'SI'}else{'NO'})" | Out-File $log -Append

    Write-Host "`n--- ESTAT ABANS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN ---" -ForegroundColor DarkCyan
    Write-Host "  Add-MailboxPermission -Identity `"$bustia`" -User `"$usuari`" -AccessRights FullAccess -AutoMapping `$false" -ForegroundColor White
    Write-Host "  Set-Mailbox -Identity `"$bustia`" -GrantSendOnBehalfTo @{Add=`"$usuari`"}" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes l'acció? (S/N)"
    if ($confirm -ne "S") {
        Write-Host "Acció cancel·lada." -ForegroundColor Gray
        "Acció cancel·lada per l'usuari." | Out-File $log -Append
        return
    }

    try {
        Add-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -AutoMapping $false -ErrorAction Stop
        Write-Host "  [OK] FullAccess afegit: $usuari --> $bustia" -ForegroundColor Green
        "  [OK] FullAccess afegit: $usuari --> $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] FullAccess NO afegit: $usuari --> $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] FullAccess NO afegit: $usuari --> $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    try {
        Set-Mailbox -Identity $bustia -GrantSendOnBehalfTo @{Add=$usuari} -ErrorAction Stop
        Write-Host "  [OK] Send on Behalf afegit: $usuari --> $bustia" -ForegroundColor Green
        "  [OK] Send on Behalf afegit: $usuari --> $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] Send on Behalf NO afegit: $usuari --> $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] Send on Behalf NO afegit: $usuari --> $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    $faAfter  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $sobAfter = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo -contains $alies
    "[DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobAfter){'SI'}else{'NO'})" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n--- ESTAT DESPRÉS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari
    Write-Host "`nLog guardat a: $log" -ForegroundColor Gray

    $revert = Read-Host "`nVols revertir els canvis? (S/N)"
    if ($revert -eq "S") {
        Write-Host "`nRevertint canvis..." -ForegroundColor DarkYellow
        "--- REVERT ---" | Out-File $log -Append

        try {
            Remove-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -Confirm:$false -ErrorAction Stop
            Write-Host "  [OK] FullAccess eliminat: $usuari <-- $bustia" -ForegroundColor Green
            "  [OK] FullAccess eliminat: $usuari <-- $bustia" | Out-File $log -Append
        } catch {
            Write-Host "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
        }

        try {
            Set-Mailbox -Identity $bustia -GrantSendOnBehalfTo @{Remove=$usuari} -ErrorAction Stop
            Write-Host "  [OK] Send on Behalf eliminat: $usuari <-- $bustia" -ForegroundColor Green
            "  [OK] Send on Behalf eliminat: $usuari <-- $bustia" | Out-File $log -Append
        } catch {
            Write-Host "  [ERROR] Send on Behalf NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] Send on Behalf NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
        }

        $faRevert  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
        $sobRevert = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo -contains $alies
        "[FINAL REVERT] FullAccess: $(if($faRevert){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobRevert){'SI'}else{'NO'})" | Out-File $log -Append
        "============================================================" | Out-File $log -Append

        Write-Host "`n--- ESTAT FINAL (després de revertir) ---" -ForegroundColor DarkYellow
        Show-EstatActual -bustia $bustia -usuari $usuari
    }
}

# Opció 5: Denegar accés total (FullAccess + SendAs) - un usuari
function Opcio-DenegarAccesTotal-Usuari {
    $usuari = Read-Host "`nIntrodueix l'usuari"
    $bustia = Read-Host "Introdueix la bústia compartida"

    $logFileName = "log_ONPREM_EnNomDe_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    "============================================================" | Out-File $log -Append
    "ON-PREM - LOG EXECUCIÓ: $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Opció  : Denegar accés total (FullAccess + SendAs)" | Out-File $log -Append
    "Usuari : $usuari" | Out-File $log -Append
    "Bústia : $bustia" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    $faBefore = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $saBefore = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
                Where-Object { $_.ExtendedRights -like "*Send-As*" }
    "[ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendAs: $(if($saBefore){'SI'}else{'NO'})" | Out-File $log -Append

    Write-Host "`n--- ESTAT ABANS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN ---" -ForegroundColor DarkCyan
    Write-Host "  Remove-MailboxPermission -Identity `"$bustia`" -User `"$usuari`" -AccessRights FullAccess -Confirm:`$false" -ForegroundColor White
    Write-Host "  Get-Mailbox `"$bustia`" | Remove-ADPermission -User `"$usuari`" -ExtendedRights `"Send As`" -InheritanceType All -Confirm:`$false" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes l'acció? (S/N)"
    if ($confirm -ne "S") {
        Write-Host "Acció cancel·lada." -ForegroundColor Gray
        "Acció cancel·lada per l'usuari." | Out-File $log -Append
        return
    }

    try {
        Remove-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -Confirm:$false -ErrorAction Stop
        Write-Host "  [OK] FullAccess eliminat: $usuari <-- $bustia" -ForegroundColor Green
        "  [OK] FullAccess eliminat: $usuari <-- $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    try {
        Get-Mailbox -Identity $bustia -ErrorAction Stop |
            Remove-ADPermission -User $usuari -ExtendedRights "Send As" -InheritanceType All -Confirm:$false -ErrorAction Stop
        Write-Host "  [OK] Send As eliminat: $usuari <-- $bustia" -ForegroundColor Green
        "  [OK] Send As eliminat: $usuari <-- $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] Send As NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] Send As NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    $faAfter = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $saAfter = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
               Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
               Where-Object { $_.ExtendedRights -like "*Send-As*" }
    "[DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendAs: $(if($saAfter){'SI'}else{'NO'})" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n--- ESTAT DESPRÉS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari
    Write-Host "`nLog guardat a: $log" -ForegroundColor Gray
}

# Opció 6: Denegar en nom de (FullAccess + SendOnBehalf) - un usuari
function Opcio-DenegarEnNomDe-Usuari {
    $usuari = Read-Host "`nIntrodueix l'usuari"
    $bustia = Read-Host "Introdueix la bústia compartida"
    
    $logFileName = "log_ONPREM_EnNomDe_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    "============================================================" | Out-File $log -Append
    "ON-PREM - LOG EXECUCIÓ: $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Opció  : Denegar en nom de (FullAccess + SendOnBehalf)" | Out-File $log -Append
    "Usuari : $usuari" | Out-File $log -Append
    "Bústia : $bustia" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    $faBefore  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $alies     = (Get-Mailbox -Identity $usuari -ErrorAction SilentlyContinue).Alias
    $sobBefore = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo -contains $alies
    "[ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobBefore){'SI'}else{'NO'})" | Out-File $log -Append

    Write-Host "`n--- ESTAT ABANS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN ---" -ForegroundColor DarkCyan
    Write-Host "  Remove-MailboxPermission -Identity `"$bustia`" -User `"$usuari`" -AccessRights FullAccess -Confirm:`$false" -ForegroundColor White
    Write-Host "  Set-Mailbox -Identity `"$bustia`" -GrantSendOnBehalfTo @{Remove=`"$usuari`"}" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes l'acció? (S/N)"
    if ($confirm -ne "S") {
        Write-Host "Acció cancel·lada." -ForegroundColor Gray
        "Acció cancel·lada per l'usuari." | Out-File $log -Append
        return
    }

    try {
        Remove-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -Confirm:$false -ErrorAction Stop
        Write-Host "  [OK] FullAccess eliminat: $usuari <-- $bustia" -ForegroundColor Green
        "  [OK] FullAccess eliminat: $usuari <-- $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] FullAccess NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    try {
        Set-Mailbox -Identity $bustia -GrantSendOnBehalfTo @{Remove=$usuari} -ErrorAction Stop
        Write-Host "  [OK] Send on Behalf eliminat: $usuari <-- $bustia" -ForegroundColor Green
        "  [OK] Send on Behalf eliminat: $usuari <-- $bustia" | Out-File $log -Append
    } catch {
        Write-Host "  [ERROR] Send on Behalf NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" -ForegroundColor Red
        "  [ERROR] Send on Behalf NO eliminat: $usuari <-- $bustia | $($_.Exception.Message)" | Out-File $log -Append
    }

    $faAfter  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
    $sobAfter = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo -contains $alies
    "[DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobAfter){'SI'}else{'NO'})" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n--- ESTAT DESPRÉS ---" -ForegroundColor DarkYellow
    Show-EstatActual -bustia $bustia -usuari $usuari
    Write-Host "`nLog guardat a: $log" -ForegroundColor Gray
}

# Opció 7: Delegar accés total massiu (CSV) - FullAccess + SendAs
function Opcio-DelegarAccesTotal-CSV {
    $bustia  = Read-Host "`nIntrodueix la bústia compartida"
    $csvPath = Read-Host "Ruta del CSV (ex: C:\Temp\OnPrem\.csv)"
    
    $logFileName = "log_ONPREM_EnNomDe_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    $users  = Import-Csv -Path $csvPath -Delimiter ";"
    $total  = $users.Count
    $ok     = 0
    $errors = 0

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN PER CADA USUARI ---" -ForegroundColor DarkCyan
    Write-Host "  Add-MailboxPermission  ... -AccessRights FullAccess -AutoMapping `$false" -ForegroundColor White
    Write-Host "  Get-Mailbox `"bustia`" | Add-ADPermission -User usuari -ExtendedRights `"Send As`" -InheritanceType All" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes l'acció per $total usuaris? (S/N)"
    if ($confirm -ne "S") { Write-Host "Acció cancel·lada." -ForegroundColor Gray; return }

    "============================================================" | Out-File $log -Append
    "ON-PREM - LOG EXECUCIÓ ACCÉS TOTAL CSV: $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Bústia: $bustia" | Out-File $log -Append
    "Total usuaris: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`nProcessant $total usuaris sobre: $bustia`n" -ForegroundColor Cyan

    foreach ($row in $users) {
        $usuari = $row.UserEmail.Trim()
        Write-Host "--- $usuari ---" -ForegroundColor White
        "--- $usuari ---" | Out-File $log -Append

        $faBefore = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
        $saBefore = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                    Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
                    Where-Object { $_.ExtendedRights -like "*Send-As*" }
        "  [ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendAs: $(if($saBefore){'SI'}else{'NO'})" | Out-File $log -Append
        Show-EstatActual -bustia $bustia -usuari $usuari

        try {
            Add-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -AutoMapping $false -ErrorAction Stop
            Write-Host "  [OK] FullAccess afegit: $usuari --> $bustia" -ForegroundColor Green
            "  [OK] FullAccess afegit: $usuari --> $bustia" | Out-File $log -Append

            Get-Mailbox -Identity $bustia -ErrorAction Stop |
                Add-ADPermission -User $usuari -ExtendedRights "Send As" -InheritanceType All -ErrorAction Stop
            Write-Host "  [OK] Send As afegit: $usuari --> $bustia" -ForegroundColor Green
            "  [OK] Send As afegit: $usuari --> $bustia" | Out-File $log -Append

            $faAfter = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
            $saAfter = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                       Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
                       Where-Object { $_.ExtendedRights -like "*Send-As*" }
            "  [DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendAs: $(if($saAfter){'SI'}else{'NO'})" | Out-File $log -Append
            Show-EstatActual -bustia $bustia -usuari $usuari

            $ok++
        } catch {
            Write-Host "  [ERROR] $usuari --> $bustia | $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] $usuari --> $bustia | $($_.Exception.Message)" | Out-File $log -Append
            $errors++
        }
        "" | Out-File $log -Append
    }

    "============================================================" | Out-File $log -Append
    "RESUM: $ok OK | $errors ERRORS | TOTAL: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n===== RESUM =====" -ForegroundColor Cyan
    Write-Host "OK: $ok | ERRORS: $errors | TOTAL: $total" -ForegroundColor Yellow
    Write-Host "Log guardat a: $log" -ForegroundColor Gray
}

# Opció 8: Delegar en nom de massiu (CSV) - FullAccess + SendOnBehalf
function Opcio-DelegarEnNomDe-CSV {
    $bustia  = Read-Host "`nIntrodueix la bústia compartida"
    $csvPath = Read-Host "Ruta del CSV (ex: C:\Temp\OnPrem\.csv)"
    
    $logFileName = "log_ONPREM_EnNomDe_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    $users  = Import-Csv -Path $csvPath -Delimiter ";"
    $total  = $users.Count
    $ok     = 0
    $errors = 0

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN PER CADA USUARI ---" -ForegroundColor DarkCyan
    Write-Host "  Add-MailboxPermission... -AccessRights FullAccess -AutoMapping `$false" -ForegroundColor White
    Write-Host "  Set-Mailbox... -GrantSendOnBehalfTo @{Add=usuari}" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes l'acció per $total usuaris? (S/N)"
    if ($confirm -ne "S") { Write-Host "Acció cancel·lada." -ForegroundColor Gray; return }

    "============================================================" | Out-File $log -Append
    "ON-PREM - LOG EXECUCIÓ EN NOM DE CSV: $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Bústia: $bustia" | Out-File $log -Append
    "Total usuaris: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`nProcessant $total usuaris sobre: $bustia`n" -ForegroundColor Cyan

    foreach ($row in $users) {
        $usuari = $row.UserEmail.Trim()
        Write-Host "--- $usuari ---" -ForegroundColor White
        "--- $usuari ---" | Out-File $log -Append

        $faBefore  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
        $alies     = (Get-Mailbox -Identity $usuari -ErrorAction SilentlyContinue).Alias
        $sobBefore = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo -contains $alies
        "  [ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobBefore){'SI'}else{'NO'})" | Out-File $log -Append
        Show-EstatActual -bustia $bustia -usuari $usuari

        try {
            Add-MailboxPermission -Identity $bustia -User $usuari -AccessRights FullAccess -AutoMapping $false -ErrorAction Stop
            Write-Host "  [OK] FullAccess afegit: $usuari --> $bustia" -ForegroundColor Green
            "  [OK] FullAccess afegit: $usuari --> $bustia" | Out-File $log -Append

            Set-Mailbox -Identity $bustia -GrantSendOnBehalfTo @{Add=$usuari} -ErrorAction Stop
            Write-Host "  [OK] Send on Behalf afegit: $usuari --> $bustia" -ForegroundColor Green
            "  [OK] Send on Behalf afegit: $usuari --> $bustia" | Out-File $log -Append

            $faAfter  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
            $sobAfter = (Get-Mailbox -Identity $bustia).GrantSendOnBehalfTo -contains $alies
            "  [DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobAfter){'SI'}else{'NO'})" | Out-File $log -Append
            Show-EstatActual -bustia $bustia -usuari $usuari

            $ok++
        } catch {
            Write-Host "  [ERROR] $usuari --> $bustia | $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] $usuari --> $bustia | $($_.Exception.Message)" | Out-File $log -Append
            $errors++
        }
        "" | Out-File $log -Append
    }

    "============================================================" | Out-File $log -Append
    "RESUM: $ok OK | $errors ERRORS | TOTAL: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n===== RESUM =====" -ForegroundColor Cyan
    Write-Host "OK: $ok | ERRORS: $errors | TOTAL: $total" -ForegroundColor Yellow
    Write-Host "Log guardat a: $log" -ForegroundColor Gray
}

# Opció 9: Denegar accés total massiu (CSV) - FullAccess + SendAs
function Opcio-DenegarAccesTotal-CSV {

    $bustia  = Read-Host "`nIntrodueix la bústia compartida"
    $csvPath = Read-Host "Ruta del CSV (ex: C:\Temp\usuaris.csv)"

    if (-not (Test-Path $csvPath)) {
        Write-Host "ERROR: El CSV no existeix." -ForegroundColor Red
        return
    }

    $users  = Import-Csv -Path $csvPath -Delimiter ";"
    $total  = $users.Count
    $ok     = 0
    $errors = 0

    if ($total -eq 0) {
        Write-Host "ERROR: El CSV està buit." -ForegroundColor Red
        return
    }

    # LOG
    $logFileName = "log_ONPREM_Denegar_AccesTotal_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN PER CADA USUARI ---" -ForegroundColor DarkRed
    Write-Host "  Remove-MailboxPermission -Identity `"$bustia`" -User usuari -AccessRights FullAccess" -ForegroundColor White
    Write-Host "  Get-Mailbox `"$bustia`" | Remove-ADPermission -User usuari -ExtendedRights `"Send As`"" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes la DENEGACIÓ MASSIVA per $total usuaris? (S/N)"
    if ($confirm -ne "S") {
        Write-Host "Acció cancel·lada." -ForegroundColor Gray
        return
    }

    "============================================================" | Out-File $log -Append
    "ON-PREM - DENEGAR ACCÉS TOTAL (CSV): $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Bústia: $bustia" | Out-File $log -Append
    "Total usuaris: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`nProcessant $total usuaris..." -ForegroundColor Cyan

    foreach ($row in $users) {

        $usuari = $row.UserEmail.Trim()
        Write-Host "`n--- $usuari ---" -ForegroundColor White
        "--- $usuari ---" | Out-File $log -Append

        # ===== ESTAT ABANS =====
        $faBefore = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
        $saBefore = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                    Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
                    Where-Object { $_.ExtendedRights -like "*Send-As*" }

        "  [ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendAs: $(if($saBefore){'SI'}else{'NO'})" | Out-File $log -Append
        Show-EstatActual -bustia $bustia -usuari $usuari

        try {
            # ===== EXECUCIÓ =====
            Remove-MailboxPermission -Identity $bustia -User $usuari `
                -AccessRights FullAccess -Confirm:$false -ErrorAction SilentlyContinue

            Get-Mailbox -Identity $bustia -ErrorAction Stop |
                Remove-ADPermission -User $usuari -ExtendedRights "Send As" `
                -InheritanceType All -Confirm:$false -ErrorAction Stop

            Write-Host "  [OK] Permisos eliminats" -ForegroundColor Green
            "  [OK] Permisos eliminats" | Out-File $log -Append

            # ===== ESTAT DESPRÉS =====
            $faAfter = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
            $saAfter = Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue |
                       Get-ADPermission -User $usuari -ErrorAction SilentlyContinue |
                       Where-Object { $_.ExtendedRights -like "*Send-As*" }

            "  [DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendAs: $(if($saAfter){'SI'}else{'NO'})" | Out-File $log -Append
            Show-EstatActual -bustia $bustia -usuari $usuari

            $ok++
        }
        catch {
            Write-Host "  [ERROR] $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] $($_.Exception.Message)" | Out-File $log -Append
            $errors++
        }
    }

    "============================================================" | Out-File $log -Append
    "RESUM: $ok OK | $errors ERRORS | TOTAL: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n===== RESUM FINAL =====" -ForegroundColor Cyan
    Write-Host "OK: $ok | ERRORS: $errors | TOTAL: $total" -ForegroundColor Yellow
    Write-Host "Log guardat a: $log" -ForegroundColor Gray
}

# Opció 10: Denegar en nom de massiu (CSV) - FullAccess + SendOnBehalf
function Opcio-DenegarEnNomDe-CSV {

    $bustia  = Read-Host "`nIntrodueix la bústia compartida"
    $csvPath = Read-Host "Ruta del CSV (ex: C:\Temp\usuaris.csv)"

    if (-not (Test-Path $csvPath)) {
        Write-Host "ERROR: El CSV no existeix." -ForegroundColor Red
        return
    }

    $users  = Import-Csv -Path $csvPath -Delimiter ";"
    $total  = $users.Count
    $ok     = 0
    $errors = 0

    if ($total -eq 0) {
        Write-Host "ERROR: El CSV està buit." -ForegroundColor Red
        return
    }

    # LOG
    $logFileName = "log_ONPREM_Denegar_EnNomDe_$((Get-Date).ToString('yyyyMMdd_HHmm')).log"
    $log         = Join-Path $LogsPath $logFileName

    Write-Host "`n--- COMANDOS QUE S'EXECUTARAN PER CADA USUARI ---" -ForegroundColor DarkRed
    Write-Host "  Remove-MailboxPermission -Identity `"$bustia`" -User usuari -AccessRights FullAccess" -ForegroundColor White
    Write-Host "  Set-Mailbox -Identity `"$bustia`" -GrantSendOnBehalfTo @{Remove=usuari}" -ForegroundColor White

    $confirm = Read-Host "`nConfirmes la DENEGACIÓ MASSIVA per $total usuaris? (S/N)"
    if ($confirm -ne "S") {
        Write-Host "Acció cancel·lada." -ForegroundColor Gray
        return
    }

    "============================================================" | Out-File $log -Append
    "ON-PREM - DENEGAR EN NOM DE (CSV): $(Get-Date -Format 'dd/MM/yyyy HH:mm')" | Out-File $log -Append
    "Bústia: $bustia" | Out-File $log -Append
    "Total usuaris: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`nProcessant $total usuaris..." -ForegroundColor Cyan

    foreach ($row in $users) {

        $usuari = $row.UserEmail.Trim()
        Write-Host "`n--- $usuari ---" -ForegroundColor White
        "--- $usuari ---" | Out-File $log -Append

        # ===== ESTAT ABANS =====
        $faBefore  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
        $aliasU    = (Get-Mailbox -Identity $usuari -ErrorAction SilentlyContinue).Alias
        $sobBefore = (Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue).GrantSendOnBehalfTo -contains $aliasU

        "  [ABANS] FullAccess: $(if($faBefore){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobBefore){'SI'}else{'NO'})" | Out-File $log -Append
        Show-EstatActual -bustia $bustia -usuari $usuari

        try {
            # ===== EXECUCIÓ =====
            Remove-MailboxPermission -Identity $bustia -User $usuari `
                -AccessRights FullAccess -Confirm:$false -ErrorAction SilentlyContinue

            Set-Mailbox -Identity $bustia -GrantSendOnBehalfTo @{Remove=$usuari} -ErrorAction Stop

            Write-Host "  [OK] Permisos eliminats" -ForegroundColor Green
            "  [OK] Permisos eliminats" | Out-File $log -Append

            # ===== ESTAT DESPRÉS =====
            $faAfter  = Get-MailboxPermission -Identity $bustia -User $usuari -ErrorAction SilentlyContinue
            $sobAfter = (Get-Mailbox -Identity $bustia -ErrorAction SilentlyContinue).GrantSendOnBehalfTo -contains $aliasU

            "  [DESPRÉS] FullAccess: $(if($faAfter){'SI'}else{'NO'}) | SendOnBehalf: $(if($sobAfter){'SI'}else{'NO'})" | Out-File $log -Append
            Show-EstatActual -bustia $bustia -usuari $usuari

            $ok++
        }
        catch {
            Write-Host "  [ERROR] $($_.Exception.Message)" -ForegroundColor Red
            "  [ERROR] $($_.Exception.Message)" | Out-File $log -Append
            $errors++
        }
    }

    "============================================================" | Out-File $log -Append
    "RESUM: $ok OK | $errors ERRORS | TOTAL: $total" | Out-File $log -Append
    "============================================================" | Out-File $log -Append

    Write-Host "`n===== RESUM FINAL =====" -ForegroundColor Cyan
    Write-Host "OK: $ok | ERRORS: $errors | TOTAL: $total" -ForegroundColor Yellow
    Write-Host "Log guardat a: $log" -ForegroundColor Gray
}


# ===============================
# FUNCIONS
# ===============================

function Conectar-ExchangeOnPrem {

    Write-Host "`n--- CONNEXIÓ A EXCHANGE ON-PREM ---" -ForegroundColor Cyan

    if ($Global:ExchangeSession) {
        Write-Host "Ja existeix una sessió activa amb Exchange." -ForegroundColor Yellow
        return
    }

    $UserCredential = Get-Credential

    try {
        $Global:ExchangeSession = New-PSSession `
            -ConfigurationName Microsoft.Exchange `
            -ConnectionUri http://exchange-server/PowerShell/ `
            -Authentication Kerberos `
            -Credential $UserCredential

        Import-PSSession $Global:ExchangeSession -DisableNameChecking -ErrorAction Stop

        Write-Host "Connexió a Exchange establerta correctament." -ForegroundColor Green
    }
    catch {
        Write-Host "ERROR: No s'ha pogut connectar a Exchange." -ForegroundColor Red
        $Global:ExchangeSession = $null
    }
}

# ============================================================
# MENÚ PRINCIPAL
# ============================================================

do {
    Write-Host "`n============================================================" -ForegroundColor DarkGray
    Write-Host "  AJUDA D'ÚS DEL SCRIPT" -ForegroundColor DarkCyan
    Write-Host "============================================================" -ForegroundColor DarkGray
    Write-Host "  Format de dades:" -ForegroundColor White
    Write-Host "   - Bústia compartida : shared-mailbox@domini.local " -ForegroundColor Gray
    Write-Host "   - Usuari            : user@domini.local " -ForegroundColor Gray
    Write-Host "   - CSV               : pot estar en qualsevol ruta" -ForegroundColor Gray
    Write-Host "                         cal indicar la ruta absoluta" -ForegroundColor Gray
    Write-Host "                         Exemple: C:\Temp\OnPrem\CSV\usuaris.csv" -ForegroundColor Gray
    Write-Host "------------------------------------------------------------" -ForegroundColor DarkGray

    Write-Host "`n============================================================" -ForegroundColor Cyan
    Write-Host "  ON-PREM - GESTIÓ BÚSTIES DE SERVEI  v2 " -ForegroundColor Cyan
    Write-Host "============================================================" -ForegroundColor Cyan

    Write-Host "  CONFIGURACIÓ" -ForegroundColor DarkYellow
    Write-Host "    C. Connectar a Exchange On-Prem (OBLIGATORI)" -ForegroundColor Yellow

    Write-Host "  DIAGNÒSTIC  " -ForegroundColor DarkCyan
    Write-Host "    1. Diagnòstic bústia compartida (tots els usuaris)" -ForegroundColor White
    Write-Host "    2. Diagnòstic usuari sobre bústia específica" -ForegroundColor White

    Write-Host "  DELEGAR" -ForegroundColor DarkGreen
    Write-Host "    3. Delegar accés total (FullAccess + SendAs)      - un usuari" -ForegroundColor White
    Write-Host "    4. Delegar en nom de  (FullAccess + SendOnBehalf) - un usuari" -ForegroundColor White
    Write-Host "    7. Delegar accés total massiu (CSV)" -ForegroundColor White
    Write-Host "    8. Delegar en nom de massiu  (CSV)" -ForegroundColor White

    Write-Host "  DENEGAR" -ForegroundColor DarkRed
    Write-Host "    5. Denegar accés total (FullAccess + SendAs)      - un usuari" -ForegroundColor White
    Write-Host "    6. Denegar en nom de  (FullAccess + SendOnBehalf) - un usuari" -ForegroundColor White
    Write-Host "    9. Denegar accés total massiu (CSV)" -ForegroundColor White
    Write-Host "   10. Denegar en nom de massiu  (CSV)" -ForegroundColor White

    Write-Host "  ──────────────────────────────────────────────────────────" -ForegroundColor DarkGray
    Write-Host "    0. Sortir" -ForegroundColor Gray

    $opcio = Read-Host "`nTria una opció"

    switch ($opcio) {

        "C" { Conectar-ExchangeOnPrem }

        "1"  { Opcio-DiagnosticBustia }
        "2"  { Opcio-DiagnosticUsuari }

        "3"  { Opcio-DelegarAccesTotal-Usuari }
        "4"  { Opcio-DelegarEnNomDe-Usuari }
        "7"  { Opcio-DelegarAccesTotal-CSV }
        "8"  { Opcio-DelegarEnNomDe-CSV }

        "5"  { Opcio-DenegarAccesTotal-Usuari }
        "6"  { Opcio-DenegarEnNomDe-Usuari }
        "9"  { Opcio-DenegarAccesTotal-CSV }
        "10" { Opcio-DenegarEnNomDe-CSV }

        "0"  { Write-Host "`nSortint..." -ForegroundColor Gray }
        default { Write-Host "`nOpció no vàlida." -ForegroundColor Red }
    }

} while ($opcio -ne "0")