# Requiere módulo GroupPolicy
# Instalar con: Install-WindowsFeature RSATClient-AD-PowerShell
# O desde Configuración > Aplicaciones > Características opcionales > RSAT

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Cargar módulo
try {
    Import-Module GroupPolicy -ErrorAction Stop
} catch {
    [System.Windows.Forms.MessageBox]::Show(
        "Error: No se pudo cargar el módulo GroupPolicy.`n`n" +
        "Instale RSAT con:`n" +
        "Install-WindowsFeature RSATClient-AD-PowerShell`n`n" +
        "O desde: Configuración > Aplicaciones > Características opcionales > RSAT",
        "Error de Módulo",
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error
    )
    exit
}

# Crear formulario principal
$form = New-Object System.Windows.Forms.Form
$form.Text = "Visor de GPOs - Group Policy Objects"
$form.Size = New-Object System.Drawing.Size(1200, 700)
$form.StartPosition = "CenterScreen"
$form.MinimumSize = New-Object System.Drawing.Size(1000, 600)

# Panel izquierdo para lista y búsqueda
$leftPanel = New-Object System.Windows.Forms.Panel
$leftPanel.Location = New-Object System.Drawing.Point(10, 10)
$leftPanel.Size = New-Object System.Drawing.Size(350, 600)
$leftPanel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$form.Controls.Add($leftPanel)

# Label para búsqueda
$searchLabel = New-Object System.Windows.Forms.Label
$searchLabel.Location = New-Object System.Drawing.Point(10, 10)
$searchLabel.Size = New-Object System.Drawing.Size(330, 20)
$searchLabel.Text = "Buscar GPO:"
$leftPanel.Controls.Add($searchLabel)

# TextBox de búsqueda
$searchBox = New-Object System.Windows.Forms.TextBox
$searchBox.Location = New-Object System.Drawing.Point(10, 35)
$searchBox.Size = New-Object System.Drawing.Size(330, 25)
$leftPanel.Controls.Add($searchBox)

# Label para lista
$listLabel = New-Object System.Windows.Forms.Label
$listLabel.Location = New-Object System.Drawing.Point(10, 70)
$listLabel.Size = New-Object System.Drawing.Size(330, 20)
$listLabel.Text = "GPOs encontradas:"
$leftPanel.Controls.Add($listLabel)

# Lista de GPOs
$listBox = New-Object System.Windows.Forms.ListBox
$listBox.Location = New-Object System.Drawing.Point(10, 95)
$listBox.Size = New-Object System.Drawing.Size(330, 450)
$listBox.Sorted = $false
$leftPanel.Controls.Add($listBox)

# Label de estado
$statusLabel = New-Object System.Windows.Forms.Label
$statusLabel.Location = New-Object System.Drawing.Point(10, 550)
$statusLabel.Size = New-Object System.Drawing.Size(330, 40)
$statusLabel.Text = "Cargando GPOs..."
$statusLabel.ForeColor = [System.Drawing.Color]::Blue
$leftPanel.Controls.Add($statusLabel)

# Panel derecho para detalles
$rightPanel = New-Object System.Windows.Forms.Panel
$rightPanel.Location = New-Object System.Drawing.Point(370, 10)
$rightPanel.Size = New-Object System.Drawing.Size(810, 600)
$rightPanel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$form.Controls.Add($rightPanel)

# TabControl para organizar información
$tabControl = New-Object System.Windows.Forms.TabControl
$tabControl.Location = New-Object System.Drawing.Point(10, 10)
$tabControl.Size = New-Object System.Drawing.Size(790, 550)
$rightPanel.Controls.Add($tabControl)

# Tab de Información General
$tabGeneral = New-Object System.Windows.Forms.TabPage
$tabGeneral.Text = "Información General"
$tabControl.Controls.Add($tabGeneral)

$textBoxGeneral = New-Object System.Windows.Forms.RichTextBox
$textBoxGeneral.Dock = [System.Windows.Forms.DockStyle]::Fill
$textBoxGeneral.Font = New-Object System.Drawing.Font("Consolas", 9)
$textBoxGeneral.ReadOnly = $true
$textBoxGeneral.BackColor = [System.Drawing.Color]::White
$tabGeneral.Controls.Add($textBoxGeneral)

# Tab de Configuraciones de Equipo
$tabComputer = New-Object System.Windows.Forms.TabPage
$tabComputer.Text = "Configuraciones de Equipo"
$tabControl.Controls.Add($tabComputer)

$textBoxComputer = New-Object System.Windows.Forms.RichTextBox
$textBoxComputer.Dock = [System.Windows.Forms.DockStyle]::Fill
$textBoxComputer.Font = New-Object System.Drawing.Font("Consolas", 9)
$textBoxComputer.ReadOnly = $true
$textBoxComputer.BackColor = [System.Drawing.Color]::White
$tabComputer.Controls.Add($textBoxComputer)

# Tab de Configuraciones de Usuario
$tabUser = New-Object System.Windows.Forms.TabPage
$tabUser.Text = "Configuraciones de Usuario"
$tabControl.Controls.Add($tabUser)

$textBoxUser = New-Object System.Windows.Forms.RichTextBox
$textBoxUser.Dock = [System.Windows.Forms.DockStyle]::Fill
$textBoxUser.Font = New-Object System.Drawing.Font("Consolas", 9)
$textBoxUser.ReadOnly = $true
$textBoxUser.BackColor = [System.Drawing.Color]::White
$tabUser.Controls.Add($textBoxUser)

# Tab de Enlaces
$tabLinks = New-Object System.Windows.Forms.TabPage
$tabLinks.Text = "Enlaces y Permisos"
$tabControl.Controls.Add($tabLinks)

$textBoxLinks = New-Object System.Windows.Forms.RichTextBox
$textBoxLinks.Dock = [System.Windows.Forms.DockStyle]::Fill
$textBoxLinks.Font = New-Object System.Drawing.Font("Consolas", 9)
$textBoxLinks.ReadOnly = $true
$textBoxLinks.BackColor = [System.Drawing.Color]::White
$tabLinks.Controls.Add($textBoxLinks)

# Botones en la parte inferior
$buttonPanel = New-Object System.Windows.Forms.Panel
$buttonPanel.Location = New-Object System.Drawing.Point(370, 570)
$buttonPanel.Size = New-Object System.Drawing.Size(810, 40)
$form.Controls.Add($buttonPanel)

# Botón para exportar reporte HTML
$buttonExportHTML = New-Object System.Windows.Forms.Button
$buttonExportHTML.Location = New-Object System.Drawing.Point(10, 5)
$buttonExportHTML.Size = New-Object System.Drawing.Size(150, 30)
$buttonExportHTML.Text = "Exportar HTML"
$buttonExportHTML.Enabled = $false
$buttonPanel.Controls.Add($buttonExportHTML)

# Botón para exportar reporte XML
$buttonExportXML = New-Object System.Windows.Forms.Button
$buttonExportXML.Location = New-Object System.Drawing.Point(170, 5)
$buttonExportXML.Size = New-Object System.Drawing.Size(150, 30)
$buttonExportXML.Text = "Exportar XML"
$buttonExportXML.Enabled = $false
$buttonPanel.Controls.Add($buttonExportXML)

# Botón para refrescar
$buttonRefresh = New-Object System.Windows.Forms.Button
$buttonRefresh.Location = New-Object System.Drawing.Point(650, 5)
$buttonRefresh.Size = New-Object System.Drawing.Size(150, 30)
$buttonRefresh.Text = "Refrescar Lista"
$buttonPanel.Controls.Add($buttonRefresh)

# Variables globales
$global:allGPOs = @()
$global:currentGPO = $null

# Función para cargar GPOs
function Load-GPOs {
    $statusLabel.Text = "Cargando GPOs..."
    $statusLabel.ForeColor = [System.Drawing.Color]::Blue
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $listBox.Items.Clear()
    
    try {
        $global:allGPOs = Get-GPO -All -ErrorAction Stop | Sort-Object DisplayName
        foreach ($gpo in $global:allGPOs) {
            $listBox.Items.Add($gpo.DisplayName)
        }
        $statusLabel.Text = "Total: $($global:allGPOs.Count) GPOs cargadas"
        $statusLabel.ForeColor = [System.Drawing.Color]::Green
    } catch {
        $statusLabel.Text = "Error al cargar GPOs"
        $statusLabel.ForeColor = [System.Drawing.Color]::Red
        [System.Windows.Forms.MessageBox]::Show(
            "Error al cargar GPOs: $($_.Exception.Message)",
            "Error",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Error
        )
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}

# Cargar GPOs inicialmente
Load-GPOs

# Función para formatear texto con colores en RichTextBox
function Add-FormattedText {
    param(
        [System.Windows.Forms.RichTextBox]$RichTextBox,
        [string]$Text,
        [System.Drawing.Color]$Color = [System.Drawing.Color]::Black,
        [bool]$Bold = $false
    )
    
    $start = $RichTextBox.TextLength
    $RichTextBox.AppendText($Text)
    $RichTextBox.SelectionStart = $start
    $RichTextBox.SelectionLength = $Text.Length
    $RichTextBox.SelectionColor = $Color
    if ($Bold) {
        $RichTextBox.SelectionFont = New-Object System.Drawing.Font($RichTextBox.Font, [System.Drawing.FontStyle]::Bold)
    }
    $RichTextBox.SelectionLength = 0
}

# Función para mostrar información de GPO
function Show-GPOInfo {
    param($gpoName)
    
    if (-not $gpoName) {
        $textBoxGeneral.Clear()
        $textBoxComputer.Clear()
        $textBoxUser.Clear()
        $textBoxLinks.Clear()
        $buttonExportHTML.Enabled = $false
        $buttonExportXML.Enabled = $false
        return
    }
    
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    
    try {
        $gpo = Get-GPO -Name $gpoName -ErrorAction Stop
        $global:currentGPO = $gpo
        
        # Obtener reporte XML
        $report = Get-GPOReport -Name $gpoName -ReportType Xml -ErrorAction Stop
        [xml]$xml = $report
        
        # ========== INFORMACIÓN GENERAL ==========
        $textBoxGeneral.Clear()
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "═══════════════════════════════════════════════════════`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "           INFORMACIÓN GENERAL DE LA GPO`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "═══════════════════════════════════════════════════════`n`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "Nombre: " -Color [System.Drawing.Color]::Black -Bold $true
        $textBoxGeneral.AppendText("$($gpo.DisplayName)`n")
        
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "ID (GUID): " -Color [System.Drawing.Color]::Black -Bold $true
        $textBoxGeneral.AppendText("$($gpo.Id)`n")
        
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "Estado: " -Color [System.Drawing.Color]::Black -Bold $true
        $statusColor = if ($gpo.GpoStatus -eq "AllSettingsEnabled") { [System.Drawing.Color]::Green } else { [System.Drawing.Color]::Orange }
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "$($gpo.GpoStatus)`n" -Color $statusColor
        
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "Creado: " -Color [System.Drawing.Color]::Black -Bold $true
        $textBoxGeneral.AppendText("$($gpo.CreationTime)`n")
        
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "Modificado: " -Color [System.Drawing.Color]::Black -Bold $true
        $textBoxGeneral.AppendText("$($gpo.ModificationTime)`n")
        
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "Modificado por: " -Color [System.Drawing.Color]::Black -Bold $true
        $textBoxGeneral.AppendText("$($gpo.ModificationUser)`n`n")
        
        # Descripción
        if ($gpo.Description) {
            Add-FormattedText -RichTextBox $textBoxGeneral -Text "Descripción:`n" -Color [System.Drawing.Color]::Black -Bold $true
            $textBoxGeneral.AppendText("$($gpo.Description)`n`n")
        }
        
        # ========== CONFIGURACIONES DE EQUIPO ==========
        $textBoxComputer.Clear()
        Add-FormattedText -RichTextBox $textBoxComputer -Text "═══════════════════════════════════════════════════════`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxComputer -Text "     CONFIGURACIONES DE EQUIPO (COMPUTER)`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxComputer -Text "═══════════════════════════════════════════════════════`n`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        
        $computerConfig = $xml.GPO.Computer
        if ($computerConfig -and $computerConfig.ExtensionData -and $computerConfig.ExtensionData.Extension) {
            $extensions = $computerConfig.ExtensionData.Extension
            
            # Políticas administrativas
            $policies = $extensions | Where-Object { $_.Name -eq "Registry" }
            if ($policies -and $policies.Policy) {
                Add-FormattedText -RichTextBox $textBoxComputer -Text "📋 Políticas Administrativas:`n" -Color [System.Drawing.Color]::DarkGreen -Bold $true
                $policyCount = 0
                foreach ($policy in $policies.Policy) {
                    if ($policy.State -and $policy.State -ne "NotConfigured") {
                        $textBoxComputer.AppendText("  • $($policy.Name): $($policy.State)`n")
                        $policyCount++
                    }
                }
                if ($policyCount -eq 0) {
                    $textBoxComputer.AppendText("  (Ninguna configurada)`n")
                }
                $textBoxComputer.AppendText("`n")
            }
            
            # Configuraciones de seguridad
            $security = $extensions | Where-Object { $_.Name -eq "Security" }
            if ($security) {
                Add-FormattedText -RichTextBox $textBoxComputer -Text "🔒 Configuraciones de Seguridad:`n" -Color [System.Drawing.Color]::DarkRed -Bold $true
                $textBoxComputer.AppendText("  (Configuraciones de seguridad detectadas. Verifique el reporte XML/HTML para detalles completos)`n`n")
            }
            
            # Scripts
            $scripts = $extensions | Where-Object { $_.Name -eq "Scripts" }
            if ($scripts -and $scripts.Script) {
                Add-FormattedText -RichTextBox $textBoxComputer -Text "📜 Scripts:`n" -Color [System.Drawing.Color]::Purple -Bold $true
                $scriptCount = 0
                foreach ($script in $scripts.Script) {
                    if ($script.Command) {
                        $textBoxComputer.AppendText("  • $($script.Command)`n")
                        $scriptCount++
                    }
                }
                if ($scriptCount -eq 0) {
                    $textBoxComputer.AppendText("  (Ninguno configurado)`n")
                }
                $textBoxComputer.AppendText("`n")
            }
            
            # Otras extensiones
            $otherExtensions = $extensions | Where-Object { $_.Name -notin @("Registry", "Security", "Scripts") }
            if ($otherExtensions) {
                Add-FormattedText -RichTextBox $textBoxComputer -Text "📦 Otras Extensiones:`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
                foreach ($ext in $otherExtensions) {
                    $textBoxComputer.AppendText("  • $($ext.Name)`n")
                }
                $textBoxComputer.AppendText("`n")
            }
        } else {
            $textBoxComputer.AppendText("No hay configuraciones de equipo definidas.`n")
        }
        
        # ========== CONFIGURACIONES DE USUARIO ==========
        $textBoxUser.Clear()
        Add-FormattedText -RichTextBox $textBoxUser -Text "═══════════════════════════════════════════════════════`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxUser -Text "     CONFIGURACIONES DE USUARIO (USER)`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxUser -Text "═══════════════════════════════════════════════════════`n`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        
        $userConfig = $xml.GPO.User
        if ($userConfig -and $userConfig.ExtensionData -and $userConfig.ExtensionData.Extension) {
            $extensions = $userConfig.ExtensionData.Extension
            
            # Políticas administrativas
            $policies = $extensions | Where-Object { $_.Name -eq "Registry" }
            if ($policies -and $policies.Policy) {
                Add-FormattedText -RichTextBox $textBoxUser -Text "📋 Políticas Administrativas:`n" -Color [System.Drawing.Color]::DarkGreen -Bold $true
                $policyCount = 0
                foreach ($policy in $policies.Policy) {
                    if ($policy.State -and $policy.State -ne "NotConfigured") {
                        $textBoxUser.AppendText("  • $($policy.Name): $($policy.State)`n")
                        $policyCount++
                    }
                }
                if ($policyCount -eq 0) {
                    $textBoxUser.AppendText("  (Ninguna configurada)`n")
                }
                $textBoxUser.AppendText("`n")
            }
            
            # Scripts
            $scripts = $extensions | Where-Object { $_.Name -eq "Scripts" }
            if ($scripts -and $scripts.Script) {
                Add-FormattedText -RichTextBox $textBoxUser -Text "📜 Scripts:`n" -Color [System.Drawing.Color]::Purple -Bold $true
                $scriptCount = 0
                foreach ($script in $scripts.Script) {
                    if ($script.Command) {
                        $textBoxUser.AppendText("  • $($script.Command)`n")
                        $scriptCount++
                    }
                }
                if ($scriptCount -eq 0) {
                    $textBoxUser.AppendText("  (Ninguno configurado)`n")
                }
                $textBoxUser.AppendText("`n")
            }
            
            # Otras extensiones
            $otherExtensions = $extensions | Where-Object { $_.Name -notin @("Registry", "Scripts") }
            if ($otherExtensions) {
                Add-FormattedText -RichTextBox $textBoxUser -Text "📦 Otras Extensiones:`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
                foreach ($ext in $otherExtensions) {
                    $textBoxUser.AppendText("  • $($ext.Name)`n")
                }
                $textBoxUser.AppendText("`n")
            }
        } else {
            $textBoxUser.AppendText("No hay configuraciones de usuario definidas.`n")
        }
        
        # ========== ENLACES Y PERMISOS ==========
        $textBoxLinks.Clear()
        Add-FormattedText -RichTextBox $textBoxLinks -Text "═══════════════════════════════════════════════════════`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxLinks -Text "           ENLACES Y PERMISOS`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxLinks -Text "═══════════════════════════════════════════════════════`n`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        
        # Enlaces
        Add-FormattedText -RichTextBox $textBoxLinks -Text "🔗 Enlaces (Sites, Domains, OUs):`n" -Color [System.Drawing.Color]::DarkGreen -Bold $true
        try {
            $links = Get-GPOReport -Name $gpoName -ReportType Xml | Select-String -Pattern '<LinksTo>.*?</LinksTo>' -AllMatches
            if ($links -and $links.Matches.Count -gt 0) {
                foreach ($link in $links.Matches) {
                    $linkText = $link.Value -replace '<.*?>', ''
                    if ($linkText.Trim()) {
                        $textBoxLinks.AppendText("  • $($linkText.Trim())`n")
                    }
                }
            } else {
                $textBoxLinks.AppendText("  (No hay enlaces configurados)`n")
            }
        } catch {
            $textBoxLinks.AppendText("  (Error al obtener enlaces: $($_.Exception.Message))`n")
        }
        $textBoxLinks.AppendText("`n")
        
        # Permisos
        Add-FormattedText -RichTextBox $textBoxLinks -Text "👥 Permisos:`n" -Color [System.Drawing.Color]::DarkRed -Bold $true
        try {
            $permissions = Get-GPPermissions -Name $gpoName -All -ErrorAction SilentlyContinue
            if ($permissions) {
                foreach ($perm in $permissions) {
                    $textBoxLinks.AppendText("  • $($perm.Trustee.Name) ($($perm.Trustee.Sid)): $($perm.Permission)`n")
                }
            } else {
                $textBoxLinks.AppendText("  (No se pudieron obtener permisos)`n")
            }
        } catch {
            $textBoxLinks.AppendText("  (Error al obtener permisos: $($_.Exception.Message))`n")
        }
        
        # Habilitar botones de exportación
        $buttonExportHTML.Enabled = $true
        $buttonExportXML.Enabled = $true
        
    } catch {
        $errorMsg = "Error al cargar información de la GPO: $($_.Exception.Message)"
        $textBoxGeneral.Clear()
        $textBoxGeneral.AppendText($errorMsg)
        [System.Windows.Forms.MessageBox]::Show($errorMsg, "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    } finally {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
}

# Evento de búsqueda
$searchBox.Add_TextChanged({
    $searchText = $searchBox.Text.ToLower()
    $listBox.Items.Clear()
    
    if ([string]::IsNullOrWhiteSpace($searchText)) {
        foreach ($gpo in $global:allGPOs) {
            $listBox.Items.Add($gpo.DisplayName)
        }
        $listLabel.Text = "GPOs encontradas: $($global:allGPOs.Count)"
    } else {
        $filtered = $global:allGPOs | Where-Object { $_.DisplayName.ToLower() -like "*$searchText*" }
        foreach ($gpo in $filtered) {
            $listBox.Items.Add($gpo.DisplayName)
        }
        $listLabel.Text = "GPOs encontradas: $($filtered.Count) de $($global:allGPOs.Count)"
    }
})

# Evento al seleccionar una GPO
$listBox.Add_SelectedIndexChanged({
    $selected = $listBox.SelectedItem
    Show-GPOInfo -gpoName $selected
})

# Evento para exportar HTML
$buttonExportHTML.Add_Click({
    if (-not $global:currentGPO) {
        [System.Windows.Forms.MessageBox]::Show("Por favor selecciona una GPO primero.", "Información", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }
    
    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "HTML files (*.html)|*.html"
    $saveDialog.FileName = "$($global:currentGPO.DisplayName).html"
    $saveDialog.Title = "Guardar reporte HTML"
    
    if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            Get-GPOReport -Name $global:currentGPO.DisplayName -ReportType Html -Path $saveDialog.FileName
            [System.Windows.Forms.MessageBox]::Show("Reporte HTML exportado correctamente.", "Éxito", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error al exportar: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
    }
})

# Evento para exportar XML
$buttonExportXML.Add_Click({
    if (-not $global:currentGPO) {
        [System.Windows.Forms.MessageBox]::Show("Por favor selecciona una GPO primero.", "Información", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        return
    }
    
    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "XML files (*.xml)|*.xml"
    $saveDialog.FileName = "$($global:currentGPO.DisplayName).xml"
    $saveDialog.Title = "Guardar reporte XML"
    
    if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            Get-GPOReport -Name $global:currentGPO.DisplayName -ReportType Xml -Path $saveDialog.FileName
            [System.Windows.Forms.MessageBox]::Show("Reporte XML exportado correctamente.", "Éxito", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error al exportar: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
    }
})

# Evento para refrescar
$buttonRefresh.Add_Click({
    Load-GPOs
    $searchBox.Clear()
    $textBoxGeneral.Clear()
    $textBoxComputer.Clear()
    $textBoxUser.Clear()
    $textBoxLinks.Clear()
    $buttonExportHTML.Enabled = $false
    $buttonExportXML.Enabled = $false
    $global:currentGPO = $null
})

# Mostrar formulario
$form.ShowDialog()