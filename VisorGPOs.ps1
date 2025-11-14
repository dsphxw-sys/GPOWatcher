# Visor de GPOs sin dependencias de RSAT
# Creado por Jules
# Versión 2.0 - 2024

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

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

$treeViewComputer = New-Object System.Windows.Forms.TreeView
$treeViewComputer.Dock = [System.Windows.Forms.DockStyle]::Fill
$treeViewComputer.Font = New-Object System.Drawing.Font("Consolas", 9)
$tabComputer.Controls.Add($treeViewComputer)

# Tab de Configuraciones de Usuario
$tabUser = New-Object System.Windows.Forms.TabPage
$tabUser.Text = "Configuraciones de Usuario"
$tabControl.Controls.Add($tabUser)

$treeViewUser = New-Object System.Windows.Forms.TreeView
$treeViewUser.Dock = [System.Windows.Forms.DockStyle]::Fill
$treeViewUser.Font = New-Object System.Drawing.Font("Consolas", 9)
$tabUser.Controls.Add($treeViewUser)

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
        # Obtener el dominio actual
        try {
            $domain = [System.DirectoryServices.ActiveDirectory.Domain]::GetCurrentDomain()
            $domainDN = "DC=" + $domain.Name.Replace(".", ",DC=")
        } catch {
            [System.Windows.Forms.MessageBox]::Show("No se pudo detectar el dominio. Asegúrate de que estás en un equipo unido a un dominio.", "Error de Dominio", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }

        # Buscar GPOs en Active Directory
        $searcher = New-Object System.DirectoryServices.DirectorySearcher
        $searcher.SearchRoot = "LDAP://CN=Policies,CN=System,$domainDN"
        $searcher.Filter = "(objectClass=groupPolicyContainer)"
        $searcher.PageSize = 1000
        $searcher.PropertiesToLoad.AddRange(@("displayName", "cn", "whenCreated", "whenChanged", "gPCFileSysPath", "flags", "description"))

        $results = $searcher.FindAll()

        $global:allGPOs = @()
        foreach ($result in $results) {
            $gpo = [PSCustomObject]@{
                DisplayName = $result.Properties["displayname"][0]
                Id = $result.Properties["cn"][0]
                CreationTime = $result.Properties["whencreated"][0]
                ModificationTime = $result.Properties["whenchanged"][0]
                SysVolPath = $result.Properties["gpcfilesyspath"][0]
                GpoStatus = switch ($result.Properties["flags"][0]) {
                    0 { "Habilitada" }
                    1 { "Config. de usuario deshabilitada" }
                    2 { "Config. de equipo deshabilitada" }
                    3 { "Deshabilitada" }
                    default { "Desconocido" }
                }
                Description = if ($result.Properties.Contains("description")) { $result.Properties["description"][0] } else { "" }
            }
            $global:allGPOs += $gpo
        }

        $global:allGPOs = $global:allGPOs | Sort-Object DisplayName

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
        $treeViewComputer.Nodes.Clear()
        $treeViewUser.Nodes.Clear()
        $textBoxLinks.Clear()
        return
    }

    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor

    try {
        $gpo = $global:allGPOs | Where-Object { $_.DisplayName -eq $gpoName }
        $global:currentGPO = $gpo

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
        $statusColor = if ($gpo.GpoStatus -eq "Habilitada") { [System.Drawing.Color]::Green } else { [System.Drawing.Color]::Orange }
        Add-FormattedText -RichTextBox $textBoxGeneral -Text "$($gpo.GpoStatus)`n" -Color $statusColor

        Add-FormattedText -RichTextBox $textBoxGeneral -Text "Creado: " -Color [System.Drawing.Color]::Black -Bold $true
        $textBoxGeneral.AppendText("$($gpo.CreationTime)`n")

        Add-FormattedText -RichTextBox $textBoxGeneral -Text "Modificado: " -Color [System.Drawing.Color]::Black -Bold $true
        $textBoxGeneral.AppendText("$($gpo.ModificationTime)`n")

        # Descripción
        if ($gpo.Description) {
            Add-FormattedText -RichTextBox $textBoxGeneral -Text "Descripción:`n" -Color [System.Drawing.Color]::Black -Bold $true
            $textBoxGeneral.AppendText("$($gpo.Description)`n`n")
        }

        # ========== CONFIGURACIONES ==========
        $treeViewComputer.Nodes.Clear()
        $treeViewUser.Nodes.Clear()

        $policyFileUser = Join-Path $gpo.SysVolPath "User\Registry.pol"
        if (Test-Path $policyFileUser) {
            Parse-RegistryPol -Path $policyFileUser -TreeView $treeViewUser
        } else {
            $treeViewUser.Nodes.Add("No hay configuraciones de usuario definidas.")
        }

        $policyFileComputer = Join-Path $gpo.SysVolPath "Machine\Registry.pol"
        if (Test-Path $policyFileComputer) {
            Parse-RegistryPol -Path $policyFileComputer -TreeView $treeViewComputer
        } else {
            $treeViewComputer.Nodes.Add("No hay configuraciones de equipo definidas.")
        }

        # ========== ENLACES Y PERMISOS ==========
        $textBoxLinks.Clear()
        Add-FormattedText -RichTextBox $textBoxLinks -Text "═══════════════════════════════════════════════════════`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxLinks -Text "           ENLACES Y PERMISOS`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true
        Add-FormattedText -RichTextBox $textBoxLinks -Text "═══════════════════════════════════════════════════════`n`n" -Color [System.Drawing.Color]::DarkBlue -Bold $true

        # Enlaces
        Add-FormattedText -RichTextBox $textBoxLinks -Text "🔗 Enlaces (OUs):`n" -Color [System.Drawing.Color]::DarkGreen -Bold $true
        try {
            $domain = [System.DirectoryServices.ActiveDirectory.Domain]::GetCurrentDomain()
            $domainDN = "DC=" + $domain.Name.Replace(".", ",DC=")
            $searcher = New-Object System.DirectoryServices.DirectorySearcher
            $searcher.SearchRoot = "LDAP://$domainDN"
            $searcher.Filter = "(&(objectClass=organizationalUnit)(gplink=*[{$($gpo.Id)}]
*))"
            $searcher.PageSize = 1000
            $searcher.PropertiesToLoad.Add("distinguishedName")
            $links = $searcher.FindAll()

            if ($links.Count -gt 0) {
                foreach ($link in $links) {
                    $textBoxLinks.AppendText("  • $($link.Properties['distinguishedname'][0])`n")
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
            $domain = [System.DirectoryServices.ActiveDirectory.Domain]::GetCurrentDomain()
            $domainDN = "DC=" + $domain.Name.Replace(".", ",DC=")
            $gpoPath = "LDAP://CN={$($gpo.Id)},CN=Policies,CN=System,$domainDN"
            $gpoEntry = New-Object System.DirectoryServices.DirectoryEntry($gpoPath)
            $acl = $gpoEntry.ObjectSecurity

            foreach ($ace in $acl.Access) {
                $sid = $ace.IdentityReference.Value
                $account = (New-Object System.Security.Principal.SecurityIdentifier($sid)).Translate([System.Security.Principal.NTAccount]).Value
                $permissions = $ace.ActiveDirectoryRights
                $type = $ace.AccessControlType
                $textBoxLinks.AppendText("  • $account : $permissions ($type)`n")
            }
        } catch {
            $textBoxLinks.AppendText("  (Error al obtener permisos: $($_.Exception.Message))`n")
        }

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
    $buttonExportHTML.Enabled = ($selected -ne $null)
    $buttonExportXML.Enabled = ($selected -ne $null)
})

# Función para parsear archivos Registry.pol
function Parse-RegistryPol {
    param(
        [string]$Path,
        [System.Windows.Forms.TreeView]$TreeView
    )

    $TreeView.Nodes.Clear()

    try {
        # Formato de archivo: https://learn.microsoft.com/en-us/previous-versions/windows/desktop/policy/registry-policy-file-format
        $fileBytes = [System.IO.File]::ReadAllBytes($Path)

        # Validar cabecera PReg
        $signature = [System.Text.Encoding]::ASCII.GetString($fileBytes, 0, 4)
        if ($signature -ne "PReg") {
            $TreeView.Nodes.Add("Error: Formato de archivo no válido.")
            return
        }

        $reader = New-Object System.IO.BinaryReader(New-Object System.IO.MemoryStream($fileBytes))
        $reader.BaseStream.Position = 8 # Omitir firma y versión

        while ($reader.BaseStream.Position -lt $reader.BaseStream.Length) {
            $openingBracket = [System.Text.Encoding]::Unicode.GetString($reader.ReadBytes(2))
            if ($openingBracket -ne "[") { break }

            $keyPath = ""
            while (($char = [System.Text.Encoding]::Unicode.GetString($reader.ReadBytes(2))) -ne ";") {
                $keyPath += $char
            }

            $valueName = ""
            while (($char = [System.Text.Encoding]::Unicode.GetString($reader.ReadBytes(2))) -ne ";") {
                $valueName += $char
            }

            $typeBytes = $reader.ReadBytes(4)
            [Array]::Reverse($typeBytes) # Little-endian
            $type = [System.BitConverter]::ToInt32($typeBytes, 0)

            $sizeBytes = $reader.ReadBytes(4)
            [Array]::Reverse($sizeBytes) # Little-endian
            $size = [System.BitConverter]::ToInt32($sizeBytes, 0)

            $dataBytes = $reader.ReadBytes($size)

            $valueData = ""
            switch ($type) {
                1 { $valueData = [System.Text.Encoding]::Unicode.GetString($dataBytes).TrimEnd("`0") } # REG_SZ
                2 { $valueData = [System.Text.Encoding]::Unicode.GetString($dataBytes).TrimEnd("`0") } # REG_EXPAND_SZ
                4 { [Array]::Reverse($dataBytes); $valueData = "0x" + ([System.BitConverter]::ToInt32($dataBytes, 0)).ToString("X8") } # REG_DWORD
                7 { $valueData = ($dataBytes | ForEach-Object { [System.Text.Encoding]::Unicode.GetString($_) }) -join " " } # REG_MULTI_SZ
                11 { [Array]::Reverse($dataBytes); $valueData = ([System.BitConverter]::ToInt64($dataBytes, 0)) } # REG_QWORD
                default { $valueData = "Tipo de dato no soportado ($type)" }
            }

            # Agregar al TreeView
            $keyNodes = $keyPath.Split('\')
            $currentNodeCollection = $TreeView.Nodes
            $fullPath = ""

            foreach ($nodeName in $keyNodes) {
                $fullPath += $nodeName
                $foundNode = $null
                foreach ($node in $currentNodeCollection) {
                    if ($node.Name -eq $fullPath) {
                        $foundNode = $node
                        break
                    }
                }

                if ($foundNode) {
                    $currentNodeCollection = $foundNode.Nodes
                } else {
                    $newNode = New-Object System.Windows.Forms.TreeNode($nodeName)
                    $newNode.Name = $fullPath
                    $currentNodeCollection.Add($newNode)
                    $currentNodeCollection = $newNode.Nodes
                }
                 $fullPath += "\"
            }

            $valueNode = New-Object System.Windows.Forms.TreeNode("($valueName): $valueData")
            $currentNodeCollection.Add($valueNode)

            $closingBracket = [System.Text.Encoding]::Unicode.GetString($reader.ReadBytes(2))
        }
    } catch {
        $TreeView.Nodes.Add("Error al parsear el archivo: $($_.Exception.Message)")
    } finally {
        if ($reader) { $reader.Close() }
    }
}


# Evento para refrescar
$buttonRefresh.Add_Click({
    Load-GPOs
    $searchBox.Clear()
    $textBoxGeneral.Clear()
    $treeViewComputer.Nodes.Clear()
    $treeViewUser.Nodes.Clear()
    $textBoxLinks.Clear()
    $global:currentGPO = $null
})

# Evento para exportar HTML
$buttonExportHTML.Add_Click({
    if (-not $global:currentGPO) { return }

    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "HTML files (*.html)|*.html"
    $saveDialog.FileName = "$($global:currentGPO.DisplayName).html"
    $saveDialog.Title = "Guardar reporte HTML"

    if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            Export-GPOtoHTML -GPO $global:currentGPO -Path $saveDialog.FileName
            [System.Windows.Forms.MessageBox]::Show("Reporte HTML exportado correctamente.", "Éxito", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error al exportar: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
    }
})

# Evento para exportar XML
$buttonExportXML.Add_Click({
    if (-not $global:currentGPO) { return }

    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "XML files (*.xml)|*.xml"
    $saveDialog.FileName = "$($global:currentGPO.DisplayName).xml"
    $saveDialog.Title = "Guardar reporte XML"

    if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            Export-GPOtoXML -GPO $global:currentGPO -Path $saveDialog.FileName
            [System.Windows.Forms.MessageBox]::Show("Reporte XML exportado correctamente.", "Éxito", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        } catch {
            [System.Windows.Forms.MessageBox]::Show("Error al exportar: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
    }
})

# Función para exportar a XML
function Export-GPOtoXML {
    param($GPO, $Path)

    $xmlWriter = New-Object System.XML.XmlTextWriter($Path, [System.Text.Encoding]::UTF8)
    $xmlWriter.Formatting = 'Indented'
    $xmlWriter.WriteStartDocument()
    $xmlWriter.WriteStartElement('GPOReport')

    # Información General
    $xmlWriter.WriteStartElement('General')
    $xmlWriter.WriteElementString('DisplayName', $GPO.DisplayName)
    $xmlWriter.WriteElementString('ID', $GPO.Id)
    $xmlWriter.WriteElementString('Status', $GPO.GpoStatus)
    $xmlWriter.WriteElementString('CreationTime', $GPO.CreationTime)
    $xmlWriter.WriteElementString('ModificationTime', $GPO.ModificationTime)
    $xmlWriter.WriteElementString('Description', $GPO.Description)
    $xmlWriter.WriteEndElement() # General

    # Configuraciones
    $xmlWriter.WriteStartElement('Settings')
    $xmlWriter.WriteStartElement('Computer')
    Write-TreeViewNodesToXml -xmlWriter $xmlWriter -nodes $treeViewComputer.Nodes
    $xmlWriter.WriteEndElement() # Computer
    $xmlWriter.WriteStartElement('User')
    Write-TreeViewNodesToXml -xmlWriter $xmlWriter -nodes $treeViewUser.Nodes
    $xmlWriter.WriteEndElement() # User
    $xmlWriter.WriteEndElement() # Settings

    $xmlWriter.WriteEndElement() # GPOReport
    $xmlWriter.WriteEndDocument()
    $xmlWriter.Flush()
    $xmlWriter.Close()
}

function Write-TreeViewNodesToXml {
    param($xmlWriter, $nodes)

    foreach ($node in $nodes) {
        $xmlWriter.WriteStartElement('Policy')
        $xmlWriter.WriteAttributeString('Name', $node.Text)
        if ($node.Nodes.Count -gt 0) {
            Write-TreeViewNodesToXml -xmlWriter $xmlWriter -nodes $node.Nodes
        }
        $xmlWriter.WriteEndElement() # Policy
    }
}

# Función para exportar a HTML
function Export-GPOtoHTML {
    param($GPO, $Path)

    $computerSettings = Convert-TreeViewToHtml -nodes $treeViewComputer.Nodes
    $userSettings = Convert-TreeViewToHtml -nodes $treeViewUser.Nodes

    $html = @"
<!DOCTYPE html>
<html>
<head>
    <title>Reporte de GPO: $($GPO.DisplayName)</title>
    <style>
        body { font-family: Segoe UI, sans-serif; }
        h1, h2 { color: #2E4053; }
        table { border-collapse: collapse; width: 100%; }
        th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
        th { background-color: #f2f2f2; }
        ul { list-style-type: none; }
    </style>
</head>
<body>
    <h1>Reporte de GPO: $($GPO.DisplayName)</h1>
    <h2>Información General</h2>
    <table>
        <tr><th>Propiedad</th><th>Valor</th></tr>
        <tr><td>Nombre</td><td>$($GPO.DisplayName)</td></tr>
        <tr><td>ID (GUID)</td><td>$($GPO.Id)</td></tr>
        <tr><td>Estado</td><td>$($GPO.GpoStatus)</td></tr>
        <tr><td>Creado</td><td>$($GPO.CreationTime)</td></tr>
        <tr><td>Modificado</td><td>$($GPO.ModificationTime)</td></tr>
        <tr><td>Descripción</td><td>$($GPO.Description)</td></tr>
    </table>

    <h2>Configuraciones de Equipo</h2>
    $computerSettings

    <h2>Configuraciones de Usuario</h2>
    $userSettings

</body>
</html>
"@

    $html | Out-File -FilePath $Path -Encoding UTF8
}

function Convert-TreeViewToHtml {
    param($nodes)

    if ($nodes.Count -eq 0) {
        return "<p>(Ninguna)</p>"
    }

    $html = "<ul>"
    foreach ($node in $nodes) {
        $html += "<li>$($node.Text)"
        if ($node.Nodes.Count -gt 0) {
            $html += Convert-TreeViewToHtml -nodes $node.Nodes
        }
        $html += "</li>"
    }
    $html += "</ul>"

    return $html
}


# Mostrar formulario
$form.ShowDialog()
