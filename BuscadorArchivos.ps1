Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Crear formulario principal
$form = New-Object System.Windows.Forms.Form
$form.Text = "Buscador de Archivos Importantes"
$form.Size = New-Object System.Drawing.Size(1200, 700)
$form.StartPosition = "CenterScreen"
$form.MinimumSize = New-Object System.Drawing.Size(1000, 600)

# Label de instrucciones
$label = New-Object System.Windows.Forms.Label
$label.Location = New-Object System.Drawing.Point(20, 20)
$label.Size = New-Object System.Drawing.Size(1140, 30)
$label.Text = "Selecciona una carpeta y presiona 'Buscar' para encontrar archivos importantes (.docx, .xlsx, .pdf, .txt, .jpg, etc.)"
$form.Controls.Add($label)

# TextBox para mostrar la ruta seleccionada
$textBoxPath = New-Object System.Windows.Forms.TextBox
$textBoxPath.Location = New-Object System.Drawing.Point(20, 60)
$textBoxPath.Size = New-Object System.Drawing.Size(1000, 30)
$textBoxPath.ReadOnly = $true
$form.Controls.Add($textBoxPath)

# Botón para seleccionar carpeta
$buttonBrowse = New-Object System.Windows.Forms.Button
$buttonBrowse.Location = New-Object System.Drawing.Point(1040, 58)
$buttonBrowse.Size = New-Object System.Drawing.Size(120, 30)
$buttonBrowse.Text = "Explorar..."
$buttonBrowse.Add_Click({
    $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($folderBrowser.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $textBoxPath.Text = $folderBrowser.SelectedPath
    }
})
$form.Controls.Add($buttonBrowse)

# Botón para iniciar búsqueda
$buttonSearch = New-Object System.Windows.Forms.Button
$buttonSearch.Location = New-Object System.Drawing.Point(20, 100)
$buttonSearch.Size = New-Object System.Drawing.Size(120, 30)
$buttonSearch.Text = "Buscar"
$form.Controls.Add($buttonSearch)

# DataGridView para mostrar resultados
$dataGrid = New-Object System.Windows.Forms.DataGridView
$dataGrid.Location = New-Object System.Drawing.Point(20, 150)
$dataGrid.Size = New-Object System.Drawing.Size(600, 400)
$dataGrid.AutoSizeColumnsMode = "Fill"
$dataGrid.ReadOnly = $true
$dataGrid.SelectionMode = "FullRowSelect"
$dataGrid.MultiSelect = $false
$dataGrid.AllowUserToAddRows = $false
$dataGrid.RowHeadersVisible = $false
$dataGrid.AllowUserToResizeRows = $false
$form.Controls.Add($dataGrid)

# Panel de vista previa
$previewPanel = New-Object System.Windows.Forms.Panel
$previewPanel.Location = New-Object System.Drawing.Point(640, 150)
$previewPanel.Size = New-Object System.Drawing.Size(520, 400)
$previewPanel.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$previewPanel.AutoScroll = $true
$form.Controls.Add($previewPanel)

# Label para título de vista previa
$previewLabel = New-Object System.Windows.Forms.Label
$previewLabel.Location = New-Object System.Drawing.Point(10, 10)
$previewLabel.Size = New-Object System.Drawing.Size(500, 25)
$previewLabel.Text = "Vista Previa"
$previewLabel.Font = New-Object System.Drawing.Font("Microsoft Sans Serif", 10, [System.Drawing.FontStyle]::Bold)
$previewPanel.Controls.Add($previewLabel)

# PictureBox para vista previa de imágenes
$previewPictureBox = New-Object System.Windows.Forms.PictureBox
$previewPictureBox.Location = New-Object System.Drawing.Point(10, 40)
$previewPictureBox.Size = New-Object System.Drawing.Size(480, 300)
$previewPictureBox.SizeMode = [System.Windows.Forms.PictureBoxSizeMode]::Zoom
$previewPictureBox.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
$previewPictureBox.Visible = $false
$previewPanel.Controls.Add($previewPictureBox)

# RichTextBox para información del archivo
$previewTextBox = New-Object System.Windows.Forms.RichTextBox
$previewTextBox.Location = New-Object System.Drawing.Point(10, 40)
$previewTextBox.Size = New-Object System.Drawing.Size(480, 340)
$previewTextBox.ReadOnly = $true
$previewTextBox.BorderStyle = [System.Windows.Forms.BorderStyle]::None
$previewTextBox.Font = New-Object System.Drawing.Font("Consolas", 9)
$previewTextBox.Visible = $false
$previewPanel.Controls.Add($previewTextBox)

# Label para información de imagen (se reutiliza)
$imageInfoLabel = New-Object System.Windows.Forms.Label
$imageInfoLabel.Location = New-Object System.Drawing.Point(10, 350)
$imageInfoLabel.Size = New-Object System.Drawing.Size(480, 50)
$imageInfoLabel.Font = New-Object System.Drawing.Font("Microsoft Sans Serif", 8)
$imageInfoLabel.Visible = $false
$previewPanel.Controls.Add($imageInfoLabel)

# Botón para exportar resultados
$buttonExport = New-Object System.Windows.Forms.Button
$buttonExport.Location = New-Object System.Drawing.Point(1040, 560)
$buttonExport.Size = New-Object System.Drawing.Size(120, 30)
$buttonExport.Text = "Exportar CSV"
$buttonExport.Enabled = $false
$form.Controls.Add($buttonExport)

# Botón para abrir archivo
$buttonOpen = New-Object System.Windows.Forms.Button
$buttonOpen.Location = New-Object System.Drawing.Point(900, 560)
$buttonOpen.Size = New-Object System.Drawing.Size(120, 30)
$buttonOpen.Text = "Abrir Archivo"
$buttonOpen.Enabled = $false
$form.Controls.Add($buttonOpen)

# Variable para almacenar resultados
$global:results = @()

# Evento al hacer clic en "Buscar"
$buttonSearch.Add_Click({
    $path = $textBoxPath.Text
    if ([string]::IsNullOrWhiteSpace($path)) {
        [System.Windows.Forms.MessageBox]::Show("Por favor selecciona una carpeta válida.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        return
    }
    
    if (-not (Test-Path $path)) {
        [System.Windows.Forms.MessageBox]::Show("La carpeta seleccionada no existe.", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        return
    }

    # Deshabilitar botones durante la búsqueda
    $buttonSearch.Enabled = $false
    $buttonExport.Enabled = $false
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    
    try {
        $extensions = @("*.docx", "*.xlsx", "*.pdf", "*.txt", "*.jpg", "*.png", "*.pptx", "*.zip")
        $global:results = @()

        # Corregir el uso de -Include con -Recurse
        $searchPath = Join-Path $path "*"
        $files = Get-ChildItem -Path $searchPath -Recurse -Include $extensions -ErrorAction SilentlyContinue
        
        foreach ($file in $files) {
            $global:results += [PSCustomObject]@{
                Nombre = $file.Name
                Ruta   = $file.FullName
                Tamaño = "$([math]::Round($file.Length / 1MB, 2)) MB"
                Fecha  = $file.LastWriteTime
            }
        }

        if ($global:results.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("No se encontraron archivos importantes.", "Información", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
            $dataGrid.DataSource = $null
            # Limpiar vista previa
            if ($previewPictureBox.Image) {
                $previewPictureBox.Image.Dispose()
                $previewPictureBox.Image = $null
            }
            $previewPictureBox.Visible = $false
            $previewTextBox.Visible = $false
            $imageInfoLabel.Visible = $false
            $buttonOpen.Enabled = $false
        } else {
            $dataGrid.DataSource = $null
            [System.Windows.Forms.Application]::DoEvents()
            $dataGrid.DataSource = $global:results
            [System.Windows.Forms.Application]::DoEvents()
            $buttonExport.Enabled = $true
            
            # Seleccionar la primera fila automáticamente después de que se cargue el DataSource
            if ($dataGrid.Rows.Count -gt 0) {
                $dataGrid.ClearSelection()
                $dataGrid.Rows[0].Selected = $true
                $dataGrid.CurrentCell = $dataGrid.Rows[0].Cells[0]
                [System.Windows.Forms.Application]::DoEvents()
                Update-PreviewFromGrid
            }
        }
    }
    catch {
        [System.Windows.Forms.MessageBox]::Show("Error durante la búsqueda: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
    finally {
        $buttonSearch.Enabled = $true
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
    }
})

# Función para mostrar vista previa
function Show-Preview {
    param($filePath)
    
    if (-not $filePath -or -not (Test-Path $filePath)) {
        # Limpiar imagen anterior si existe
        if ($previewPictureBox.Image) {
            $previewPictureBox.Image.Dispose()
            $previewPictureBox.Image = $null
        }
        $previewPictureBox.Visible = $false
        $previewTextBox.Visible = $false
        $imageInfoLabel.Visible = $false
        return
    }
    
    $file = Get-Item $filePath -ErrorAction SilentlyContinue
    if (-not $file) { return }
    
    $extension = $file.Extension.ToLower()
    $imageExtensions = @('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.ico', '.tiff', '.webp')
    
    if ($imageExtensions -contains $extension) {
        # Mostrar imagen
        try {
            # Liberar imagen anterior si existe
            if ($previewPictureBox.Image) {
                $previewPictureBox.Image.Dispose()
                $previewPictureBox.Image = $null
            }
            
            $image = [System.Drawing.Image]::FromFile($filePath)
            $previewPictureBox.Image = $image
            $previewPictureBox.Visible = $true
            $previewTextBox.Visible = $false
            
            # Información adicional debajo de la imagen
            $info = "Nombre: $($file.Name)`n"
            $info += "Ruta: $($file.DirectoryName)`n"
            $info += "Tamaño: $([math]::Round($file.Length / 1MB, 2)) MB`n"
            $info += "Dimensiones: $($image.Width) x $($image.Height) píxeles`n"
            $info += "Fecha modificación: $($file.LastWriteTime)`n"
            $info += "Fecha creación: $($file.CreationTime)"
            
            $imageInfoLabel.Text = $info
            $imageInfoLabel.Visible = $true
        }
        catch {
            # Limpiar en caso de error
            if ($previewPictureBox.Image) {
                $previewPictureBox.Image.Dispose()
                $previewPictureBox.Image = $null
            }
            $previewPictureBox.Visible = $false
            $imageInfoLabel.Visible = $false
            $previewTextBox.Text = "Error al cargar la imagen: $($_.Exception.Message)"
            $previewTextBox.Visible = $true
        }
    }
    else {
        # Mostrar información del archivo
        # Limpiar imagen anterior si existe
        if ($previewPictureBox.Image) {
            $previewPictureBox.Image.Dispose()
            $previewPictureBox.Image = $null
        }
        $previewPictureBox.Visible = $false
        $imageInfoLabel.Visible = $false
        $previewTextBox.Visible = $true
        
        $info = "═══════════════════════════════════════════════════════`n"
        $info += "           INFORMACIÓN DEL ARCHIVO`n"
        $info += "═══════════════════════════════════════════════════════`n`n"
        $info += "Nombre:          $($file.Name)`n`n"
        $info += "Ruta completa:   $($file.FullName)`n`n"
        $info += "Directorio:      $($file.DirectoryName)`n`n"
        $info += "Tamaño:          $([math]::Round($file.Length / 1MB, 2)) MB ($($file.Length) bytes)`n`n"
        $info += "Extensión:       $($file.Extension)`n`n"
        $info += "Fecha creación:  $($file.CreationTime)`n`n"
        $info += "Fecha modif.:    $($file.LastWriteTime)`n`n"
        $info += "Último acceso:   $($file.LastAccessTime)`n`n"
        $info += "Atributos:       $($file.Attributes)`n`n"
        
        # Intentar leer contenido de archivos de texto
        if ($extension -in @('.txt', '.log', '.csv', '.ps1', '.bat', '.cmd', '.ini', '.xml', '.json')) {
            try {
                $content = Get-Content -Path $filePath -TotalCount 50 -ErrorAction SilentlyContinue
                if ($content) {
                    $info += "═══════════════════════════════════════════════════════`n"
                    $info += "           VISTA PREVIA (primeras 50 líneas)`n"
                    $info += "═══════════════════════════════════════════════════════`n`n"
                    $info += ($content -join "`n")
                    if ((Get-Content -Path $filePath -ErrorAction SilentlyContinue).Count -gt 50) {
                        $info += "`n`n... (archivo truncado, muestra solo las primeras 50 líneas)"
                    }
                }
            }
            catch {
                $info += "`nNo se pudo leer el contenido del archivo."
            }
        }
        
        $previewTextBox.Text = $info
        $previewTextBox.SelectionStart = 0
        $previewTextBox.SelectionLength = 0
    }
}

# Función auxiliar para actualizar vista previa desde DataGridView
function Update-PreviewFromGrid {
    $filePath = $null
    
    if ($dataGrid.SelectedRows.Count -gt 0) {
        $selectedRow = $dataGrid.SelectedRows[0]
        
        # Método 1: Intentar obtener desde DataBoundItem (más confiable)
        try {
            $dataRow = $selectedRow.DataBoundItem
            if ($dataRow -and $dataRow.Ruta) {
                $filePath = $dataRow.Ruta
            }
        }
        catch { }
        
        # Método 2: Obtener desde las celdas del DataGridView
        if (-not $filePath) {
            try {
                $filePath = $selectedRow.Cells["Ruta"].Value
            }
            catch { }
        }
        
        # Método 3: Obtener desde resultados globales usando el índice
        if (-not $filePath) {
            try {
                $rowIndex = $selectedRow.Index
                if ($rowIndex -ge 0 -and $rowIndex -lt $global:results.Count) {
                    $filePath = $global:results[$rowIndex].Ruta
                }
            }
            catch { }
        }
        
        # Si encontramos una ruta válida, mostrar la vista previa
        if ($filePath -and (Test-Path $filePath)) {
            Show-Preview -filePath $filePath
            $buttonOpen.Enabled = $true
            return
        }
    }
    
    # Limpiar vista previa si no hay selección válida
    if ($previewPictureBox.Image) {
        $previewPictureBox.Image.Dispose()
        $previewPictureBox.Image = $null
    }
    $previewPictureBox.Visible = $false
    $previewTextBox.Visible = $false
    $imageInfoLabel.Visible = $false
    $buttonOpen.Enabled = $false
}

# Evento de selección en DataGridView
$dataGrid.Add_SelectionChanged({
    Update-PreviewFromGrid
})

# Evento cuando se hace clic en una celda
$dataGrid.Add_CellClick({
    param($sender, $e)
    if ($e.RowIndex -ge 0) {
        Update-PreviewFromGrid
    }
})

# Evento cuando se entra en una fila
$dataGrid.Add_RowEnter({
    param($sender, $e)
    Update-PreviewFromGrid
})

# Evento para abrir archivo
$buttonOpen.Add_Click({
    $filePath = $null
    
    if ($dataGrid.SelectedRows.Count -gt 0) {
        $selectedRow = $dataGrid.SelectedRows[0]
        $rowIndex = $selectedRow.Index
        
        # Intentar obtener desde resultados globales
        if ($rowIndex -ge 0 -and $rowIndex -lt $global:results.Count) {
            $filePath = $global:results[$rowIndex].Ruta
        }
        
        # Método alternativo
        if (-not $filePath) {
            try {
                $filePath = $selectedRow.Cells["Ruta"].Value
            }
            catch {
                try {
                    $dataRow = $selectedRow.DataBoundItem
                    if ($dataRow) {
                        $filePath = $dataRow.Ruta
                    }
                }
                catch { }
            }
        }
        
        if ($filePath -and (Test-Path $filePath)) {
            try {
                Start-Process $filePath
            }
            catch {
                [System.Windows.Forms.MessageBox]::Show("Error al abrir el archivo: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
            }
        }
    }
})

# Evento de doble clic en fila para abrir archivo
$dataGrid.Add_CellDoubleClick({
    param($sender, $e)
    if ($e.RowIndex -ge 0) {
        $buttonOpen.PerformClick()
    }
})

# Evento para exportar a CSV
$buttonExport.Add_Click({
    $saveDialog = New-Object System.Windows.Forms.SaveFileDialog
    $saveDialog.Filter = "CSV files (*.csv)|*.csv"
    $saveDialog.Title = "Guardar resultados"
    if ($saveDialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            $global:results | Export-Csv -Path $saveDialog.FileName -NoTypeInformation -Encoding UTF8
            [System.Windows.Forms.MessageBox]::Show("Resultados exportados correctamente.", "Éxito", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show("Error al exportar: $($_.Exception.Message)", "Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
        }
    }
})

# Limpiar recursos al cerrar el formulario
$form.Add_FormClosed({
    if ($previewPictureBox.Image) {
        $previewPictureBox.Image.Dispose()
        $previewPictureBox.Image = $null
    }
})

# Mostrar formulario
$form.ShowDialog()