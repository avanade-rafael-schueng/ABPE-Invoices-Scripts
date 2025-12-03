$_ui_global = @{
    optimizedInvoicesFolder = ""
}

function Start-GUI {
    # 1. Carregar Assemblies
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    # 2. Criar o Formulário Principal
    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Simple ABPE Tools - GUI'
    $form.Size = New-Object System.Drawing.Size(400, 400)
    $form.StartPosition = 'CenterScreen'
    $form.BackColor = [System.Drawing.Color]::LightGray

    Add-Button -form $form -text "Conectar ao Azure do ABPE" -location (New-Object System.Drawing.Point(100, 100)) -size (New-Object System.Drawing.Size(200, 30)) -onClick {
        [System.Windows.Forms.MessageBox]::Show("Funcionalidade não pronta!", "Informação")
    }

    Add-Button -form $form -text "Baixar todas as NFs do ABPE" -location (New-Object System.Drawing.Point(100, 135)) -size (New-Object System.Drawing.Size(200, 30)) -onClick {
        [System.Windows.Forms.MessageBox]::Show("Funcionalidade não pronta!", "Informação")
    }

    Add-Button -form $form -text "Ajustar Arquivo com Notas Fiscais" -location (New-Object System.Drawing.Point(100, 175)) -size (New-Object System.Drawing.Size(200, 30)) -onClick {
        New-InvoiceAdjustmentWindow -Title "Ajustar Arquivo com Notas Fiscais" | Out-Null
    }

    Add-Button -form $form -text "Procurar Notas Fiscais" -location (New-Object System.Drawing.Point(100, 210)) -size (New-Object System.Drawing.Size(200, 30)) -onClick {
        [System.Windows.Forms.MessageBox]::Show("Funcionalidade não pronta!", "Informação")
    }

    # 5. Exibir a GUI
    $form.ShowDialog() | Out-Null
}

function New-InvoiceAdjustmentWindow {
    param (
        [string]$Title = "Simple ABPE Tools - GUI"
    )

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing

    # Cria uma nova janela GUI
    $_form = New-Object System.Windows.Forms.Form
    $_form.Text = $Title
    $_form.Size = New-Object System.Drawing.Size(400, 400)
    $_form.StartPosition = "CenterScreen"
    $_form.BackColor = [System.Drawing.Color]::LightGray

    $optimizedInvoicesFolder = ""

    Add-Button -form $_form -text "Configurar diretório de NFs otimizadas" -location (New-Object System.Drawing.Point(100, 100)) -size (New-Object System.Drawing.Size(200, 50)) -onClick {
        $folderBrowser = New-Object System.Windows.Forms.FolderBrowserDialog
        $folderBrowser.Description = "Selecione a pasta que contém as NFs otimizadas"
        $folderBrowser.RootFolder = [System.Environment+SpecialFolder]::MyComputer
        $folderBrowser.ShowNewFolderButton = $false

        $result = $folderBrowser.ShowDialog()
        if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
            $_ui_global.optimizedInvoicesFolder = $folderBrowser.SelectedPath
            [System.Windows.Forms.MessageBox]::Show("Diretório selecionado: $optimizedInvoicesFolder", "Informação")
        }
    }
    
    Add-Button -form $_form -text "Selecionar e ajustar" -location (New-Object System.Drawing.Point(100, 170)) -size (New-Object System.Drawing.Size(200, 30)) -onClick {
        Add-ImportNFFileDialogAction;
        [System.Windows.Forms.MessageBox]::Show("Ajuste concluído com sucesso!", "Status")
    }

    $_form.ShowDialog() | Out-Null
    
    return $_form
}


function Add-Button {
    param (
        [System.Windows.Forms.Form]$form,
        [string]$text,
        [System.Drawing.Point]$location,
        [System.Drawing.Size]$size,
        [scriptblock]$onClick
    )

    $button = New-Object System.Windows.Forms.Button
    $button.Text = $text
    $button.Location = $location
    $button.Size = $size
    $button.Add_Click($onClick)
    $form.Controls.Add($button)
    return $button
}


function Add-ImportNFFileDialogAction {

    $openFileDialog = New-Object System.Windows.Forms.OpenFileDialog

    
    $openFileDialog.InitialDirectory = [Environment]::GetFolderPath('MyDocuments') 
    $openFileDialog.Filter = "Arquivos do Excel (*.xlsx)|*.xlsx|Arquivos CSV (*.csv)|*.csv|Todos os Arquivos (*.*)|*.*"
    $openFileDialog.Title = "Selecione o arquivo para importação"
    $openFileDialog.FilterIndex = 1

    
    $result = $openFileDialog.ShowDialog()

    # D. Processa o resultado
    # Se o usuário clicou em "OK" (não cancelou)
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        $filePath = $openFileDialog.FileName # Obtém o caminho completo do arquivo
        
        # 2. Executa a lógica de importação (ex: Import-Csv, Get-Content, etc.)
        Write-Host "Selected file: $filePath"

        $fileExists = Test-Path -Path $filePath
        if ($fileExists) {
            [System.Windows.Forms.MessageBox]::Show("Iniciando o reparo do arquivo: $filePath", "Informação")
            Repair-NFEasyInputFile -InputFilePath $filePath -OptimizedFolder $_ui_global.optimizedInvoicesFolder -OutputFileName "./nf-repaired.xlsx"
        }

        if (-not $fileExists) {
            [System.Windows.Forms.MessageBox]::Show(
                "O arquivo selecionado não existe ou não é válido: $filePath", 
                "Erro", 
                [System.Windows.Forms.MessageBoxButtons]::OK, 
                [System.Windows.Forms.MessageBoxIcon]::Error)
            return
        }
    }
}