$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, System.Windows.Forms
$workerPath = Join-Path $PSScriptRoot 'Convertir.ps1'
[xml]$layout = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="QueLi CDR Converter" Width="660" Height="730" MinWidth="420" MinHeight="460"
        WindowStartupLocation="CenterScreen" Background="#EFF5F2" FontFamily="Segoe UI" FontSize="15">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="18,10"/>
      <Setter Property="Background" Value="#E4EFEB"/>
      <Setter Property="BorderThickness" Value="0"/>
      <Setter Property="Foreground" Value="#12352D"/>
      <Setter Property="FontWeight" Value="SemiBold"/>
      <Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template">
        <Setter.Value>
          <ControlTemplate TargetType="Button">
            <Border x:Name="ButtonBorder" Background="{TemplateBinding Background}" CornerRadius="9" Padding="{TemplateBinding Padding}" BorderThickness="2" BorderBrush="Transparent">
              <ContentPresenter RecognizesAccessKey="True" HorizontalAlignment="Center" VerticalAlignment="Center"/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="ButtonBorder" Property="BorderBrush" Value="#299775"/></Trigger>
              <Trigger Property="IsMouseOver" Value="True"><Setter Property="Opacity" Value="0.82"/></Trigger>
              <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="0.45"/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>
  <ScrollViewer VerticalScrollBarVisibility="Auto">
    <StackPanel MaxWidth="590" Margin="24,18,24,18">
      <Border Background="#164638" CornerRadius="19" Padding="23,16">
        <StackPanel>
          <TextBlock Text="QueLi CDR Converter" Foreground="#CEF78A" FontSize="13" FontWeight="SemiBold"/>
          <TextBlock Text="Convierte tus diseños" Foreground="White" FontSize="28" FontWeight="Bold" Margin="0,3,0,2"/>
          <TextBlock Text="Guarda una copia para abrirla en un CorelDRAW anterior." Foreground="#E1F3E8" TextWrapping="Wrap"/>
        </StackPanel>
      </Border>
      <Border Margin="0,12,0,0" Background="White" CornerRadius="19" Padding="19">
        <StackPanel>
          <TextBlock Text="1. Agrega tus archivos" FontSize="17" FontWeight="Bold" Foreground="#19362D"/>
          <Border x:Name="Drop" AllowDrop="True" Background="#ECF7F0" BorderBrush="#A9CFB8" BorderThickness="1" CornerRadius="12" Padding="10" Margin="0,7,0,6">
            <DockPanel LastChildFill="True">
              <Button x:Name="Add" Content="_Agregar archivos" DockPanel.Dock="Right" Background="#D5F484" Margin="8,0,0,0"/>
              <TextBlock Text="Suelta aquí tus archivos .cdr" TextWrapping="Wrap" Foreground="#19362D" VerticalAlignment="Center"/>
            </DockPanel>
          </Border>
          <DockPanel x:Name="QueueHeader" Margin="0,0,0,4" Visibility="Collapsed">
            <Button x:Name="Remove" Content="_Quitar" DockPanel.Dock="Right" Padding="11,3" IsEnabled="False" ToolTip="Quitar archivos seleccionados de la lista"/>
            <TextBlock x:Name="QueueTitle" VerticalAlignment="Center" Foreground="#52675E"/>
          </DockPanel>
          <ListBox x:Name="Queue" MaxHeight="78" Visibility="Collapsed" AutomationProperties.Name="Archivos para convertir" BorderBrush="#DDE9E3" DisplayMemberPath="Name" SelectionMode="Extended" ScrollViewer.HorizontalScrollBarVisibility="Auto"/>
          <Label Content="_2. Elige la versión de destino" FontSize="17" FontWeight="Bold" Foreground="#19362D" Target="{Binding ElementName=Versions}" Padding="0" Margin="0,10,0,5"/>
          <ComboBox x:Name="Versions" DisplayMemberPath="Label" MinHeight="36"/>
          <Expander Header="Carpeta de las copias" Foreground="#52675E" Margin="0,10,0,0">
            <StackPanel Margin="0,6,0,0">
              <TextBlock x:Name="PathLabel" Text="Por defecto, en la carpeta del primer archivo." Foreground="#52675E" TextWrapping="Wrap"/>
              <Button x:Name="Pick" Content="Cambiar carpeta" HorizontalAlignment="Left" Margin="0,5,0,0"/>
            </StackPanel>
          </Expander>
          <Button x:Name="Convert" Content="_Convertir archivos" Background="#17664E" Foreground="White" FontSize="17" Margin="0,12,0,0"/>
          <TextBlock x:Name="Status" Text="Elige tus archivos y la versión en la que quieres abrirlos." TextWrapping="Wrap" Foreground="#324F43" Margin="0,8,0,0"/>
          <ProgressBar x:Name="Progress" Height="5" Margin="0,8,0,0" Foreground="#20936E" Visibility="Collapsed"/>
          <ListBox x:Name="Results" AutomationProperties.Name="Resultado de la conversión" BorderThickness="0" MaxHeight="98" Margin="0,5,0,0" ScrollViewer.HorizontalScrollBarVisibility="Disabled" Visibility="Collapsed">
            <ListBox.ItemTemplate>
              <DataTemplate><TextBlock Text="{Binding}" TextWrapping="Wrap"/></DataTemplate>
            </ListBox.ItemTemplate>
          </ListBox>
          <Button x:Name="OpenFolder" Content="_Ver copias guardadas" Visibility="Collapsed" Margin="0,7,0,0"/>
        </StackPanel>
      </Border>
      <TextBlock Text="Desarrollo: Eber Antonio Quevedo Lizama" HorizontalAlignment="Center" FontSize="12" Foreground="#52675E" Margin="0,10,0,0"/>
    </StackPanel>
  </ScrollViewer>
</Window>
'@
$window = [Windows.Markup.XamlReader]::Load([System.Xml.XmlNodeReader]::new($layout))
foreach ($name in 'Drop','Add','Queue','QueueTitle','QueueHeader','Remove','Versions','PathLabel','Pick','Convert','OpenFolder','Status','Progress','Results') {
    Set-Variable -Name $name -Value $window.FindName($name)
}
$state = @{ Folder = ''; CustomFolder = $false; SavedFolder = ''; Job = $null; Runspace = $null; Results = $null; Seen = 0; Success = 0; Failed = 0; Fatal = $false }
$versionNames = [ordered]@{
    '26' = '2025'; '25' = '2024'; '24' = '2022 / 2023'; '23' = '2021'
    '22' = '2020'; '21' = '2019'; '20' = '2018'; '19' = '2017'
    '18' = 'X8'; '17' = 'X7'; '16' = 'X6'; '15' = 'X5'; '14' = 'X4'; '13' = 'X3'; '12' = '12'
}
foreach ($entry in $versionNames.GetEnumerator()) {
    [void]$Versions.Items.Add([pscustomobject]@{ Label = "CorelDRAW $($entry.Value)"; Value = [int]$entry.Key })
}
[void]$Versions.Items.Insert(0, [pscustomobject]@{ Label = 'Selecciona una versión'; Value = 0 })
$Versions.SelectedIndex = 0

function Update-Ready {
    $QueueTitle.Text = "Archivos · $($Queue.Items.Count)"
    $Queue.Visibility = $QueueHeader.Visibility = if ($Queue.Items.Count) { 'Visible' } else { 'Collapsed' }
    $Remove.IsEnabled = $Queue.SelectedItems.Count -gt 0
    if (-not $state.CustomFolder) {
        $state.Folder = if ($Queue.Items.Count) { [IO.Path]::GetDirectoryName($Queue.Items[0].Path) } else { '' }
    }
    $PathLabel.Text = if ($state.Folder) { $state.Folder } else { 'Por defecto, en la carpeta del primer archivo.' }
    $Status.Text = if (-not $Queue.Items.Count) {
        'Para comenzar, pulsa Agregar archivos o arrastra tus diseños.'
    } elseif ($Versions.SelectedItem.Value -eq 0) {
        'Ahora elige la versión de CorelDRAW que usará la persona que recibirá la copia.'
    } else {
        'Todo listo. Pulsa Convertir archivos. Tus originales se conservan.'
    }
}

$Versions.Add_SelectionChanged({ if (-not $state.Job) { Update-Ready } })
$Queue.Add_SelectionChanged({
    if (-not $state.Job) { $Remove.IsEnabled = $Queue.SelectedItems.Count -gt 0 }
})

function Add-Files([string[]]$Paths) {
    foreach ($path in $Paths) {
        if ([IO.Path]::GetExtension($path) -ne '.cdr' -or -not [IO.File]::Exists($path)) { continue }
        if ($Queue.Items.Path -contains $path) { continue }
        [void]$Queue.Items.Add([pscustomobject]@{ Name = [IO.Path]::GetFileName($path); Path = $path })
    }
    Update-Ready
    if (-not $Queue.Items.Count) { $Status.Text = "Agrega al menos un archivo con extensión .cdr." }
}

$Add.Add_Click({
    $picker = [Microsoft.Win32.OpenFileDialog]::new()
    $picker.Filter = 'Archivos de CorelDRAW (*.cdr)|*.cdr'
    $picker.Multiselect = $true
    if ($picker.ShowDialog($window)) { Add-Files $picker.FileNames }
})
$Drop.Add_DragOver({
    param($sender, $eventArgs)
    $eventArgs.Effects = [Windows.DragDropEffects]::None
    if (-not $state.Job -and $eventArgs.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) {
        $eventArgs.Effects = [Windows.DragDropEffects]::Copy
    }
    $eventArgs.Handled = $true
})
$Drop.Add_Drop({
    param($sender, $eventArgs)
    if (-not $state.Job -and $eventArgs.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) {
        Add-Files ($eventArgs.Data.GetData([Windows.DataFormats]::FileDrop))
    }
    $eventArgs.Handled = $true
})
$Remove.Add_Click({
    foreach ($item in @($Queue.SelectedItems)) { $Queue.Items.Remove($item) }
    Update-Ready
})
$Pick.Add_Click({
    $picker = [Windows.Forms.FolderBrowserDialog]::new()
    try {
        $picker.Description = 'Elige la carpeta para las copias convertidas'
        $picker.SelectedPath = $state.Folder
        if ($picker.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) {
            $state.Folder = $picker.SelectedPath
            $state.CustomFolder = $true
            Update-Ready
        }
    } finally { $picker.Dispose() }
})
$OpenFolder.Add_Click({
    if ([IO.Directory]::Exists($state.SavedFolder)) {
        Start-Process explorer.exe -ArgumentList ('"' + $state.SavedFolder + '"')
    } else { $Status.Text = 'La carpeta de salida ya no está disponible.' }
})

$timer = [Windows.Threading.DispatcherTimer]::new()
$timer.Interval = [TimeSpan]::FromMilliseconds(200)
$timer.Add_Tick({
    $done = $state.Async.IsCompleted
    while ($state.Seen -lt $state.Results.Count) {
        $result = $state.Results[$state.Seen]
        $state.Seen++
        switch ($result.Kind) {
            'Ok' { $state.Success++; $label = 'Copia guardada' }
            'Error' { $state.Failed++; $label = 'Error' }
            'Fatal' { $state.Fatal = $true; $label = 'CorelDRAW' }
        }
        [void]$Results.Items.Add("$label  |  $($result.Message)")
        $Progress.IsIndeterminate = $false
        $Progress.Value = $state.Success + $state.Failed
    }
    if (-not $done) {
        $Status.Text = "Archivos revisados: $($state.Success + $state.Failed) de $($Queue.Items.Count)…"
        return
    }
    $timer.Stop()
    $Progress.IsIndeterminate = $false
    try {
        [void]$state.Job.EndInvoke($state.Async)
        foreach ($problem in $state.Job.Streams.Error) {
            $state.Fatal = $true
            [void]$Results.Items.Add($problem.ToString())
        }
        if ($state.Seen -eq 0 -and -not $state.Fatal) {
            $state.Fatal = $true
            [void]$Results.Items.Add('CorelDRAW terminó sin informar que hubiera guardado alguna copia.')
        }
    } catch {
        $state.Fatal = $true
        [void]$Results.Items.Add($_.Exception.Message)
    } finally {
        $state.Job.Dispose()
        $state.Runspace.Dispose()
        $state.Job = $null
        foreach ($control in $Add,$Remove,$Pick,$Convert,$Versions,$OpenFolder) { $control.IsEnabled = $true }
    }
    $Remove.IsEnabled = $Queue.SelectedItems.Count -gt 0
    if ($state.Success -gt 0) {
        $state.SavedFolder = $state.Folder
        $OpenFolder.Visibility = 'Visible'
    }
    $Status.Text = if ($state.Fatal) {
        'La conversión se detuvo. Revisa el detalle debajo.'
    } elseif ($state.Failed -gt 0) {
        "$($state.Success) de $($Queue.Items.Count) copias guardadas. Revisa los archivos con error."
    } elseif ($state.Success -eq 1) {
        '¡Listo! Se guardó tu copia. Pulsa Ver copias para encontrarla.'
    } else {
        "¡Listo! Se guardaron $($state.Success) copias. Pulsa Ver copias para encontrarlas."
    }
})
$Convert.Add_Click({
    if ($Queue.Items.Count -eq 0) {
        $Status.Text = 'Primero agrega uno o varios archivos .cdr.'
        [void]$Add.Focus()
        return
    }
    if ($Versions.SelectedItem.Value -le 0) {
        $Status.Text = 'Elige la versión de CorelDRAW en la que quieres abrir las copias.'
        [void]$Versions.Focus()
        $Versions.IsDropDownOpen = $true
        return
    }
    if (-not [IO.Directory]::Exists($state.Folder)) {
        $Status.Text = 'La carpeta ya no está disponible. Abre Carpeta de las copias y elige otra.'
        return
    }
    if (-not [type]::GetTypeFromProgID('CorelDRAW.Application')) {
        $Status.Text = 'Instala CorelDRAW para Windows con compatibilidad para automatización.'
        return
    }
    $Results.Items.Clear()
    $Results.Visibility = 'Visible'
    $Progress.Visibility = 'Visible'
    $OpenFolder.Visibility = 'Collapsed'
    $Progress.Value = 0
    $Progress.Maximum = $Queue.Items.Count
    $state.Seen = $state.Success = $state.Failed = 0
    $state.Fatal = $false
    try {
        $state.Runspace = [runspacefactory]::CreateRunspace()
        $state.Runspace.ApartmentState = 'STA'
        $state.Runspace.ThreadOptions = 'ReuseThread'
        $state.Runspace.Open()
        $state.Job = [powershell]::Create()
        $state.Job.Runspace = $state.Runspace
        [void]$state.Job.AddCommand($workerPath, $true)
        [void]$state.Job.AddParameter('Files', [string[]]@($Queue.Items | ForEach-Object Path))
        [void]$state.Job.AddParameter('Folder', $state.Folder)
        [void]$state.Job.AddParameter('Version', $Versions.SelectedItem.Value)
        $state.Results = [System.Management.Automation.PSDataCollection[psobject]]::new()
        # PowerShell 5.1 cannot call generic methods directly.
        $begin = $state.Job.GetType().GetMethods() | Where-Object {
            $_.Name -eq 'BeginInvoke' -and $_.GetGenericArguments().Count -eq 2 -and $_.GetParameters().Count -eq 2
        } | Select-Object -First 1
        $inputBuffer = [System.Management.Automation.PSDataCollection[psobject]]::new()
        $inputBuffer.Complete()
        $arguments = [object[]]::new(2)
        $arguments[0] = $inputBuffer
        $arguments[1] = $state.Results
        $state.Async = $begin.MakeGenericMethod([psobject], [psobject]).Invoke($state.Job, $arguments)
    } catch {
        if ($state.Job) { $state.Job.Dispose() }
        if ($state.Runspace) { $state.Runspace.Dispose() }
        $state.Job = $null
        $Progress.Visibility = 'Collapsed'
        $Status.Text = 'No se pudo iniciar la conversión. Revisa el detalle debajo.'
        [void]$Results.Items.Add($_.Exception.Message)
        return
    }
    foreach ($control in $Add,$Remove,$Pick,$Convert,$Versions,$OpenFolder) { $control.IsEnabled = $false }
    $Progress.IsIndeterminate = $true
    $Status.Text = 'Abriendo CorelDRAW para guardar tus copias…'
    $timer.Start()
})
$window.Add_Closing({
    param($sender, $eventArgs)
    if ($state.Job) {
        $eventArgs.Cancel = $true
        $Status.Text = 'Espera a que termine la conversión antes de cerrar.'
    }
})
[void]$window.ShowDialog()
