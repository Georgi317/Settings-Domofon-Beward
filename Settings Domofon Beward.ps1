Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

#Список устройств (добавьте свои)
$Devices = @(
    @{ Name = "название домофона/адрес где стоит"; IP = "Ip адрес домофона + порт"; User = "admin"; Pass = "пароль от админки домофона" },
    
)
#Инструкция по домофонии
$InstructionText = @"
Инструкция настройки уровней открытия и поднятия трубки
Шаг 1: Введите номер квартиры. Убедитесь, что трубка квартиры не снята, и нажмите кнопку «Равен». Справа появится число (например, 250) это будет Х2.
Шаг 2: Снимите трубку квартиры и нажмите кнопку «Равен». Справа появится число (например, 450) это будет Х1. «Уровень снятия трубки» вычисляется по формуле (X1-X2)/2+250. (450-250)/2+250.
Шаг 3: Зажмите и не отпускайте кнопку открытия двери на трубке. Нажмите кнопку «Равен». Справа появится число (например, 650). Отнимите от этого числа 50 и занесите результат в поле «Уровень открытия двери». X5 = X4 - 50

Нестандартные адреса квартир
В ЖК Гвардейский стр1, Стр3 и Стр4
Вест Сайд Стр1, Стр2 и Стр3
Соколова Стр1 и Стр2 
присутствует префикс строения
номер квартиры начинается с цифры номера строения.
К примеру, если квартира 74, то набирать нужно 1074, 
если 152, то 1152 и т.д.

Список нестандартных квартир
ЖК Гвардейский 
11/1 с 1001 - 1153
11/3 с 3001 - 3126
11/4 с 4001 - 4152


Если значения всех трех положений трубки одинаковые, то или ее нет, или кз в линии.
Если уровень меньше  то это кз в линии
Если уровень более 600 постоянно, то трубки в квартире нет или домофон ее невидит, проблема в линии
"@

#Форма
$form = New-Object System.Windows.Forms.Form
$form.Text = "Калькулятор уровней открытия и поднятия трубки"
$form.Size = New-Object System.Drawing.Size(850, 580)
$form.StartPosition = "CenterScreen"
$form.Topmost = $true

#TabControl
$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = 'Fill'
$form.Controls.Add($tabs)

#Вкладка 1
$tab1 = New-Object System.Windows.Forms.TabPage
$tab1.Text = "Уровни / Калькулятор"
$tabs.TabPages.Add($tab1)

#Вкладка 2 
$tab2 = New-Object System.Windows.Forms.TabPage
$tab2.Text = "Различные настройки"
$tabs.TabPages.Add($tab2)

#Контейнер для вкладки 1
$panel1 = New-Object System.Windows.Forms.Panel
$panel1.Dock = 'Fill'
$tab1.Controls.Add($panel1)

#Выбор устройства
$lblDev = New-Object System.Windows.Forms.Label
$lblDev.Text = "Устройство:"
$lblDev.Location = New-Object System.Drawing.Point(20, 15)
$panel1.Controls.Add($lblDev)
#Поле
$cbDevice = New-Object System.Windows.Forms.ComboBox
$cbDevice.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$cbDevice.Location = New-Object System.Drawing.Point(120, 12)
$cbDevice.Size = New-Object System.Drawing.Size(260, 400)
$Devices | ForEach-Object { [void]$cbDevice.Items.Add($_.Name) }
if ($cbDevice.Items.Count -gt 0) { $cbDevice.SelectedIndex = 0 }
$panel1.Controls.Add($cbDevice)

#Ввод квартиры
$lblApt = New-Object System.Windows.Forms.Label
$lblApt.Text = "Квартира:"
$lblApt.Location = New-Object System.Drawing.Point(380, 15)
$panel1.Controls.Add($lblApt)
#Поле ввода 
$tbApt = New-Object System.Windows.Forms.TextBox
$tbApt.Location = New-Object System.Drawing.Point(500, 12)
$tbApt.Size = New-Object System.Drawing.Size(50, 20)
$panel1.Controls.Add($tbApt)

#Лог
$infoBox = New-Object System.Windows.Forms.TextBox
$infoBox.Multiline = $true
$infoBox.ReadOnly = $true
$infoBox.ScrollBars = "Vertical"
$infoBox.Location = New-Object System.Drawing.Point(20, 45)
$infoBox.Size = New-Object System.Drawing.Size(700, 250)
$infoBox.BackColor = [System.Drawing.Color]::White
$infoBox.Font = New-Object System.Drawing.Font("Consolas", 10)
$panel1.Controls.Add($infoBox)
#Кнопка отчистки  лога
$btnClearLog = New-Object System.Windows.Forms.Button
$btnClearLog.Text = "Очистить лог"
$btnClearLog.Location = New-Object System.Drawing.Point(570, 12)
$btnClearLog.Size = New-Object System.Drawing.Size(100, 23)
$panel1.Controls.Add($btnClearLog)
#Функция вывода данных в лог
function Write-Log($msg) {
    $infoBox.AppendText(("[$((Get-Date).ToString('HH:mm:ss'))] {0}`r`n" -f $msg))
}

#Кнопка "Инструкция"
$btnHelp = New-Object System.Windows.Forms.Button
$btnHelp.Text = "Инструкция"
$btnHelp.Location = New-Object System.Drawing.Point(670, 12)
$btnHelp.Size = New-Object System.Drawing.Size(110, 23)
$panel1.Controls.Add($btnHelp)

#Поле информации для расчетов
#X2
$2 = New-Object System.Windows.Forms.Label
$2.Text = "Норма: 250-350"
$2.Location = New-Object System.Drawing.Point(220, 320)
$panel1.Controls.Add($2)

$1 = New-Object System.Windows.Forms.Label
$1.Text = "Норма: 350-450"
$1.Location = New-Object System.Drawing.Point(20, 320)
$panel1.Controls.Add($1)

$4 = New-Object System.Windows.Forms.Label
$4.Text = "Норма: 450-550"
$4.Location = New-Object System.Drawing.Point(20, 380)
$panel1.Controls.Add($4)

#Поля X1/X2/X4
#Кнопка для опроса X1
$labelX1 = New-Object System.Windows.Forms.Label
$labelX1.Text = "X1: трубка снята"
$labelX1.Location = New-Object System.Drawing.Point(20, 300)
$panel1.Controls.Add($labelX1)
#Поле ввода уровня X1
$textX1 = New-Object System.Windows.Forms.TextBox
$textX1.Location = New-Object System.Drawing.Point(120, 300)
$textX1.Size = New-Object System.Drawing.Size(50, 20)
$panel1.Controls.Add($textX1)
#Кнопка для опроса X2
$labelX2 = New-Object System.Windows.Forms.Label
$labelX2.Text = "X2:трубка в покое"
$labelX2.Location = New-Object System.Drawing.Point(220, 300)
$panel1.Controls.Add($labelX2)
#Поле ввода уровня X2
$textX2 = New-Object System.Windows.Forms.TextBox
$textX2.Location = New-Object System.Drawing.Point(340, 300)
$textX2.Size = New-Object System.Drawing.Size(50, 20)
$panel1.Controls.Add($textX2)
#Кнопка для опроса X4
$labelX4 = New-Object System.Windows.Forms.Label
$labelX4.Text = "X4:Кнопка нажата"
$labelX4.Location = New-Object System.Drawing.Point(20, 350)
$panel1.Controls.Add($labelX4)
#Поле ввода уровня X4
$textX4 = New-Object System.Windows.Forms.TextBox
$textX4.Location = New-Object System.Drawing.Point(120, 350)
$textX4.Size = New-Object System.Drawing.Size(50, 20)
$panel1.Controls.Add($textX4)

#Результаты
#Результат X3
$labelResult = New-Object System.Windows.Forms.Label
$labelResult.Text = "X3 = "
$labelResult.Location = New-Object System.Drawing.Point(20, 400)
$labelResult.Size = New-Object System.Drawing.Size(150, 30)
$labelResult.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$panel1.Controls.Add($labelResult)
#Результат X5
$labelResultX5 = New-Object System.Windows.Forms.Label
$labelResultX5.Text = "X5 = "
$labelResultX5.Location = New-Object System.Drawing.Point(20, 445)
$labelResultX5.Size = New-Object System.Drawing.Size(150, 30)
$labelResultX5.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$panel1.Controls.Add($labelResultX5)

#Кнопки локальных расчётов
#Рассчитать X3
$button = New-Object System.Windows.Forms.Button
$button.Text = "Рассчитать X3, уровень поднятия трубки"
$button.Location = New-Object System.Drawing.Point(460, 300)
$button.Size = New-Object System.Drawing.Size(120, 60)
$panel1.Controls.Add($button)
#Рассчитать X5
$buttonX5 = New-Object System.Windows.Forms.Button
$buttonX5.Text = "Рассчитать X5, уровень открытия двери"
$buttonX5.Location = New-Object System.Drawing.Point(460, 360)
$buttonX5.Size = New-Object System.Drawing.Size(120, 60)
$panel1.Controls.Add($buttonX5)

#Кнопки получения X2 и X1, X4
#Получить X2
$btnGetX2 = New-Object System.Windows.Forms.Button
$btnGetX2.Text = "Получить X2, трубка в покое"
$btnGetX2.Location = New-Object System.Drawing.Point(600, 300)
$btnGetX2.Size = New-Object System.Drawing.Size(100, 40)
$panel1.Controls.Add($btnGetX2)
#Получить X1
$btnGetX1 = New-Object System.Windows.Forms.Button
$btnGetX1.Text = "Получить X1, трубка поднята"
$btnGetX1.Location = New-Object System.Drawing.Point(600, 340)
$btnGetX1.Size = New-Object System.Drawing.Size(100, 40)
$panel1.Controls.Add($btnGetX1)
#Получить X4
$btnGetX4 = New-Object System.Windows.Forms.Button
$btnGetX4.Text = "Получить X4, кнопка зажата"
$btnGetX4.Location = New-Object System.Drawing.Point(600, 380)
$btnGetX4.Size = New-Object System.Drawing.Size(100, 40)
$panel1.Controls.Add($btnGetX4)

#Получить уровни
$btnSet1 = New-Object System.Windows.Forms.Button
$btnSet1.Text = "Проверить уровни"
$btnSet1.Location = New-Object System.Drawing.Point(440, 450)
$btnSet1.Size = New-Object System.Drawing.Size(140, 40)
$panel1.Controls.Add($btnSet1)

#Кнопка применения настроек
$btnSet = New-Object System.Windows.Forms.Button
$btnSet.Text = "Применить настройки"
$btnSet.Location = New-Object System.Drawing.Point(580, 450)
$btnSet.Size = New-Object System.Drawing.Size(140, 40)
$panel1.Controls.Add($btnSet)

#Helpers
function Get-SelectedDevice {
    param([string]$name)
    return $Devices | Where-Object { $_.Name -eq $name } | Select-Object -First 1
}
#Функция аунтинтификации
function New-AuthSession([string]$user, [string]$pass) {
    $sess = New-Object Microsoft.PowerShell.Commands.WebRequestSession
    if ($user -and $pass) {
        $pair = "{0}:{1}" -f $user, $pass
        $basic = [System.Convert]::ToBase64String([System.Text.Encoding]::ASCII.GetBytes($pair))
        $sess.Headers["Authorization"] = "Basic $basic"
    }
    return $sess
}
#Запрос уровня трубки в квартиру X2
function Get-X2([string]$ip, [string]$apt, $sess) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=linelevel&Apartment=$apt"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Запрос уровня трубке в квартире X1 
function Get-X1([string]$ip, [string]$apt, $sess) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=linelevel&Apartment=$apt"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Запрос уровня трубки в квартире X4
function Get-X4([string]$ip, [string]$apt, $sess) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=linelevel&Apartment=$apt"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Применение настроек уровней квартиры
function Set-Params([string]$ip, $sess, $handsetUpLevel, $doorOpenLevel) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=set&HandsetUpLevel=$handsetUpLevel&DoorOpenLevel=$doorOpenLevel&IndividualLevels=on"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Запрос  настроек домофона 
function Get-Params([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=get&Apartment=$apt"

    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#ОБработка лишних символов
function Parse-KeyValue($content) {
    $lines = ($content -split '\r?\n') | Where-Object { $_ -match '=' }
    foreach ($ln in $lines) {
        if ($ln -match '^\s*([A-Za-z0-9_]+)\s*=\s*([-\d\.,]+)\s*$') {
            return @{ Key = $Matches[1]; Value = ($Matches[2] -replace ',', '.') }
        }
    }
    return $null
}

#Обработчики нажатий кнопок
##Обработка нажатия кнопки расчета X3 + расчет по формуле
$button.Add_Click({
        $X1 = $textX1.Text -replace ",", "."
        $X2 = $textX2.Text -replace ",", "."
        $v1 = 0.0; $v2 = 0.0
        if ([double]::TryParse($X1, [ref]$v1) -and [double]::TryParse($X2, [ref]$v2)) {
            $x3 = ($v1 - $v2) / 2 + 250
            $labelResult.Text = "X3 = $x3"
        }
        else {
            $labelResult.Text = ""
            Write-Log "Некорректные X1/X2"
        }
    })
#Обработка нажатия кнопки расчета X5 + расчет по формуле
$buttonX5.Add_Click({
        $X4 = $textX4.Text -replace ",", "."
        $v = 0.0
        if ([double]::TryParse($X4, [ref]$v)) {
            $x5 = $v - 50
            $labelResultX5.Text = "X5 = $x5"
        }
        else {
            $labelResultX5.Text = ""
            Write-Log "Некорректный X4"
        }
    })
#Обработка нажатия кнопки для X2 и запрос уровней
$btnGetX2.Add_Click({
        try {   
            $sel = Get-SelectedDevice -name $cbDevice.Text
            if (-not $sel) { Write-Log "Выберите устройство."; return }
            $apt = $tbApt.Text.Trim()
            if (-not $apt) { Write-Log "Укажите номер квартиры."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            Write-Log "[$($sel.Name)] Запрос X2 для квартиры $apt"
            $resp = Get-X2 $sel.IP $apt $sess
            Write-Log ("X2: " + ($resp.Content | Out-String))
            $kv = Parse-KeyValue $resp.Content
            if ($kv -and $kv.Key -ieq 'X2') {
                $v = 0.0
                if ([double]::TryParse($kv.Value, [ref]$v)) { $textX2.Text = $v.ToString() }
            }
            else {
                #   Write-Log "Не найден X2 в ответе."
            }
        }
        catch {
            # Write-Log ("Ошибка X2: " + $($_Exception.Message))
        }
    })
#Обработка нажатия кнопки для X1 и запрос уровней
$btnGetX1.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice.Text
            if (-not $sel) { Write-Log "Выберите устройство."; return }
            $apt = $tbApt.Text.Trim()
            if (-not $apt) { Write-Log "Укажите номер квартиры."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            Write-Log  "$($sel.Name) Запрос X1 для квартиры $apt..."
            $resp = Get-X1 $sel.IP $apt $sess
            Write-Log ("X1: " + ($resp.Content | Out-String))
            $kv = Parse-KeyValue $resp.Content
            if ($kv -and $kv.Key -ieq 'X1') {
                $v = 0.0
                if ([double]::TryParse($kv.Value, [ref]$v)) { $textX1.Text = $v.ToString() }
            } 
        }
        catch { Write-Log "Ошибка ...: $($_Exception.Message)" }
    })
#Обработка нажатия кнопки для X4 и запрос уровней
$btnGetX4.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice.Text
            if (-not $sel) { Write-Log "Выберите устройство."; return }
            $apt = $tbApt.Text.Trim()
            if (-not $apt) { Write-Log "Укажите номер квартиры."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            Write-Log "$($sel.Name) Запрос X4 для квартиры $apt..."
            $resp = Get-X4 $sel.IP $apt $sess
            Write-Log ("X4: " + ($resp.Content | Out-String))
            $kv = Parse-KeyValue $resp.Content
            if ($kv -and $kv.Key -ieq 'X4') {
                $v = 0.0
                if ([double]::TryParse($kv.Value, [ref]$v)) { $textX1.Text = $v.ToString() }
            } 
        }
        catch { Write-Log "Ошибка ...: $($_Exception.Message)" }
    })
#Отчистка лог файла
$btnClearLog.Add_Click({
        $infoBox.Clear()
    })
#Применение настроек (подставляем X3 и X5 и отправляем в домофон)
$btnSet.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice.Text
            if (-not $sel) { Write-Log "Выберите устройство."; return }
            $apt = $tbApt.Text.Trim()
            $h = ($labelResult.Text -replace '^\s*X3\s*=\s*', '').Trim()
            $d = ($labelResultX5.Text -replace '^\s*X5\s*=\s*', '').Trim()
            if (-not $h -or -not $d) { Write-Log "Сначала рассчитайте X3 и X5."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            Write-Log "Установка уровней: X3=$h, X5=$d (Apartment=$apt)"
            $resp = Set-Params $sel.IP $sess $h $d $apt
            Write-Log ("Status: {0}" -f $resp.StatusCode)
            Write-Log ("Content: " + ($resp.Content | Out-String))
            Write-Log "Готово."
        }
        catch {
            Write-Log ("Ошибка установки: " + $_.Exception.Message)
            Write-Log ($url)

            
        }
    })
#Запрос уровней квартиры
$btnSet1.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice.Text
            if (-not $sel) { Write-Log "Выберите устройство."; return }
            $apt = $tbApt.Text.Trim()
            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Get-Params $sel.IP $sess 
            Write-Log ("Content: " + ($resp.Content | Out-String))
        }
        catch {
            Write-Log ("Ошибка установки: " + $_.Exception.Message)
            Write-Log ($url)
            
        }
    })
#Обработка нажатия кнопки инструкции
$btnHelp.Add_Click({
        $f = New-Object System.Windows.Forms.Form
        $f.Text = "Инструкция"
        $f.Size = New-Object System.Drawing.Size(800, 600)
        $f.StartPosition = "CenterParent"
        $tb = New-Object System.Windows.Forms.TextBox
        $tb.Multiline = $true
        $tb.ReadOnly = $true
        $tb.ScrollBars = "Vertical"
        $tb.Font = New-Object System.Drawing.Font("Consolas", 10)
        $tb.Dock = 'Fill'
        $tb.Text = $InstructionText
        $f.Controls.Add($tb)
        [void]$f.ShowDialog($form)
    })
#>

#Вкладка 2
#Выбор устройства
$lblDev1 = New-Object System.Windows.Forms.Label
$lblDev1.Text = "Устройство:"
$lblDev1.Location = New-Object System.Drawing.Point(20, 15)
$tab2.Controls.Add($lblDev1)
#Поле выбора домофона
$cbDevice1 = New-Object System.Windows.Forms.ComboBox
$cbDevice1.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$cbDevice1.Location = New-Object System.Drawing.Point(120, 12)
$cbDevice1.Size = New-Object System.Drawing.Size(260, 21)
$Devices | ForEach-Object { [void]$cbDevice1.Items.Add($_.Name) }
if ($cbDevice1.Items.Count -gt 0) { $cbDevice1.SelectedIndex = 0 }
$tab2.Controls.Add($cbDevice1)

#Ввод квартиры
$lblApt1 = New-Object System.Windows.Forms.Label
$lblApt1.Text = "Квартира:"
$lblApt1.Location = New-Object System.Drawing.Point(20, 190)
$lblApt1.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$tab2.Controls.Add($lblApt1)
#Поле ввода квартиры
$tbApt1 = New-Object System.Windows.Forms.TextBox
$tbApt1.Location = New-Object System.Drawing.Point(120, 190)
$tbApt1.Size = New-Object System.Drawing.Size(50, 20)
$tab2.Controls.Add($tbApt1)

# Текст инструкции
$instructions = @"
Информация по ошибка
SIP1 всегда ложен быть статус ОК! SIP2 неважен
Статус 200 значит домофон доступен и все отлично
Статус 401 не правельный пароль
Статус 403 значит что нет доступа к нему, нет прав и т.д.
Статус 404 значит что он не доступен, выключен, не работает, проблемы с сетью
"@

# Информационное поле
$infoBox1 = New-Object System.Windows.Forms.TextBox
$infoBox1.Multiline = $true
$infoBox1.ReadOnly = $true
$infoBox1.Text = $instructions
$infoBox1.ScrollBars = "None"
$infoBox1.Location = New-Object System.Drawing.Point(550, 180)
$infoBox1.Size = New-Object System.Drawing.Size(280, 250)
$infoBox1.BackColor = [System.Drawing.Color]::White
$infoBox1.Font = New-Object System.Drawing.Font("Arial", 10)
$tab2.Controls.Add($infoBox1)

# Лог
$infoBox1 = New-Object System.Windows.Forms.TextBox
$infoBox1.Multiline = $true
$infoBox1.ReadOnly = $true
$infoBox1.ScrollBars = "Vertical"
$infoBox1.Location = New-Object System.Drawing.Point(20, 45)
$infoBox1.Size = New-Object System.Drawing.Size(780, 125)
$infoBox1.BackColor = [System.Drawing.Color]::White
$infoBox1.Font = New-Object System.Drawing.Font("Consolas", 10)
$tab2.Controls.Add($infoBox1)
#Кнопка отчистки лог файла
$btnClearLog = New-Object System.Windows.Forms.Button
$btnClearLog.Text = "Очистить лог"
$btnClearLog.Location = New-Object System.Drawing.Point(620, 12)
$btnClearLog.Size = New-Object System.Drawing.Size(100, 23)
$tab2.Controls.Add($btnClearLog)

#Функция логирования
function Write-Log2($msg1) {
    $infoBox1.AppendText(("[$((Get-Date).ToString('HH:mm:ss'))] {0}`r`n" -f $msg1))
}

#Результаты проверки SIP1 и SIP2
$labelResultSIP1 = New-Object System.Windows.Forms.Label
$labelResultSIP1.Text = "SIP1 = " 
$labelResultSIP1.Location = New-Object System.Drawing.Point(20, 320)
$labelResultSIP1.Size = New-Object System.Drawing.Size(150, 30)
$labelResultSIP1.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$tab2.Controls.Add($labelResultSIP1)

#Результаты проверки SIP1 и SIP2
$labelResultSIP2 = New-Object System.Windows.Forms.Label
$labelResultSIP2.Text = "SIP2 = "
$labelResultSIP2.Location = New-Object System.Drawing.Point(20, 350)
$labelResultSIP2.Size = New-Object System.Drawing.Size(150, 30)
$labelResultSIP2.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$tab2.Controls.Add($labelResultSIP2)

#Результаты проверки доступности домофона
$labelResultPING = New-Object System.Windows.Forms.Label
$labelResultPING.Text = "Статус = "
$labelResultPING.Location = New-Object System.Drawing.Point(20, 400)
$labelResultPING.Size = New-Object System.Drawing.Size(250, 50)
$labelResultPING.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$tab2.Controls.Add($labelResultPING)

#Статус включения и отключения магнита
$labelResultMagnit = New-Object System.Windows.Forms.Label
$labelResultMagnit.Text = "Статус = "
$labelResultMagnit.Location = New-Object System.Drawing.Point(20, 250)
$labelResultMagnit.Size = New-Object System.Drawing.Size(200, 50)
$labelResultMagnit.Font = New-Object System.Drawing.Font("Arial", 12, [System.Drawing.FontStyle]::Bold)
$tab2.Controls.Add($labelResultMagnit)

##################
######Кнопки######
##################

#Кнопка звонка в квартиру
$btnCall = New-Object System.Windows.Forms.Button
$btnCall.Text = "Звонок в квартиру"
$btnCall.Location = New-Object System.Drawing.Point(270, 180)
$btnCall.Size = New-Object System.Drawing.Size(120, 40)
$tab2.Controls.Add($btnCall)
#Кнопка отмены звонка в квартиру
$btnCancel = New-Object System.Windows.Forms.Button
$btnCancel.Text = "Отменить звонок"
$btnCancel.Location = New-Object System.Drawing.Point(400, 180)
$btnCancel.Size = New-Object System.Drawing.Size(120, 40)
$tab2.Controls.Add($btnCancel)
#Кнопка проверки SIP 
$btnSIP = New-Object System.Windows.Forms.Button
$btnSIP.Text = "Проверить регистрацию SIP"
$btnSIP.Location = New-Object System.Drawing.Point(270, 320)
$btnSIP.Size = New-Object System.Drawing.Size(120, 40)
$tab2.Controls.Add($btnSIP)
#Кнопка проверки доступности домофона
$btnPING = New-Object System.Windows.Forms.Button
$btnPING.Text = "Проверка домофона"
$btnPING.Location = New-Object System.Drawing.Point(270, 390)
$btnPING.Size = New-Object System.Drawing.Size(120, 40)
$tab2.Controls.Add($btnPING)
#Кнопки Включения магнита
$btnMagnitOn = New-Object System.Windows.Forms.Button
$btnMagnitOn.Text = "Включение магнита"
$btnMagnitOn.Location = New-Object System.Drawing.Point(270, 250)
$btnMagnitOn.Size = New-Object System.Drawing.Size(120, 40)
$tab2.Controls.Add($btnMagnitOn)
#Кнопка отключения магнита
$btnMagnitOff = New-Object System.Windows.Forms.Button
$btnMagnitOff.Text = "Выключение магнита"
$btnMagnitOff.Location = New-Object System.Drawing.Point(400, 250)
$btnMagnitOff.Size = New-Object System.Drawing.Size(120, 40)
$tab2.Controls.Add($btnMagnitOff)

##########################################
######Функции для обработки действий######
##########################################
#Звонок в квартиру
function Get-call([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/diag_cgi?action=call&Apartment=$apt1"

    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Отмена звонока в квартиру
function Get-cancel([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/diag_cgi?action=cancel"

    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#проверка доступности домофона
function Get-Ping([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/systeminfo_cgi?action=get"

    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Указываем виды ошибок согласно статус коду
function Map-HttpStatus {
    param([int]$code)
    switch ($code) {
        200 { 'OK' }
        401 { 'Ошибка: неверный логин/пароль (401)' }
        403 { 'Ошибка: доступ запрещён (403)' }
        404 { 'Ошибка: не найдено (404)' }
        408 { 'Ошибка: таймаут (408)' }
        500 { 'Ошибка: внутренняя ошибка сервера (500)' }
        default { "Статус: $code" }
    }
}
#проверка регестрации SIP  и парсинга
function Get-SIP([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/sip_cgi?action=regstatus"

    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Парсим полученные данные о регистраиции SIP 
function Parse-SIP($content) {
    $res = @{ SIP1 = $null; SIP2 = $null }
    $txt = [string]$content
    $m1 = [regex]::Match($txt, 'AccountReg1\s*=\s*(\d)')
    if ($m1.Success) { $res.SIP1 = $m1.Groups[1].Value }
    $m2 = [regex]::Match($txt, 'AccountReg2\s*=\s*(\d)')
    if ($m2.Success) { $res.SIP2 = $m2.Groups[1].Value }
    return $res
}
#Указываем что 1=ОК, а 0=Fail
function Map-SIPStatus {
    param([string]$v)
    switch ($v) {
        '1' { 'OK'; break }
        '0' { 'FAIL'; break }
        default { 'N/A' }
    }
}
#Включение магнита
function Get-MagnitOn([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=set&MainDoorOpenMode=off"

    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
#Выключение магнита
function Get-MagnitOff([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=set&MainDoorOpenMode=on"

    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Get-MagnetStatus([string]$ip, $sess) {
    $url = "http://$ip/cgi-bin/intercom_cgi?action=locked"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET -UseBasicParsing
}
function Map-MagnetStatus([string]$content) {
    $txt = ($content -replace '\s+', ' ').Trim()  # "1 1" или "0 0"
    # Берём первое число
    $m = [regex]::Match($txt, '(-?\d+)')
    if ($m.Success) {
        switch ($m.Groups[1].Value) {
            '1' { return 'Магнит включен' }
            '0' { return 'Магнит выключен' }
            default { return "Неизвестно ($($m.Groups[1].Value))" }
        }
    }
    return 'Неизвестно'
}

######################
###Обработка кнопок###
###################### НУЖНО ДОПОЛНИТЬ ЛОГИРОВАНИЕ!!
#Обработка нажатия кнопки для проверки SIP 
$btnSIP.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice1.Text
            if (-not $sel) { Write-Log2 "Выберите устройство."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Get-SIP $sel.IP $sess
            $sip = Parse-SIP $resp.Content
            $labelResultSIP1.Text = "SIP1 = " + (Map-SIPStatus ($sip.SIP1))
            $labelResultSIP2.Text = "SIP2 = " + (Map-SIPStatus ($sip.SIP2))
            Write-Log2 ("SIP: " + ($resp.Content | Out-String))

        }
        catch {
            Write-Log2 ("Ошибка SIP: " + $_Exception.Message)
        }
    })
#Обработка нажатия кнопки звонка в квартиру
$btnCall.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice1.Text
            if (-not $sel) { Write-Log2 "Выберите устройство."; return }
            $apt1 = $tbApt1.Text.Trim()
            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Get-call $sel.IP $sess $apt1
            Write-Log2 ("Content: Звонок в квартиру $apt1 " + ($resp.Content | Out-String))

        }
        catch {
            Write-Log2 ("Ошибка установки: " + $_.Exception.Message)
            Write-Log2 ($url)
        }
    })
#Обработка нажатия кнопки отмены звонка в квартиру
$btnCancel.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice1.Text
            if (-not $sel) { Write-Log2 "Выберите устройство."; return }
            $apt1 = $tbApt1.Text.Trim()
            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Get-cancel $sel.IP $sess 
            Write-Log2 ("Content: " + ($resp.Content | Out-String))

        }
        catch {
            Write-Log2 ("Ошибка установки: " + $_.Exception.Message)
            Write-Log2 ($url)   
        }
    })
#Обработка нажатия кнопки включения магнита 
$btnMagnitOn.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice1.Text
            if (-not $sel) { Write-Log2 "Выберите устройство."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            #Включить
            $resp = Get-MagnitOn $sel.IP $sess
            Write-Log2 ("Магнит включен: " + ($resp.Content | Out-String))

            Start-Sleep -Milliseconds 300  #небольшая пауза, чтобы статус успел примениться
            #Проверить статус
            try {
                $st = Get-MagnetStatus $sel.IP $sess
                $msg1 = Map-MagnetStatus ($st.Content)
                $labelResultMagnit.Text = "Статус = $msg1"
                Write-Log2 ("Статус магнита: $msg1 (: $($st.Content))")
            }
            catch {
                $labelResultMagnit.Text = "Статус = Ошибка статуса"
                Write-Log2 ("Ошибка статуса магнита: " + $_Exception.Message)
            }
        }
        catch {
            $labelResultMagnit.Text = "Статус = Ошибка"
            Write-Log2 ("Магнит ON ошибка: " + $_Exception.Message)
        }
    })
#Обработка нажатия кнопки выключения магнита 
$btnMagnitOff.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice1.Text
            if (-not $sel) { Write-Log2 "Выберите устройство."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            #Выключить
            $resp = Get-MagnitOff $sel.IP $sess
            Write-Log2 ("Магнит выключен: " + ($resp.Content | Out-String))

            Start-Sleep -Milliseconds 300
            #Проверить статус
            try {
                $st = Get-MagnetStatus $sel.IP $sess
                $msg1 = Map-MagnetStatus ($st.Content)
                $labelResultMagnit.Text = "Статус = $msg1"
                Write-Log2 ("Статус магнита: $msg1 (: $($st.Content))")
            }
            catch {
                $labelResultMagnit.Text = "Статус = Ошибка статуса"
                Write-Log2 ("Ошибка статуса магнита: " + $_Exception.Message)
            }
        }
        catch {
            $labelResultMagnit.Text = "Статус = Ошибка"
            Write-Log2 ("Магнит OFF ошибка: " + $_Exception.Message)
        }
    })
#Проверка доступности домофона
$btnPING.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice1.Text
            if (-not $sel) { Write-Log2 "Выберите устройство."; return }
            $sess = New-AuthSession $sel.User $sel.Pass
            $url = "http://$($sel.IP)/cgi-bin/systeminfo_cgi?action=get"
            try {
                $resp = Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET -UseBasicParsing
                $code = [int]$resp.StatusCode
            }
            catch {
                $we = $_.Exception
                if ($we -is [System.Net.WebException] -and $we.Response) {
                    $code = [int]$we.Response.StatusCode
                }
                else {
                    $labelResultPING.Text = "Статус = Ошибка сети"
                    Write-Log2 ("PING ошибка: " + $we.Message)
                    return
                }
            }
            $msg1 = Map-HttpStatus $code
            $labelResultPING.Text = "Статус = $msg1"
            Write-Log2 ("PING: $msg1")

        }
        catch {
            $labelResultPING.Text = "Статус = Ошибка"
            Write-Log2 ("PING ошибка: " + $_.Exception.Message)
        }
    })
#Обработка кнопки отчистки лога
$btnClearLog.Add_Click({
        $infoBox1.Clear()
    })


# ---------------------------
# Вкладка 3 — Коды / Блок / Дисплей
# (вставить после $Devices = @( ... ))
# ---------------------------

$tab3 = New-Object System.Windows.Forms.TabPage
$tab3.Text = "Коды / Блок / Дисплей"
$tabs.TabPages.Add($tab3)

function Add-Log3([string]$msg) {
    $tbLog3.AppendText(("{0}  {1}`r`n" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $msg))
}
function Show-Err([string]$msg) {
    [System.Windows.Forms.MessageBox]::Show($msg, "Ошибка", "OK", "Error") | Out-Null
}

# Выбор устройства
$lblDev3 = New-Object System.Windows.Forms.Label
$lblDev3.Text = "Устройство:"
$lblDev3.Location = New-Object System.Drawing.Point(20, 15)
$tab3.Controls.Add($lblDev3)

$cbDevice3 = New-Object System.Windows.Forms.ComboBox
$cbDevice3.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$cbDevice3.Location = New-Object System.Drawing.Point(120, 12)
$cbDevice3.Size = New-Object System.Drawing.Size(350, 21)
$Devices | ForEach-Object { [void]$cbDevice3.Items.Add($_.Name) }
if ($cbDevice3.Items.Count -gt 0) { $cbDevice3.SelectedIndex = 0 }
$tab3.Controls.Add($cbDevice3)

# --- 1) Общий код открытия двери ---
$lblDoorCode = New-Object System.Windows.Forms.Label
$lblDoorCode.Text = "Общий код двери:"
$lblDoorCode.Location = New-Object System.Drawing.Point(20, 60)
$tab3.Controls.Add($lblDoorCode)

$tbDoorCode = New-Object System.Windows.Forms.TextBox
$tbDoorCode.Location = New-Object System.Drawing.Point(160, 58)
$tbDoorCode.Size = New-Object System.Drawing.Size(140, 20)
$tab3.Controls.Add($tbDoorCode)

$btnSetDoorCode = New-Object System.Windows.Forms.Button
$btnSetDoorCode.Text = "Установить"
$btnSetDoorCode.Location = New-Object System.Drawing.Point(320, 52)
$btnSetDoorCode.Size = New-Object System.Drawing.Size(120, 30)
$tab3.Controls.Add($btnSetDoorCode)

# --- 2) Блокировка вызова на трубку ---
$lblBlockApt = New-Object System.Windows.Forms.Label
$lblBlockApt.Text = "Квартира:"
$lblBlockApt.Location = New-Object System.Drawing.Point(20, 110)
$tab3.Controls.Add($lblBlockApt)

$tbBlockApt = New-Object System.Windows.Forms.TextBox
$tbBlockApt.Location = New-Object System.Drawing.Point(120, 108)
$tbBlockApt.Size = New-Object System.Drawing.Size(60, 20)
$tab3.Controls.Add($tbBlockApt)

$chkBlock = New-Object System.Windows.Forms.CheckBox
$chkBlock.Text = "Блокировать вызов на трубку (BlockCMS)"
$chkBlock.Location = New-Object System.Drawing.Point(200, 108)
$chkBlock.Size = New-Object System.Drawing.Size(320, 20)
$tab3.Controls.Add($chkBlock)

$btnApplyBlock = New-Object System.Windows.Forms.Button
$btnApplyBlock.Text = "Применить"
$btnApplyBlock.Location = New-Object System.Drawing.Point(540, 102)
$btnApplyBlock.Size = New-Object System.Drawing.Size(120, 30)
$tab3.Controls.Add($btnApplyBlock)

# --- 3) Код открытия двери для квартиры ---
$lblApt3 = New-Object System.Windows.Forms.Label
$lblApt3.Text = "Квартира:"
$lblApt3.Location = New-Object System.Drawing.Point(20, 170)
$tab3.Controls.Add($lblApt3)

$tbApt3 = New-Object System.Windows.Forms.TextBox
$tbApt3.Location = New-Object System.Drawing.Point(120, 168)
$tbApt3.Size = New-Object System.Drawing.Size(60, 20)
$tab3.Controls.Add($tbApt3)

$lblAptCode = New-Object System.Windows.Forms.Label
$lblAptCode.Text = "Код двери:"
$lblAptCode.Location = New-Object System.Drawing.Point(200, 170)
$tab3.Controls.Add($lblAptCode)

$tbAptCode = New-Object System.Windows.Forms.TextBox
$tbAptCode.Location = New-Object System.Drawing.Point(300, 168)
$tbAptCode.Size = New-Object System.Drawing.Size(140, 20)
$tab3.Controls.Add($tbAptCode)

$btnSetAptCode = New-Object System.Windows.Forms.Button
$btnSetAptCode.Text = "Установить"
$btnSetAptCode.Location = New-Object System.Drawing.Point(460, 162)
$btnSetAptCode.Size = New-Object System.Drawing.Size(120, 30)
$tab3.Controls.Add($btnSetAptCode)

# --- 4) Дисплей (TickerText) ---
$lblTicker = New-Object System.Windows.Forms.Label
$lblTicker.Text = "Текст бегущей строки:"
$lblTicker.Location = New-Object System.Drawing.Point(20, 230)
$tab3.Controls.Add($lblTicker)

$tbTicker = New-Object System.Windows.Forms.TextBox
$tbTicker.Location = New-Object System.Drawing.Point(20, 255)
$tbTicker.Size = New-Object System.Drawing.Size(540, 20)
$tab3.Controls.Add($tbTicker)

$btnSetTicker = New-Object System.Windows.Forms.Button
$btnSetTicker.Text = "Установить текст"
$btnSetTicker.Location = New-Object System.Drawing.Point(580, 248)
$btnSetTicker.Size = New-Object System.Drawing.Size(150, 30)
$tab3.Controls.Add($btnSetTicker)


# =========================
# Intercom Info (звук/тексты) — Tab3
# =========================

# --- UI (расположено над логом, чтобы не перекрывать $tbLog3 с y=330) ---
$gbInfo = New-Object System.Windows.Forms.GroupBox
$gbInfo.Text = "Звук и текст (intercom_info_cgi)"
$gbInfo.Location = New-Object System.Drawing.Point(20, 285)
$gbInfo.Size = New-Object System.Drawing.Size(790, 40)
$tab3.Controls.Add($gbInfo)

$lblType = New-Object System.Windows.Forms.Label
$lblType.Text = "Событие:"
$lblType.Location = New-Object System.Drawing.Point(10, 16)
$lblType.AutoSize = $true
$gbInfo.Controls.Add($lblType)

$cbInfoType = New-Object System.Windows.Forms.ComboBox
$cbInfoType.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
$cbInfoType.Location = New-Object System.Drawing.Point(70, 13)
$cbInfoType.Size = New-Object System.Drawing.Size(140, 21)
[void]$cbInfoType.Items.Add("0 - Вызов")
[void]$cbInfoType.Items.Add("1 - Открытие двери")
[void]$cbInfoType.Items.Add("2 - Ошибка")
$cbInfoType.SelectedIndex = 1
$gbInfo.Controls.Add($cbInfoType)

$btnInfoGet = New-Object System.Windows.Forms.Button
$btnInfoGet.Text = "Получить"
$btnInfoGet.Location = New-Object System.Drawing.Point(220, 11)
$btnInfoGet.Size = New-Object System.Drawing.Size(80, 24)
$gbInfo.Controls.Add($btnInfoGet)

# Ниже — отдельный блок параметров (звук + тикер) — размещаем на самой вкладке
$lblSound = New-Object System.Windows.Forms.Label
$lblSound.Text = "Звук:"
$lblSound.Location = New-Object System.Drawing.Point(20, 300)
$lblSound.Visible = $false # не нужен (мы используем GroupBox), оставляю на случай переносов

# Чекбокс включения звука
$chkSoundActive = New-Object System.Windows.Forms.CheckBox
$chkSoundActive.Text = "SoundActive"
$chkSoundActive.Location = New-Object System.Drawing.Point(320, 350)
$chkSoundActive.Size = New-Object System.Drawing.Size(110, 20)
$chkSoundActive.Checked = $true
$chkSoundActive.Visible = $false

# Поле файла + кнопки (вынесем ниже на вкладке, компактно)
$tbSoundFile = New-Object System.Windows.Forms.TextBox
$tbSoundFile.Location = New-Object System.Drawing.Point(20, 350)
$tbSoundFile.Size = New-Object System.Drawing.Size(470, 20)
$tbSoundFile.ReadOnly = $true
$tab3.Controls.Add($tbSoundFile)

$btnBrowseSound = New-Object System.Windows.Forms.Button
$btnBrowseSound.Text = "Файл..."
$btnBrowseSound.Location = New-Object System.Drawing.Point(500, 350)
$btnBrowseSound.Size = New-Object System.Drawing.Size(70, 25)
$tab3.Controls.Add($btnBrowseSound)

$btnUploadSound = New-Object System.Windows.Forms.Button
$btnUploadSound.Text = "Загрузить"
$btnUploadSound.Location = New-Object System.Drawing.Point(580, 350)
$btnUploadSound.Size = New-Object System.Drawing.Size(75, 25)
$tab3.Controls.Add($btnUploadSound)

$btnDeleteSound = New-Object System.Windows.Forms.Button
$btnDeleteSound.Text = "Удалить"
$btnDeleteSound.Location = New-Object System.Drawing.Point(660, 350)
$btnDeleteSound.Size = New-Object System.Drawing.Size(70, 25)
$tab3.Controls.Add($btnDeleteSound)

$btnPlaySound = New-Object System.Windows.Forms.Button
$btnPlaySound.Text = "Play"
$btnPlaySound.Location = New-Object System.Drawing.Point(640, 400)
$btnPlaySound.Size = New-Object System.Drawing.Size(45, 25)
$tab3.Controls.Add($btnPlaySound)

$btnStopSound = New-Object System.Windows.Forms.Button
$btnStopSound.Text = "Stop"
$btnStopSound.Location = New-Object System.Drawing.Point(690, 400)
$btnStopSound.Size = New-Object System.Drawing.Size(45, 25)
$tab3.Controls.Add($btnStopSound)

# Текст, который показывается при событии (Ticker)
$chkTickerEnable = New-Object System.Windows.Forms.CheckBox
$chkTickerEnable.Text = "TickerEnable"
$chkTickerEnable.Location = New-Object System.Drawing.Point(20, 400)
$chkTickerEnable.Size = New-Object System.Drawing.Size(100, 20)
$chkTickerEnable.Checked = $true
$tab3.Controls.Add($chkTickerEnable)

$tbInfoTickerText = New-Object System.Windows.Forms.TextBox
$tbInfoTickerText.Location = New-Object System.Drawing.Point(125, 400)
$tbInfoTickerText.Size = New-Object System.Drawing.Size(300, 20)
$tab3.Controls.Add($tbInfoTickerText)

$lblTickerTimeout = New-Object System.Windows.Forms.Label
$lblTickerTimeout.Text = "Timeout:"
$lblTickerTimeout.Location = New-Object System.Drawing.Point(450, 400)
$lblTickerTimeout.AutoSize = $true
$tab3.Controls.Add($lblTickerTimeout)

$nudTickerTimeout = New-Object System.Windows.Forms.NumericUpDown
$nudTickerTimeout.Location = New-Object System.Drawing.Point(515, 400)
$nudTickerTimeout.Size = New-Object System.Drawing.Size(50, 20)
$nudTickerTimeout.Minimum = 1
$nudTickerTimeout.Maximum = 999
$nudTickerTimeout.Value = 5
$tab3.Controls.Add($nudTickerTimeout)

$btnInfoSet = New-Object System.Windows.Forms.Button
$btnInfoSet.Text = "Применить"
$btnInfoSet.Location = New-Object System.Drawing.Point(580, 400)
$btnInfoSet.Size = New-Object System.Drawing.Size(50, 27)
$tab3.Controls.Add($btnInfoSet)






# --- ВАЛИДАЦИЯ ВВОДА (Tab3) ---

# Настраиваем ограничения (при желании поменяй под свою модель)
$AptMaxLen = 4      # макс. длина номера квартиры
$DoorCodeMinLen = 5      # мин. длина кода
$DoorCodeMaxLen = 5      # макс. длина кода

function Enable-DigitsOnlyTextBox([System.Windows.Forms.TextBox]$tb) {

    # Запрещаем ввод нецифр с клавиатуры
    $tb.Add_KeyPress({
            param($sender, $e)
            if (-not [char]::IsControl($e.KeyChar) -and -not [char]::IsDigit($e.KeyChar)) {
                $e.Handled = $true
            }
        })

    # На случай вставки через Ctrl+V — вычищаем всё, что не цифры
    $tb.Add_TextChanged({
            param($sender, $e)
            $old = $sender.Text
            $new = ($old -replace '[^\d]', '')
            if ($new -ne $old) {
                $pos = $sender.SelectionStart
                $sender.Text = $new
                $sender.SelectionStart = [Math]::Min($pos, $sender.Text.Length)
            }
        })
}

# Ограничения длины
$tbApt3.MaxLength = $AptMaxLen
$tbBlockApt.MaxLength = $AptMaxLen
$tbAptCode.MaxLength = $DoorCodeMaxLen
$tbDoorCode.MaxLength = $DoorCodeMaxLen

# Цифры-only
Enable-DigitsOnlyTextBox $tbApt3
Enable-DigitsOnlyTextBox $tbBlockApt
Enable-DigitsOnlyTextBox $tbAptCode
Enable-DigitsOnlyTextBox $tbDoorCode

function Test-DigitsField([string]$value, [string]$caption, [int]$minLen = 1, [int]$maxLen = 999) {
    if ([string]::IsNullOrWhiteSpace($value)) { Show-Err "Поле '$caption' пустое."; return $false }
    if ($value -notmatch '^\d+$') { Show-Err "Поле '$caption' должно содержать только цифры."; return $false }
    if ($value.Length -lt $minLen) { Show-Err "Поле '$caption' слишком короткое (мин. $minLen)."; return $false }
    if ($value.Length -gt $maxLen) { Show-Err "Поле '$caption' слишком длинное (макс. $maxLen)."; return $false }
    return $true
}

# ---------------------------
# CGI-функции
# ---------------------------
function Set-DoorCodeGlobal([string]$ip, $sess, [string]$codDoor) {
    $uCode1 = [uri]::EscapeDataString($codDoor)
    $url = "http://$ip/cgi-bin/intercom_cgi?action=set&DoorCode=$uCode1&DoorCodeActive=on"   
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Set-BlockCMS([string]$ip, $sess, [string]$apt, [bool]$enable) {
    $state = if ($enable) { "on" } else { "off" }
    $uApt = [uri]::EscapeDataString($apt)

    # Блокировка/разблокировка по конкретной квартире
    $url = "http://$ip/cgi-bin/apartment_cgi?action=set&Number=$uApt&BlockCMS=$state"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Set-ApartmentDoorCode([string]$ip, $sess, [string]$apt, [string]$codApt) {
    $uApt = [uri]::EscapeDataString($apt)
    $uCode = [uri]::EscapeDataString($codApt)
    $url = "http://$ip/cgi-bin/apartment_cgi?action=set&Number=$uApt&DoorCode=$uCode&DoorCodeActive=on"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Set-DisplayTicker([string]$ip, $sess, [string]$textDisplay) {
    $uText = [uri]::EscapeDataString($textDisplay)
    $url = "http://$ip/cgi-bin/display_cgi?action=set&TickerText=$uText"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}

# --- Вспомогательные функции ---
function Get-InfoTypeValue {
    # из "1 - Открытие двери" -> 1
    $t = $cbInfoType.Text
    return [int]($t.Split('-')[0].Trim())
}
function Parse-IntercomInfo([string]$content) {
    $h = @{}
    ($content -split "`n") | ForEach-Object {
        $line = $_.Trim()
        if (-not $line) { return }
        $parts = $line.Split('=', 2)
        if ($parts.Count -ne 2) { return }
        $k = $parts[0].Trim()
        $v = $parts[1]
        # тексты обычно URL-encoded
        try { $v = [uri]::UnescapeDataString($v) } catch {}
        $h[$k] = $v
    }
    return $h
}
function Get-IntercomInfo([string]$ip, $sess, [int]$type) {
    $url = "http://$ip/cgi-bin/intercom_info_cgi?action=get&Type=$type"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Set-IntercomInfo([string]$ip, $sess, [int]$type, [hashtable]$params) {
    $qs = @("action=set", "Type=$type")
    foreach ($k in $params.Keys) {
        $v = $params[$k]
        $qs += ("{0}={1}" -f $k, ([uri]::EscapeDataString([string]$v)))
    }
    $url = "http://$ip/cgi-bin/intercom_info_cgi?" + ($qs -join "&")
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Invoke-IntercomInfoSimple([string]$ip, $sess, [string]$action, [int]$type) {
    $url = "http://$ip/cgi-bin/intercom_info_cgi?action=$action&Type=$type"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}

# --- Вспомогательные функции ---

function Get-InfoTypeValue {
    # из "1 - Открытие двери" -> 1
    $t = $cbInfoType.Text
    return [int]($t.Split('-')[0].Trim())
}
function Parse-IntercomInfo([string]$content) {
    $h = @{}
    ($content -split "`n") | ForEach-Object {
        $line = $_.Trim()
        if (-not $line) { return }
        $parts = $line.Split('=', 2)
        if ($parts.Count -ne 2) { return }
        $k = $parts[0].Trim()
        $v = $parts[1]
        # тексты обычно URL-encoded
        try { $v = [uri]::UnescapeDataString($v) } catch {}
        $h[$k] = $v
    }
    return $h
}
function Get-IntercomInfo([string]$ip, $sess, [int]$type) {
    $url = "http://$ip/cgi-bin/intercom_info_cgi?action=get&Type=$type"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Set-IntercomInfo([string]$ip, $sess, [int]$type, [hashtable]$params) {
    $qs = @("action=set", "Type=$type")
    foreach ($k in $params.Keys) {
        $v = $params[$k]
        $qs += ("{0}={1}" -f $k, ([uri]::EscapeDataString([string]$v)))
    }
    $url = "http://$ip/cgi-bin/intercom_info_cgi?" + ($qs -join "&")
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
function Invoke-IntercomInfoSimple([string]$ip, $sess, [string]$action, [int]$type) {
    $url = "http://$ip/cgi-bin/intercom_info_cgi?action=$action&Type=$type"
    Invoke-WebRequest -Uri $url -WebSession $sess -TimeoutSec 10 -Method GET
}
# Загрузка звука через HttpClient (multipart/form-data)
function Upload-IntercomSound([string]$ip, [string]$user, [string]$pass, [int]$type, [string]$filePath) {
    if (-not (Test-Path $filePath)) { throw "Файл не найден: $filePath" }

    $fileName = [System.IO.Path]::GetFileName($filePath)
    $url = "http://$ip/cgi-bin/intercom_info_cgi?action=upload_sound&Type=$type&filename=$([uri]::EscapeDataString($fileName))"

    $handler = New-Object System.Net.Http.HttpClientHandler
    $client = New-Object System.Net.Http.HttpClient($handler)

    # Basic Auth
    if ($user -and $pass) {
        $pair = "{0}:{1}" -f $user, $pass
        $basic = [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes($pair))
        $client.DefaultRequestHeaders.Authorization = New-Object System.Net.Http.Headers.AuthenticationHeaderValue("Basic", $basic)
    }

    $multipart = New-Object System.Net.Http.MultipartFormDataContent

    $fs = [System.IO.File]::OpenRead($filePath)
    try {

        $sc = New-Object System.Net.Http.StreamContent($fs)
        $sc.Headers.ContentType = New-Object System.Net.Http.Headers.MediaTypeHeaderValue("audio/wav")

        # имя части "file" — самое типовое для upload, если у устройства другое — скажешь, подправим
        $multipart.Add($sc, "file", $fileName)

        $resp = $client.PostAsync($url, $multipart).GetAwaiter().GetResult()
        $body = $resp.Content.ReadAsStringAsync().GetAwaiter().GetResult()
        return @{ StatusCode = [int]$resp.StatusCode; Body = $body }
    }
    finally {
        $fs.Dispose()
        $client.Dispose()
    }
}

# --- Диалог выбора файла ---
$dlgSound = New-Object System.Windows.Forms.OpenFileDialog
$dlgSound.Filter = "WAV (*.wav)|*.wav|All files (*.*)|*.*"
$dlgSound.Multiselect = $false

# ---------------------------
# Обработчики кнопок
# ---------------------------
$btnBrowseSound.Add_Click({
        if ($dlgSound.ShowDialog() -eq "OK") {
            $tbSoundFile.Text = $dlgSound.FileName
        }
    })
# --- Получить текущие значения ---
$btnInfoGet.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $type = Get-InfoTypeValue
            $sess = New-AuthSession $sel.User $sel.Pass

            $resp = Get-IntercomInfo $sel.IP $sess $type
            $info = Parse-IntercomInfo $resp.Content

            Add-Log3 ("intercom_info Type=$type -> OK")

            if ($info.ContainsKey("TickerText")) { $tbInfoTickerText.Text = $info["TickerText"] }
            if ($info.ContainsKey("TickerEnable")) { $chkTickerEnable.Checked = ($info["TickerEnable"] -eq "on") }
            if ($info.ContainsKey("TickerTimeout")) {
                $val = 0
                if ([int]::TryParse($info["TickerTimeout"], [ref]$val)) {
                    $nudTickerTimeout.Value = [Math]::Max($nudTickerTimeout.Minimum, [Math]::Min($nudTickerTimeout.Maximum, $val))
                }
            }

            # просто выведем важное в лог
            foreach ($k in @("SoundActive", "SoundFileUploaded", "TickerEnable", "TickerText", "TickerTimeout")) {
                if ($info.ContainsKey($k)) { Add-Log3 ("  {0}={1}" -f $k, $info[$k]) }
            }
        }
        catch {
            Show-Err ("Ошибка GET intercom_info: " + $_.Exception.Message)
        }
    })
# --- Применить текст/таймаут тикера (в т.ч. для открытия двери Type=1) ---
$btnInfoSet.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $type = Get-InfoTypeValue
            $sess = New-AuthSession $sel.User $sel.Pass

            $params = @{
                TickerEnable  = ($(if ($chkTickerEnable.Checked) { "on" }else { "off" }))
                TickerText    = $tbInfoTickerText.Text.Trim()
                TickerTimeout = [int]$nudTickerTimeout.Value
                SoundActive   = "on"   # можно убрать/сделать отдельным чекбоксом, если нужно
            }

            $resp = Set-IntercomInfo $sel.IP $sess $type $params
            Add-Log3 ("SET intercom_info Type=$type -> HTTP {0}" -f $resp.StatusCode)
        }
        catch {
            Show-Err ("Ошибка SET intercom_info: " + $_.Exception.Message)
        }
    })
# --- Удалить звук ---
$btnDeleteSound.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $type = Get-InfoTypeValue
            $sess = New-AuthSession $sel.User $sel.Pass

            $resp = Invoke-IntercomInfoSimple $sel.IP $sess "delete_sound" $type
            Add-Log3 ("delete_sound Type=$type -> HTTP {0}" -f $resp.StatusCode)
        }
        catch {
            Show-Err ("Ошибка delete_sound: " + $_.Exception.Message)
        }
    })
# --- Play/Stop ---
$btnPlaySound.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $type = Get-InfoTypeValue
            $sess = New-AuthSession $sel.User $sel.Pass

            $resp = Invoke-IntercomInfoSimple $sel.IP $sess "play_sound" $type
            Add-Log3 ("play_sound Type=$

> PulseGPT - AI Assistant:
type -> HTTP {0}" -f $resp.StatusCode)
        }
        catch {
            Show-Err ("Ошибка playsound: " + $_.Exception.Message)
        }
    })
$btnStopSound.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $type = Get-InfoTypeValue
            $sess = New-AuthSession $sel.User $sel.Pass

            $resp = Invoke-IntercomInfoSimple $sel.IP $sess "stopsound" $type
            Add-Log3 ("stopsound Type=$type -> HTTP {0}" -f $resp.StatusCode)
        }
        catch {
            Show-Err ("Ошибка stopsound: " + $_.Exception.Message)
        }
    })
# --- Загрузить WAV в домофон ---
$btnUploadSound.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $path = $tbSoundFile.Text.Trim()
            if (string::IsNullOrWhiteSpace($path)) { Show-Err "Выберите WAV файл."; return }
            if (-not (Test-Path $path)) { Show-Err "Файл не найден."; return }

            $type = Get-InfoTypeValue

            $result = Upload-IntercomSound $sel.IP $sel.User $sel.Pass $type $path
            Add-Log3 ("uploadsound Type=$type -> HTTP {0}" -f $result.StatusCode)
            if ($result.Body) { Add-Log3 ("BODY -> " + $result.Body) }
        }
        catch {
            Show-Err ("Ошибка uploadsound: " + $_.Exception.Message)
        }
    })
$btnSetDoorCode.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $cod = $tbDoorCode.Text.Trim()
            if (-not (Test-DigitsField $cod "Общий код двери" $DoorCodeMinLen $DoorCodeMaxLen)) { return }

            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Set-DoorCodeGlobal $sel.IP $sess $cod
            Add-Log3 ("Установлен общий код двери: {0}. Ответ: {1}" -f $cod, ($resp.StatusCode))
        }
        catch {
            Show-Err ("Ошибка установки общего кода двери: " + $_.Exception.Message)
        }
    })
$btnApplyBlock.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $apt = $tbBlockApt.Text.Trim()
            if (-not (Test-DigitsField $apt "Квартира для BlockCMS" 1 $AptMaxLen)) { return }

            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Set-BlockCMS $sel.IP $sess $apt $chkBlock.Checked

            $state = if ($chkBlock.Checked) { "on" } else { "off" }
            Add-Log3 ("Квартира {0}: BlockCMS={1}. Ответ: {2}" -f $apt, $state, ($resp.StatusCode))
        }
        catch {
            Show-Err ("Ошибка установки BlockCMS по квартире: " + $_.Exception.Message)
        }
    })
$btnSetAptCode.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $apt = $tbApt3.Text.Trim()
            $apt = $tbApt3.Text.Trim()
            $cod = $tbAptCode.Text.Trim()
            if (-not (Test-DigitsField $apt "Квартира" 1 $AptMaxLen)) { return }
            if (-not (Test-DigitsField $cod "Код двери для квартиры" $DoorCodeMinLen $DoorCodeMaxLen)) { return }

            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Set-ApartmentDoorCode $sel.IP $sess $apt $cod
            Add-Log3 ("Квартира {0}: установлен код двери {1}. Ответ: {2}" -f $apt, $cod, ($resp.StatusCode))
        }
        catch {
            Show-Err ("Ошибка установки кода по квартире: " + $_.Exception.Message)
        }
    })
$btnSetTicker.Add_Click({
        try {
            $sel = Get-SelectedDevice -name $cbDevice3.Text
            if (-not $sel) { Show-Err "Выберите устройство."; return }

            $text = $tbTicker.Text.Trim()
            if ([string]::IsNullOrWhiteSpace($text)) { Show-Err "Введите текст для дисплея."; return }

            $sess = New-AuthSession $sel.User $sel.Pass
            $resp = Set-DisplayTicker $sel.IP $sess $text
            Add-Log3 ("Установлен TickerText: '{0}'. Ответ: {1}" -f $text, ($resp.StatusCode))
        }
        catch {
            Show-Err ("Ошибка установки текста дисплея: " + $_.Exception.Message)
        }
    })
$form.Add_Shown({ $form.Activate() })
[void]$form.ShowDialog()
