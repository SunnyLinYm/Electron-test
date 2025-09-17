# 根據傳入的參數執行動作
param ([string]$action)
# 載入 System.Drawing 程式庫以使用顏色功能
Add-Type -AssemblyName System.Drawing


Write-Host "Action received: $action"

# 檢查 Word COM 物件是否已存在
try {
    $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
} catch {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    # 如果是新增的文件，這裡可以加入這行程式碼
    $word.Documents.Add() | Out-Null
}

# 確保文件處於活動狀態，以便選擇
if ($word.Documents.Count -eq 0) {
    $word.Documents.Add() | Out-Null
}

$wcount=$word.Documents.Count
Write-Host " Word  $word ..."
Write-Host " Wordcount  $wcount ..."
# 確保至少有一個文件被開啟
if ($word.Documents.Count -eq 0) {
    $word.Documents.Add()
}

$activeDocument = $word.ActiveDocument
$selection = $word.Selection


Write-Host "Starting Word automation  $selection ..."


switch ($action) {
    "123" {
			Write-Host "Inserting $action..."
        # 圓形常數 msoShapeOval = 9
        # 使用 AddShape 方法，它屬於 ActiveDocument.Shapes 集合
        $shape = $activeDocument.Shapes.AddShape(9, $selection.Information(3), $selection.Information(4), 100, 100)
        # 設置顏色
        $shape.Fill.ForeColor.RGB = [System.Drawing.ColorTranslator]::ToOle([System.Drawing.Color]::Blue)
        # 設置無框線
        $shape.Line.Visible = $false
        # 將圖形設為內嵌以跟隨文字流動 (可選)
        # $shape.ConvertToInlineShape()
    }
    "circle" {
			Write-Host "Inserting $action..."
        # 圓形常數 msoShapeOval = 9
        # 使用 AddShape 方法，它屬於 ActiveDocument.Shapes 集合
        $shape = $activeDocument.Shapes.AddShape(9, $selection.Information(3), $selection.Information(4), 100, 100)
        # 設置顏色
        $shape.Fill.ForeColor.RGB = [System.Drawing.ColorTranslator]::ToOle([System.Drawing.Color]::Blue)
        # 設置無框線
        $shape.Line.Visible = $false
        # 將圖形設為內嵌以跟隨文字流動 (可選)
        # $shape.ConvertToInlineShape()
    }
    "rect" {
        # 矩形常數 msoShapeRectangle = 1
        $shape = $activeDocument.Shapes.AddShape(1, $selection.Information(3), $selection.Information(4), 100, 100)
        $shape.Fill.ForeColor.RGB = [System.Drawing.ColorTranslator]::ToOle([System.Drawing.Color]::Green)
        $shape.Line.Visible = $false
        # 將圖形設為內嵌以跟隨文字流動 (可選)
        # $shape.ConvertToInlineShape()
    }
    'Hi' {
        # 直接在選取處插入文字
        $selection.TypeText('Hi Word!')
    }
    default {
			Write-Host "default $action ..."
    }
}