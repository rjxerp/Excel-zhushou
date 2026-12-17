# 『Excel超能小助手』VBA 全量源码

> 本文件为 `Excel超能小助手 v1.02.xlsm` 内嵌 VBA 工程的**全量源码转录**，按来源分类整理。
> 所有代码均自工作簿原始字节解压取得，保留原有注释与空行，未作任何改写、删节或格式化调整。

## 一、提取说明

| 项目 | 内容 |
| --- | --- |
| 提取来源 | `Excel超能小助手 v1.02.xlsm` → `xl/vbaProject.bin`（工作簿内嵌 VBA 工程） |
| 工程代码页 | 936（GBK）——模块名与源码中的中文均按此编码解码 |
| 模块总数 | 35 个（类模块 9 + 用户窗体 12 + 标准模块 14） |
| 源码总行数 | 4,822 行（含空行与注释行） |
| 源码总字符数 | 139,549 个字符 |
| 工作表数 | 8 张，均有对应的工作表文档模块 |
| 交叉校验 | 与 `BAS/` 目录 2023-08-21 导出快照逐行比对：**26 个模块完全一致，0 处差异** |
| 增量部分 | `ThisWorkbook` 与 8 个工作表文档模块——历史导出脚本只导出标准模块与窗体，故这 9 个模块此前无备份 |

提取方式：解析 OLE 复合文档（.xlsm 内的 `vbaProject.bin`）→ 定位每个模块流 → 按 MS-OVBA 压缩容器规范解压源码 → 用 `Attribute VB_Name` 与流名交叉校验模块归属。
解析脚本：`output/_tools/vba_extract.py`（纯标准库实现，可重复运行）。

### 关于用户窗体的设计器信息

用户窗体的**控件布局**（标题、尺寸、控件清单）保存在窗体的设计器流（`.frx`）中，属于二进制资源而非代码，因此不在源码转录范围内。各窗体的 `VERSION / Begin ... End` 设计器头快照见「附录 B」，该部分取自 2023-08-21 的导出目录，仅作参照。

## 二、模块总览

| # | 模块名 | 类别 | 归属对象 / 作用 | 行数 |
| ---: | --- | --- | --- | ---: |
| 1 | `ThisWorkbook` | 工作簿 / 工程文档模块 | 工作簿对象（工作簿事件） | 101 |
| 2 | `Sheet154` | 工作表文档模块 | 工作表「打印模板」 | 11 |
| 3 | `Sheet230` | 工作表文档模块 | 工作表「工具说明」 | 32 |
| 4 | `Sheet2` | 工作表文档模块 | 工作表「工资表」 | 8 |
| 5 | `Sheet5` | 工作表文档模块 | 工作表「现金-张三」 | 41 |
| 6 | `Sheet6` | 工作表文档模块 | 工作表「基础资料」 | 8 |
| 7 | `Sheet7` | 工作表文档模块 | 工作表「银行-建行-张明-1234」 | 35 |
| 8 | `Sheet3` | 工作表文档模块 | 工作表「工资条」 | 8 |
| 9 | `Sheet1` | 工作表文档模块 | 工作表「目录」 | 8 |
| 10 | `UserForm1` | 用户窗体 | 主控台（调度全部功能入口） | 228 |
| 11 | `UserForm2` | 用户窗体 | 自动生成工作表的名称输入窗体 | 22 |
| 12 | `UserForm4` | 用户窗体 | 系统管理密码验证窗体 | 25 |
| 13 | `UserForm3` | 用户窗体 | 系统管理窗体 | 25 |
| 14 | `UserForm5` | 用户窗体 | 工资表与工资条参数窗体 | 21 |
| 15 | `DelSheets` | 用户窗体 | 删除指定工作表（左右列表选择） | 573 |
| 16 | `选择字段建立工作表` | 用户窗体 | 选择字段创建工作表窗体 | 523 |
| 17 | `标题字段列表` | 用户窗体 | 工作表标题字段列表窗体 | 134 |
| 18 | `列表选择值_标准` | 用户窗体 | 多功能列表框窗体 | 269 |
| 19 | `收支登记` | 用户窗体 | 现金／银行收支登记窗体 | 391 |
| 20 | `复合框演示1` | 用户窗体 | 复合框演示窗体（示例） | 111 |
| 21 | `复合框演示2` | 用户窗体 | 复合框演示窗体（示例） | 43 |
| 22 | `RJX` | 标准模块 | 工作表内「Excel超能小助手」按钮的回调入口（显示主控台） | 5 |
| 23 | `ExcelGJ` | 标准模块 | 主控台核心过程：目录、复制新建、模板套打、工作表排序、多工作表导入、工作簿拆分、数据匹配提取等 | 1154 |
| 24 | `批量导出VBA模块` | 标准模块 | 导出 VBA 工程全部模块与窗体，并生成导出日志 | 62 |
| 25 | `生成工资条` | 标准模块 | 由「工资表」生成分条工资条 | 257 |
| 26 | `打开指定文件夹` | 标准模块 | 打开指定路径的文件夹 | 11 |
| 27 | `提取收支类别` | 标准模块 | 从日记账类别列提取唯一收支类别 | 77 |
| 28 | `一键拆分工作表` | 标准模块 | 按唯一值把明细数据拆分为多个工作表 | 93 |
| 29 | `删除指定工作表` | 标准模块 | 按保留名单批量删除其余工作表 | 108 |
| 30 | `重新计算` | 标准模块 | 重算日记账余额与合计，并刷新分类汇总 | 116 |
| 31 | `激活工作表` | 标准模块 | 显示并激活被隐藏的「基础资料」 | 21 |
| 32 | `隐藏工作表` | 标准模块 | 非当前表时隐藏「基础资料」 | 21 |
| 33 | `分类汇总收支金额` | 标准模块 | 按收支类别汇总收入与支出 | 174 |
| 34 | `模块1` | 标准模块 | 收支登记的早期版本实现 | 86 |
| 35 | `备份工作簿` | 标准模块 | 带时间戳备份当前工作簿 | 20 |

> 表中行数为该模块源码的物理行数（含空行与以 `'` 开头的注释行）。

## 三、工作簿与工作表事件代码（类模块，9 个）

本节为工作簿级与工作表级的文档模块，包含 `Workbook_Open`、`Workbook_SheetDeactivate` 等事件过程。

### 3.1 ThisWorkbook

| 项目 | 内容 |
| --- | --- |
| 模块名 | `ThisWorkbook` |
| 模块类别 | 类模块（工作簿 / 工程文档模块） |
| 归属对象 | 工作簿对象：工作簿打开 / 离开工作表 / 关闭前等事件的承载模块 |
| 源码行数 | 101 行（2,750 字符） |
| 过程一览 | Sub Workbook_Activate；Sub Workbook_Open；Sub Workbook_BeforeClose |

```vba
Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Option Explicit


Private Sub Workbook_Activate()
 Dim ws As Worksheet
UserForm1.Show
    Set ws = ThisWorkbook.Worksheets("工具说明") ' 将 "Sheet1" 替换为你要操作的工作表的名称
'    ws.Rows.RowHeight = 30
    
End Sub


Private Sub Workbook_Open()
 Dim ws As Worksheet
 UserForm1.Show
    Set ws = ThisWorkbook.Worksheets("工具说明") ' 将 "Sheet1" 替换为你要操作的工作表的名称
'    ws.Rows.RowHeight = 30
' -------
'     ' 设置按钮所在工作表和按钮名称
'    Dim targetSheet As Worksheet
'    Dim buttonName As String
'
'    Set targetSheet = ThisWorkbook.Sheets("基础资料") ' 替换 "基础资料" 为你的工作表名称
'    buttonName = "显示/隐藏基础资料" ' 替换为你想要的按钮名称
'
    ' 在目标工作表中创建按钮
'    Call CreateButton(targetSheet, buttonName)

End Sub
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' 记录关闭时间
    ThisWorkbook.Worksheets("工具说明").Range("h25").value = "上次退出时间："
    ThisWorkbook.Worksheets("工具说明").Range("j25").value = Now
End Sub

'''----------------------------------------

'Private Sub Workbook_Open()
''    ' 设置按钮所在工作表和按钮名称
''    Dim targetSheet As Worksheet
''    Dim buttonName As String
''
''    Set targetSheet = ThisWorkbook.Sheets("基础资料") ' 替换 "基础资料" 为你的工作表名称
''    buttonName = "显示/隐藏基础资料" ' 替换为你想要的按钮名称
''
''    ' 在目标工作表中创建按钮
''    Call CreateButton(targetSheet, buttonName)
'End Sub

'Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
'    ' 当离开工作表时自动隐藏
'    If Sh.name = "基础资料" Then
'        Sh.Visible = xlSheetVeryHidden
'    End If
'End Sub

'Private Sub CreateButton(ws As Worksheet, buttonName As String)
'    ' 在工作表中创建按钮
'    Dim btn As Button
'    Dim btnLeft As Single
'    Dim btnTop As Single
'    Dim btnWidth As Single
'    Dim btnHeight As Single
'
'    ' 定义按钮的位置和大小
'    btnLeft = 10 ' 按钮的左上角 x 坐标
'    btnTop = 10 ' 按钮的左上角 y 坐标
'    btnWidth = 120 ' 按钮宽度
'    btnHeight = 30 ' 按钮高度
'
'    ' 在工作表中创建按钮
'    Set btn = ws.Buttons.Add(btnLeft, btnTop, btnWidth, btnHeight)
'
'    ' 设置按钮的文本和名称
'    btn.Text = buttonName
'    btn.name = "btnShowHideBasicData"
'
'    ' 设置按钮的宏
'    btn.OnAction = "ShowHideBasicData"
'End Sub

'Sub ShowHideBasicData()
'    ' 显示/隐藏"基础资料"工作表
'    Dim targetSheet As Worksheet
'    Set targetSheet = ThisWorkbook.Sheets("基础资料") ' 替换 "基础资料" 为你的工作表名称
'
'    If targetSheet.Visible = xlSheetVeryHidden Then
'        targetSheet.Visible = xlSheetVisible
'        targetSheet.Activate
'    Else
'        targetSheet.Visible = xlSheetVeryHidden
'    End If
'End Sub
```

### 3.2 Sheet154

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet154` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「打印模板」的文档模块（工作表事件） |
| 源码行数 | 11 行（362 字符） |
| 过程一览 | Sub CommandButton1_Click |

```vba
Attribute VB_Name = "Sheet154"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Private Sub CommandButton1_Click()
UserForm1.Show
End Sub
```

### 3.3 Sheet230

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet230` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「工具说明」的文档模块（工作表事件） |
| 源码行数 | 32 行（779 字符） |
| 过程一览 | Sub Worksheet_Activate；Sub Worksheet_Deactivate |

```vba
Attribute VB_Name = "Sheet230"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True


Private Sub Worksheet_Activate()
    Dim ws As Worksheet

    ' 显示用户窗体
'    UserForm1.Show

    ' 设置要操作的工作表
    Set ws = ThisWorkbook.Worksheets("工具说明")

    ' 检查工作表是否存在
    If Not ws Is Nothing Then
        ' 设置工作表的第一行行高为 30
        ws.Rows(1).RowHeight = 30
    Else
        MsgBox "无法找到名为 '工具说明' 的工作表。" & vbCrLf & "请确保工作表名称正确并位于此工作簿中。", vbExclamation, "找不到工作表"
    End If
End Sub


Private Sub Worksheet_Deactivate()
Call Worksheet_Activate
End Sub
```

### 3.4 Sheet2

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet2` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「工资表」的文档模块（工作表事件） |
| 源码行数 | 8 行（299 字符） |

```vba
Attribute VB_Name = "Sheet2"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
```

### 3.5 Sheet5

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet5` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「现金-张三」的文档模块（工作表事件） |
| 源码行数 | 41 行（1,059 字符） |
| 过程一览 | Sub CommandButton1_Click；Sub Worksheet_Activate；Sub Worksheet_SelectionChange；Sub 打开主控台_Click；Sub 重算检验_Click |

```vba
Attribute VB_Name = "Sheet5"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Attribute VB_Control = "CommandButton1, 6, 0, MSForms, CommandButton"
Attribute VB_Control = "重算检验, 4, 1, MSForms, CommandButton"
Attribute VB_Control = "打开主控台, 5, 2, MSForms, CommandButton"
Private Sub CommandButton1_Click()
    ' 显示登记窗体
     收支登记.Show

End Sub

Private Sub Worksheet_Activate()
 ' 在工作表激活时将第一行的高度设为30
    Rows(1).RowHeight = 30
    Rows(2).RowHeight = 25
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)

End Sub

Private Sub 打开主控台_Click()
Call UserForm1.Show
End Sub

Private Sub 重算检验_Click()
Call 重新计算.重新计算

End Sub
'Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
'    ' Sh 参数表示被离开的工作表对象
'    ' 这里我们使用 Sh.Visible = True 将被离开的工作表重新显示
'    Sh.Visible = xlSheetVisible
'End Sub
```

### 3.6 Sheet6

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet6` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「基础资料」的文档模块（工作表事件） |
| 源码行数 | 8 行（299 字符） |

```vba
Attribute VB_Name = "Sheet6"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
```

### 3.7 Sheet7

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet7` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「银行-建行-张明-1234」的文档模块（工作表事件） |
| 源码行数 | 35 行（883 字符） |
| 过程一览 | Sub CommandButton1_Click；Sub Worksheet_Activate；Sub Worksheet_SelectionChange；Sub 打开主控台_Click；Sub 重算检验_Click |

```vba
Attribute VB_Name = "Sheet7"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Attribute VB_Control = "重算检验, 1, 0, MSForms, CommandButton"
Attribute VB_Control = "打开主控台, 2, 1, MSForms, CommandButton"
Attribute VB_Control = "CommandButton1, 3, 2, MSForms, CommandButton"
Private Sub CommandButton1_Click()
    ' 显示登记窗体
     收支登记.Show

End Sub

Private Sub Worksheet_Activate()
 ' 在工作表激活时将第一行的高度设为30
    Rows(1).RowHeight = 30
    Rows(2).RowHeight = 25
End Sub

Private Sub Worksheet_SelectionChange(ByVal Target As Range)

End Sub

Private Sub 打开主控台_Click()
Call UserForm1.Show
End Sub

Private Sub 重算检验_Click()
Call 重新计算.重新计算

End Sub
```

### 3.8 Sheet3

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet3` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「工资条」的文档模块（工作表事件） |
| 源码行数 | 8 行（299 字符） |

```vba
Attribute VB_Name = "Sheet3"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
```

### 3.9 Sheet1

| 项目 | 内容 |
| --- | --- |
| 模块名 | `Sheet1` |
| 模块类别 | 类模块（工作表文档模块） |
| 归属对象 | 工作表「目录」的文档模块（工作表事件） |
| 源码行数 | 8 行（299 字符） |

```vba
Attribute VB_Name = "Sheet1"
Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
```

## 四、用户窗体代码（12 个）

本节为 MSForms 用户窗体的代码模块，含各控件的事件过程与窗体初始化逻辑。

### 4.1 UserForm1

| 项目 | 内容 |
| --- | --- |
| 模块名 | `UserForm1` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 主控台（调度全部功能入口） |
| 源码行数 | 228 行（5,390 字符） |
| 过程一览 | Sub ComboBox1_DropButtonClick；Sub Cmd现金日记账_Click；Sub CommandButton1_Click；Sub CommandButton10_Click；Sub CommandButton11_Click；Sub CommandButton12_Click；Sub CommandButton13_Click；Sub CommandButton14_Click；Sub CommandButton15_Click；Sub CommandButton2_Click；Sub CommandButton4_Click；Sub CommandButton5_Click；Sub CommandButton6_Click；Sub CommandButton7_Click；Sub CommandButton8_Click；Sub CommandButton9_Click；Sub Label7_Click；Sub ListBox1_Click；Function WorksheetExists；Sub UserForm_Initialize；Sub RefreshData；Sub 备份当前工作簿_Click |

```vba
Attribute VB_Name = "UserForm1"
Attribute VB_Base = "0{C4D5BE33-2A28-4CD6-B25E-769B7589FC69}{7DB7A018-1B85-4623-8055-3AA0FC304072}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False



Private Sub ComboBox1_DropButtonClick()
Call UserForm_Initialize
End Sub

Private Sub Cmd现金日记账_Click()
Me.Hide
' 激活打开"现金日记账"工作表
'ThisWorkbook.Sheets("现金日记账").Activate
''显示登记窗口

收支登记.Show
End Sub

Private Sub CommandButton1_Click()
Call FillDataAndPrint
End Sub

Private Sub CommandButton10_Click()
Call ImportWorksheetsToNewSheets   '导入其他工作簿中的工作表
UserForm1.RefreshData ' 调用刷新数据的过程

End Sub

Private Sub CommandButton11_Click()
Call SplitWorkbookIntoFiles   '工作簿拆分为多个单独的Excel文件

End Sub

Private Sub CommandButton12_Click()
'Dim message As String
'message = "在生成【工资条】格式的报表时，" & vbCrLf & vbCrLf & "先将导入的源数据工作表名称改为【工资表】" & vbCrLf & vbCrLf & "然后将源数据表格的列字段进行相应的调整：" & vbCrLf & vbCrLf & "排列顺序为：第一、二个字段应为【编号】、【姓名】类型，" & vbCrLf & vbCrLf & "其余的字段随意。"
'MsgBox message, vbInformation, TxtTitle
'
'Call 生成工资条.GeneratePaySlips
 ThisWorkbook.Worksheets("工资表").Activate

UserForm5.Show
End Sub

Private Sub CommandButton13_Click()
DelSheets.Show
End Sub

Private Sub CommandButton14_Click()
选择字段建立工作表.Show
UserForm1.RefreshData ' 调用刷新数据的过程

End Sub

Private Sub CommandButton15_Click()

End Sub

Private Sub CommandButton2_Click() '
Call CreateWorksheetsFromSelection

UserForm1.RefreshData ' 调用刷新数据的过程
End Sub


Private Sub CommandButton4_Click()
Call 创建工作表目录
UserForm1.RefreshData ' 调用刷新数据的过程

End Sub

Private Sub CommandButton5_Click() ' 按自定义选择的值拆分建立工作表(一键拆分工作表)

Call SplitWorksheetByValue
UserForm1.RefreshData ' 调用刷新数据的过程
End Sub


Private Sub CommandButton6_Click()
' 在退出 Excel 之前显示确认提示框
    Dim response As VbMsgBoxResult
    response = MsgBox("确定要退出 Excel 吗？", vbQuestion + vbYesNo, "确认退出")
    
    ' 如果用户点击 "No"，取消关闭操作
    If response = vbNo Then
        Cancel = True
        Else
    ' 保存并关闭VBA编辑器
     ThisWorkbook.Close SaveChanges:=True

    End If
End Sub

Private Sub CommandButton7_Click()
UserForm2.Show
UserForm1.RefreshData ' 调用刷新数据的过程

'Call 自动生成工作表.AddWorksheet
End Sub


Private Sub CommandButton8_Click()
Call CopyToWorksheets

UserForm1.RefreshData ' 调用刷新数据的过程

End Sub

Private Sub CommandButton9_Click()
Call SortWorksheetsByName
UserForm1.RefreshData ' 调用刷新数据的过程

End Sub

Private Sub Label7_Click()
    Dim PasswordForm As UserForm4
'    Dim password As String
    
'    ' 显示密码输入窗体
'    Set UserForm4 = New UserForm4
    UserForm4.Show
    
End Sub
Private Sub ListBox1_Click()
    Dim selectedRow As Long
    Dim selectedSheetName As String
       ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
 
    ' 获取所选行的索引
    selectedRow = ListBox1.ListIndex
    
    ' 检查是否选择了有效的行
    If selectedRow >= 0 Then
        ' 获取所选行的工作表名称
        selectedSheetName = ListBox1.List(selectedRow, 0) ' 假设工作表名称在列表框的第一列
        
        ' 检查所选行的记录值是否与工作表名称相同
        If selectedSheetName = ThisWorkbook.Worksheets(selectedSheetName).name Then
            ' 打开或激活相应的工作表
            ThisWorkbook.Worksheets(selectedSheetName).Activate
        End If
    End If
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

End Sub



Private Function WorksheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    
    ' 检查工作表是否存在
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(sheetName)
    On Error GoTo 0
    
    ' 返回工作表是否存在的结果
    WorksheetExists = Not ws Is Nothing
End Function

'Private Sub UserForm_Activate()
'           TxtTitle = "Excel 小工具"
'
'End Sub

Private Sub UserForm_Initialize()
'    Dim ws As Worksheet
'    ' 清空列表框
    ListBox1.Clear

    ' 循环遍历工作簿中的工作表，并将名称添加到列表框中
    For Each ws In ThisWorkbook.Worksheets
        ListBox1.AddItem ws.name
    Next ws
''     ListBox1.ColumnCount = 1 ' 设置列表框的列数
'    ListBox1.ColumnHeads = True ' 显示列标题
Dim totalRecords As Long
    totalRecords = ListBox1.ListCount
'    ' 将记录总数显示在标签上
    列表行数.Caption = "工作表总数：" & totalRecords & " 张"
    
'    Me.Cmd现金日记账.ControlTipText = "说明：新建多个银行、现金账户注意事项：" & vbCrLf & "1、在“基础资料”工作表的“现金银行账户”表格里，添加一条现金或银行账户资料：依次输入：如：银行、建行、张明、1234.再组合成“银行-建行-张明-1234”；" & vbCrLf & "2、复制新建现有的任一张现金、银行日记账表格，命名为：“银行-建行-张明-1234；”" & vbCrLf & "3、修改A3、B3单元格的值：" & vbCrLf & " A3:“现金账户”,“银行账户”；" & vbCrLf & "  B3:“银行-建行-张明-1234”;"

End Sub
'Private Sub UserForm_Initialize()
'    Dim ws As Worksheet
'
'    ' 清空列表框
'    ListBox1.Clear
'
'    ' 循环遍历工作簿中的工作表，并将名称添加到列表框中
'    For Each ws In ThisWorkbook.Worksheets
'        ' 排除名称为"模板套打"和"工具说明"的工作表
'        If ws.name <> "打印模板" And ws.name <> "工具说明" Then
'            ListBox1.AddItem ws.name
'        End If
'    Next ws
'
'    ' 设置列表框的列数为1
'    ListBox1.ColumnCount = 1
'    ' 显示列标题
''    ListBox1.ColumnHeads = True
'
'    Dim totalRecords As Long
'    totalRecords = ListBox1.ListCount
'
'    ' 将记录总数显示在标签上
'    列表行数.Caption = "工作表总数：" & totalRecords & " 张"
'End Sub

Public Sub RefreshData()
    ' 刷新数据的操作
Call UserForm_Initialize
End Sub

Private Sub 备份当前工作簿_Click()
Call 备份工作簿.备份工作簿
End Sub
```

### 4.2 UserForm2

| 项目 | 内容 |
| --- | --- |
| 模块名 | `UserForm2` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 自动生成工作表的名称输入窗体 |
| 源码行数 | 22 行（565 字符） |
| 过程一览 | Sub CommandButton1_Click |

```vba
Attribute VB_Name = "UserForm2"
Attribute VB_Base = "0{E278A705-A4B4-4D46-A478-81B7E8C4E08E}{49E0DDD8-FB93-4341-B1BA-81FA4F5E6358}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
'Public sheetName As String

Private Sub CommandButton1_Click() '确定按钮之后，根据输入的工作表名称，自动生成工作表

 ' 获取 TextBox1 的值
    
sheetName = TextBox1.value
    
Call AddWorksheet
'Unload Me
Me.Hide
End Sub
```

### 4.3 UserForm4

| 项目 | 内容 |
| --- | --- |
| 模块名 | `UserForm4` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 系统管理密码验证窗体 |
| 源码行数 | 25 行（720 字符） |
| 过程一览 | Sub CommandButton1_Click |

```vba
Attribute VB_Name = "UserForm4"
Attribute VB_Base = "0{C67315F6-16E4-4431-80EB-8F3F98E7AE58}{1B1E3377-441A-4FA1-A51D-B0DB180A6BFE}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()
   Dim password As String
    
    password = TextBox1.value
    
    If password = "123456" Then
        UserForm3.Show
        Unload Me ' 关闭密码输入窗体
    Else
        MsgBox "密码错误！请重新输入。", vbCritical, TxtTitle
        TextBox1.value = "" ' 清空密码输入框
        TextBox1.SetFocus ' 设置焦点到密码输入框
    End If
    
    Unload Me
End Sub
```

### 4.4 UserForm3

| 项目 | 内容 |
| --- | --- |
| 模块名 | `UserForm3` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 系统管理窗体 |
| 源码行数 | 25 行（625 字符） |
| 过程一览 | Sub CommandButton1_Click；Sub CommandButton2_Click；Sub CommandButton3_Click；Sub CommandButton4_Click |

```vba
Attribute VB_Name = "UserForm3"
Attribute VB_Base = "0{8A456EAF-AAED-4B03-A0CC-3CE31BA3247B}{841F0F2A-F3E5-41C8-8A00-A66E042A2C2C}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()
Call 批量导出VBA模块.ExportAllModulesAndUserForms

Unload Me
End Sub

Private Sub CommandButton2_Click()
Unload Me
End Sub

Private Sub CommandButton3_Click()
标题字段列表.Show
End Sub

Private Sub CommandButton4_Click()
列表选择值_标准.Show
End Sub
```

### 4.5 UserForm5

| 项目 | 内容 |
| --- | --- |
| 模块名 | `UserForm5` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 工资表与工资条参数窗体 |
| 源码行数 | 21 行（570 字符） |
| 过程一览 | Sub CommandButton1_Click；Sub CommandButton2_Click |

```vba
Attribute VB_Name = "UserForm5"
Attribute VB_Base = "0{9801C03C-9353-4895-BB63-3CB8B02B24EE}{33E572B5-9355-4D9A-9646-68ED99F21B7A}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()

Call 生成工资条.GeneratePaySlips
UserForm1.RefreshData ' 调用刷新数据的过程

 ThisWorkbook.Worksheets("工资条").Activate
 Unload Me
 End Sub

Private Sub CommandButton2_Click()
Unload Me
End Sub
```

### 4.6 DelSheets

| 项目 | 内容 |
| --- | --- |
| 模块名 | `DelSheets` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 删除指定工作表（左右列表选择） |
| 源码行数 | 573 行（15,839 字符） |
| 过程一览 | Sub ChkBox1_Click；Sub cmdAdd_Click；Sub cmdDel_Click；Sub CommandButton1_Click；Sub ListBox1_Change；Sub ListBox2_Change；Sub ListBox2_DblClick；Sub ListBox1_DblClick；Sub ListBox3_DblClick；Sub SpinButton1_Change；Sub SpinButton2_Change；Sub UserForm_Initialize；Sub ExportToTXT；Sub 删除字段_Click；Sub 添加字段_Click；Sub 确认删除_Click |

```vba
Attribute VB_Name = "DelSheets"
Attribute VB_Base = "0{9C7034F2-56ED-4EB6-8C45-A1E217266EB4}{695AF2B1-8490-4408-933D-6A0455071C18}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Private Sub ChkBox1_Click()
   ' 清空列表框
    ListBox1.Clear
'    ListBox2.Clear

    ' 循环遍历工作簿中的工作表，并将名称添加到列表框中
  Dim ws As Worksheet
 
' 在窗体加载时填充列表框
For Each ws In ThisWorkbook.Worksheets
    If ChkBox1.value = True Then
        Me.ListBox1.AddItem ws.name
    Else
        If ws.name <> "工具说明" And ws.name <> "打印模板" And ws.name <> "工资表" And _
            InStr(1, ws.name, "现金") = 0 And InStr(1, ws.name, "银行") = 0 And _
            ws.name <> "基础资料" Then
            Me.ListBox1.AddItem ws.name
        End If
    End If
Next ws
  
    Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
'    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2

End Sub

Private Sub cmdAdd_Click()
    Dim i As Integer
    
    ' 遍历ListBox1中的选项
    For i = ListBox1.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox1.Selected(i) Then
            ' 将选中的项添加到ListBox2中
            ListBox2.AddItem ListBox1.List(i)
            
            ' 从ListBox1中移除选中的项
            ListBox1.RemoveItem i
        End If
    Next i
    
        Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
'    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2


End Sub


Private Sub cmdDel_Click()
    Dim i As Integer
    
    ' 遍历ListBox2中的选项
    For i = ListBox2.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox2.Selected(i) Then
            ' 将选中的项添加到ListBox1中
            ListBox1.AddItem ListBox2.List(i)
            
            ' 从ListBox2中移除选中的项
            ListBox2.RemoveItem i
        End If
    Next i
    
        Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
'    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2


End Sub




Private Sub CommandButton1_Click()
Unload Me
End Sub

Private Sub ListBox1_Change()
    Dim selectedSheetName As String
    Dim ws As Worksheet
    Dim usedRange As Range
    Dim firstRow As Long
    Dim lastColumn As Long
    
    ' 检查是否有选中的记录
    If ListBox1.ListIndex <> -1 Then
        ' 获取光标所在行的记录
        selectedSheetName = ListBox1.List(ListBox1.ListIndex)
        
        ' 遍历所有工作表
        For Each ws In ThisWorkbook.Worksheets
            ' 如果工作表名称与选择的值相等
            If ws.name = selectedSheetName Then
                ' 激活对应的工作表
                ws.Activate
                
                ' 获取工作表的实际使用范围
                Set usedRange = ws.usedRange
                
                ' 获取实际使用范围的首行号
                firstRow = usedRange.Cells(1).Row
                
                ' 获取实际使用范围的最末列号
                lastColumn = usedRange.Columns(usedRange.Columns.Count).Column
                
                ' 将首行号和最末列号分别输入到 TextBox1 和 TextBox2
'                TextBox1.value = firstRow
'                TextBox2.value = lastColumn
                
                Exit For ' 退出循环，因为已找到匹配的工作表
            End If
        Next ws
    End If

End Sub

Private Sub ListBox2_Change()
    Dim selectedSheetName As String
    Dim ws As Worksheet
    Dim usedRange As Range
    Dim firstRow As Long
    Dim lastColumn As Long
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取光标所在行的记录
        selectedSheetName = ListBox2.List(ListBox2.ListIndex)
        
        ' 遍历所有工作表
        For Each ws In ThisWorkbook.Worksheets
            ' 如果工作表名称与选择的值相等
            If ws.name = selectedSheetName Then
                ' 激活对应的工作表
                ws.Activate
                
                ' 获取工作表的实际使用范围
                Set usedRange = ws.usedRange
                
                ' 获取实际使用范围的首行号
                firstRow = usedRange.Cells(1).Row
                
                ' 获取实际使用范围的最末列号
                lastColumn = usedRange.Columns(usedRange.Columns.Count).Column
                
                ' 将首行号和最末列号分别输入到 TextBox1 和 TextBox2
'                TextBox1.value = firstRow
'                TextBox2.value = lastColumn
                
                Exit For ' 退出循环，因为已找到匹配的工作表
            End If
        Next ws
    End If
End Sub



Private Sub ListBox2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedData As String
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox2.List(ListBox2.ListIndex)
        
        ' 将记录添加到 ListBox1
        ListBox1.AddItem selectedData
        
        ' 从 ListBox2 中移除记录
        ListBox2.RemoveItem ListBox2.ListIndex
    End If
        Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
'    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2


End Sub


Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedData As String
    
    ' 检查是否有选中的记录
    If ListBox1.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox1.List(ListBox1.ListIndex)
        
        ' 将记录添加到 ListBox2
        ListBox2.AddItem selectedData
        
        ' 从 ListBox1 中移除记录
        ListBox1.RemoveItem ListBox1.ListIndex
    End If
        Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
'    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2


End Sub





Private Sub ListBox3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
Call 删除字段_Click
End Sub

Private Sub SpinButton1_Change()
    Dim value As Integer
    
    ' 从旋转按钮获取值
    value = SpinButton1.value
    
    ' 将值显示在文本框中
    TextBox1.value = value
End Sub


Private Sub SpinButton2_Change()
    Dim value As Integer
    
    ' 从旋转按钮获取值
    value = SpinButton2.value
    
    ' 将值显示在文本框中
    TextBox2.value = value

End Sub

Private Sub UserForm_Initialize() '窗体加载
   ' 清空列表框
    ListBox1.Clear
    ListBox2.Clear
    
    ChkBox1.value = False

    ' 循环遍历工作簿中的工作表，并将名称添加到列表框中
  Dim ws As Worksheet
    
'    ' 在窗体加载时填充列表框
'    For Each ws In ThisWorkbook.Worksheets
''        If ws.name <> "工具说明" And ws.name <> "打印模板" And ws.name <> "工资表" And ws.name <> "现金日记账" And ws.name <> "基础资料" Then
'        If ws.name <> "工具说明" And ws.name <> "打印模板" And ws.name <> "工资表" And InStr(1, ws.name, "现金") = 0 And InStr(1, ws.name, "银行") = 0 And ws.name <> "基础资料" Then
'            Me.ListBox1.AddItem ws.name
'
'        End If
'    Next ws
'
    
 ' 在窗体加载时填充列表框
For Each ws In ThisWorkbook.Worksheets
    If ChkBox1.value = True Then
        Me.ListBox1.AddItem ws.name
    Else
        If ws.name <> "工具说明" And ws.name <> "打印模板" And ws.name <> "工资表" And _
            InStr(1, ws.name, "现金-") = 0 And InStr(1, ws.name, "银行-") = 0 And _
            ws.name <> "基础资料" Then
            Me.ListBox1.AddItem ws.name
        End If
    End If
Next ws


    Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
'    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2


End Sub



'Private Sub 导出TXT_Click()
'    ' 调用导出函数，将 ListBox3 和 TextBox3 中的值导出为 TXT 文件
'    ExportToTXT ListBox3, TextBox3, ThisWorkbook.Path
'End Sub

Sub ExportToTXT(listBox As MSForms.listBox, textBox As MSForms.textBox, exportPath As String)
    Dim fileName As String
    Dim filePath As String
    Dim txtFile As Object
    Dim i As Integer
    
    ' 创建导出的 TXT 文件名
    fileName = "表格标题行-字段.txt"
    filePath = exportPath & "\" & fileName
    
    ' 创建一个新的文本文件
    Set txtFile = CreateObject("Scripting.FileSystemObject").CreateTextFile(filePath, True)
    
    ' 写入 ListBox3 的值到 TXT 文件
    For i = 0 To listBox.ListCount - 1
        txtFile.WriteLine listBox.List(i)
    Next i
    
    ' 插入分隔线
    txtFile.WriteLine "-------------------------------------------------"
    
    ' 写入 TextBox3 的值到 TXT 文件
    txtFile.WriteLine textBox.value
    
    ' 关闭文本文件
    txtFile.Close
    
    ' 提示导出完成
    MsgBox "表格标题字段已成功导出为 TXT 文件！文件保存在：" & filePath, vbInformation
    
    ' 打开文件夹
    Shell "explorer.exe """ & exportPath & """", vbNormalFocus
End Sub

Private Sub 删除字段_Click()
    Dim i As Integer
    Dim fieldValues As String
    Dim selectedValue As String
    
    ' 遍历 ListBox3 中的选项
    For i = ListBox3.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox3.Selected(i) Then
            ' 获取选中的值
            selectedValue = ListBox3.List(i)
            
            ' 从 TextBox3 中删除对应的值
            fieldValues = TextBox3.value
            
            ' 处理以英文逗号分隔的完整对应值
            If InStr(1, fieldValues, selectedValue & ",", vbTextCompare) > 0 Then
                fieldValues = Replace(fieldValues, selectedValue & ",", "")
            ElseIf InStr(1, fieldValues, "," & selectedValue, vbTextCompare) > 0 Then
                fieldValues = Replace(fieldValues, "," & selectedValue, "")
            Else
                fieldValues = Replace(fieldValues, selectedValue, "")
            End If
            
            ' 移除可能产生的多余逗号
            fieldValues = Replace(fieldValues, ",,", ",")
            fieldValues = Trim(fieldValues)
            TextBox3.value = fieldValues
            
            ' 从 ListBox3 中移除选中的项
            ListBox3.RemoveItem i
        End If
    Next i
    
    ' 移除 TextBox3 最后的逗号
    If Right(TextBox3.value, 1) = "," Then
        TextBox3.value = Left(TextBox3.value, Len(TextBox3.value) - 1)
    End If
End Sub



Private Sub 添加字段_Click()
    Dim selectedSheetName As String
    Dim selectedRow As Long
    Dim selectedColumn As Long
    Dim ws As Worksheet
    Dim lastColumn As Long
    Dim fillRange As Range
    Dim cell As Range
    Dim selectedData As String
    Dim fieldValues As String
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox2.List(ListBox2.ListIndex)
        
        ' 获取选择的工作表名称、行号和列号
        selectedSheetName = selectedData
        selectedRow = CLng(TextBox1.value)
        selectedColumn = CLng(TextBox2.value)
    End If
    
    ' 遍历所有工作表
    For Each ws In ThisWorkbook.Worksheets
        ' 如果工作表名称与选择的名称相等
        If ws.name = selectedSheetName Then
            ' 获取工作表最后一列的列号
            lastColumn = ws.Cells(selectedRow, ws.Columns.Count).End(xlToLeft).Column
            
            ' 确保选择的列号不大于最后一列的列号
            If selectedColumn <= lastColumn Then
                ' 定义要填充的范围
                Set fillRange = ws.Range(ws.Cells(selectedRow, 1), ws.Cells(selectedRow, selectedColumn))
                
                ' 清空 ListBox3 中的项和文本框 TextBox3 的内容
'                ListBox3.Clear
'                TextBox3.value = ""
                
                ' 填充 ListBox3 和文本框 TextBox3
                For Each cell In fillRange
                    ListBox3.AddItem cell.value
                    fieldValues = fieldValues & cell.value & ","
                Next cell
                
                ' 移除最后一个逗号
                If Len(fieldValues) > 0 Then
                    fieldValues = Left(fieldValues, Len(fieldValues) - 1)
                End If
                
                ' 将字段值填充到文本框 TextBox3 中
                If TextBox3.value <> "" Then
                TextBox3.value = TextBox3.value & "," & fieldValues
                Else
                TextBox3.value = fieldValues
                End If

                ' 退出循环，因为已找到匹配的工作表
                Exit For
            Else
                ' 如果选择的列号大于最后一列的列号，则显示错误消息
                MsgBox "选择的列号大于最后一列的列号。", vbExclamation
                Exit Sub
            End If
        End If
    Next ws
End Sub

' 删除指定工作表以外的其他工作表并清除A1单元格内容

Private Sub 确认删除_Click()



    On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim ws As Worksheet
    Dim sheetName As String
    Dim isDuplicate As Boolean
    
    ' 清空列表框
    ListBox1.Clear
    
    ' 加载不包含特定项和 ListBox2 中记录的工作表名称到列表框
    For Each ws In ThisWorkbook.Worksheets
        sheetName = ws.name
'        If sheetName <> "工具说明" And sheetName <> "打印模板" And sheetName <> "工资表" And sheetName <> "现金日记账" And sheetName <> "基础资料" Then
        If sheetName <> "工具说明" And sheetName <> "打印模板" And sheetName <> "工资表" And InStr(1, sheetName, "现金-") = 0 And InStr(1, sheetName, "银行-") = 0 And sheetName <> "基础资料" Then
            isDuplicate = False
            
            
            

            
            ' 检查工作表名称是否与 ListBox2 中记录相同
            For i = 0 To ListBox2.ListCount - 1
                If ListBox2.List(i) = sheetName Then
                    isDuplicate = True
                    Exit For
                End If
            Next i
            
            ' 如果工作表名称不重复，则添加到 ListBox1
            If Not isDuplicate Then
                ListBox1.AddItem sheetName
            End If
        End If
    Next ws
    
    ' 默认全选列表框中的所有记录
    For i = 0 To ListBox1.ListCount - 1
        ListBox1.Selected(i) = True
    Next i

    ' 确认删除
    If MsgBox("确定要删除选定的工作表吗？", vbYesNo, TxtTitle) = vbYes Then
        Application.DisplayAlerts = False
        
        ' 删除选定的工作表并清除 A1 单元格内容
        For i = ListBox1.ListCount - 1 To 0 Step -1
            If ListBox1.Selected(i) Then
                Set ws = ThisWorkbook.Sheets(ListBox1.List(i))
                ws.Delete
            End If
        Next i
        
        Application.DisplayAlerts = True
    End If
    
    ' 清空列表框
    ListBox1.Clear
    
    ' 重新加载不包含特定项和 ListBox2 中记录的工作表名称到列表框
    For Each ws In ThisWorkbook.Worksheets
        sheetName = ws.name
        If sheetName <> "工具说明" And sheetName <> "打印模板" And sheetName <> "工资表" And InStr(1, sheetName, "现金") = 0 And InStr(1, sheetName, "银行") = 0 And sheetName <> "基础资料" Then
            isDuplicate = False
            
            ' 检查工作表名称是否与 ListBox2 中记录相同
            For i = 0 To ListBox2.ListCount - 1
                If ListBox2.List(i) = sheetName Then
                    isDuplicate = True
                    Exit For
                End If
            Next i
            
            ' 如果工作表名称不重复，则添加到 ListBox1
            If Not isDuplicate Then
                ListBox1.AddItem sheetName
            End If
        End If
    Next ws
    
    ' 清除 A1 单元格内容
    For Each ws In ThisWorkbook.Worksheets
        If ws.Range("A1") <> "" Then
            ws.Range("A1").ClearContents
        End If
    Next ws

    Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2
    
    UserForm1.RefreshData ' 调用刷新数据的过程
         MsgBox "删除成功！", vbInformation, TxtTitle

    Exit Sub
ErrorHandler:
    ' 错误处理代码
    MsgBox "发生错误: " & Err.Description, vbCritical, "Excel工具"
    
    ' 清空列表框
    ListBox1.Clear
    
    ' 启用警告消息的显示
    Application.DisplayAlerts = True

End Sub
```

### 4.7 选择字段建立工作表

| 项目 | 内容 |
| --- | --- |
| 模块名 | `选择字段建立工作表` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 选择字段创建工作表窗体 |
| 源码行数 | 523 行（15,753 字符） |
| 过程一览 | Sub cmdAdd_Click；Sub cmdDel_Click；Sub ListBox2_Change；Sub ListBox2_DblClick；Sub ListBox1_DblClick；Sub ListBox3_DblClick；Sub SpinButton1_Change；Sub SpinButton2_Change；Sub UserForm_Initialize；Sub ExportToTXT；Sub 创建表格_Click；Function GenerateRandomData；Function GenerateRandomChineseName；Function WorksheetExists；Sub 删除字段_Click；Sub 添加字段_Click；Sub 向上_Click；Sub 向下_Click |

```vba
Attribute VB_Name = "选择字段建立工作表"
Attribute VB_Base = "0{BD5036E2-68AB-4BF3-BDB5-D4A190404A41}{25E900C4-5AD6-4713-B022-E4B88F0B5392}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub cmdAdd_Click()
    Dim i As Integer
    
    ' 遍历ListBox1中的选项
    For i = ListBox1.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox1.Selected(i) Then
            ' 将选中的项添加到ListBox2中
            ListBox2.AddItem ListBox1.List(i)
            
            ' 从ListBox1中移除选中的项
            ListBox1.RemoveItem i
        End If
    Next i
End Sub


Private Sub cmdDel_Click()
    Dim i As Integer
    
    ' 遍历ListBox2中的选项
    For i = ListBox2.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox2.Selected(i) Then
            ' 将选中的项添加到ListBox1中
            ListBox1.AddItem ListBox2.List(i)
            
            ' 从ListBox2中移除选中的项
            ListBox2.RemoveItem i
        End If
    Next i
End Sub



Private Sub ListBox2_Change()
    Dim selectedSheetName As String
    Dim ws As Worksheet
    Dim usedRange As Range
    Dim firstRow As Long
    Dim lastColumn As Long
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取光标所在行的记录
        selectedSheetName = ListBox2.List(ListBox2.ListIndex)
        
        ' 遍历所有工作表
        For Each ws In ThisWorkbook.Worksheets
            ' 如果工作表名称与选择的值相等
            If ws.name = selectedSheetName Then
                ' 激活对应的工作表
                ws.Activate
                
                ' 获取工作表的实际使用范围
                Set usedRange = ws.usedRange
                
                ' 获取实际使用范围的首行号
                firstRow = usedRange.Cells(1).Row
                
                ' 获取实际使用范围的最末列号
                lastColumn = usedRange.Columns(usedRange.Columns.Count).Column
                
                ' 将首行号和最末列号分别输入到 TextBox1 和 TextBox2
                TextBox1.value = firstRow
                TextBox2.value = lastColumn
                
                Exit For ' 退出循环，因为已找到匹配的工作表
            End If
        Next ws
    End If
End Sub



Private Sub ListBox2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedData As String
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox2.List(ListBox2.ListIndex)
        
        ' 将记录添加到 ListBox1
        ListBox1.AddItem selectedData
        
        ' 从 ListBox2 中移除记录
        ListBox2.RemoveItem ListBox2.ListIndex
    End If
End Sub


Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedData As String
    
    ' 检查是否有选中的记录
    If ListBox1.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox1.List(ListBox1.ListIndex)
        
        ' 将记录添加到 ListBox2
        ListBox2.AddItem selectedData
        
        ' 从 ListBox1 中移除记录
        ListBox1.RemoveItem ListBox1.ListIndex
    End If
End Sub





Private Sub ListBox3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
Call 删除字段_Click
End Sub

Private Sub SpinButton1_Change()
    Dim value As Integer
    
    ' 从旋转按钮获取值
    value = SpinButton1.value
    
    ' 将值显示在文本框中
    TextBox1.value = value
End Sub


Private Sub SpinButton2_Change()
    Dim value As Integer
    
    ' 从旋转按钮获取值
    value = SpinButton2.value
    
    ' 将值显示在文本框中
    TextBox2.value = value

End Sub

Private Sub UserForm_Initialize()
   ' 清空列表框
    ListBox1.Clear

    ' 循环遍历工作簿中的工作表，并将名称添加到列表框中
    For Each ws In ThisWorkbook.Worksheets
        ListBox1.AddItem ws.name
    Next ws
End Sub




Sub ExportToTXT(listBox As MSForms.listBox, textBox As MSForms.textBox, exportPath As String)
    Dim fileName As String
    Dim filePath As String
    Dim txtFile As Object
    Dim i As Integer
    
    ' 创建导出的 TXT 文件名
    fileName = "表格标题行-字段.txt"
    filePath = exportPath & "\" & fileName
    
    ' 创建一个新的文本文件
    Set txtFile = CreateObject("Scripting.FileSystemObject").CreateTextFile(filePath, True)
    
    ' 写入 ListBox3 的值到 TXT 文件
    For i = 0 To listBox.ListCount - 1
        txtFile.WriteLine listBox.List(i)
    Next i
    
    ' 插入分隔线
    txtFile.WriteLine "-------------------------------------------------"
    
    ' 写入 TextBox3 的值到 TXT 文件
    txtFile.WriteLine textBox.value
    
    ' 关闭文本文件
    txtFile.Close
    
    ' 提示导出完成
    MsgBox "表格标题字段已成功导出为 TXT 文件！文件保存在：" & filePath, vbInformation
    
    ' 打开文件夹
    Shell "explorer.exe """ & exportPath & """", vbNormalFocus
End Sub


Private Sub 创建表格_Click() '创建表格
    Dim newTableName As String
    Dim newSheet As Worksheet
    Dim listBoxValues() As Variant
    Dim i As Integer
    Dim j As Integer
    Dim randomData As Variant
           ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 获取文本框(NewTblName)的值
    newTableName = Trim(选择字段建立工作表.NewTblName.value)
    
    ' 检查工作表是否已存在
    If WorksheetExists(newTableName) Then
        MsgBox "工作表已存在！"
        Exit Sub
    End If
    
    ' 创建新工作表
    Set newSheet = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    newSheet.name = newTableName
    
    ' 在新工作表的A2单元格输入文本框的值
    newSheet.Range("A2").value = newTableName
    
    ' 获取列表框(ListBox3)中的记录值
    With 选择字段建立工作表.ListBox3
        ReDim listBoxValues(1 To .ListCount)
        For i = 1 To .ListCount
            listBoxValues(i) = .List(i - 1)
        Next i
    End With
    
    ' 将记录值从第三行的A3单元格开始横向填充到新工作表
    j = 1
    For i = 1 To UBound(listBoxValues)
        newSheet.Cells(3, j).value = listBoxValues(i)
        j = j + 1
    Next i
    
    ' 从第4行开始，随机生成TextBox3行数据，并与行标题字段类型匹配
    Dim rowCount As Integer
    rowCount = TextBox3.value
    For i = 1 To rowCount
        For j = 1 To UBound(listBoxValues)
            randomData = GenerateRandomData(listBoxValues(j))
            newSheet.Cells(i + 3, j).value = randomData
        Next j
    Next i
    
    ' 设置表格样式
    With newSheet
        ' 合并第2行从A列至表格的最末列的单元格
        .Range(.Cells(2, 1), .Cells(2, UBound(listBoxValues))).Merge
        ' 设置合并单元格的样式
        With .Range(.Cells(2, 1), .Cells(2, UBound(listBoxValues)))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .RowHeight = 30
            .Font.name = "微软雅黑"
            .Font.Size = 14
            .Font.Bold = True
            .Font.Underline = True
        End With
        
        ' 设置第三行的字体加粗、行高、水平居中和垂直居中
        With .Range(.Cells(3, 1), .Cells(3, UBound(listBoxValues)))
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .Font.Bold = True
            .RowHeight = 25
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        
        ' 设置从第4行开始到最末行，从A列开始到最末列的单元格样式
        With .Range(.Cells(4, 1), .Cells(rowCount + 3, UBound(listBoxValues)))
            .RowHeight = 25
            .Font.name = "宋体"
            .Font.Size = 10
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            
            ' 将日期列的格式设置为日期
            Dim lastColumn As Integer
            lastColumn = UBound(listBoxValues)
            If IsDate(.Cells(4, lastColumn).value) Then
                .Cells(4, lastColumn).NumberFormat = "yyyy-mm-dd"
            End If
            
            ' 将数字类型的单元格设置为水平居右
            For Each cell In .Cells
                If IsNumeric(cell.value) Then
                    cell.HorizontalAlignment = xlRight
                End If
            Next cell
        End With
    End With
           ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    UserForm1.RefreshData ' 调用刷新数据的过程

    MsgBox "表格:【" & newTableName & "】创建成功！", vbInformation, TxtTitle
End Sub
Function GenerateRandomData(ByVal dataType As String) As Variant
    Dim randomValue As Variant
    
    Select Case True
        Case InStr(1, LCase(dataType), "日期") > 0
            randomValue = DateAdd("d", -Int(Rnd * 3650), Date)
            ' 如果dataType中包含"日期"字符串，则生成一个随机日期
            ' 使用DateAdd函数将当前日期减去0到3650之间的随机天数，得到一个随机日期
        Case InStr(1, LCase(dataType), "ID") > 0, InStr(1, LCase(dataType), "序号") > 0, InStr(1, LCase(dataType), "编号") > 0
            randomValue = Int((100 - 1 + 1) * Rnd + 1)
            ' 如果dataType中包含"数值"、"序号"或"编号"字符串，则生成一个随机整数
            ' 使用Rnd函数生成0到1之间的随机数，乘以(100 - 1 + 1)得到一个0到100之间的随机数
            ' 再加1得到一个1到101之间的随机数，然后使用Int函数取整，得到一个1到100之间的随机整数
        Case InStr(1, LCase(dataType), "金额") > 0, InStr(1, LCase(dataType), "余额") > 0, InStr(1, LCase(dataType), "工资") > 0, InStr(1, LCase(dataType), "补贴") > 0, InStr(1, LCase(dataType), "款") > 0
            randomValue = Format((1000 - 1 + 1) * Rnd + 1, "0.00")
            ' 如果dataType中包含"金额"、"余额"、"工资"、"补贴"或"款"字符串，则生成一个随机金额
            ' 使用Rnd函数生成0到1之间的随机数，乘以(1000 - 1 + 1)得到一个0到1000之间的随机数
            ' 再加1得到一个1到1001之间的随机数，然后使用Format函数将其格式化为保留两位小数的随机金额
        Case InStr(1, LCase(dataType), "姓名") > 0, InStr(1, LCase(dataType), "名称") > 0
            randomValue = GenerateRandomChineseName()
        Case Else
            randomValue = ""
            ' 如果dataType不匹配任何已知类型，则将randomValue设置为空值
    End Select
    
    GenerateRandomData = randomValue
    ' 将randomValue赋值给GenerateRandomData，作为函数的返回值
End Function

Function GenerateRandomChineseName() As String
    Dim lastName() As Variant
    lastName = Array("赵", "钱", "孙", "李", "周", "吴", "郑", "王", "冯", "陈", "褚", "卫", "蒋", "沈", "韩", "杨")
    
    Dim firstName() As Variant
    firstName = Array("豪", "文", "鑫", "晓", "伟", "佳", "怡", "雪", "瑞", "婷", "晨", "静", "梦", "辰", "萌", "泽", "志")
    
    Dim name As String
    Dim nameLength As Integer
    nameLength = Int((3 - 2 + 1) * Rnd + 2)
    
    Dim i As Integer
    For i = 1 To nameLength
        If i = 1 Then
            name = name & lastName(Int((UBound(lastName) + 1) * Rnd))
        Else
            name = name & firstName(Int((UBound(firstName) + 1) * Rnd))
        End If
    Next i
    
    GenerateRandomChineseName = name
End Function

Function WorksheetExists(ByVal worksheetName As String) As Boolean '创建表格
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        If ws.name = worksheetName Then
            WorksheetExists = True
            Exit Function
        End If
    Next ws
    WorksheetExists = False
End Function


Private Sub 删除字段_Click()
    Dim i As Integer
    Dim fieldValues As String
    Dim selectedValue As String
    
    ' 遍历 ListBox3 中的选项
    For i = ListBox3.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox3.Selected(i) Then
            ' 获取选中的值
            selectedValue = ListBox3.List(i)
            
'            ' 从 TextBox3 中删除对应的值
'            fieldValues = TextBox3.value
            
            ' 处理以英文逗号分隔的完整对应值
            If InStr(1, fieldValues, selectedValue & ",", vbTextCompare) > 0 Then
                fieldValues = Replace(fieldValues, selectedValue & ",", "")
            ElseIf InStr(1, fieldValues, "," & selectedValue, vbTextCompare) > 0 Then
                fieldValues = Replace(fieldValues, "," & selectedValue, "")
            Else
                fieldValues = Replace(fieldValues, selectedValue, "")
            End If
            
            ' 移除可能产生的多余逗号
            fieldValues = Replace(fieldValues, ",,", ",")
            fieldValues = Trim(fieldValues)
'            TextBox3.value = fieldValues
            
            ' 从 ListBox3 中移除选中的项
            ListBox3.RemoveItem i
        End If
    Next i
    
'    ' 移除 TextBox3 最后的逗号
'    If Right(TextBox3.value, 1) = "," Then
'        TextBox3.value = Left(TextBox3.value, Len(TextBox3.value) - 1)
'    End If
End Sub



Private Sub 添加字段_Click()
    Dim selectedSheetName As String
    Dim selectedRow As Long
    Dim selectedColumn As Long
    Dim ws As Worksheet
    Dim lastColumn As Long
    Dim fillRange As Range
    Dim cell As Range
    Dim selectedData As String
    Dim fieldValues As String
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox2.List(ListBox2.ListIndex)
        
        ' 获取选择的工作表名称、行号和列号
        selectedSheetName = selectedData
        selectedRow = CLng(TextBox1.value)
        selectedColumn = CLng(TextBox2.value)
    End If
    
    ' 遍历所有工作表
    For Each ws In ThisWorkbook.Worksheets
        ' 如果工作表名称与选择的名称相等
        If ws.name = selectedSheetName Then
            ' 获取工作表最后一列的列号
            lastColumn = ws.Cells(selectedRow, ws.Columns.Count).End(xlToLeft).Column
            
            ' 确保选择的列号不大于最后一列的列号
            If selectedColumn <= lastColumn Then
                ' 定义要填充的范围
                Set fillRange = ws.Range(ws.Cells(selectedRow, 1), ws.Cells(selectedRow, selectedColumn))
                
                ' 清空 ListBox3 中的项和文本框 TextBox3 的内容
'                ListBox3.Clear
'                TextBox3.value = ""
                
                ' 填充 ListBox3 和文本框 TextBox3
                For Each cell In fillRange
                    ListBox3.AddItem cell.value
                    fieldValues = fieldValues & cell.value & ","
                Next cell
                
                ' 移除最后一个逗号
                If Len(fieldValues) > 0 Then
                    fieldValues = Left(fieldValues, Len(fieldValues) - 1)
                End If
                
'                ' 将字段值填充到文本框 TextBox3 中
'                If TextBox3.value <> "" Then
'                TextBox3.value = TextBox3.value & "," & fieldValues
'                Else
'                TextBox3.value = fieldValues
'                End If

                ' 退出循环，因为已找到匹配的工作表
                Exit For
            Else
                ' 如果选择的列号大于最后一列的列号，则显示错误消息
                MsgBox "选择的列号大于最后一列的列号。", vbExclamation
                Exit Sub
            End If
        End If
    Next ws
End Sub

Private Sub 向上_Click()
    Dim selectedIndex As Integer
    Dim temp As Variant
    
    ' 获取当前选中项的索引
    selectedIndex = ListBox3.ListIndex
    
    ' 检查是否有选中项
    If selectedIndex >= 0 Then
        ' 检查是否已经是第一项
        If selectedIndex > 0 Then
            ' 交换选中项与上一项的值
            temp = ListBox3.List(selectedIndex)
            ListBox3.List(selectedIndex) = ListBox3.List(selectedIndex - 1)
            ListBox3.List(selectedIndex - 1) = temp
            
            ' 更新选中项的索引和滚动位置
            ListBox3.ListIndex = selectedIndex - 1
            ListBox3.TopIndex = ListBox3.TopIndex - 1
        End If
    End If
End Sub

Private Sub 向下_Click()
    Dim selectedIndex As Integer
    Dim temp As Variant
    
    ' 获取当前选中项的索引
    selectedIndex = ListBox3.ListIndex
    
    ' 检查是否有选中项
    If selectedIndex >= 0 Then
        ' 检查是否已经是最后一项
        If selectedIndex < ListBox3.ListCount - 1 Then
            ' 交换选中项与下一项的值
            temp = ListBox3.List(selectedIndex)
            ListBox3.List(selectedIndex) = ListBox3.List(selectedIndex + 1)
            ListBox3.List(selectedIndex + 1) = temp
            
            ' 更新选中项的索引和滚动位置
            ListBox3.ListIndex = selectedIndex + 1
            ListBox3.TopIndex = ListBox3.TopIndex + 1
        End If
    End If
End Sub
```

### 4.8 标题字段列表

| 项目 | 内容 |
| --- | --- |
| 模块名 | `标题字段列表` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 工作表标题字段列表窗体 |
| 源码行数 | 134 行（3,190 字符） |
| 过程一览 | Sub cmdListValues_Click；Sub ComboBox1_Change；Sub ComboBox1_Enter；Sub UserForm_Initialize；Sub 导出_Click |

```vba
Attribute VB_Name = "标题字段列表"
Attribute VB_Base = "0{66DA5E89-C7CA-4450-9162-5252E547D69C}{4603B000-3486-4526-A991-10F1375B3162}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub cmdListValues_Click()
    Dim ws As Worksheet
    Dim rowNum As Long
    Dim colNum As Long
    Dim lastCol As Long
    Dim rng As Range
    Dim cell As Range

    ' 获取选择的工作表
    Set ws = ThisWorkbook.Worksheets(ComboBox1.value)

    ' 获取输入的行号和列号
    rowNum = CLng(TextBox1.value)
    colNum = CLng(TextBox2.value)

    ' 确保输入的行号在工作表的有效范围内
    If rowNum < 1 Or rowNum > ws.Rows.Count Then
        MsgBox "无效的行号"
        Exit Sub
    End If

    ' 获取指定行的最后一列的列号
    lastCol = ws.Cells(rowNum, ws.Columns.Count).End(xlToLeft).Column

    ' 确保输入的列号在指定行的有效范围内
    If colNum < 1 Or colNum > lastCol Then
        MsgBox "无效的列号"
        Exit Sub
    End If

    ' 清空列表框
    ListBox1.Clear

    ' 获取指定范围内的单元格值并添加到列表框
    Set rng = ws.Range(ws.Cells(rowNum, 1), ws.Cells(rowNum, colNum))
    For Each cell In rng
        ListBox1.AddItem cell.value
    Next cell
End Sub



Private Sub ComboBox1_Change()
    Dim ws As Worksheet
    Dim firstRow As Long
    Dim lastCol As Long
    '    ' 清空列表框
    ListBox1.Clear

    ' 检查组合框的值是否等于工作表名称
    If ComboBox1.value <> "" Then
        ' 获取对应的工作表
        Set ws = ThisWorkbook.Worksheets(ComboBox1.value)
        
        ' 激活工作表
        ws.Activate
        
        ' 获取表格的首行号和最末列号
        firstRow = ws.usedRange.Row
        lastCol = ws.usedRange.Column + ws.usedRange.Columns.Count - 1
        
        ' 将首行号和最末列号填入 TextBox1 和 TextBox2
        TextBox1.value = firstRow
        TextBox2.value = lastCol
    End If
End Sub

Private Sub ComboBox1_Enter()
    ComboBox1.DropDown
End Sub

'
Private Sub UserForm_Initialize()
    Dim ws As Worksheet

    ' 清空组合框中的选项
    ComboBox1.Clear

    ' 遍历所有工作表
    For Each ws In ThisWorkbook.Worksheets
        ' 将工作表名称添加到组合框
        ComboBox1.AddItem ws.name
    Next ws
'        ComboBox1.DropDown
End Sub

Private Sub 导出_Click()
    Dim filePath As String
    Dim fileName As String
    Dim fileContent As String
    Dim i As Long
    Dim fileNumber As Integer
    
    ' 检查列表框是否有值
    If ListBox1.ListCount = 0 Then
        MsgBox "列表框中没有数据可导出。"
        Exit Sub
    End If
    
    ' 获取文件路径和文件名
    filePath = ThisWorkbook.Path & "\"
    fileName = ComboBox1.value & "-标题行字段.txt"
    
    ' 检查文件是否存在，如果存在则删除
    If Dir(filePath & fileName) <> "" Then
        Kill filePath & fileName
    End If
    
    ' 构建文件内容
    For i = 0 To ListBox1.ListCount - 1
        fileContent = fileContent & ListBox1.List(i) & vbCrLf
    Next i
    
    ' 打开文件并写入内容
    fileNumber = FreeFile
    Open filePath & fileName For Output As fileNumber
    Print #fileNumber, fileContent
    Close fileNumber
    
    MsgBox "导出成功！文件保存在：" & filePath & fileName
    
            ' 打开文件夹
    Shell "explorer.exe """ & filePath & """", vbNormalFocus

End Sub
```

### 4.9 列表选择值_标准

| 项目 | 内容 |
| --- | --- |
| 模块名 | `列表选择值_标准` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 多功能列表框窗体 |
| 源码行数 | 269 行（8,286 字符） |
| 过程一览 | Sub cmdAdd_Click；Sub cmdDel_Click；Sub ListBox2_Change；Sub ListBox2_DblClick；Sub ListBox1_DblClick；Sub ListBox3_DblClick；Sub SpinButton1_Change；Sub SpinButton2_Change；Sub UserForm_Initialize；Sub 导出TXT_Click；Sub ExportToTXT；Sub 删除字段_Click；Sub 添加字段_Click |

```vba
Attribute VB_Name = "列表选择值_标准"
Attribute VB_Base = "0{C4CD08D8-439A-42B3-A1AF-178CABFC8FA2}{FBBBD4A2-1E5E-4000-A56D-A4D6A22A2EB4}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub cmdAdd_Click()
    Dim i As Integer
    ' 遍历ListBox1中的选项
    For i = ListBox1.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox1.Selected(i) Then
            ' 将选中的项添加到ListBox2中
            ListBox2.AddItem ListBox1.List(i)
            ' 从ListBox1中移除选中的项
            ListBox1.RemoveItem i
        End If
    Next i
End Sub
Private Sub cmdDel_Click()
    Dim i As Integer
    ' 遍历ListBox2中的选项
    For i = ListBox2.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox2.Selected(i) Then
            ' 将选中的项添加到ListBox1中
            ListBox1.AddItem ListBox2.List(i)
            ' 从ListBox2中移除选中的项
            ListBox2.RemoveItem i
        End If
    Next i
End Sub
Private Sub ListBox2_Change()
    Dim selectedSheetName As String
    Dim ws As Worksheet
    Dim usedRange As Range
    Dim firstRow As Long
    Dim lastColumn As Long
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取光标所在行的记录
        selectedSheetName = ListBox2.List(ListBox2.ListIndex)
        
        ' 遍历所有工作表
        For Each ws In ThisWorkbook.Worksheets
            ' 如果工作表名称与选择的值相等
            If ws.name = selectedSheetName Then
                ' 激活对应的工作表
                ws.Activate
                
                ' 获取工作表的实际使用范围
                Set usedRange = ws.usedRange
                
                ' 获取实际使用范围的首行号
                firstRow = usedRange.Cells(1).Row
                
                ' 获取实际使用范围的最末列号
                lastColumn = usedRange.Columns(usedRange.Columns.Count).Column
                
                ' 将首行号和最末列号分别输入到 TextBox1 和 TextBox2
                TextBox1.value = firstRow
                TextBox2.value = lastColumn
                
                Exit For ' 退出循环，因为已找到匹配的工作表
            End If
        Next ws
    End If
End Sub
Private Sub ListBox2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedData As String
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox2.List(ListBox2.ListIndex)
        ' 将记录添加到 ListBox1
        ListBox1.AddItem selectedData
        ' 从 ListBox2 中移除记录
        ListBox2.RemoveItem ListBox2.ListIndex
    End If
End Sub
Private Sub ListBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim selectedData As String
    ' 检查是否有选中的记录
    If ListBox1.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox1.List(ListBox1.ListIndex)
        ' 将记录添加到 ListBox2
        ListBox2.AddItem selectedData
        ' 从 ListBox1 中移除记录
        ListBox1.RemoveItem ListBox1.ListIndex
    End If
End Sub
Private Sub ListBox3_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Call 删除字段_Click
End Sub
Private Sub SpinButton1_Change()
    Dim value As Integer
    ' 从旋转按钮获取值
    value = SpinButton1.value
    ' 将值显示在文本框中
    TextBox1.value = value
End Sub
Private Sub SpinButton2_Change()
    Dim value As Integer
    ' 从旋转按钮获取值
    value = SpinButton2.value
    ' 将值显示在文本框中
    TextBox2.value = value
End Sub
Private Sub UserForm_Initialize()
   ' 清空列表框
    ListBox1.Clear
    ' 循环遍历工作簿中的工作表，并将名称添加到列表框中
    For Each ws In ThisWorkbook.Worksheets
        ListBox1.AddItem ws.name
    Next ws
End Sub
Private Sub 导出TXT_Click()
    ' 调用导出函数，将 ListBox3 和 TextBox3 中的值导出为 TXT 文件
    ExportToTXT ListBox3, TextBox3, ThisWorkbook.Path
End Sub

Sub ExportToTXT(listBox As MSForms.listBox, textBox As MSForms.textBox, exportPath As String)
    Dim fileName As String
    Dim filePath As String
    Dim txtFile As Object
    Dim i As Integer
    
    ' 创建导出的 TXT 文件名
    fileName = "表格标题行-字段.txt"
    filePath = exportPath & "\" & fileName
    
    ' 创建一个新的文本文件
    Set txtFile = CreateObject("Scripting.FileSystemObject").CreateTextFile(filePath, True)
    
    ' 写入 ListBox3 的值到 TXT 文件
    For i = 0 To listBox.ListCount - 1
        txtFile.WriteLine listBox.List(i)
    Next i
    
    ' 插入分隔线
    txtFile.WriteLine "-------------------------------------------------"
    
    ' 写入 TextBox3 的值到 TXT 文件
    txtFile.WriteLine textBox.value
    
    ' 关闭文本文件
    txtFile.Close
    
    ' 提示导出完成
    MsgBox "表格标题字段已成功导出为 TXT 文件！文件保存在：" & filePath, vbInformation
    
    ' 打开文件夹
    Shell "explorer.exe """ & exportPath & """", vbNormalFocus
End Sub

Private Sub 删除字段_Click()
    Dim i As Integer
    Dim fieldValues As String
    Dim selectedValue As String
    
    ' 遍历 ListBox3 中的选项
    For i = ListBox3.ListCount - 1 To 0 Step -1
        ' 检查当前项是否被选中
        If ListBox3.Selected(i) Then
            ' 获取选中的值
            selectedValue = ListBox3.List(i)
            
            ' 从 TextBox3 中删除对应的值
            fieldValues = TextBox3.value
            
            ' 处理以英文逗号分隔的完整对应值
            If InStr(1, fieldValues, selectedValue & ",", vbTextCompare) > 0 Then
                fieldValues = Replace(fieldValues, selectedValue & ",", "")
            ElseIf InStr(1, fieldValues, "," & selectedValue, vbTextCompare) > 0 Then
                fieldValues = Replace(fieldValues, "," & selectedValue, "")
            Else
                fieldValues = Replace(fieldValues, selectedValue, "")
            End If
            
            ' 移除可能产生的多余逗号
            fieldValues = Replace(fieldValues, ",,", ",")
            fieldValues = Trim(fieldValues)
            TextBox3.value = fieldValues
            
            ' 从 ListBox3 中移除选中的项
            ListBox3.RemoveItem i
        End If
    Next i
    
    ' 移除 TextBox3 最后的逗号
    If Right(TextBox3.value, 1) = "," Then
        TextBox3.value = Left(TextBox3.value, Len(TextBox3.value) - 1)
    End If
End Sub



Private Sub 添加字段_Click()
    Dim selectedSheetName As String
    Dim selectedRow As Long
    Dim selectedColumn As Long
    Dim ws As Worksheet
    Dim lastColumn As Long
    Dim fillRange As Range
    Dim cell As Range
    Dim selectedData As String
    Dim fieldValues As String
    
    ' 检查是否有选中的记录
    If ListBox2.ListIndex <> -1 Then
        ' 获取双击的记录
        selectedData = ListBox2.List(ListBox2.ListIndex)
        
        ' 获取选择的工作表名称、行号和列号
        selectedSheetName = selectedData
        selectedRow = CLng(TextBox1.value)
        selectedColumn = CLng(TextBox2.value)
    End If
    
    ' 遍历所有工作表
    For Each ws In ThisWorkbook.Worksheets
        ' 如果工作表名称与选择的名称相等
        If ws.name = selectedSheetName Then
            ' 获取工作表最后一列的列号
            lastColumn = ws.Cells(selectedRow, ws.Columns.Count).End(xlToLeft).Column
            
            ' 确保选择的列号不大于最后一列的列号
            If selectedColumn <= lastColumn Then
                ' 定义要填充的范围
                Set fillRange = ws.Range(ws.Cells(selectedRow, 1), ws.Cells(selectedRow, selectedColumn))
                
                ' 清空 ListBox3 中的项和文本框 TextBox3 的内容
'                ListBox3.Clear
'                TextBox3.value = ""
                
                ' 填充 ListBox3 和文本框 TextBox3
                For Each cell In fillRange
                    ListBox3.AddItem cell.value
                    fieldValues = fieldValues & cell.value & ","
                Next cell
                
                ' 移除最后一个逗号
                If Len(fieldValues) > 0 Then
                    fieldValues = Left(fieldValues, Len(fieldValues) - 1)
                End If
                
                ' 将字段值填充到文本框 TextBox3 中
                If TextBox3.value <> "" Then
                TextBox3.value = TextBox3.value & "," & fieldValues
                Else
                TextBox3.value = fieldValues
                End If

                ' 退出循环，因为已找到匹配的工作表
                Exit For
            Else
                ' 如果选择的列号大于最后一列的列号，则显示错误消息
                MsgBox "选择的列号大于最后一列的列号。", vbExclamation
                Exit Sub
            End If
        End If
    Next ws
End Sub
```

### 4.10 收支登记

| 项目 | 内容 |
| --- | --- |
| 模块名 | `收支登记` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 现金／银行收支登记窗体 |
| 源码行数 | 391 行（10,487 字符） |
| 过程一览 | Sub cmb类别_Enter；Sub Cmb现金银行_Change；Sub Cmb现金银行_Enter；Sub Cmd确定添加_Click；Sub ComboBox1_Change；Sub ComboBox1_Enter；Sub CommandButton1_Click；Sub txt日期_Enter；Sub txt收入金额_Enter；Sub txt摘要_Enter；Sub txt摘要_Exit；Sub txt支出金额_Enter；Sub UserForm_Initialize；Function ConvertCollectionToArray；Sub 打开基础资料_Click |

```vba
Attribute VB_Name = "收支登记"
Attribute VB_Base = "0{FEB62D2D-5E89-4895-96B8-63456177421C}{11D2379C-84F2-419A-90B6-2C9A53E34CF1}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub cmb类别_Enter()
    cmb类别.DropDown
End Sub



Private Sub Cmb现金银行_Change()
    Dim ws As Worksheet
    On Error Resume Next ' 忽略可能发生的工作表不存在错误

    ' 检查组合框的值是否等于工作表名称
    If Cmb现金银行.value <> "" Then
        ' 获取对应的工作表
        Set ws = ThisWorkbook.Worksheets(Cmb现金银行.value)
        
        ' 激活工作表
        ws.Activate
    End If

End Sub

Private Sub Cmb现金银行_Enter()
    Cmb现金银行.DropDown
End Sub

Private Sub Cmd确定添加_Click()
    On Error GoTo ErrorHandler ' 添加错误处理机制
    
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim cashBalance As Double
    Dim formulaD3 As String
    Dim formulaE3 As String
    Dim formulaF3 As String
    Dim formulaF4 As String
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 检查输入是否完整
Select Case True



    Case IsEmpty(Cmb现金银行.value), Len(Cmb现金银行.value) = 0
            MsgBox "请输入现金银行！", vbCritical, "错误"
        Cmb现金银行.SetFocus
        Exit Sub

    Case IsEmpty(ComboBox1.value), Len(ComboBox1.value) = 0
            MsgBox "请输入收支类别！", vbCritical, "错误"
        ComboBox1.SetFocus
        Exit Sub

    Case IsEmpty(cmb类别.value), Len(cmb类别.value) = 0
            MsgBox "请输入类别！", vbCritical, "错误"
        cmb类别.SetFocus
        Exit Sub



    Case IsEmpty(txt摘要.value), Len(txt摘要.value) = 0
            MsgBox "请输入摘要！", vbCritical, "错误"
        txt摘要.SetFocus
        Exit Sub


    Case (CDbl(txt收入金额.value) = 0 And CDbl(txt支出金额.value) = 0)
        MsgBox "请输入收支金额！", vbCritical, "错误"
        txt收入金额.SetFocus
        Exit Sub
End Select

    ' 设置工作表名称为"现金日记账"
    On Error Resume Next ' 忽略可能发生的工作表不存在错误
    Set ws = ThisWorkbook.Sheets(Cmb现金银行.value)
    On Error GoTo 0 ' 恢复正常的错误处理
    
    If ws Is Nothing Then
        MsgBox "工作表 " & Cmb现金银行 & " 不存在！", vbCritical, "错误"
        Exit Sub
    End If
    
    ' 获取最后一行的行号
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' 在最后一行的下一行插入新数据
    formulaF4 = CStr(lastRow - 3)
    ws.Cells(lastRow + 1, 1).value = formulaF4
    ws.Cells(lastRow + 1, 2).value = txt日期.value
    ws.Cells(lastRow + 1, 3).value = cmb类别.value
    ws.Cells(lastRow + 1, 4).value = txt摘要.value
    ws.Cells(lastRow + 1, 5).value = CDbl(txt收入金额.value)
    ws.Cells(lastRow + 1, 6).value = CDbl(txt支出金额.value)
    
    ' 计算现金余额
    cashBalance = ws.Cells(lastRow, 7).value + CDbl(txt收入金额.value) - CDbl(txt支出金额.value)
    ws.Cells(lastRow + 1, 7).value = cashBalance
    
    ' 更新合计行的值
    formulaD3 = "=SUM(E4:E" & lastRow + 1 & ")"
    formulaE3 = "=SUM(F4:F" & lastRow + 1 & ")"
    formulaF3 = "=G" & lastRow + 1
    
    ws.Range("E3").value = ws.Evaluate(formulaD3)
    ws.Range("F3").value = ws.Evaluate(formulaE3)
    ws.Range("G3").value = ws.Evaluate(formulaF3)
    
    On Error Resume Next ' 忽略可能发生的子过程调用错误
    Call 提取收支类别.提取收支类别
    Call 分类汇总收支金额.分类汇总收支金额
    On Error GoTo 0 ' 恢复正常的错误处理
    
                          

    
    ' 获取现金日记账表格的最末行
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' 添加现金日记账边框线
    With ws.Range("A" & lastRow & ":G" & lastRow).Borders
        .LineStyle = xlContinuous
        .Color = RGB(0, 0, 0) ' 设置边框颜色为黑色
        .Weight = xlThin ' 设置边框线宽度为细
    End With
    
    ' 设置行高为25
    ws.Rows(lastRow).RowHeight = 20
    
        ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    
    Dim message As String
    If txt收入金额 <> 0 Then
      message = "【 " & Cmb现金银行.value & " 】 账户：" & vbCrLf & _
     "-----------------------------------------" & vbCrLf & vbCrLf & _
     "[ " & Me.Txt类别.value & " ] - [ " & cmb类别.value & " ]：" & vbCrLf & vbCrLf & _
     "金额：￥" & Format(Me.txt收入金额, "#,###.00") & "  元" & vbCrLf & vbCrLf & _
     "------------------------------------添加成功！"
    Else
     message = "【 " & Cmb现金银行.value & " 】 账户：" & vbCrLf & _
     "-----------------------------------------" & vbCrLf & vbCrLf & _
     "[ " & Me.Txt类别.value & " ] - [ " & cmb类别.value & " ]：" & vbCrLf & vbCrLf & _
     "金额：￥" & Format(Me.txt支出金额, "#,###.00") & "  元" & vbCrLf & vbCrLf & _
     "------------------------------------添加成功！"
    End If
     MsgBox message, vbInformation, TxtTitle

    
    ' 清空文本框的值
    txt日期.value = Format(Now, "yyyy-mm-dd")
    Cmb现金银行.value = ""
    ComboBox1.value = ""
    cmb类别.value = ""
    txt摘要.value = ""
    txt收入金额.value = Format(0, "#,##0.00")
    txt支出金额.value = Format(0, "#,##0.00")

    
    ' 焦点返回到日期文本框
    Cmb现金银行.SetFocus
    
      ' 将光标定位到最后一行
    ws.Cells(ws.Rows.Count, 1).End(xlUp).Offset(1, 0).Select
ExitSub:
    Exit Sub

ErrorHandler:
    MsgBox "发生错误：" & Err.Description, vbCritical, "错误"
    Resume ExitSub
End Sub

Private Sub ComboBox1_Change()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rngB As Range
    Dim rngA As Range
    Dim searchValue As Variant
    Dim dataRange As Range
    Dim matchRange As Range
    Dim dataArray() As Variant
    Dim i As Long
    Dim rowCount As Long
    
    ' 指定基础资料工作表
    Set ws = ThisWorkbook.Worksheets("基础资料")
    
    ' 获取B列的数据范围
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    Set rngB = ws.Range("B1:B" & lastRow)
    
    ' 获取A列的数据范围
    Set rngA = ws.Range("A1:A" & lastRow)
    
    ' 获取ComboBox1的值
    searchValue = ComboBox1.value
    
    ' 清空数据源
    cmb类别.Clear
    
    ' 在B列中查找匹配的值
    For Each matchRange In rngB
        If matchRange.value = searchValue Then
            ' 获取匹配行的A列数据范围
            Set dataRange = rngA.Cells(matchRange.Row, 1)
            ' 将匹配行的A列的值添加到数组中
            rowCount = rowCount + 1
            ReDim Preserve dataArray(1 To rowCount)
            dataArray(rowCount) = dataRange.value
        End If
    Next matchRange
    
    ' 将数组赋给ComboBox2的数据源
    If rowCount > 0 Then
        cmb类别.List = dataArray
        Txt类别.value = ComboBox1.value

    End If
    
    
        Select Case ComboBox1.value
        Case "收入"
            ' 锁定txt收入金额文本框，允许输入和修改txt支出金额文本框
            txt收入金额.Locked = False
            txt支出金额.Locked = True
'            txt摘要.SetFocus ' 将光标移至txt支出金额文本框
        Case "支出", "费用"
            ' 锁定txt支出金额文本框，允许输入和修改txt收入金额文本框
            txt支出金额.Locked = False
            txt收入金额.Locked = True
'            txt摘要.SetFocus ' 将光标移至txt收入金额文本框
        Case Else
            ' 其他情况下，解除文本框的锁定状态
'                    cmb类别.value = ""
            txt收入金额.Locked = False
            txt支出金额.Locked = False
    End Select

End Sub

Private Sub ComboBox1_Enter()
ComboBox1.DropDown
End Sub

Private Sub CommandButton1_Click()
Call 重新计算.重新计算

End Sub


Private Sub txt日期_Enter()
   ' 在进入txt日期文本框时全选文本框中的内容
    txt日期.SelStart = 0 ' 设置选定文本的起始位置为0，即文本框的开头
    txt日期.SelLength = Len(txt日期.Text) ' 设置选定文本的长度为文本框中文本的长度

End Sub

Private Sub txt收入金额_Enter()
   ' 在进入txt收入金额文本框时全选文本框中的内容
    txt收入金额.SelStart = 0 ' 设置选定文本的起始位置为0，即文本框的开头
    txt收入金额.SelLength = Len(txt收入金额.Text) ' 设置选定文本的长度为文本框中文本的长度
End Sub

Private Sub txt摘要_Enter()
   ' 在进入txt摘要文本框时全选文本框中的内容
    txt摘要.SelStart = 0 ' 设置选定文本的起始位置为0，即文本框的开头
    txt摘要.SelLength = Len(txt摘要.Text) ' 设置选定文本的长度为文本框中文本的长度
End Sub

Private Sub txt摘要_Exit(ByVal Cancel As MSForms.ReturnBoolean)
     ' 检查txt类别的值
    Select Case Txt类别.value
        Case "收入"
            txt收入金额.SetFocus ' 将光标移至txt支出金额文本框
        Case "支出", "费用"
            txt支出金额.SetFocus ' 将光标移至txt收入金额文本框
        Case Else
            ' 其他情况下，解除文本框的锁定状态
            txt收入金额.Locked = False
            txt支出金额.Locked = False
    End Select
End Sub

Private Sub txt支出金额_Enter()
   ' 在进入txt支出金额文本框时全选文本框中的内容
    txt支出金额.SelStart = 0 ' 设置选定文本的起始位置为0，即文本框的开头
    txt支出金额.SelLength = Len(txt支出金额.Text) ' 设置选定文本的长度为文本框中文本的长度

End Sub

Private Sub UserForm_Initialize()
Me.Caption = TxtTitle
txt日期.value = Format(Now, "yyyy-mm-dd")
txt收入金额.value = Format(0, "#,##0.00")
txt支出金额.value = Format(0, "#,##0.00")
Dim ws As Worksheet
    Dim basicData As Range 'cmb类别
    Dim lastRow As Long
    Dim categoryRange As Range
    Dim categoryCell As Range
    
    Dim basicData1 As Range 'cmb现金银行
    Dim lastRow1 As Long
    Dim categoryRange1 As Range
    Dim categoryCell1 As Range
    
    Dim rng As Range
    Dim uniqueValues As Collection
    Dim value As Variant
    
       Txt类别.Locked = True
 
    ' 设置工作表名称为"基础资料"
    Set ws = ThisWorkbook.Sheets("基础资料")
   ' 获取B列的数据范围，从第3行以下至最末行
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    Set rng = ws.Range("B4:B" & lastRow)
    
    ' 创建一个集合来存储唯一值
    Set uniqueValues = New Collection
    
    ' 将B列的唯一值添加到集合中
    On Error Resume Next
    For Each value In rng
        uniqueValues.Add value, CStr(value)
    Next value
    On Error GoTo 0
    
    ' 将唯一值分配给复合框的数据源
    ComboBox1.List = ConvertCollectionToArray(uniqueValues)
    ' 获取基础资料范围（假设数据从第1行开始）
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Set basicData = ws.Range("A4:A" & lastRow) 'cmb类别
    lastRow1 = ws.Cells(ws.Rows.Count, 8).End(xlUp).Row
    Set basicData1 = ws.Range("H4:H" & lastRow1) 'cmb现金银行

    ' 清空cmb类别组合框
    cmb类别.Clear
    Cmb现金银行.Clear
'    ' 遍历基础资料范围，将值添加到cmb类别组合框
'    For Each categoryCell In basicData
'        cmb类别.AddItem categoryCell.value
'    Next categoryCell
    
    For Each categoryCell1 In basicData1
        Cmb现金银行.AddItem categoryCell1.value
    Next categoryCell1
End Sub
' 将集合转换为数组的辅助函数
Private Function ConvertCollectionToArray(ByVal col As Collection) As Variant
    Dim arr() As Variant
    Dim i As Integer
    
    ReDim arr(1 To col.Count, 1 To 1)
    For i = 1 To col.Count
        arr(i, 1) = col(i)
    Next i
    
    ConvertCollectionToArray = arr
End Function


Private Sub 打开基础资料_Click()
    Dim ws As Worksheet
       For Each ws In Worksheets
    
        If ws.name = "基础资料" Then
        
            ws.Visible = True
            
            ws.Activate
            
            Exit For
            
        End If
        
    Next ws
    Me.Hide
End Sub
```

### 4.11 复合框演示1

| 项目 | 内容 |
| --- | --- |
| 模块名 | `复合框演示1` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 复合框演示窗体（示例） |
| 源码行数 | 111 行（2,672 字符） |
| 过程一览 | Sub ComboBox1_Change；Sub ComboBox1_Enter；Sub ComboBox2_Enter；Sub UserForm_Initialize；Function ConvertCollectionToArray |

```vba
Attribute VB_Name = "复合框演示1"
Attribute VB_Base = "0{59590920-19B6-4174-9BF7-C911FDC27965}{E5CC7EA4-E355-4CCC-B189-BBC5CA9A01DD}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Private Sub ComboBox1_Change()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rngB As Range
    Dim rngA As Range
    Dim searchValue As Variant
    Dim dataRange As Range
    Dim matchRange As Range
    Dim dataArray() As Variant
    Dim i As Long
    Dim rowCount As Long
    
    ' 指定基础资料工作表
    Set ws = ThisWorkbook.Worksheets("基础资料")
    
    ' 获取B列的数据范围
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    Set rngB = ws.Range("B1:B" & lastRow)
    
    ' 获取A列的数据范围
    Set rngA = ws.Range("A1:A" & lastRow)
    
    ' 获取ComboBox1的值
    searchValue = ComboBox1.value
    
    ' 清空数据源
    ComboBox2.Clear
    
    ' 在B列中查找匹配的值
    For Each matchRange In rngB
        If matchRange.value = searchValue Then
            ' 获取匹配行的A列数据范围
            Set dataRange = rngA.Cells(matchRange.Row, 1)
            ' 将匹配行的A列的值添加到数组中
            rowCount = rowCount + 1
            ReDim Preserve dataArray(1 To rowCount)
            dataArray(rowCount) = dataRange.value
        End If
    Next matchRange
    
    ' 将数组赋给ComboBox2的数据源
    If rowCount > 0 Then
        ComboBox2.List = dataArray
    End If
End Sub






Private Sub ComboBox1_Enter()
Me.ComboBox1.DropDown
End Sub


Private Sub ComboBox2_Enter()
Me.ComboBox2.DropDown

End Sub

Private Sub UserForm_Initialize()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rng As Range
    Dim uniqueValues As Collection
    Dim value As Variant
    
    ' 指定基础资料工作表
    Set ws = ThisWorkbook.Worksheets("基础资料")
    
    ' 获取B列的数据范围，从第3行以下至最末行
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    Set rng = ws.Range("B4:B" & lastRow)
    
    ' 创建一个集合来存储唯一值
    Set uniqueValues = New Collection
    
    ' 将B列的唯一值添加到集合中
    On Error Resume Next
    For Each value In rng
        uniqueValues.Add value, CStr(value)
    Next value
    On Error GoTo 0
    
    ' 将唯一值分配给复合框的数据源
    ComboBox1.List = ConvertCollectionToArray(uniqueValues)
End Sub

' 将集合转换为数组的辅助函数
Private Function ConvertCollectionToArray(ByVal col As Collection) As Variant
    Dim arr() As Variant
    Dim i As Integer
    
    ReDim arr(1 To col.Count, 1 To 1)
    For i = 1 To col.Count
        arr(i, 1) = col(i)
    Next i
    
    ConvertCollectionToArray = arr
End Function
```

### 4.12 复合框演示2

| 项目 | 内容 |
| --- | --- |
| 模块名 | `复合框演示2` |
| 模块类别 | 用户窗体模块（UserForm） |
| 归属对象 | 复合框演示窗体（示例） |
| 源码行数 | 43 行（1,083 字符） |
| 过程一览 | Sub ComboBox1_Change；Sub ComboBox1_Enter；Sub UserForm_Initialize |

```vba
Attribute VB_Name = "复合框演示2"
Attribute VB_Base = "0{3D75D409-F417-47A4-8A1C-69B33CE1C60D}{5CACADB7-A7BD-4DCE-98B3-AC43A166A666}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub ComboBox1_Change()
    ' 获取所选项的第二列的值
    Dim selectedValue As Variant
    selectedValue = ComboBox1.List(ComboBox1.ListIndex, 1)
    
    ' 将第二列的值赋给TextBox1
    TextBox1.value = selectedValue

End Sub

Private Sub ComboBox1_Enter()
Me.ComboBox1.DropDown
End Sub

'
Private Sub UserForm_Initialize()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rng As Range
    Dim dataRange As Range

    ' 指定基础资料工作表
    Set ws = ThisWorkbook.Worksheets("基础资料")

    ' 获取A列至B列的数据范围，从第3行以下至最末行
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    Set rng = ws.Range("A4:B" & lastRow)

    ' 将数据范围分配给复合框的数据源
    ComboBox1.List = rng.value

    ' 设置复合框的列数为2
    ComboBox1.ColumnCount = 1
End Sub
```

## 五、标准模块代码（14 个）

本节为可被任意过程调用的过程模块（标准模块）。

### 5.1 RJX

| 项目 | 内容 |
| --- | --- |
| 模块名 | `RJX` |
| 模块类别 | 标准模块 |
| 归属对象 | 工作表内「Excel超能小助手」按钮的回调入口（显示主控台） |
| 源码行数 | 5 行（108 字符） |
| 过程一览 | Sub Button_Click |

```vba
Attribute VB_Name = "RJX"
'该模块与“自动添加按钮和按钮事件代码”模块相关联，不能删除
Sub Button_Click()
    UserForm1.Show
End Sub
```

### 5.2 ExcelGJ

| 项目 | 内容 |
| --- | --- |
| 模块名 | `ExcelGJ` |
| 模块类别 | 标准模块 |
| 归属对象 | 主控台核心过程：目录、复制新建、模板套打、工作表排序、多工作表导入、工作簿拆分、数据匹配提取等 |
| 源码行数 | 1154 行（35,629 字符） |
| 过程一览 | Sub 创建工作表目录；Sub CopyToWorksheets；Sub FillDataAndPrint；Sub SortWorksheetsByName；Sub QuickSort；Sub 删除指定工作表；Function GenerateRandomChineseName；Sub AddWorksheet；Sub AddButtonToWorksheet；Sub RemoveButtonMacroFromModule；Sub AddButtonMacroToModule；Sub 匹配并提取数据；Function GetSourceSheet；Function GetHeaderRow；Function GetSearchRange；Sub PasteHeaderToAllSheets；Function GetLastRow；Sub CopyRowData；Sub 打开主控台；Sub CreateWorksheetsFromSelection；Function WorksheetNameIsValid；Sub ImportWorksheetsToNewSheets；Function WorksheetExists；Sub SplitWorkbookIntoFiles；Function FileExists；Function CompareFiles；Function CompareWorksheets；Function ExtractFileName |

```vba
Attribute VB_Name = "ExcelGJ"
Option Explicit
Public Const TxtTitle As String = "Excel超能小助手"
Public sheetName As String



' 创建工作表目录
Sub 创建工作表目录()
    On Error GoTo ErrorHandler
    
    Dim ws As Worksheet
    Dim directoryWs As Worksheet
    Dim linkAddress As String
    Dim linkRange As Range
    Dim tableRange As Range
    Dim dataRange As Range
    Dim rowNum As Long
    Dim i As Integer, j As Integer
    Dim tempSheet As Worksheet
    Dim targetSheet As Worksheet
    
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' 确保"目录"工作表存在并删除
    On Error Resume Next
    Set directoryWs = ThisWorkbook.Sheets("目录")
    On Error GoTo 0
    If Not directoryWs Is Nothing Then
        Application.DisplayAlerts = False
        directoryWs.Delete
        Application.DisplayAlerts = True
    End If
    
    ' 对工作表按表名进行排序
    For i = 1 To Sheets.Count - 1
        For j = i + 1 To Sheets.Count
            ' 按名称进行比较，使用 UCase 函数将名称转换为大写，以确保不区分大小写
            If UCase(Sheets(j).name) < UCase(Sheets(i).name) Then
                ' 如果第 j 个工作表的名称小于第 i 个工作表的名称，则交换它们的位置
                Sheets(j).Move Before:=Sheets(i)
            End If
        Next j
    Next i
    
    ' 创建新的工作表作为目录
    Set directoryWs = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    directoryWs.name = "目录"
    
    ' 设置目录工作表表头字体
    With directoryWs.Range("A2:C2")
        .Merge
        .Font.name = "微软雅黑"
        .Font.Size = 14
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Bold = True
        .Rows.RowHeight = 25
        .Font.Underline = xlUnderlineStyleSingle ' 添加下划线
'        .Borders.LineStyle = xlNone '去除边框线'设置行高
'                    .Font.Color = RGB(255, 255, 255) ' 白色字体
'            .Borders.LineStyle = xlContinuous
'            .Borders.Weight = xlThin
'            .Borders.Color = RGB(255, 255, 255)
''            .Interior.Color = RGB(0, 0, 28) ' 填充颜色


    End With
    
    ' 设置目录工作表表头内容
    directoryWs.Range("A2").value = "目        录"
    directoryWs.Range("A3").value = "序号"
    directoryWs.Range("B3").value = "    表           名    "
    directoryWs.Range("C3").value = "链  接"
    
    
    ' 遍历所有工作表
    rowNum = 4 ' 从第三行开始添加行号与工作表名称的联接
    For Each ws In ThisWorkbook.Sheets
        If ws.name <> "目录" Then ' 排除目录工作表
            ' 在目录工作表中添加行号和工作表名称
            directoryWs.Cells(rowNum, 1).value = rowNum - 3
            directoryWs.Cells(rowNum, 2).value = ws.name
            
            ' 获取工作表的地址
            linkAddress = "'" & ws.name & "'!A1"
            
            ' 在目录工作表中添加超链接
            Set linkRange = directoryWs.Cells(rowNum, 3)
            linkRange.Hyperlinks.Add Anchor:=linkRange, Address:="", SubAddress:=linkAddress, TextToDisplay:="打开"
            
            rowNum = rowNum + 1
        End If
    Next ws
    
    ' 自动调整目录工作表列宽
    directoryWs.Columns.AutoFit
    
    ' 设置活动工作表
    Set ws = ThisWorkbook.ActiveSheet
    
    ' 设置活动工作表字体
    With ws.Range("A3:C3")
        .Font.name = "微软雅黑"
        .Font.Size = 12
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Bold = True
        .Rows.RowHeight = 25 '设置行高
 .Font.Color = RGB(255, 255, 255) ' 白色字体
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .Borders.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(0, 0, 28) ' 填充颜色
    End With
    
    ' 设置数据区域字体
    With ws.Range("A3").CurrentRegion.Offset(2)
        .Font.name = "宋体"
        .Font.Size = 11
        .Rows.RowHeight = 20 '设置行高
         .VerticalAlignment = xlCenter
    End With
    
    ' 添加边框到数据区域
    With ws.Range("A4").CurrentRegion
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With
    
    ' 设置列B的水平对齐方式为居中
    ws.Range("A:C").HorizontalAlignment = xlCenter
    ' 清除边框线
    ws.Range("A2:C2").Borders.LineStyle = xlNone
    
    ' 在其他工作表的A1单元格添加“返回目录”超链接
    For Each ws In ThisWorkbook.Sheets
        If ws.name <> "目录" Then ' 排除目录工作表
        ws.Activate ' 选择或激活目标工作表
            ' 获取目录工作表的地址
            linkAddress = "'目录'!A1"
            
            ' 在其他工作表的A1单元格添加超链接
            ws.Range("A1").Hyperlinks.Add Anchor:=ws.Range("A1"), Address:="", SubAddress:=linkAddress, TextToDisplay:="返回目录"
         ' 设置字体样式和大小
            ws.Range("A1").Font.name = "微软雅黑"
            ws.Range("A1").Font.Size = 10
            ws.Columns.AutoFit
        End If
    Next ws
    
    ' 将“目录”工作表移到最前面
    Set targetSheet = Sheets("目录")  ' 将目标工作表指定为名称为"目录"的工作表
    targetSheet.Move Before:=Sheets(1)  ' 将目标工作表移动到第一个工作表之前
    
                MsgBox "工作表目录已创建成功！", vbInformation, TxtTitle

    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    Exit Sub

ErrorHandler:
    ' 错误处理代码
    MsgBox "发生错误: " & Err.Description, vbCritical, TxtTitle
    
'    ' 启用屏幕刷新和警告消息的显示
'    Application.ScreenUpdating = True
'    Application.DisplayAlerts = True
    

End Sub

Sub CopyToWorksheets() '复制新建工作表
    On Error GoTo ErrorHandler ' 定义错误处理标签
    
    Dim ws As Worksheet ' 当前工作表
    Dim newWs As Worksheet ' 新工作表
    Dim numSheets As Integer ' 要创建的工作表数量
    Dim i As Integer ' 循环计数器
    
    ' 获取要创建的工作表数量
    numSheets = InputBox("请输入要创建的工作表数量：", TxtTitle & "创建工作表", 1)
    
    ' 检查输入的数量是否有效
    If numSheets <= 0 Then
        MsgBox "请输入一个有效的工作表数量。", vbExclamation, TxtTitle
        Exit Sub
    End If
    
    ' 禁用屏幕刷新以提高执行速度
    Application.ScreenUpdating = False
    
    ' 获取当前工作表
    Set ws = ActiveSheet
    
    ' 获取当前工作表的名称
    Dim baseName As String
    baseName = ws.name
    
    ' 重复粘贴工作表
    For i = 1 To numSheets
        ' 创建新工作表
        Set newWs = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        
        ' 复制当前工作表的内容和格式
        On Error Resume Next ' 忽略可能出现的复制错误
        ws.Cells.Copy newWs.Cells
        On Error GoTo ErrorHandler ' 恢复错误处理
        
        ' 更改新工作表的名称
        newWs.name = baseName & " " & i
    Next i
    
    ' 启用屏幕刷新
    Application.ScreenUpdating = True
    
    MsgBox "已创建 " & numSheets & " 个工作表。", vbInformation, TxtTitle
    
    Exit Sub ' 正常退出子过程，避免执行错误处理代码
    
ErrorHandler: ' 错误处理代码
    MsgBox "发生错误：" & Err.Description, vbCritical, TxtTitle ' 显示错误消息
    Application.ScreenUpdating = True ' 确保屏幕刷新被启用
    
    Exit Sub ' 退出子过程

End Sub
Sub FillDataAndPrint() '模板套打
    Dim srcSheet As Worksheet ' 源工作表
    Dim destSheet As Worksheet ' 目标工作表
    Dim lastRow As Long ' 最后一行
    Dim i As Long ' 循环计数器

    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 选择工作表
    Dim selectedSheet As Worksheet
    On Error Resume Next
    Set selectedSheet = Application.InputBox("请选择工作表：", TxtTitle, , , , Type:=8).Worksheet
    On Error GoTo 0

    ' 检查是否选择了工作表
    If selectedSheet Is Nothing Then
        ' 用户未选择工作表，显示消息提示
        MsgBox "未选择工作表。", vbExclamation, TxtTitle
        Exit Sub
    End If

    ' 设置源工作表和目标工作表
    Set srcSheet = selectedSheet
    Set destSheet = ThisWorkbook.Sheets("打印模板")

    ' 获取源工作表的最后一行
    lastRow = srcSheet.Cells(srcSheet.Rows.Count, "A").End(xlUp).Row

    ' 循环遍历源工作表的每一行
    For i = 4 To lastRow ' 假设数据从第四行开始，如果从其他行开始，请相应地更改起始行号
        ' 检查是否要打印该行数据
        If srcSheet.Cells(i, 7).value = 1 Then ' 假设“是否打印”列的列号为 7，如果列号不同，请相应地更改列号
            ' 将数据复制到目标工作表
            With destSheet
                .Range("C2").value = srcSheet.Cells(i, 4).value ' 假设“账号名称”列的列号为 4，如果列号不同，请相应地更改列号
                .Range("C3").value = srcSheet.Cells(i, 2).value ' 假设“日期”列的列号为 2，如果列号不同，请相应地更改列号
                .Range("C4").value = srcSheet.Cells(i, 1).value ' 假设“银行名称”列的列号为 1，如果列号不同，请相应地更改列号
                .Range("C5").value = srcSheet.Cells(i, 3).value ' 假设“收款账号”列的列号为 3，如果列号不同，请相应地更改列号
                .Range("C6").value = srcSheet.Cells(i, 5).value ' 假设“交易金额”列的列号为 5，如果列号不同，请相应地更改列号
                .Range("C7").value = srcSheet.Cells(i, 6).value ' 假设“汇款用途”列的列号为 6，如果列号不同，请相应地更改列号
                .Range("D8").value = Now ' 当前时间
                ' 打印目标工作表
                .PrintOut ' 打印当前目标工作表
                ' 可根据需要添加其他打印设置，如打印份数、打印区域等
            End With
        End If
    Next i
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

End Sub


'工作表排序
Sub SortWorksheetsByName()
    Dim ws As Worksheet
    Dim i As Integer
    Dim sortAscending As Boolean
    Dim sheetNames() As String
    
    ' 获取排序方式（升序或降序）
    sortAscending = MsgBox("请选择排序方式：" & vbNewLine & _
                           "是 - 升序" & vbNewLine & _
                           "否 - 降序", vbQuestion + vbYesNo, TxtTitle) = vbYes
    
    ' 收集工作表名称
    ReDim sheetNames(1 To ThisWorkbook.Worksheets.Count)
    For Each ws In ThisWorkbook.Worksheets
        i = i + 1
        sheetNames(i) = ws.name
    Next ws
    
    ' 排序工作表名称
    If sortAscending Then
        Call QuickSort(sheetNames, LBound(sheetNames), UBound(sheetNames), True)
    Else
        Call QuickSort(sheetNames, LBound(sheetNames), UBound(sheetNames), False)
    End If
    
    ' 重新排列工作表
    Application.ScreenUpdating = False ' 禁用屏幕刷新以提高执行速度
    For i = 1 To UBound(sheetNames)
        ThisWorkbook.Worksheets(sheetNames(i)).Move Before:=ThisWorkbook.Worksheets(i)
    Next i
    Application.ScreenUpdating = True ' 启用屏幕刷新
    
    MsgBox "工作表已按名称排序。", vbInformation, TxtTitle
End Sub
Sub QuickSort(arr() As String, ByVal low As Long, ByVal high As Long, ByVal ascending As Boolean)
    Dim i As Long
    Dim j As Long
    Dim pivot As String
    Dim temp As String
    
    i = low
    j = high
    pivot = arr((low + high) \ 2) ' 选择枢轴元素
    
    While i <= j ' 当左指针小于等于右指针时进行循环
        If ascending Then ' 升序排序
            While StrComp(arr(i), pivot, vbBinaryCompare) < 0 ' 左指针指向的元素小于枢轴元素时继续向右移动
                i = i + 1
            Wend
            While StrComp(arr(j), pivot, vbBinaryCompare) > 0 ' 右指针指向的元素大于枢轴元素时继续向左移动
                j = j - 1
            Wend
        Else ' 降序排序
            While StrComp(arr(i), pivot, vbBinaryCompare) > 0 ' 左指针指向的元素大于枢轴元素时继续向右移动
                i = i + 1
            Wend
            While StrComp(arr(j), pivot, vbBinaryCompare) < 0 ' 右指针指向的元素小于枢轴元素时继续向左移动
                j = j - 1
            Wend
        End If
        
        If i <= j Then ' 左指针小于等于右指针时，交换两个元素的位置，并更新指针
            temp = arr(i)
            arr(i) = arr(j)
            arr(j) = temp
            i = i + 1
            j = j - 1
        End If
    Wend
    
    If low < j Then Call QuickSort(arr, low, j, ascending) ' 递归调用快速排序，对左侧子数组进行排序
    If i < high Then Call QuickSort(arr, i, high, ascending) ' 递归调用快速排序，对右侧子数组进行排序
End Sub






' 删除指定工作表以外的其他工作表并清除A1单元格内容
Sub 删除指定工作表()
    On Error GoTo ErrorHandler
    
    Dim customSheetNames As String
    Dim sheetNameArr() As String
    Dim sheet As Worksheet
    Dim deleteSheets As Object
    Dim i As Long
    
    ' 输入自定义的工作表名称
     customSheetNames = InputBox("请输入* 需要保留 *的工作表名称，如果有多个工作表名称，请用英文逗号（ , ）分隔：", TxtTitle, "打印模板,工具说明,工资表,现金日记账,基础资料")
    sheetNameArr = Split(customSheetNames, ",") ' 将输入的名称分割成数组
    
    ' 创建字典对象来存储自定义工作表名称
    Set deleteSheets = CreateObject("Scripting.Dictionary")
    
    ' 将自定义工作表名称添加到字典中
    For i = LBound(sheetNameArr) To UBound(sheetNameArr)
        deleteSheets(sheetNameArr(i)) = True
    Next i
    
    Application.DisplayAlerts = False ' 禁用警告框
    
    ' 循环遍历每个工作表，删除除自定义工作表外的其他工作表
    For Each sheet In ThisWorkbook.Sheets
        If sheet.name <> "打印模板" And sheet.name <> "工具说明" And sheet.name <> "工资表" And sheet.name <> "现金日记账" And sheet.name <> "基础资料" And Not deleteSheets.Exists(sheet.name) Then
            sheet.Delete
        End If
    Next sheet
    
    Application.DisplayAlerts = True ' 启用警告框
    
    ' 清除需要保留的工作表A1单元格内容
    For i = LBound(sheetNameArr) To UBound(sheetNameArr)
        If ThisWorkbook.Sheets(sheetNameArr(i)).Range("A1").value <> "" Then
            ThisWorkbook.Sheets(sheetNameArr(i)).Range("A1").ClearContents
        End If
    Next i
    
'    MsgBox " 【 " & customSheetNames & " 】以外的其他所有工作表删除成功！", vbInformation, TxtTitle
    MsgBox " 工作表删除成功！", vbInformation, TxtTitle
    
    Exit Sub
    
ErrorHandler:
    ' 错误处理代码
    MsgBox "发生错误: " & Err.Description, vbCritical, TxtTitle
    ' 启用警告框
    Application.DisplayAlerts = True
End Sub


Function GenerateRandomChineseName() As String
    Dim lastName() As Variant
    lastName = Array("赵", "钱", "孙", "李", "周", "吴", "郑", "王", "冯", "陈", "褚", "卫", "蒋", "沈", "韩", "杨")
    
    Dim firstName() As Variant
    firstName = Array("豪", "文", "鑫", "晓", "伟", "佳", "怡", "雪", "瑞", "婷", "晨", "静", "梦", "辰", "萌", "泽", "志")
    
    Dim name As String
    Dim nameLength As Integer
    nameLength = Int((3 - 2 + 1) * Rnd + 2)
    
    Dim i As Integer
    For i = 1 To nameLength
        If i = 1 Then
            name = name & lastName(Int((UBound(lastName) + 1) * Rnd))
        Else
            name = name & firstName(Int((UBound(firstName) + 1) * Rnd))
        End If
    Next i
    
    GenerateRandomChineseName = name
End Function

Sub AddWorksheet() '自动生成工作表
    'Const sheetName As String = "abc" ' 工作表名称
    Const tableName As String = "银行交易明细表" ' 表格名称
    Const headerRow As Long = 3 ' 表头行号
    
    Dim StrSheetName As String
    StrSheetName = UserForm2.TextBox1.value
           ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False


    ' 检查工作簿中是否存在名为 "abc" 的工作表，如果存在则删除
    On Error Resume Next
    ThisWorkbook.Sheets(StrSheetName).Delete
    On Error GoTo 0
    
    Application.DisplayAlerts = True

    ' 新建工作表 "abc"
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.name = StrSheetName
    
    With ws
        ' 设置表格名称行的样式
        With .Range("A2:G2")
            .Merge ' 合并单元格
            .HorizontalAlignment = xlCenter ' 水平居中
            .VerticalAlignment = xlCenter ' 垂直居中
            .Font.name = "微软雅黑" ' 字体
            .Font.Bold = True
            .Font.Underline = xlUnderlineStyleSingle
            .Font.Size = 14 ' 字号
            .Font.Color = RGB(255, 255, 255) ' 白色字体
            .Interior.Color = RGB(0, 0, 28) ' 填充颜色
            .Borders.Color = RGB(255, 255, 255) ' 添加白色表格线
        End With
        
        .Cells(2, 1) = tableName ' 设置表格名称

        ' 设置表头行的样式
        With .Range("A3:G3")
            .HorizontalAlignment = xlCenter ' 水平居中
            .VerticalAlignment = xlCenter ' 垂直居中
            .Font.name = "微软雅黑" ' 字体
            .Font.Bold = True
            .Font.Size = 12 ' 字号
            .Font.Color = RGB(255, 255, 255) ' 白色字体
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .Borders.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(0, 0, 28) ' 填充颜色
        End With

        ' 填充表头数据
        Dim headerValues As Variant
        headerValues = Array("开户银行", "日期", "账号", "账号名称", "交易金额", "汇款用途", "是否打印")
        .Range(.Cells(headerRow, 1), .Cells(headerRow, 7)).value = headerValues

        ' 随机生成数据
        Dim bankNames() As Variant
        bankNames = Array("中国银行", "工商银行", "建设银行", "农业银行", "招商银行", "交通银行", "中信银行", "浦发银行", "光大银行", "民生银行") ' 银行名称数据
        
        Dim transactionDescriptions() As String
        transactionDescriptions = Split("购物支付,工资收入,转账汇款,利息收入,信用卡还款,房屋贷款,股票买入,股票卖出,基金投资,保险费用,生活费用,医疗支出,教育费用,旅行支出,电话费用,水电费用,网络购物,手机充值,网上转账,外汇兑换", ",") ' 汇款用途数据
        
        Dim i As Long
        For i = 1 To 20
            ' 随机银行名称
            Dim bankIndex As Integer
            bankIndex = WorksheetFunction.RandBetween(LBound(bankNames), UBound(bankNames))
            .Cells(i + headerRow, 1) = bankNames(bankIndex)
            
            ' 随机日期
            .Cells(i + headerRow, 2).NumberFormat = "yyyy-mm-dd" ' 设置日期格式为 "yyyy-mm-dd"
            .Cells(i + headerRow, 2) = DateAdd("d", i, Date) ' 填充日期
            
            ' 随机19位账号
            Dim accountNumber As String
            accountNumber = ""
            
            Dim j As Integer
            For j = 1 To 19
                Dim digit As Integer
                digit = WorksheetFunction.RandBetween(0, 9)
                accountNumber = accountNumber & digit
            Next j
            .Cells(i + headerRow, 3).NumberFormat = "@" ' 设置账号格式为文本格式
            .Cells(i + headerRow, 3) = accountNumber
            
            ' 随机账户名称
            .Cells(i + headerRow, 4) = GenerateRandomChineseName()
            
            ' 随机交易金额
            .Cells(i + headerRow, 5).NumberFormat = "#,###.00" ' 设置金额格式为 "#,###.00"
            .Cells(i + headerRow, 5) = WorksheetFunction.RandBetween(500, 10000)
            
            ' 随机汇款用途
            Dim transactionIndex As Integer
            transactionIndex = WorksheetFunction.RandBetween(LBound(transactionDescriptions), UBound(transactionDescriptions))
            .Cells(i + headerRow, 6) = transactionDescriptions(transactionIndex)
            
            ' 随机选择是否打印
            '.Cells(i + headerRow, 7) = IIf(WorksheetFunction.RandBetween(0, 1) = 0, "", "1")
        Next i
        
        ' 设置数据区域的样式
        Dim dataRange As Range
        Set dataRange = .Range(.Cells(headerRow + 1, 1), .Cells(headerRow + 20, 7))
        With dataRange
            .HorizontalAlignment = xlCenter ' 水平居中
            .VerticalAlignment = xlCenter ' 垂直居中
            .Font.name = "微软雅黑" ' 字体
            .Font.Size = 10 ' 字号
            .Font.Color = RGB(0, 0, 0) ' 黑色字体
            .Borders.LineStyle = xlContinuous ' 添加表格线
        End With
        
        ' 自动调整行高和列宽
        .Rows(headerRow + 1 & ":" & headerRow + 20).RowHeight = 25
        .Cells.EntireColumn.AutoFit
    End With
           ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    Call AddButtonToWorksheet
End Sub


Sub AddButtonToWorksheet() '自动添加按钮和按钮事件代码.
    Dim ws As Worksheet
    Dim btn As Button
    Dim rng As Range
    
    ' 新建工作表
'    Set ws = ThisWorkbook.Sheets.Add
    Set ws = ActiveSheet
    ' 将按钮添加到A8单元格
    Set rng = ws.Range("i1")
    Set btn = ws.Buttons.Add(rng.Left, rng.Top, 0, 0)
    
    ' 设置按钮文本
    btn.Text = TxtTitle
    
    ' 调整按钮大小以适应文本内容
'    btn.AutoSize = True
    
    ' 设置按钮的高度和宽度
    btn.Height = 40
    btn.Width = 100
    ' 添加按钮点击事件代码
    With btn
        .OnAction = "Button_Click"
        .Caption = TxtTitle
    End With
    
    ' 在模块中先删除原有的按钮点击事件代码，然后再添加新代码
    RemoveButtonMacroFromModule
    AddButtonMacroToModule
    
    ' 保存并关闭VBA编辑器
    ' ThisWorkbook.Close savechanges:=True
End Sub


Sub RemoveButtonMacroFromModule()
    Dim vbMod As Object
    Dim lineNum As Long
    Dim codeLine As String
    Dim foundLine As Boolean

    Set vbMod = ThisWorkbook.VBProject.VBComponents("rjx").CodeModule
    lineNum = vbMod.CountOfLines

    ' 逐行查找是否有Button_Click过程，如果有，则删除该过程及其代码
    Do While lineNum > 0
        codeLine = vbMod.Lines(lineNum, 1)
        If codeLine Like "Sub Button_Click()" Then
            foundLine = True
            Exit Do
        End If
        lineNum = lineNum - 1
    Loop

    If foundLine Then
        ' 删除Button_Click过程及其代码
        vbMod.DeleteLines lineNum, vbMod.CountOfLines - lineNum + 1
    End If
End Sub

Sub AddButtonMacroToModule()
    Dim vbMod As Object
    Dim lineNum As Long
    
    Set vbMod = ThisWorkbook.VBProject.VBComponents("rjx").CodeModule
    lineNum = vbMod.CountOfLines + 1
    
    ' 添加新的按钮点击事件代码
    vbMod.InsertLines lineNum, "Sub Button_Click()"
    lineNum = lineNum + 1
    vbMod.InsertLines lineNum, "    UserForm1.Show"
    lineNum = lineNum + 1
    vbMod.InsertLines lineNum, "End Sub"
End Sub


'本模块需与【批量生成工作表】组合使用才有效果。
'先执行【批量生成工作表】，再执行本模块


Sub 匹配并提取数据()
    Dim sourceSheet As Worksheet ' 源工作表对象
    Dim targetSheet As Worksheet ' 目标工作表对象
    Dim searchRange As Range ' 搜索范围
    Dim cell As Range ' 单元格对象
    Dim searchValue As String ' 搜索的值
    Dim lastRow As Long ' 目标工作表最后一行的行号
    Dim headerRow As Long ' 表头所在行号
    Dim ws As Worksheet ' 用于循环遍历工作表的变量
    Dim rng As Range ' 用于调整行高和自动调整列宽的变量
    ' 常量定义
    Const ROW_HEIGHT As Long = 20 ' 行高
    

    
    ' 输入源工作表的名称
    Set sourceSheet = GetSourceSheet()
    
    If sourceSheet Is Nothing Then
        MsgBox "源工作表不存在。", vbExclamation, TxtTitle
        Exit Sub
        
    End If
    
    


    ' 输入源工作表表头所在行号
    headerRow = GetHeaderRow()
    
    ' 选择源工作表的单元格区域
    Set searchRange = GetSearchRange()
    If searchRange Is Nothing Then
        MsgBox "未选择有效的区域。", vbExclamation, TxtTitle
        Exit Sub
    End If
    
    ' 禁用屏幕刷新和显示警告框
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    

    ' 复制源工作表的表头
    sourceSheet.Rows(headerRow).Copy
    PasteHeaderToAllSheets sourceSheetName:=sourceSheet.name, headerRow:=headerRow
    
    ' 循环遍历选择区域中的每个单元格
    For Each cell In searchRange
        searchValue = cell.value
        
        ' 检查选择区域的单元格值是否与其他工作表的名称相同
        For Each targetSheet In ThisWorkbook.Sheets
            If targetSheet.name <> sourceSheet.name And targetSheet.name = searchValue Then
                lastRow = GetLastRow(targetSheet)
                CopyRowData sourceSheet.Rows(cell.Row), targetSheet.Rows(lastRow + 1)
            End If
        Next targetSheet
    Next cell
    
    ' 调整所有工作表的行高和列宽
    For Each ws In ThisWorkbook.Worksheets
        Set rng = ws.usedRange
        
        ' 调整行高为指定值
        rng.Rows.RowHeight = ROW_HEIGHT
        
        ' 自动调整列宽
        rng.Columns.AutoFit
    Next ws
    
    ' 启用屏幕刷新和显示警告框
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    ' 显示操作完成的消息框
    MsgBox "数据匹配和填充成功！", vbInformation, TxtTitle
End Sub

' 获取源工作表
Function GetSourceSheet() As Worksheet
    Dim sourceSheetName As String
    
'    sourceSheetName = InputBox("请输入源工作表名称：", TxtTitle, TextBox1)
    sourceSheetName = InputBox("请输入源工作表名称：", TxtTitle)
    On Error Resume Next
    Set GetSourceSheet = ThisWorkbook.Sheets(sourceSheetName)
    GetSourceSheet.Activate

    On Error GoTo 0
End Function

' 获取源工作表表头所在行号
Function GetHeaderRow() As Long
    Dim headerRow As String
    
    headerRow = InputBox("请输入源工作表表头所在行的行号（数字）：", TxtTitle, "3")
    GetHeaderRow = Val(headerRow)
End Function

' 选择源工作表的单元格区域
Function GetSearchRange() As Range
    On Error Resume Next
    Set GetSearchRange = Application.InputBox("请选择源工作表的单元格区域：", TxtTitle, Type:=8)
    On Error GoTo 0
End Function

' 将源工作表的表头粘贴到其他工作表的指定行
Sub PasteHeaderToAllSheets(ByVal sourceSheetName As String, ByVal headerRow As Long)
    Dim targetSheet As Worksheet
    
    For Each targetSheet In ThisWorkbook.Sheets
        If targetSheet.name <> sourceSheetName And targetSheet.name <> "打印模板" Then
            targetSheet.Rows(headerRow).PasteSpecial Paste:=xlPasteFormats
            targetSheet.Rows(headerRow).PasteSpecial Paste:=xlPasteValues
        End If
    Next targetSheet
    
    ' 清除剪贴板中的复制内容
    Application.CutCopyMode = False
End Sub

' 获取目标工作表的最后一行
Function GetLastRow(ByVal targetSheet As Worksheet) As Long
    GetLastRow = targetSheet.Cells(targetSheet.Rows.Count, 1).End(xlUp).Row
End Function

' 复制源行数据到目标行
Sub CopyRowData(ByVal sourceRow As Range, ByVal targetRow As Range)
    sourceRow.Copy
    targetRow.PasteSpecial Paste:=xlPasteFormats
    targetRow.PasteSpecial Paste:=xlPasteValues
    
    ' 清除剪贴板中的复制内容
    Application.CutCopyMode = False
End Sub

Sub 打开主控台()
UserForm1.Show
End Sub
' 从选择区域创建工作表
Sub CreateWorksheetsFromSelection()
Dim rng As Range ' 选择区域
Dim cell As Range ' 单元格
Dim ws As Worksheet ' 工作表
Dim dict As Object ' 字典对象
Dim key As Variant ' 键值

' 创建字典对象，用于存储唯一值
Set dict = CreateObject("Scripting.Dictionary")

' 显示选择区域的对话框
On Error Resume Next
Set rng = Application.InputBox("请选择单元格区域：", Type:=8)
On Error GoTo 0

' 检查是否选择了区域
If rng Is Nothing Then
    MsgBox "未选择任何区域。", vbExclamation, TxtTitle
    Exit Sub
End If

' 遍历选择的区域，收集不重复的值
For Each cell In rng
    If Not dict.Exists(cell.value) Then
        dict.Add cell.value, cell.value
    End If
Next cell

' 创建工作表
For Each key In dict.Keys
    ' 检查工作表名称是否有效
    If WorksheetNameIsValid(CStr(key)) Then
        ' 创建新工作表
        Set ws = ThisWorkbook.Worksheets.Add
        ws.name = CStr(key)
    End If
Next key

MsgBox "已创建 " & dict.Count & " 个工作表。", vbInformation, TxtTitle

End Sub

' 检查工作表名称是否有效
Function WorksheetNameIsValid(name As String) As Boolean
Dim invalidChars As Variant ' 无效字符数组
Dim char As Variant ' 字符

' 设置无效字符数组
invalidChars = Array("/", "\", "*", "?", "[", "]", ":")

' 检查名称是否包含无效字符
For Each char In invalidChars
    If InStr(name, char) > 0 Then
        WorksheetNameIsValid = False
        MsgBox "工作表名称包含无效字符: " & char, vbExclamation, TxtTitle
        Exit Function
    End If
Next char

' 检查名称长度是否符合限制
If Len(name) > 31 Then
    WorksheetNameIsValid = False
    MsgBox "工作表名称长度超过限制（31个字符）。", vbExclamation, TxtTitle
    Exit Function
End If

' 名称有效
WorksheetNameIsValid = True
End Function
Sub ImportWorksheetsToNewSheets() '导入其他工作簿中的工作表

    Application.ScreenUpdating = False ' 禁用屏幕刷新
    Application.DisplayAlerts = False ' 禁用警告消息
    
    Dim selectedFiles As fileDialog
    Dim selectedFile As Variant
    Dim sourceWorkbook As Workbook
    Dim sourceSheet As Worksheet
    Dim destinationWorkbook As Workbook
    Dim destinationSheet As Worksheet
    Dim sheetName As String
    Dim conflictCounter As Integer
    
    ' 打开文件选择对话框，获取要导入的工作簿路径和文件名
    Set selectedFiles = Application.fileDialog(msoFileDialogFilePicker)
    selectedFiles.Title = "选择要导入的工作簿"
    selectedFiles.Filters.Clear
    selectedFiles.Filters.Add "Excel Files", "*.xlsx; *.xls; *.xlsm"
    selectedFiles.AllowMultiSelect = True
    
    If selectedFiles.Show = -1 Then
        ' 禁用事件处理
        Application.EnableEvents = False
        
        For Each selectedFile In selectedFiles.selectedItems
            ' 打开选中的工作簿
            Set sourceWorkbook = Workbooks.Open(selectedFile)
            
            ' 检查工作簿中的工作表数量
            If sourceWorkbook.Worksheets.Count = 1 Then
                ' 只有一个工作表，直接导入
                Set sourceSheet = sourceWorkbook.Worksheets(1)
            Else
            
                Application.ScreenUpdating = True ' 禁用屏幕刷新
    Application.DisplayAlerts = True ' 禁用警告消息

                ' 显示源工作簿窗口以供选择工作表
                sourceWorkbook.Windows(1).Visible = True
                
                ' 选择要导入的工作表
                On Error Resume Next
                Set sourceSheet = Application.InputBox("请选择要导入的工作表：", Type:=8, Title:="导入工作表", Default:=sourceWorkbook.Worksheets(1).name).Parent
                On Error GoTo 0
                
                ' 隐藏源工作簿的窗口
                sourceWorkbook.Windows(1).Visible = False
                
                    Application.ScreenUpdating = False ' 禁用屏幕刷新
    Application.DisplayAlerts = False ' 禁用警告消息

                
                ' 检查是否选择了工作表
                If sourceSheet Is Nothing Then
                    MsgBox "未选择工作表。", vbExclamation, "导入工作表"
                End If
            End If
            
            ' 如果选择了工作表
            If Not sourceSheet Is Nothing Then
                ' 创建新的工作表作为目标工作表
                Set destinationWorkbook = ThisWorkbook ' 当前活动工作簿
                
                ' 根据源工作表的名称处理名称冲突
                sheetName = sourceSheet.name
                conflictCounter = 1
                
                ' 检查目标工作簿中是否已存在同名工作表
                Do Until Not WorksheetExists(destinationWorkbook, sheetName)
                    ' 如果存在冲突，添加序列号
                    sheetName = sourceSheet.name & "_" & conflictCounter
                    conflictCounter = conflictCounter + 1
                Loop
                
                ' 复制选定的工作表到目标工作簿中
                sourceSheet.Copy After:=destinationWorkbook.Sheets(destinationWorkbook.Sheets.Count)
                
                ' 获取复制后的工作表对象
                Set destinationSheet = destinationWorkbook.Sheets(destinationWorkbook.Sheets.Count)
                
                ' 将新添加的工作表命名为所选择源工作表的名称（或带序列号的名称）
                destinationSheet.name = sheetName
            End If
            
            ' 关闭源工作簿，不保存更改
            sourceWorkbook.Close False
        Next selectedFile
        
        ' 启用事件处理
        Application.EnableEvents = True
        
 Dim ws As Worksheet
    Set ws = ActiveSheet ' 获取当前工作表
    
    ' 禁用屏幕刷新以提高执行速度
'    Application.ScreenUpdating = False
    
    ' 插入一行在首行之前
    ws.Rows(1).Insert Shift:=xlDown
    
    ' 启用屏幕刷新
'    Application.ScreenUpdating = True
        MsgBox "工作表已成功导入到新的工作表中。", vbInformation, "导入工作表"
    End If
    
    Application.ScreenUpdating = True ' 启用屏幕刷新
    Application.DisplayAlerts = True ' 启用警告消息
End Sub

Function WorksheetExists(Workbook As Workbook, sheetName As String) As Boolean '导入其他工作簿中的工作表
    Dim sheet As Worksheet
    On Error Resume Next
    Set sheet = Workbook.Sheets(sheetName)
    On Error GoTo 0
    WorksheetExists = Not sheet Is Nothing
End Function
'//////////////////////////////////////////////////////

'下面代码的应用场景是将一个包含多个工作表的工作簿拆分为多个单独的文件。每个工作表将成为一个单独的文件，保存在与原工作簿相同的文件夹中。该代码的功能包括以下几个方面：
'
'创建同名文件夹：根据原工作簿的文件名创建一个同名的文件夹，用于存储拆分后的文件。
'
'重命名文件夹：如果同名文件夹已经存在，可以选择覆盖原文件夹或输入新的文件夹名称。
'
'更新方式选择：如果选择覆盖原文件夹，可以选择全新更新或新增更新。全新更新将删除原文件夹和文件，并创建一个新的空文件夹。新增更新将保留原文件夹中已存在的文件，只新增不存在的文件。
'
'拆分工作簿为多个文件：对于每个工作表，判断对应的文件是否已存在。如果文件已存在且内容没有更新，则忽略。如果文件内容有更新，删除原文件并将工作表复制为新文件。
'
'禁用屏幕刷新和警告消息的显示：在拆分过程中禁用屏幕刷新和警告消息，以提高执行效率。
'
'错误处理：在发生错误时，显示错误消息，并中断拆分过程。
'
'启用屏幕刷新和警告消息的显示：在拆分完成后，恢复屏幕刷新和警告消息的显示。
'
'提示消息：在拆分完成后，显示一个消息框，显示拆分后文件的保存路径和文件夹。
'
'该代码对于需要将一个包含多个工作表的工作簿拆分为多个单独文件的情况非常有用。例如，如果你有一个包含多个报表的工作簿，你可以使用该代码将每个报表保存为一个单独的文件，方便分发和管理。

'/////////////////////////////////////////////////////


Sub SplitWorkbookIntoFiles() '工作簿拆分为多个单独的Excel文件
    On Error GoTo ErrorHandler ' 错误处理标签
    
    Dim wb As Workbook
    Dim newFolderPath As String
    Dim newFolderName As String
    Dim newFolder As Object
    Dim ws As Worksheet
    
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 获取当前工作簿
    Set wb = ThisWorkbook
    
    ' 创建同名文件夹
    newFolderName = ExtractFileName(wb.FullName) & "-工作簿拆分文件"
    newFolderPath = wb.Path & "\" & newFolderName
    
    If Dir(newFolderPath, vbDirectory) <> "" Then ' 检查同名文件夹是否存在
        Dim response1 As VbMsgBoxResult
        response1 = MsgBox("存在同名文件夹，是否要更改名称？" & vbNewLine & vbNewLine & _
                          "点击 【是】 ：覆盖原文件夹" & vbNewLine & vbNewLine & _
                          "点击 【否】 ：输入新的文件夹名称", vbQuestion + vbYesNo, TxtTitle)
        If response1 = vbYes Then ' 覆盖原文件夹
            Dim response2 As VbMsgBoxResult
            response2 = MsgBox("选择更新方式：" & vbNewLine & vbNewLine & _
                               "点击 【是】 ：进行全部更新" & vbNewLine & _
                               "点击 【否】 ：进行部分更新", vbQuestion + vbYesNo, TxtTitle)
            Select Case response2
                Case vbYes ' 全新更新
                    On Error Resume Next
                    Kill newFolderPath & "\*.*" ' 删除原文件夹内的所有文件
                    On Error GoTo ErrorHandler ' 恢复错误处理
                    RmDir newFolderPath ' 删除原文件夹
                    Set newFolder = CreateObject("Scripting.FileSystemObject").CreateFolder(newFolderPath)
                Case vbNo ' 新增更新
                    Set newFolder = CreateObject("Scripting.FileSystemObject").GetFolder(newFolderPath)
            End Select
        Else ' 输入新的文件夹名称
            newFolderName = InputBox("请输入新的文件夹名称:", TxtTitle, newFolderName)
            If newFolderName <> "" Then
                newFolderPath = wb.Path & "\" & newFolderName
                Set newFolder = CreateObject("Scripting.FileSystemObject").CreateFolder(newFolderPath)
            Else
                MsgBox "输入的文件夹名称无效。操作取消。", vbCritical, TxtTitle
                Exit Sub
            End If
        End If
    Else ' 文件夹不存在，直接创建
        Set newFolder = CreateObject("Scripting.FileSystemObject").CreateFolder(newFolderPath)
    End If
    
    ' 拆分工作簿为多个文件
    For Each ws In wb.Worksheets
        Dim filePath As String
        filePath = newFolderPath & "\" & ws.name & ".xlsx"
        
        If FileExists(filePath) Then ' 文件存在
            If CompareFiles(ws, filePath) Then ' 文件内容没有更新，忽略
                ' 无操作
            Else ' 文件内容有更新，删除原文件并添加新文件
                Kill filePath ' 删除原文件
                ws.Copy ' 复制当前工作表
                ActiveWorkbook.SaveAs filePath ' 以工作表名称保存为新文件
                ActiveWorkbook.Close SaveChanges:=False ' 关闭新文件，不保存更改
            End If
        Else ' 文件不存在，新增文件
            ws.Copy ' 复制当前工作表
            ActiveWorkbook.SaveAs filePath ' 以工作表名称保存为新文件
            ActiveWorkbook.Close SaveChanges:=False ' 关闭新文件，不保存更改
        End If
    Next ws
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "工作簿已成功拆分为多个文件" & vbNewLine & vbNewLine & _
           "并保存在下面的路径和文件夹：" & vbNewLine & vbNewLine & _
           newFolderPath, vbInformation, TxtTitle
           
           
    Dim folderPath As String
    folderPath = newFolderPath
    
    ' 打开文件夹
    Shell "explorer.exe """ & folderPath & """", vbNormalFocus

    
    Exit Sub ' 正常退出

ErrorHandler: ' 错误处理
    MsgBox "发生错误：" & Err.Description, vbCritical
    Exit Sub
End Sub

Function FileExists(filePath As String) As Boolean '工作簿拆分为多个单独的Excel文件
    FileExists = Dir(filePath) <> ""
End Function

Function CompareFiles(ws As Worksheet, filePath As String) As Boolean '工作簿拆分为多个单独的Excel文件
    Dim existingFile As Workbook
    Dim existingWS As Worksheet
    
    Set existingFile = Workbooks.Open(filePath)
    Set existingWS = existingFile.Worksheets(1)
    
    CompareFiles = CompareWorksheets(ws, existingWS)
    
    existingFile.Close SaveChanges:=False
End Function

Function CompareWorksheets(ws1 As Worksheet, ws2 As Worksheet) As Boolean '工作簿拆分为多个单独的Excel文件
    Dim cell1 As Range
    Dim cell2 As Range
    Dim diffCount As Long
    
    For Each cell1 In ws1.usedRange
        Set cell2 = ws2.Range(cell1.Address)
        
        If cell1.value <> cell2.value Then
            diffCount = diffCount + 1
        End If
    Next cell1
    
    CompareWorksheets = (diffCount = 0)
End Function

Function ExtractFileName(filePath As String) As String '工作簿拆分为多个单独的Excel文件
    Dim fileName As String
    Dim fileExtension As String

    ' 从路径中提取文件名和扩展名
    fileName = Mid(filePath, InStrRev(filePath, "\") + 1)
    fileExtension = Right(fileName, Len(fileName) - InStrRev(fileName, "."))

    ' 去除扩展名
    fileName = Left(fileName, Len(fileName) - (Len(fileExtension) + 1))

    ' 返回提取的文件名
    ExtractFileName = fileName
End Function
```

### 5.3 批量导出VBA模块

| 项目 | 内容 |
| --- | --- |
| 模块名 | `批量导出VBA模块` |
| 模块类别 | 标准模块 |
| 归属对象 | 导出 VBA 工程全部模块与窗体，并生成导出日志 |
| 源码行数 | 62 行（2,039 字符） |
| 过程一览 | Sub ExportAllModulesAndUserForms |

```vba
Attribute VB_Name = "批量导出VBA模块"
'如果在编译VBA代码时出现"用户定义类型未定义"错误，这通常是因为缺少对应的引用。
'在这种情况下，你需要手动添加对"Microsoft Visual Basic for Applications Extensibility"引用的引用。

Sub ExportAllModulesAndUserForms()
    Dim VBProj As VBIDE.VBProject
    Dim VBComp As VBIDE.VBComponent
    Dim exportPath As String
    Dim dlg As fileDialog
    Dim selectedFolder As Variant
    Dim logFilePath As String
    Dim logFile As Object
    
    Set dlg = Application.fileDialog(msoFileDialogFolderPicker)
    dlg.Title = "选择导出路径"
    
    ' 显示文件夹选择对话框
    If dlg.Show = -1 Then
        selectedFolder = dlg.selectedItems(1) & Application.PathSeparator
    Else
        Exit Sub ' 用户取消了选择，退出宏
    End If
    
    ' 移除最后一个路径分隔符
    exportPath = Left(selectedFolder, Len(selectedFolder) - 1)
    
    ' 获取当前工作簿的VBA项目
    Set VBProj = ThisWorkbook.VBProject
    
    ' 创建log日志文件路径
    logFilePath = exportPath & Application.PathSeparator & Left(ThisWorkbook.name, InStrRev(ThisWorkbook.name, ".") - 1) & "_VBA模块和窗体导出Log.txt"
    
    ' 创建一个新的文本文件
    Set logFile = CreateObject("Scripting.FileSystemObject").CreateTextFile(logFilePath, True)
    
    ' 写入表格行标题
    logFile.WriteLine "导出的时间" & vbTab & "文件名称" & vbTab & "文件尺寸"
    
    ' 遍历每个模块并导出
    For Each VBComp In VBProj.VBComponents
        ' 排除类模块和本地工作簿模块
        If VBComp.Type = vbext_ct_StdModule Or VBComp.Type = vbext_ct_MSForm Then
            ' 导出模块和窗体
            VBComp.Export exportPath & Application.PathSeparator & VBComp.name & ".bas"
            
            ' 记录导出的时间、文件名称和文件尺寸到log日志文件
            logFile.WriteLine Format(Now(), "yyyy/mm/dd hh:mm:ss") & vbTab & VBComp.name & ".bas" & vbTab & FileLen(exportPath & Application.PathSeparator & VBComp.name & ".bas")
        End If
    Next VBComp
    
    ' 关闭log日志文件
    logFile.Close
    
    ' 提示导出完成
    MsgBox "VBA模块和窗体已导出到路径：" & exportPath & vbCrLf & "导出Log文件已保存为：" & logFilePath, vbInformation
    
    ' 打开文件夹
    Shell "explorer.exe """ & exportPath & """", vbNormalFocus
End Sub
```

### 5.4 生成工资条

| 项目 | 内容 |
| --- | --- |
| 模块名 | `生成工资条` |
| 模块类别 | 标准模块 |
| 归属对象 | 由「工资表」生成分条工资条 |
| 源码行数 | 257 行（8,341 字符） |
| 过程一览 | Sub GeneratePaySlips；Sub GeneratePaySlips1 |

```vba
Attribute VB_Name = "生成工资条"

Sub GeneratePaySlips()
    On Error GoTo ErrorHandler
    
    Dim wsSalaryTable As Worksheet
    Dim wsPaySlips As Worksheet
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim rowIndex As Long
    Dim name As String
    Dim month As String
    Dim StrNo As String
    Dim message As String
    Dim BGname As String
    Dim NumBth As Long
    Dim nextRow As Long ' 用于跟踪下一个工资条的行号
    
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets("工资表")
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "找不到名为 '工资表' 的工作表。请确保工资表的名称正确。", vbExclamation, "错误"
        Exit Sub
    End If
    
    Dim salaryMonth As String
    On Error Resume Next
    salaryMonth = Format(ws.Range("H3").value, "YYYY.MM")
    On Error GoTo 0
    If salaryMonth = "" Then
        MsgBox "无法获取工资月份。请确保工资表的H3单元格包含正确的日期。", vbExclamation, "错误"
        Exit Sub
    End If
    
    month = InputBox("请输入年月（YYYY.MM)：", TxtTitle, salaryMonth)
    If month = "" Then
        MsgBox "年月不能为空。", vbExclamation, "错误"
        Exit Sub
    End If
    
    BGname = InputBox("请输入将要生成的表格（报表）名称：", TxtTitle, "工资条")
    If BGname = "" Then
        MsgBox "报表名称不能为空。", vbExclamation, "错误"
        Exit Sub
    End If
    
    Dim validInput As Boolean
    Do
        validInput = True
        NumBth = InputBox("请输入工资表（源工作表）的标题栏所在的行数：", TxtTitle, "2")
        If NumBth = 0 Then
            MsgBox "标题栏行数不能为0。", vbExclamation, "错误"
            validInput = False
        ElseIf NumBth < 0 Then
            MsgBox "标题栏行数不能为负数。", vbExclamation, "错误"
            validInput = False
        End If
    Loop While Not validInput
    
    ' 创建工资条工作表（如果已存在，则先删除）
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("工资条").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsPaySlips = ThisWorkbook.Worksheets.Add
    wsPaySlips.name = "工资条"
    nextRow = 2 ' 下一个工资条的起始行号为2
    
    ' 获取工资表工作表和数据范围的引用
    Set wsSalaryTable = ThisWorkbook.Worksheets("工资表")
    lastRow = wsSalaryTable.Cells(wsSalaryTable.Rows.Count, "A").End(xlUp).Row - NumBth
    lastColumn = wsSalaryTable.Cells(NumBth, wsSalaryTable.Columns.Count).End(xlToLeft).Column
    
    ' 循环生成工资条
    For rowIndex = 1 To lastRow
        ' 获取姓名和月份
        StrNo = wsSalaryTable.Cells(rowIndex + NumBth, 1).value
        name = wsSalaryTable.Cells(rowIndex + NumBth, 2).value
        
        ' 插入表头
        wsPaySlips.Rows(nextRow).Insert Shift:=xlDown
        With wsPaySlips.Range(wsPaySlips.Cells(nextRow, 1), wsPaySlips.Cells(nextRow, lastColumn))
            .Merge
            .value = StrNo & "、 " & name & "  " & month & "  " & BGname
            .Font.name = "微软雅黑"
            .Font.Size = 14
            .Font.Bold = True
            .Font.Underline = xlUnderlineStyleSingle
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .RowHeight = 30
        End With
        
        ' 插入标题
        nextRow = nextRow + 1 ' 更新下一个工资条的行号
        wsPaySlips.Rows(nextRow).Insert Shift:=xlDown
        wsSalaryTable.Rows(NumBth).Copy Destination:=wsPaySlips.Cells(nextRow, 1)
        
        ' 写入工资数据和内容
        nextRow = nextRow + 1 ' 更新下一个工资条的行号
        wsSalaryTable.Rows(rowIndex + NumBth).Copy Destination:=wsPaySlips.Cells(nextRow, 1)
        
        ' 插入分隔行
        nextRow = nextRow + 1 ' 更新下一个工资条的行号
        wsPaySlips.Rows(nextRow).Insert Shift:=xlDown
        With wsPaySlips.Range(wsPaySlips.Cells(nextRow, 1), wsPaySlips.Cells(nextRow, lastColumn))
            .Merge
            .value = "----------------------**----------------------**-----------------------**----------------------"
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .RowHeight = 30
        End With
        
        nextRow = nextRow + 1 ' 更新下一个工资条的行号，留出两行空白
        
    Next rowIndex
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    message = month & BGname & "  成功制作！"
    MsgBox message, vbInformation, TxtTitle
    
    Exit Sub
    
ErrorHandler:
    ' 错误处理
    MsgBox "发生错误：" & Err.Description, vbExclamation, "错误"
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

Sub GeneratePaySlips1()
    On Error GoTo ErrorHandler
    
    Dim wsSalaryTable As Worksheet
    Dim wsPaySlips As Worksheet
    Dim lastRow As Long
    Dim lastColumn As Long
    Dim rowIndex As Long
    Dim name As String
    Dim month As String
    Dim StrNo As String
    Dim message As String
    Dim BGname As String
    Dim NumBth As Long
    Dim nextRow As Long ' 用于跟踪下一个工资条的行号
    
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("工资表") ' 替换工资表的名称
    Dim salaryMonth As String
    salaryMonth = Format(ws.Range("H3").value, "YYYY.MM")
    month = InputBox("请输入年月（YYYY.MM)：", TxtTitle, salaryMonth)
    
    If month = "" Then MsgBox "不需要输入年月吗？", vbQuestion 'Exit Sub
    
    BGname = InputBox("请输入将要生成的表格（报表）名称：", TxtTitle, "工资条")
    If BGname = "" Then Exit Sub
    
    NumBth = InputBox("请输入工资表（源工作表）的标题栏所在的行数：", TxtTitle, "2")
    If NumBth = 0 Then Exit Sub
    
    ' 创建工资条工作表（如果已存在，则先删除）
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("工资条").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsPaySlips = ThisWorkbook.Worksheets.Add
    wsPaySlips.name = "工资条"
    nextRow = 2 ' 下一个工资条的起始行号为2
    
    ' 获取工资表工作表和数据范围的引用
    Set wsSalaryTable = ThisWorkbook.Worksheets("工资表")
    lastRow = wsSalaryTable.Cells(wsSalaryTable.Rows.Count, "A").End(xlUp).Row - NumBth
    lastColumn = wsSalaryTable.Cells(NumBth, wsSalaryTable.Columns.Count).End(xlToLeft).Column
    
    ' 循环生成工资条
    For rowIndex = 1 To lastRow
        ' 获取姓名和月份
        StrNo = wsSalaryTable.Cells(rowIndex + NumBth, 1).value
        name = wsSalaryTable.Cells(rowIndex + NumBth, 2).value
        
        ' 插入表头
        wsPaySlips.Rows(nextRow).Insert Shift:=xlDown
        With wsPaySlips.Range(wsPaySlips.Cells(nextRow, 1), wsPaySlips.Cells(nextRow, lastColumn))
            .Merge
            .value = StrNo & "、 " & name & "  " & month & "  " & BGname
            .Font.name = "微软雅黑"
            .Font.Size = 14
            .Font.Bold = True
            .Font.Underline = xlUnderlineStyleSingle
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .RowHeight = 30
        End With
        
        ' 插入标题
        nextRow = nextRow + 1 ' 更新下一个工资条的行号
        wsPaySlips.Rows(nextRow).Insert Shift:=xlDown
        wsSalaryTable.Rows(NumBth).Copy Destination:=wsPaySlips.Cells(nextRow, 1)
        
        ' 写入工资数据和内容
        nextRow = nextRow + 1 ' 更新下一个工资条的行号
        wsSalaryTable.Rows(rowIndex + NumBth).Copy Destination:=wsPaySlips.Cells(nextRow, 1)
        
        ' 插入分隔行
        nextRow = nextRow + 1 ' 更新下一个工资条的行号
        wsPaySlips.Rows(nextRow).Insert Shift:=xlDown
        With wsPaySlips.Range(wsPaySlips.Cells(nextRow, 1), wsPaySlips.Cells(nextRow, lastColumn))
            .Merge
            .value = "----------------------**----------------------**-----------------------**----------------------"
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .RowHeight = 30
        End With
        
        nextRow = nextRow + 1 ' 更新下一个工资条的行号，留出两行空白
        
    Next rowIndex
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    message = month & BGname & "  成功制作！"
    MsgBox message, vbInformation, TxtTitle
    
    Exit Sub
    
ErrorHandler:
    ' 错误处理
    MsgBox "发生错误：" & Err.Description, vbExclamation, "错误"
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub
```

### 5.5 打开指定文件夹

| 项目 | 内容 |
| --- | --- |
| 模块名 | `打开指定文件夹` |
| 模块类别 | 标准模块 |
| 归属对象 | 打开指定路径的文件夹 |
| 源码行数 | 11 行（308 字符） |
| 过程一览 | Sub OpenFolder |

```vba
Attribute VB_Name = "打开指定文件夹"

Sub OpenFolder()
    Dim folderPath As String
'    folderPath = "C:\Users\lymin\Desktop\新建文件夹\Excel小工具\Excel工具"
    folderPath = "C:\Users\lymin\Desktop\新建文件夹\Excel小工具\Excel工具"
    
    ' 打开文件夹
    Shell "explorer.exe """ & folderPath & """", vbNormalFocus
End Sub
```

### 5.6 提取收支类别

| 项目 | 内容 |
| --- | --- |
| 模块名 | `提取收支类别` |
| 模块类别 | 标准模块 |
| 归属对象 | 从日记账类别列提取唯一收支类别 |
| 源码行数 | 77 行（2,159 字符） |
| 过程一览 | Sub 提取收支类别 |

```vba
Attribute VB_Name = "提取收支类别"
'Sub 提取收支类别1()
'    Dim wsBasic As Worksheet
'    Dim wsCash As Worksheet
'    Dim lastRowBasic As Long
'    Dim lastRowCash As Long
'    Dim sourceRange As Range
'    Dim destinationRange As Range
'
'    ' 设置工作表名称
'    Set wsBasic = ThisWorkbook.Sheets("基础资料")
'    Set wsCash = ThisWorkbook.Sheets("现金日记账")
'
'    ' 获取基础资料工作表的最后一行行号
'    lastRowBasic = wsBasic.Cells(wsBasic.Rows.Count, 1).End(xlUp).Row
'
'    ' 提取基础资料工作表的数值范围
'    Set sourceRange = wsBasic.Range("A3:A" & lastRowBasic)
'
'    ' 清空现金日记账工作表"收支类别"的内容
'    lastRowCash = wsCash.Cells(wsCash.Rows.Count, 9).End(xlUp).Row
'    If lastRowCash >= 5 Then
'        wsCash.Range("I5:I" & lastRowCash).ClearContents
'    End If
'
'    ' 获取现金日记账工作表"收支类别"的起始单元格
'    lastRowCash = wsCash.Cells(wsCash.Rows.Count, 9).End(xlUp).Row + 1
'    Set destinationRange = wsCash.Cells(lastRowCash, 9)
'
'    ' 将基础资料的数值填充到现金日记账的"收支类别"列
'    destinationRange.Resize(sourceRange.Rows.Count, 1).value = sourceRange.value
'End Sub

Sub 提取收支类别()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim categoryRange As Range
    Dim uniqueCategories As Collection
    Dim category As Variant
    Dim i As Long
    
    ' 设置工作表名称为"现金日记账"
'    Set ws = ThisWorkbook.Sheets("现金-张三")
    Dim currentSheetName As String
currentSheetName = ActiveSheet.name '当前工作表名称

        Set ws = ThisWorkbook.Sheets(currentSheetName)

    ' 获取最后一行的行号
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' 获取类别列的范围
    Set categoryRange = ws.Range("C6:C" & lastRow)
    
    ' 创建集合对象来存储唯一值
    Set uniqueCategories = New Collection
    
    ' 循环遍历类别列
    For Each category In categoryRange
        If Not IsEmpty(category.value) Then
            On Error Resume Next
            uniqueCategories.Add category.value, CStr(category.value)
            On Error GoTo 0
        End If
    Next category
    
    ' 清空填充区域
    ws.Range("I5:I" & lastRow).ClearContents
    
    ' 填充收支类别列
    i = 5
    For Each category In uniqueCategories
        ws.Cells(i, "I").value = category
        i = i + 1
    Next category
End Sub
```

### 5.7 一键拆分工作表

| 项目 | 内容 |
| --- | --- |
| 模块名 | `一键拆分工作表` |
| 模块类别 | 标准模块 |
| 归属对象 | 按唯一值把明细数据拆分为多个工作表 |
| 源码行数 | 93 行（2,898 字符） |
| 过程一览 | Sub SplitWorksheetByValue |

```vba
Attribute VB_Name = "一键拆分工作表"
' 按自定义选择的值拆分建立工作表(一键拆分工作表)
Sub SplitWorksheetByValue()
    On Error GoTo ErrorHandler
    
    Dim sourceSheet As Worksheet
    Set sourceSheet = ThisWorkbook.ActiveSheet
    
    Dim selectedRange As Range
    Set selectedRange = Application.InputBox("请用鼠标选择一个单元格区域:", TxtTitle, Type:=8)
    
    Dim headerRowCount As Integer
    headerRowCount = InputBox("请输入需要保留的表头行数（数字）:", TxtTitle, 2)
    
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' 创建多个工作表
    Dim cell As Range
    Dim targetSheet As Worksheet
    Dim headerRange As Range
    Dim currentRowRange As Range
    Dim uniqueValues As Object ' 用于存储唯一值的集合
    Set uniqueValues = CreateObject("Scripting.Dictionary")
    
    ' 获取唯一值
    For Each cell In selectedRange
        If Not uniqueValues.Exists(cell.value) Then
            uniqueValues.Add cell.value, Nothing
        End If
    Next cell
    
' 创建工作表并填充数据
Dim uniqueCell As Variant
For Each uniqueCell In uniqueValues.Keys
    Dim sheetName As String
    sheetName = uniqueCell
    Set targetSheet = ThisWorkbook.Worksheets.Add()
    targetSheet.name = sheetName ' 在工作簿中添加新工作表并设置名称为单元格的值
    
    ' 复制表头
    Set headerRange = sourceSheet.Rows(1).Resize(headerRowCount) ' 获取源工作表的表头范围
    headerRange.Copy targetSheet.Cells(1, 1) ' 将表头内容复制到目标工作表的第一个单元格
    
    ' 复制对应的行数据
    For Each cell In selectedRange
        If cell.value = uniqueCell Then
            Set currentRowRange = sourceSheet.Rows(cell.Row) ' 获取源工作表中当前行的范围
            currentRowRange.Copy targetSheet.Cells(targetSheet.Cells(Rows.Count, 1).End(xlUp).Row + 1, 1) ' 将当前行内容复制到目标工作表的下一行开始的单元格
            
        ' 设置单元格外边框
              Dim lastRow As Long
               lastRow = targetSheet.Cells(targetSheet.Rows.Count, 1).End(xlUp).Row
               targetSheet.Range(targetSheet.Cells(headerRowCount + 1, 1), targetSheet.Cells(lastRow, targetSheet.Cells(1, targetSheet.Columns.Count).End(xlToLeft).Column)).Borders.LineStyle = xlContinuous
        End If
    Next cell
Next uniqueCell

    ' 循环遍历所有工作表并调整格式
    Dim ws As Worksheet
    Dim rng As Range
    
    For Each ws In ThisWorkbook.Worksheets
        ' 设置要调整的范围
        Set rng = ws.usedRange
        
        ' 调整行高为 20
        rng.Rows.RowHeight = 20
        
        ' 将垂直对齐方式设置为居中
        rng.VerticalAlignment = xlCenter
        
        ' 自动调整列宽
        rng.Columns.AutoFit
    Next ws
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    ' 显示成功消息
    MsgBox "工作表拆分和数据提取填充成功！", vbInformation, TxtTitle

    Exit Sub

ErrorHandler:
    ' 错误处理代码
    MsgBox "发生错误: " & Err.Description, vbCritical, TxtTitle

    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub
```

### 5.8 删除指定工作表

| 项目 | 内容 |
| --- | --- |
| 模块名 | `删除指定工作表` |
| 模块类别 | 标准模块 |
| 归属对象 | 按保留名单批量删除其余工作表 |
| 源码行数 | 108 行（3,020 字符） |
| 过程一览 | Sub 确认删除_Click |

```vba
Attribute VB_Name = "删除指定工作表"
Private Sub 确认删除_Click()
    On Error GoTo ErrorHandler
    
    Dim i As Integer
    Dim ws As Worksheet
    Dim sheetName As String
    Dim isDuplicate As Boolean
    
    ' 清空列表框
    ListBox1.Clear
    
    ' 加载不包含特定项和 ListBox2 中记录的工作表名称到列表框
    For Each ws In ThisWorkbook.Worksheets
        sheetName = ws.name
        If sheetName <> "工具说明" And sheetName <> "打印模板" And sheetName <> "工资表" And sheetName <> "现金日记账" And sheet.name <> "基础资料" Then
            isDuplicate = False
            
            ' 检查工作表名称是否与 ListBox2 中记录相同
            For i = 0 To ListBox2.ListCount - 1
                If ListBox2.List(i) = sheetName Then
                    isDuplicate = True
                    Exit For
                End If
            Next i
            
            ' 如果工作表名称不重复，则添加到 ListBox1
            If Not isDuplicate Then
                ListBox1.AddItem sheetName
            End If
        End If
    Next ws
    
    ' 默认全选列表框中的所有记录
    For i = 0 To ListBox1.ListCount - 1
        ListBox1.Selected(i) = True
    Next i

    ' 确认删除
    If MsgBox("确定要删除选定的工作表吗？", vbYesNo, "Excel工具") = vbYes Then
        Application.DisplayAlerts = False
        
        ' 删除选定的工作表并清除 A1 单元格内容
        For i = ListBox1.ListCount - 1 To 0 Step -1
            If ListBox1.Selected(i) Then
                Set ws = ThisWorkbook.Sheets(ListBox1.List(i))
                ws.Delete
            End If
        Next i
        
        Application.DisplayAlerts = True
    End If
    
    ' 清空列表框
    ListBox1.Clear
    
    ' 重新加载不包含特定项和 ListBox2 中记录的工作表名称到列表框
    For Each ws In ThisWorkbook.Worksheets
        sheetName = ws.name
        If sheetName <> "工具说明" And sheetName <> "打印模板" And sheetName <> "工资表" And ws.name <> "现金日记账" And sheet.name <> "基础资料" Then
            isDuplicate = False
            
            ' 检查工作表名称是否与 ListBox2 中记录相同
            For i = 0 To ListBox2.ListCount - 1
                If ListBox2.List(i) = sheetName Then
                    isDuplicate = True
                    Exit For
                End If
            Next i
            
            ' 如果工作表名称不重复，则添加到 ListBox1
            If Not isDuplicate Then
                ListBox1.AddItem sheetName
            End If
        End If
    Next ws
    
    ' 清除 A1 单元格内容
    For Each ws In ThisWorkbook.Worksheets
        If ws.Range("A1") <> "" Then
            ws.Range("A1").ClearContents
        End If
    Next ws

    Dim totalRecords1 As Long
    Dim totalRecords2 As Long
    totalRecords1 = ListBox1.ListCount
    totalRecords2 = ListBox2.ListCount
    ' 将记录总数显示在标签上
    Lab1.Caption = totalRecords1
    Lab2.Caption = totalRecords2
    
    UserForm1.RefreshData ' 调用刷新数据的过程
    
    Exit Sub
    
ErrorHandler:
    ' 错误处理代码
    MsgBox "发生错误: " & Err.Description, vbCritical, "Excel工具"
    
    ' 清空列表框
    ListBox1.Clear
    
    ' 启用警告消息的显示
    Application.DisplayAlerts = True
    
End Sub
```

### 5.9 重新计算

| 项目 | 内容 |
| --- | --- |
| 模块名 | `重新计算` |
| 模块类别 | 标准模块 |
| 归属对象 | 重算日记账余额与合计，并刷新分类汇总 |
| 源码行数 | 116 行（3,641 字符） |
| 过程一览 | Sub 现金收支登记；Sub 重新计算 |

```vba
Attribute VB_Name = "重新计算"
Sub 现金收支登记()
收支登记.Show
End Sub
'Sub 重新计算()
'    Dim ws As Worksheet
'    Dim lastRow As Long
'    Dim cashBalance As Double
'    Dim currentRow As Long
'    Dim totalIncome As Double
'    Dim totalExpenses As Double
'        ' 禁用屏幕刷新和警告消息的显示
'    Application.ScreenUpdating = False
'    Application.DisplayAlerts = False
'
'    ' 设置工作表名称为当前工作表
'
'    Dim currentSheetName As String
'    currentSheetName = ActiveSheet.name '当前工作表名称
'    Set ws = ThisWorkbook.Sheets(currentSheetName)
'
'    ' 获取最后一行的行号
'    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
'
'    ' 从第6行开始遍历数据区域
'    For currentRow = 6 To lastRow
'        ' 计算现金余额
'        cashBalance = CDbl(ws.Cells(currentRow - 1, 7).value) + CDbl(ws.Cells(currentRow, 5).value) - CDbl(ws.Cells(currentRow, 6).value)
'        ws.Cells(currentRow, 7).value = cashBalance
'    Next currentRow
'
'    ' 汇总收入金额和支出金额
'    totalIncome = Application.WorksheetFunction.Sum(ws.Range("E6:E" & lastRow))
'    totalExpenses = Application.WorksheetFunction.Sum(ws.Range("F6:F" & lastRow))
'
'    ' 将汇总结果填入指定单元格
'    ws.Range("E3").value = totalIncome
'    ws.Range("F3").value = totalExpenses
'    ws.Range("G3").value = totalIncome - totalExpenses + ws.Range("G5").value
'
'
'    ' 重新填充序号（A列）
'    For currentRow = 5 To lastRow
'      ws.Cells(currentRow, 1).value = currentRow - 4
'    Next currentRow
'
'    Call 提取收支类别.提取收支类别
'    Call 分类汇总收支金额.分类汇总收支金额
'        ' 禁用屏幕刷新和警告消息的显示
'    Application.ScreenUpdating = True
'    Application.DisplayAlerts = True
'
'MsgBox "重新计算检验成功！", vbInformation, TxtTitle
'End Sub
'
'
Sub 重新计算()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim cashBalance As Double
    Dim currentRow As Long
    Dim totalIncome As Double
    Dim totalExpenses As Double
    ' 禁用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' 设置工作表名称为当前工作表
    Dim currentSheetName As String
    currentSheetName = ActiveSheet.name '当前工作表名称
    
    ' 检查当前工作表名称是否包含"现金"或"银行"
    If InStr(1, currentSheetName, "现金") > 0 Or InStr(1, currentSheetName, "银行") > 0 Then
        ' 获取当前工作表对象
        Set ws = ThisWorkbook.Sheets(currentSheetName)
        
        ' 获取最后一行的行号
        lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        
        ' 从第6行开始遍历数据区域
        For currentRow = 6 To lastRow
            ' 计算现金余额
            cashBalance = CDbl(ws.Cells(currentRow - 1, 7).value) + CDbl(ws.Cells(currentRow, 5).value) - CDbl(ws.Cells(currentRow, 6).value)
            ws.Cells(currentRow, 7).value = cashBalance
        Next currentRow
        
        ' 汇总收入金额和支出金额
        totalIncome = Application.WorksheetFunction.Sum(ws.Range("E6:E" & lastRow))
        totalExpenses = Application.WorksheetFunction.Sum(ws.Range("F6:F" & lastRow))
        
        ' 将汇总结果填入指定单元格
        ws.Range("E3").value = totalIncome
        ws.Range("F3").value = totalExpenses
        ws.Range("G3").value = totalIncome - totalExpenses + ws.Range("G5").value
        
        ' 重新填充序号（A列）
        For currentRow = 5 To lastRow
            ws.Cells(currentRow, 1).value = currentRow - 4
        Next currentRow
        
        ' 调用其他子过程
        Call 提取收支类别.提取收支类别
        Call 分类汇总收支金额.分类汇总收支金额
        
        ' 显示消息框
        MsgBox "重新计算检验成功！", vbInformation, "提示"
        Else
        MsgBox "[" & currentSheetName & "]表不是“现金”、“银行存款”表，不能进行重新计算！", vbCritical, TxtTitle
        Exit Sub
    End If
    
    ' 启用屏幕刷新和警告消息的显示
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub
```

### 5.10 激活工作表

| 项目 | 内容 |
| --- | --- |
| 模块名 | `激活工作表` |
| 模块类别 | 标准模块 |
| 归属对象 | 显示并激活被隐藏的「基础资料」 |
| 源码行数 | 21 行（323 字符） |

```vba
Attribute VB_Name = "激活工作表"
''Excel激活被隐藏的“基础资料”工作表
'Sub ActivateHiddenSheet()
'
'    Dim ws As Worksheet
'
'    For Each ws In Worksheets
'
'        If ws.name = "基础资料" Then
'
'            ws.Visible = True
'
'            ws.Activate
'
'            Exit For
'
'        End If
'
'    Next ws
'
'End Sub
```

### 5.11 隐藏工作表

| 项目 | 内容 |
| --- | --- |
| 模块名 | `隐藏工作表` |
| 模块类别 | 标准模块 |
| 归属对象 | 非当前表时隐藏「基础资料」 |
| 源码行数 | 21 行（364 字符） |

```vba
Attribute VB_Name = "隐藏工作表"
''当“基础资料”Excel工作表不为当前工作表时，便将其隐藏
'Sub HideSheetWhenNotActive()
'
'    Dim ws As Worksheet
'
'    For Each ws In Worksheets
'
'        If ws.name = "基础资料" Then
'
'            If ws.Index <> ActiveSheet.Index Then
'
'                ws.Visible = False
'
'            End If
'
'        End If
'
'    Next ws
'
'End Sub
```

### 5.12 分类汇总收支金额

| 项目 | 内容 |
| --- | --- |
| 模块名 | `分类汇总收支金额` |
| 模块类别 | 标准模块 |
| 归属对象 | 按收支类别汇总收入与支出 |
| 源码行数 | 174 行（5,383 字符） |
| 过程一览 | Sub 分类汇总收支金额；Sub 分类汇总收支金额1 |

```vba
Attribute VB_Name = "分类汇总收支金额"
Sub 分类汇总收支金额()
    Dim categoryRange As Range
    Dim incomeRange As Range
    Dim expenseRange As Range
    Dim ws As Worksheet
    Dim lastRow As Long
    
    ' 设置工作表名称为"现金日记账"
'    Set ws = ThisWorkbook.Sheets("现金-张三")
Dim currentSheetName As String
currentSheetName = ActiveSheet.name '当前工作表名称

        Set ws = ThisWorkbook.Sheets(currentSheetName)

    ' 获取数据范围
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Set categoryRange = ws.Range("C6:C" & lastRow)
    Set incomeRange = ws.Range("E6:E" & lastRow)
    Set expenseRange = ws.Range("F6:F" & lastRow)
    
    ' 清空J列和K列的数据
    ws.Range("J5:K" & lastRow).ClearContents
    
    ' 创建字典来存储收入金额和支出金额的汇总
    Dim incomeSummary As Object
    Dim expenseSummary As Object
    Set incomeSummary = CreateObject("Scripting.Dictionary")
    Set expenseSummary = CreateObject("Scripting.Dictionary")
    
    ' 循环遍历收支类别并汇总金额
    Dim i As Long
    For i = 6 To lastRow
        Dim category As String
        category = ws.Cells(i, "C").value
        
        If Not IsEmpty(category) Then
            If incomeSummary.Exists(category) Then
                incomeSummary(category) = incomeSummary(category) + incomeRange.Cells(i - 5, 1).value
            Else
                incomeSummary.Add category, incomeRange.Cells(i - 5, 1).value
            End If
            
            If expenseSummary.Exists(category) Then
                expenseSummary(category) = expenseSummary(category) + expenseRange.Cells(i - 5, 1).value
            Else
                expenseSummary.Add category, expenseRange.Cells(i - 5, 1).value
            End If
        End If
    Next i
    
    ' 将汇总结果填入J列和K列对应的匹配单元格
    For i = 5 To lastRow
        category = ws.Cells(i, "I").value
        
        If Not IsEmpty(category) Then
            If incomeSummary.Exists(category) Then
                ws.Cells(i, "J").value = incomeSummary(category)
            End If
            
            If expenseSummary.Exists(category) Then
                ws.Cells(i, "K").value = expenseSummary(category)
            End If
        End If
    Next i
    
    ' 汇总J列和K列的值，并将结果填入J3和K3单元格
    Dim sumIncome As Double
    Dim sumExpense As Double
    sumIncome = Application.WorksheetFunction.Sum(ws.Range("J5:J" & lastRow))
    sumExpense = Application.WorksheetFunction.Sum(ws.Range("K5:K" & lastRow))
    ws.Range("J3").value = sumIncome
    ws.Range("K3").value = sumExpense
    
    ' 添加边框线
    Dim dataRange As Range
    
    ' 设置工作表名称为"现金日记账"
    ' Set ws = ThisWorkbook.Sheets("现金日记账")
    
    ' 获取数据范围（从I5至K列的非空单元格的末行）
    lastRow = ws.Cells(ws.Rows.Count, "I").End(xlUp).Row
    Set dataRange = ws.Range("I5:K" & lastRow)
    
    ' 添加边框线
    With dataRange.Borders
        .LineStyle = xlContinuous
        .Color = RGB(0, 0, 0)
        .Weight = xlThin
    End With
End Sub



Sub 分类汇总收支金额1()
    Dim categoryRange As Range
    Dim incomeRange As Range
    Dim expenseRange As Range
    Dim ws As Worksheet
    Dim lastRow As Long
    
    ' 设置工作表名称为"现金日记账"
    Set ws = ThisWorkbook.Sheets("现金日记账")

    ' 获取数据范围
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    Set categoryRange = ws.Range("C6:C" & lastRow)
    Set incomeRange = ws.Range("E6:E" & lastRow)
    Set expenseRange = ws.Range("F6:F" & lastRow)
    
    ' 清空J列和K列的数据
    ws.Range("J5:K" & lastRow).ClearContents
    
    ' 创建字典来存储收入金额和支出金额的汇总
    Dim incomeSummary As Object
    Dim expenseSummary As Object
    Set incomeSummary = CreateObject("Scripting.Dictionary")
    Set expenseSummary = CreateObject("Scripting.Dictionary")
    
    ' 循环遍历收支类别并汇总金额
    Dim i As Long
    For i = 6 To lastRow
        Dim category As String
        category = ws.Cells(i, "C").value
        
        If Not IsEmpty(category) Then
            If incomeSummary.Exists(category) Then
                incomeSummary(category) = incomeSummary(category) + incomeRange.Cells(i - 5, 1).value
            Else
                incomeSummary.Add category, incomeRange.Cells(i - 5, 1).value
            End If
            
            If expenseSummary.Exists(category) Then
                expenseSummary(category) = expenseSummary(category) + expenseRange.Cells(i - 5, 1).value
            Else
                expenseSummary.Add category, expenseRange.Cells(i - 5, 1).value
            End If
        End If
    Next i
    
    ' 将汇总结果填入J列和K列对应的匹配单元格
    For i = 5 To lastRow
        category = ws.Cells(i, "I").value
        
        If Not IsEmpty(category) Then
            If incomeSummary.Exists(category) Then
                ws.Cells(i, "J").value = incomeSummary(category)
            End If
            
            If expenseSummary.Exists(category) Then
                ws.Cells(i, "K").value = expenseSummary(category)
            End If
        End If
    Next i
    
  '添加边框线
    Dim dataRange As Range
    
    ' 设置工作表名称为"现金日记账"
'    Set ws = ThisWorkbook.Sheets("现金日记账")
    
    ' 获取数据范围（从I5至K列的非空单元格的末行）
    lastRow = ws.Cells(ws.Rows.Count, "I").End(xlUp).Row
    Set dataRange = ws.Range("I5:K" & lastRow)
    
    ' 添加边框线
    With dataRange.Borders
        .LineStyle = xlContinuous
        .Color = RGB(0, 0, 0)
        .Weight = xlThin
    End With
End Sub
```

### 5.13 模块1

| 项目 | 内容 |
| --- | --- |
| 模块名 | `模块1` |
| 模块类别 | 标准模块 |
| 归属对象 | 收支登记的早期版本实现 |
| 源码行数 | 86 行（2,615 字符） |
| 过程一览 | Sub Cmd确定添加_Click |

```vba
Attribute VB_Name = "模块1"
Private Sub Cmd确定添加_Click()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim cashBalance As Double
    Dim formulaD3 As String
    Dim formulaE3 As String
    Dim formulaF3 As String
    Dim formulaF4 As Variant
    
    If IsEmpty(txt摘要.value) Or IsEmpty(cmb类别.value) Or (CDbl(txt收入金额.value) = 0 And CDbl(txt支出金额.value) = 0) Then
        MsgBox "请输入类别、摘要和收支金额！", vbCritical, TxtTitle
        txt摘要.SetFocus
        Exit Sub
    End If
    
    ' 设置工作表名称为"现金日记账"
    Set ws = ThisWorkbook.Sheets("现金日记账")
    
    ' 获取最后一行的行号
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' 在最后一行的下一行插入新数据
    formulaF4 = "=F" & lastRow
    ws.Cells(lastRow + 1, 1).value = ws.Evaluate(formulaF4)
    ws.Cells(lastRow + 1, 2).value = txt日期.value
    ws.Cells(lastRow + 1, 3).value = cmb类别.value
    ws.Cells(lastRow + 1, 4).value = txt摘要.value
    ws.Cells(lastRow + 1, 5).value = CDbl(txt收入金额.value)
    ws.Cells(lastRow + 1, 6).value = CDbl(txt支出金额.value)
    
    ' 计算现金余额
    cashBalance = ws.Cells(lastRow, 7).value + CDbl(txt收入金额.value) - CDbl(txt支出金额.value)
    ws.Cells(lastRow + 1, 7).value = cashBalance
    
    ' 更新合计行的值
    formulaD3 = "=SUM(E5:E" & lastRow + 1 & ")"
    formulaE3 = "=SUM(F5:F" & lastRow + 1 & ")"
    formulaF3 = "=G" & lastRow + 1
    
    ws.Range("E3").value = ws.Evaluate(formulaD3)
    ws.Range("F3").value = ws.Evaluate(formulaE3)
    ws.Range("G3").value = ws.Evaluate(formulaF3)
    
    ' 汇总收入金额和支出金额到K列对应单元格
    Dim category As String
    Dim i As Long
    
    category = cmb类别.value
    
    ' 查找对应类别的行号
    For i = 4 To lastRow
        If ws.Cells(i, 9).value = category Then
            Exit For
        End If
    Next i
    
    ' 汇总收入金额到K列对应单元格
    formulaF4 = "=SUMIF(I5:I" & lastRow & ", """ & category & """, E5:E" & lastRow & ")"
    ws.Cells(i, 11).value = ws.Evaluate(formulaF4)
    
    ' 汇总支出金额到K列对应单元格
    formulaF4 = "=SUMIF(I5:I" & lastRow & ", """ & category & """, F5:F" & lastRow & ")"
    ws.Cells(i, 11).Offset(0, 1).value = ws.Evaluate(formulaF4)
    
    ' 清空文本框的值
    txt日期.value = Format(Now, "yyyy-mm-dd")
    cmb类别.value = ""
    txt摘要.value = ""
    txt收入金额.value = 0
    txt支出金额.value = 0
    
    ' 获取现金日记账表格的最末行
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' 添加边框线
    With ws.Range("A" & lastRow & ":G" & lastRow).Borders
        .LineStyle = xlContinuous
        .Color = RGB(0, 0, 0)  ' 设置边框颜色为黑色
        .Weight = xlThin  ' 设置边框线宽度为细
    End With
    
    ' 焦点返回到日期文本框
    txt日期.SetFocus
End Sub
```

### 5.14 备份工作簿

| 项目 | 内容 |
| --- | --- |
| 模块名 | `备份工作簿` |
| 模块类别 | 标准模块 |
| 归属对象 | 带时间戳备份当前工作簿 |
| 源码行数 | 20 行（512 字符） |
| 过程一览 | Sub 备份工作簿 |

```vba
Attribute VB_Name = "备份工作簿"
Sub 备份工作簿()
    Dim destinationPath As String
    
    ' 设置目标文件路径为备份文件的路径和名称
    ' 例如，将备份文件保存在同一目录下，文件名在原文件名后加上时间戳
    destinationPath = ThisWorkbook.Path & "\" & Format(Now, "yyyymmdd_hhmmss") & "_" & ThisWorkbook.name
    
    ' 使用SaveAs方法保存副本
    ThisWorkbook.SaveAs destinationPath
    
    ' 显示备份完成的消息
    MsgBox "工作簿已备份至：" & destinationPath, vbInformation
    
        ' 打开文件夹
    Shell "explorer.exe """ & ThisWorkbook.Path & """", vbNormalFocus

End Sub
```

## 附录 A　工作表代码名对照

工作表文档模块在 VBA 工程中以代码名（CodeName）标识，与工作簿中显示的工作表名并非一一同名，调试与定位事件代码时需要按此对照。

| 工作表名 | 代码名 | 模块类别 | 行数 |
| --- | --- | --- | ---: |
| 基础资料 | `Sheet6` | 类模块（工作表文档模块） | 8 |
| 工具说明 | `Sheet230` | 类模块（工作表文档模块） | 32 |
| 工资条 | `Sheet3` | 类模块（工作表文档模块） | 8 |
| 工资表 | `Sheet2` | 类模块（工作表文档模块） | 8 |
| 打印模板 | `Sheet154` | 类模块（工作表文档模块） | 11 |
| 现金-张三 | `Sheet5` | 类模块（工作表文档模块） | 41 |
| 目录 | `Sheet1` | 类模块（工作表文档模块） | 8 |
| 银行-建行-张明-1234 | `Sheet7` | 类模块（工作表文档模块） | 35 |

## 附录 B　用户窗体设计器头快照（2023-08-21 导出）

以下内容取自工作区 `BAS/` 目录中 2023-08-21 的导出快照，用于呈现各窗体的标题与基本尺寸；窗体控件的完整布局保存在二进制设计器流（`.frx`）中，不属于代码，故本附录仅作参照，不参与源码转录。

**DelSheets.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} DelSheets 
   Caption         =   "删除指定工作表_列表选择"
   ClientHeight    =   4065
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5010
   OleObjectBlob   =   "DelSheets.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '所有者中心
End
```

**UserForm1.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "主控台"
   ClientHeight    =   5295
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8565.001
   OleObjectBlob   =   "UserForm1.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '所有者中心
End
```

**UserForm2.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm2 
   Caption         =   "输入值"
   ClientHeight    =   2175
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "UserForm2.frx":0000
   StartUpPosition =   1  '所有者中心
End
```

**UserForm3.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm3 
   Caption         =   "系统管理"
   ClientHeight    =   3300
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6075
   OleObjectBlob   =   "UserForm3.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '所有者中心
End
```

**UserForm4.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm4 
   Caption         =   "输入密码验证"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "UserForm4.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '所有者中心
End
```

**UserForm5.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm5 
   Caption         =   "工资表和工资条"
   ClientHeight    =   6705
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13605
   OleObjectBlob   =   "UserForm5.frx":0000
   StartUpPosition =   1  '所有者中心
End
```

**列表选择值_标准.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 列表选择值_标准 
   Caption         =   "列表选择框"
   ClientHeight    =   3165
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9450.001
   OleObjectBlob   =   "列表选择值_标准.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '所有者中心
End
```

**复合框演示1.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 复合框演示1 
   Caption         =   "复合框演示1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7590
   OleObjectBlob   =   "复合框演示1.frx":0000
   StartUpPosition =   1  '所有者中心
End
```

**复合框演示2.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 复合框演示2 
   Caption         =   "UserForm6"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7590
   OleObjectBlob   =   "复合框演示2.frx":0000
   StartUpPosition =   1  '所有者中心
End
```

**收支登记.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 收支登记 
   Caption         =   "收支登记"
   ClientHeight    =   5340
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7950
   OleObjectBlob   =   "收支登记.frx":0000
   StartUpPosition =   1  '所有者中心
End
```

**标题字段列表.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 标题字段列表 
   Caption         =   "工作表标题字段列表"
   ClientHeight    =   3420
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6285
   OleObjectBlob   =   "标题字段列表.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '所有者中心
End
```

**选择字段建立工作表.bas**

```text
VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 选择字段建立工作表 
   Caption         =   "选择字段建立工作表"
   ClientHeight    =   4545
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7905
   OleObjectBlob   =   "选择字段建立工作表.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  '所有者中心
End
```

## 附录 C　与历史导出快照的校验结果

以 `BAS/` 目录 2023-08-21 的导出为独立参照，逐模块比对（忽略导出器附加的 `Attribute` 行与窗体设计器头）：

| 比对结果 | 模块数 | 说明 |
| --- | ---: | --- |
| 逐行完全一致 | 26 | 覆盖 `BAS/` 中的全部模块，代码与注释均无差异 |
| 存在差异 | 0 | — |
| 历史快照未包含 | 9 | `ThisWorkbook` 与 8 个工作表文档模块，已在本文件第三节完整收录 |

结论：本次提取在工程代码页下还原出的源码，与独立导出快照完全吻合，可判定为完整且未改写。
