# pnlk_FormatSelectionTable
Форматирование таблицы в Word

1)
 
2)
 
3)
 
4)
 
5)
 
6)
 
7)
 
8)
 


В документе уже должен быть стиль «РПЗ_Таблица»

Attribute VB_Name = "NewMacros"

Sub pnlk_FormatSelectionTable()

    ' Включаем перехват ошибок
    On Error GoTo ErrHandler
    
    ' Проверяем, находится ли выделение/курсор внутри таблицы
    If Selection.Information(wdWithInTable) Then



	' Для форматирования одной выделенной таблицы
    Selection.Tables(1).AutoFitBehavior (wdAutoFitContent)
    Selection.Tables(1).AutoFitBehavior (wdAutoFitContent)

    Selection.Tables(1).Rows.Alignment = wdAlignRowCenter               ' Выравнивает таблицу по центру
    Selection.Tables(1).PreferredWidthType = wdPreferredWidthPoints     ' Переключает на ширину в точках
    Selection.Tables(1).PreferredWidth = CentimetersToPoints(18.5)      ' Устанавливает ширину табилцы равную 18,5 сантиметрам
    Selection.Style = ActiveDocument.Styles("РПЗ_Таблица")              ' Применяет к Выделенной таблице стиль таблиц "РПЗ_Таблица" из документа
    Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter       ' Устанавливает вертикальное выравнивание текста в ячейках таблицы
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter        ' Устанавливает горизонтальное выравнивание текста в ячейках таблицы

    Selection.Tables(1).TopPadding = CentimetersToPoints(0)             ' Убираем отступ сверху в ячейках
    Selection.Tables(1).BottomPadding = CentimetersToPoints(0)          ' Убираем отступ снизу в ячейках
    Selection.Tables(1).LeftPadding = CentimetersToPoints(0)            ' Убираем отступ слева в ячейках
    Selection.Tables(1).RightPadding = CentimetersToPoints(0)           ' Убираем отступ справа в ячейках
    Selection.Rows.HeightRule = wdRowHeightAtLeast
    Selection.Rows.Height = CentimetersToPoints(0.3)
    
    
    With Selection.Tables(1)
        With .Borders(wdBorderLeft)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderRight)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderTop)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderBottom)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderHorizontal)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth075pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderVertical)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        .Borders(wdBorderDiagonalDown).LineStyle = wdLineStyleNone
        .Borders(wdBorderDiagonalUp).LineStyle = wdLineStyleNone
        .Borders.Shadow = False
    End With
    With Options
        .DefaultBorderLineStyle = wdLineStyleSingle
        .DefaultBorderLineWidth = wdLineWidth075pt
        .DefaultBorderColor = wdColorAutomatic
    End With
    With Selection.Cells
        With .Borders(wdBorderLeft)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderRight)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderTop)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderBottom)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        With .Borders(wdBorderVertical)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorAutomatic
        End With
        .Borders(wdBorderDiagonalDown).LineStyle = wdLineStyleNone
        .Borders(wdBorderDiagonalUp).LineStyle = wdLineStyleNone
        .Borders.Shadow = False
    End With
    With Options
        .DefaultBorderLineStyle = wdLineStyleSingle
        .DefaultBorderLineWidth = wdLineWidth075pt
        .DefaultBorderColor = wdColorAutomatic
    End With
 


    
    ' Обращаемся к первой строке текущей таблицы и делаем обводку нижней линии ячеек первой строки жирной
    Selection.Tables(1).Rows(1).Borders(wdBorderBottom).LineWidth = wdLineWidth150pt
    Selection.Tables(1).Rows(1).Borders(wdBorderBottom).LineStyle = wdLineStyleSingle
    Selection.Tables(1).Rows(1).Borders(wdBorderBottom).Color = wdColorAutomatic

    ' Устанавливаем первую строку как повторяющийся заголовок
    Selection.Tables(1).Rows(1).HeadingFormat = True

	' Убираем автоподбор по содержимому для таблицы
	Selection.Tables(1).AllowAutoFit = False


    Else
        ' Если курсор не в таблице, выдаем предупреждение
        MsgBox "Пожалуйста, установите курсор внутрь таблицы или выделите её.", vbExclamation, "Ошибка"
    End If
    
    ' Выход из процедуры при успешном выполнении
    Exit Sub
    
	' Блок обработки непредвиденных ошибок
ErrHandler:
    MsgBox "Произошла ошибка:" & vbCrLf & _
           "Номер: " & Err.Number & vbCrLf & _
           "Описание: " & Err.Description, _
           vbCritical, "Ошибка выполнения макроса"

 

    
End Sub


