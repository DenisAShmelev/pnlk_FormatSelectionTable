# pnlk_FormatSelectionTable
Форматирование таблицы в Word





1)<img width="974" height="1205" alt="изображение" src="https://github.com/user-attachments/assets/230570ba-26e8-435d-93f8-1237396c3b21" />
 
2)<img width="974" height="162" alt="изображение" src="https://github.com/user-attachments/assets/ab680276-a1db-46ce-af25-a5ab2fae54ec" />
 
3)<img width="974" height="380" alt="изображение" src="https://github.com/user-attachments/assets/b1e062bb-1f42-4b47-a50b-c6216cd21ad1" />
 
4)<img width="974" height="534" alt="изображение" src="https://github.com/user-attachments/assets/713f9343-6e5c-4c4e-888d-f645d687f14d" />
 
5)<img width="974" height="130" alt="изображение" src="https://github.com/user-attachments/assets/fa0fac4e-30d9-433a-ad1e-c6d18cb78342" />
 
6)<img width="974" height="703" alt="изображение" src="https://github.com/user-attachments/assets/1f357715-06eb-4c24-99c7-883abfdf0f84" />
 
7)<img width="974" height="703" alt="изображение" src="https://github.com/user-attachments/assets/a8830c5d-d03a-44f4-a043-1f01e58fd321" />
 
8)<img width="974" height="152" alt="изображение" src="https://github.com/user-attachments/assets/bd2a0047-f50c-4092-aae9-e8a0f912d960" />

 


# В документе уже должен быть стиль «РПЗ_Таблица»


```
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

```


