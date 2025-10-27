Attribute VB_Name = "Módulo5"
Sub Input_Rev3()
Attribute Input_Rev3.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Input_Rev3 Macro
'

'
    Sheets("Pegar Ordenes").Select
    Columns("B:B").Select
    Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    Range("B1").Select
    ActiveCell.FormulaR1C1 = "TAG"
    Range("B2").Select
    ActiveCell.FormulaR1C1 = _
        "=XLOOKUP(RC[-1],'Pegar Ordenes-Equipos'!R2C1:R1896C1,'Pegar Ordenes-Equipos'!R2C2:R1896C2)"
    Range("B2").Select
    Selection.AutoFill Destination:=Range("B2", Range("B2").End(xlDown)) 'aporte JP
    Range("B2:B3384").Select
    Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Selection.AutoFilter
    Range("G4").Select
    ActiveSheet.Range("$A$1:$V$3384").AutoFilter Field:=7, Criteria1:= _
        "<>*NOTI*", Operator:=xlAnd
    Rows("2:2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Delete Shift:=xlUp
    ActiveSheet.Range("$A$1:$V$2896").AutoFilter Field:=7
    Range("D5").Select
    Sheets("MENÚ").Select
    Range("G15").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 5296274
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
End Sub
Sub Desarrollo_Rev3()
Attribute Desarrollo_Rev3.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Desarrollo_Rev3 Macro
'

'
    Sheets("SAP").Select
    Range("A2:D2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("E3").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("F2:I2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("N3:O3").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("P2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("A2").Select
    Sheets("Pegar Ordenes").Select
    Range("C1048549").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Range("C2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Sheets("SAP").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Sheets("Pegar Ordenes").Select
    Range("E1048566").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Range("D2:E2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("SAP").Select
    Range("B2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Sheets("Pegar Ordenes").Select
    Range("G1048566").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Range("B2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("SAP").Select
    Range("D2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Sheets("Pegar Ordenes").Select
    Selection.End(xlUp).Select
    Range("C1").Select
    Selection.End(xlToRight).Select
    Range("R2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("SAP").Select
    Range("F2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("P2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Sheets("Pegar Ordenes").Select
    Range("I1048567").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Range("J2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("SAP").Select
    Range("G2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Sheets("Pegar Ordenes").Select
    Selection.End(xlUp).Select
    Range("S2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("SAP").Select
    Range("H2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Sheets("Pegar Ordenes").Select
    Range("I1048568").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Range("O2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Sheets("Pegar Ordenes").Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("SAP").Select
    Range("I2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("E2").Select
    Application.CutCopyMode = False
    Selection.AutoFill Destination:=Range("Tabla3[[TAG clean ]]")
    Range("Tabla3[[TAG clean ]]").Select
    Range("N2").Select
    Selection.AutoFill Destination:=Range("Tabla4[Indicador ABC num]")
    Range("Tabla4[Indicador ABC num]").Select
    Range("O2").Select
    Selection.AutoFill Destination:=Range("Tabla4[Indisponibilidad]")
    Range("Tabla4[Indisponibilidad]").Select
    Range("N15").Select
    Sheets("Tabla dinamica indsp").Select
    Range("F1048568").Select
    Selection.End(xlUp).Select
    Range("C10").Select
    ActiveSheet.PivotTables("TablaDinámica3").PivotCache.Refresh
    Range("B3:B4").Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Sheets("Copypaste tabla dinamica indsp").Select
    Range("B3").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Sheets("Tabla dinamica indsp").Select
    Range("C3").Select
    Range(Selection, Selection.End(xlDown)).Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("Copypaste tabla dinamica indsp").Select
    Range("D3").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("C3").Select
    Application.CutCopyMode = False
    Selection.AutoFill Destination:=Range("Tabla7[Tag clean]")
    Range("Tabla7[Tag clean]").Select
    Range("H19").Select
    Sheets("SAP Tabla Dinamica").Select
    ActiveWindow.SmallScroll Down:=-48
    Range("D27").Select
    ActiveSheet.PivotTables("TablaDinámica6").PivotCache.Refresh
    ActiveSheet.PivotTables("TablaDinámica6").PivotCache.Refresh
    Sheets("MENÚ").Select
    Range("G33").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 5296274
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
End Sub
Sub CopyPaste_Rev3()
Attribute CopyPaste_Rev3.VB_ProcData.VB_Invoke_Func = " \n14"
'
' CopyPaste_Rev3 Macro
'

'
    Sheets("2 (4)").Select
    Range("A4:F4").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("G5:S5").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("A4").Select
    Sheets("SAP Tabla Dinamica").Select
    Range("B5:G5").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Sheets("2 (4)").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    ActiveWindow.SmallScroll Down:=0
    Range("G4").Select
    Application.CutCopyMode = False
    Selection.AutoFill Destination:=Range("Tabla18[Costos de mantenimiento]")
    Range("Tabla18[Costos de mantenimiento]").Select
    Range("E20").Select
    Selection.End(xlDown).Select
    Rows("1181:1194").Select
    Selection.Delete Shift:=xlUp
    Range("E1179").Select
    ActiveWindow.SmallScroll Down:=-15
    Range("H4").Select
    Selection.AutoFill Destination:=Range("Tabla18[ACA2]")
    Range("Tabla18[ACA2]").Select
    Selection.End(xlDown).Select
    Range("H1182").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Range("Tabla18[[#Headers],[Frecuencia de Fallas3]]").Select
    ActiveWindow.SmallScroll Down:=-2
    Range("I4").Select
    Selection.AutoFill Destination:=Range("Tabla18[Frecuencia de Fallas3]")
    Range("Tabla18[Frecuencia de Fallas3]").Select
    Range("J4").Select
    Selection.AutoFill Destination:=Range("Tabla18[HH4]")
    Range("Tabla18[HH4]").Select
    Range("K4").Select
    Selection.AutoFill Destination:=Range("Tabla18[Indisponibilidad5]")
    Range("Tabla18[Indisponibilidad5]").Select
    ActiveWindow.ScrollColumn = 2
    ActiveWindow.ScrollColumn = 3
    ActiveWindow.ScrollColumn = 4
    ActiveWindow.ScrollColumn = 5
    ActiveWindow.ScrollColumn = 6
    ActiveWindow.ScrollColumn = 7
    ActiveWindow.ScrollColumn = 8
    ActiveWindow.ScrollColumn = 9
    ActiveWindow.ScrollColumn = 8
    ActiveWindow.ScrollColumn = 7
    ActiveWindow.ScrollColumn = 6
    ActiveWindow.ScrollColumn = 5
    Range("L4").Select
    Selection.AutoFill Destination:=Range("Tabla18[Costos de Mantenimiento6]")
    Range("Tabla18[Costos de Mantenimiento6]").Select
    Range("M4").Select
    Selection.AutoFill Destination:=Range("Tabla18[ACA7]")
    Range("Tabla18[ACA7]").Select
    Range("N4").Select
    Selection.AutoFill Destination:=Range("Tabla18[Frecuencia de Fallas8]")
    Range("Tabla18[Frecuencia de Fallas8]").Select
    Range("O4").Select
    Selection.AutoFill Destination:=Range("Tabla18[HH9]")
    Range("Tabla18[HH9]").Select
    Range("P4").Select
    Selection.AutoFill Destination:=Range("Tabla18[Indisponibilidad10]")
    Range("Tabla18[Indisponibilidad10]").Select
    Range("Q4").Select
    Selection.AutoFill Destination:=Range("Tabla18[Peso parcial]")
    Range("Tabla18[Peso parcial]").Select
    Range("R4").Select
    Selection.AutoFill Destination:=Range("Tabla18[Suma peso por equipo]")
    Range("Tabla18[Suma peso por equipo]").Select
    Range("S4").Select
    ActiveWindow.ScrollColumn = 6
    ActiveWindow.ScrollColumn = 7
    ActiveWindow.ScrollColumn = 13
    ActiveWindow.ScrollColumn = 15
    ActiveWindow.ScrollColumn = 16
    Selection.AutoFill Destination:=Range( _
        "Tabla18[Identifica Equipo Con suma total]")
    Range("Tabla18[Identifica Equipo Con suma total]").Select
    ActiveWindow.ScrollColumn = 15
    ActiveWindow.ScrollColumn = 13
    ActiveWindow.ScrollColumn = 12
    ActiveWindow.ScrollColumn = 11
    ActiveWindow.ScrollColumn = 10
    ActiveWindow.ScrollColumn = 9
    ActiveWindow.ScrollColumn = 8
    ActiveWindow.ScrollColumn = 7
    ActiveWindow.ScrollColumn = 6
    ActiveWindow.ScrollColumn = 5
    ActiveWindow.ScrollColumn = 4
    ActiveWindow.ScrollColumn = 3
    ActiveWindow.ScrollColumn = 2
    ActiveWindow.ScrollColumn = 1
    Sheets("3 (4)").Select
    Range("D4:V4").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("D5").Select
    Sheets("2 (4)").Select
    Range("A4:S4").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.Copy
    Sheets("3 (4)").Select
    Range("D4").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    ActiveWindow.SmallScroll Down:=33
    ActiveWindow.ScrollRow = 33
    ActiveWindow.ScrollRow = 35
    ActiveWindow.ScrollRow = 38
    ActiveWindow.ScrollRow = 39
    ActiveWindow.ScrollRow = 41
    ActiveWindow.ScrollRow = 44
    ActiveWindow.ScrollRow = 46
    ActiveWindow.ScrollRow = 49
    ActiveWindow.ScrollRow = 52
    ActiveWindow.ScrollRow = 57
    ActiveWindow.ScrollRow = 59
    ActiveWindow.ScrollRow = 61
    ActiveWindow.ScrollRow = 65
    ActiveWindow.ScrollRow = 67
    ActiveWindow.ScrollRow = 70
    ActiveWindow.ScrollRow = 72
    ActiveWindow.ScrollRow = 75
    ActiveWindow.ScrollRow = 77
    ActiveWindow.ScrollRow = 78
    ActiveWindow.ScrollRow = 80
    ActiveWindow.ScrollRow = 83
    ActiveWindow.ScrollRow = 85
    ActiveWindow.ScrollRow = 90
    ActiveWindow.ScrollRow = 93
    ActiveWindow.ScrollRow = 96
    ActiveWindow.ScrollRow = 98
    ActiveWindow.ScrollRow = 100
    ActiveWindow.ScrollRow = 103
    ActiveWindow.ScrollRow = 104
    ActiveWindow.ScrollRow = 106
    ActiveWindow.ScrollRow = 108
    ActiveWindow.ScrollRow = 109
    ActiveWindow.ScrollRow = 113
    ActiveWindow.ScrollRow = 116
    ActiveWindow.ScrollRow = 117
    ActiveWindow.ScrollRow = 119
    ActiveWindow.ScrollRow = 121
    ActiveWindow.ScrollRow = 122
    ActiveWindow.ScrollRow = 124
    ActiveWindow.ScrollRow = 126
    ActiveWindow.ScrollRow = 127
    ActiveWindow.ScrollRow = 129
    ActiveWindow.ScrollRow = 130
    ActiveWindow.ScrollRow = 134
    ActiveWindow.ScrollRow = 135
    ActiveWindow.ScrollRow = 139
    ActiveWindow.ScrollRow = 142
    ActiveWindow.ScrollRow = 145
    ActiveWindow.ScrollRow = 147
    ActiveWindow.ScrollRow = 148
    ActiveWindow.ScrollRow = 150
    ActiveWindow.ScrollRow = 152
    ActiveWindow.ScrollRow = 153
    ActiveWindow.ScrollRow = 156
    ActiveWindow.ScrollRow = 158
    ActiveWindow.ScrollRow = 161
    ActiveWindow.ScrollRow = 163
    ActiveWindow.ScrollRow = 166
    ActiveWindow.ScrollRow = 168
    ActiveWindow.ScrollRow = 169
    ActiveWindow.ScrollRow = 171
    ActiveWindow.ScrollRow = 174
    ActiveWindow.ScrollRow = 176
    ActiveWindow.ScrollRow = 179
    ActiveWindow.ScrollRow = 181
    ActiveWindow.ScrollRow = 184
    ActiveWindow.ScrollRow = 187
    ActiveWindow.ScrollRow = 189
    ActiveWindow.ScrollRow = 190
    ActiveWindow.ScrollRow = 192
    ActiveWindow.ScrollRow = 194
    ActiveWindow.ScrollRow = 200
    ActiveWindow.ScrollRow = 202
    ActiveWindow.ScrollRow = 203
    ActiveWindow.ScrollRow = 207
    ActiveWindow.ScrollRow = 208
    ActiveWindow.ScrollRow = 210
    ActiveWindow.ScrollRow = 213
    ActiveWindow.ScrollRow = 216
    ActiveWindow.ScrollRow = 218
    ActiveWindow.ScrollRow = 220
    ActiveWindow.ScrollRow = 223
    ActiveWindow.ScrollRow = 226
    ActiveWindow.ScrollRow = 229
    ActiveWindow.ScrollRow = 233
    ActiveWindow.ScrollRow = 234
    ActiveWindow.ScrollRow = 236
    ActiveWindow.ScrollRow = 241
    ActiveWindow.ScrollRow = 244
    ActiveWindow.ScrollRow = 246
    ActiveWindow.ScrollRow = 247
    ActiveWindow.ScrollRow = 251
    ActiveWindow.ScrollRow = 255
    ActiveWindow.ScrollRow = 257
    ActiveWindow.ScrollRow = 259
    ActiveWindow.ScrollRow = 260
    ActiveWindow.ScrollRow = 264
    ActiveWindow.ScrollRow = 267
    ActiveWindow.ScrollRow = 270
    ActiveWindow.ScrollRow = 273
    ActiveWindow.ScrollRow = 275
    ActiveWindow.ScrollRow = 281
    ActiveWindow.ScrollRow = 283
    ActiveWindow.ScrollRow = 291
    ActiveWindow.ScrollRow = 294
    ActiveWindow.ScrollRow = 296
    ActiveWindow.ScrollRow = 299
    ActiveWindow.ScrollRow = 302
    ActiveWindow.ScrollRow = 304
    ActiveWindow.ScrollRow = 306
    ActiveWindow.ScrollRow = 307
    ActiveWindow.ScrollRow = 311
    ActiveWindow.ScrollRow = 314
    ActiveWindow.ScrollRow = 317
    ActiveWindow.ScrollRow = 322
    ActiveWindow.ScrollRow = 324
    ActiveWindow.ScrollRow = 328
    ActiveWindow.ScrollRow = 332
    ActiveWindow.ScrollRow = 333
    ActiveWindow.ScrollRow = 335
    ActiveWindow.ScrollRow = 337
    ActiveWindow.ScrollRow = 338
    ActiveWindow.ScrollRow = 340
    ActiveWindow.ScrollRow = 341
    ActiveWindow.ScrollRow = 343
    ActiveWindow.ScrollRow = 346
    ActiveWindow.ScrollRow = 348
    ActiveWindow.ScrollRow = 350
    ActiveWindow.ScrollRow = 351
    ActiveWindow.ScrollRow = 353
    ActiveWindow.ScrollRow = 358
    ActiveWindow.ScrollRow = 361
    ActiveWindow.ScrollRow = 363
    ActiveWindow.ScrollRow = 364
    ActiveWindow.ScrollRow = 366
    ActiveWindow.ScrollRow = 367
    ActiveWindow.ScrollRow = 369
    ActiveWindow.ScrollRow = 371
    ActiveWindow.ScrollRow = 374
    ActiveWindow.ScrollRow = 377
    ActiveWindow.ScrollRow = 380
    ActiveWindow.ScrollRow = 382
    ActiveWindow.ScrollRow = 384
    ActiveWindow.ScrollRow = 385
    ActiveWindow.ScrollRow = 387
    ActiveWindow.ScrollRow = 389
    ActiveWindow.ScrollRow = 390
    ActiveWindow.ScrollRow = 392
    ActiveWindow.ScrollRow = 393
    ActiveWindow.ScrollRow = 395
    ActiveWindow.ScrollRow = 397
    ActiveWindow.ScrollRow = 400
    ActiveWindow.ScrollRow = 403
    ActiveWindow.ScrollRow = 406
    ActiveWindow.ScrollRow = 410
    ActiveWindow.ScrollRow = 411
    ActiveWindow.ScrollRow = 413
    ActiveWindow.ScrollRow = 421
    ActiveWindow.ScrollRow = 424
    ActiveWindow.ScrollRow = 426
    ActiveWindow.ScrollRow = 427
    ActiveWindow.ScrollRow = 436
    ActiveWindow.ScrollRow = 439
    ActiveWindow.ScrollRow = 440
    ActiveWindow.ScrollRow = 442
    ActiveWindow.ScrollRow = 445
    ActiveWindow.ScrollRow = 450
    ActiveWindow.ScrollRow = 453
    ActiveWindow.ScrollRow = 457
    ActiveWindow.ScrollRow = 460
    ActiveWindow.ScrollRow = 465
    ActiveWindow.ScrollRow = 468
    ActiveWindow.ScrollRow = 471
    ActiveWindow.ScrollRow = 476
    ActiveWindow.ScrollRow = 479
    ActiveWindow.ScrollRow = 486
    ActiveWindow.ScrollRow = 491
    ActiveWindow.ScrollRow = 492
    ActiveWindow.ScrollRow = 494
    ActiveWindow.ScrollRow = 499
    ActiveWindow.ScrollRow = 502
    ActiveWindow.ScrollRow = 505
    ActiveWindow.ScrollRow = 509
    ActiveWindow.ScrollRow = 512
    ActiveWindow.ScrollRow = 515
    ActiveWindow.ScrollRow = 517
    ActiveWindow.ScrollRow = 518
    ActiveWindow.ScrollRow = 520
    ActiveWindow.ScrollRow = 522
    ActiveWindow.ScrollRow = 525
    ActiveWindow.ScrollRow = 527
    ActiveWindow.ScrollRow = 528
    ActiveWindow.ScrollRow = 530
    ActiveWindow.ScrollRow = 531
    ActiveWindow.ScrollRow = 535
    ActiveWindow.ScrollRow = 536
    ActiveWindow.ScrollRow = 539
    ActiveWindow.ScrollRow = 543
    ActiveWindow.ScrollRow = 546
    ActiveWindow.ScrollRow = 548
    ActiveWindow.ScrollRow = 551
    ActiveWindow.ScrollRow = 556
    ActiveWindow.ScrollRow = 557
    ActiveWindow.ScrollRow = 561
    ActiveWindow.ScrollRow = 564
    ActiveWindow.ScrollRow = 565
    ActiveWindow.ScrollRow = 567
    ActiveWindow.ScrollRow = 570
    ActiveWindow.ScrollRow = 572
    ActiveWindow.ScrollRow = 574
    ActiveWindow.ScrollRow = 577
    ActiveWindow.ScrollRow = 578
    ActiveWindow.ScrollRow = 582
    ActiveWindow.ScrollRow = 583
    ActiveWindow.ScrollRow = 587
    ActiveWindow.ScrollRow = 588
    ActiveWindow.ScrollRow = 591
    ActiveWindow.ScrollRow = 596
    ActiveWindow.ScrollRow = 600
    ActiveWindow.ScrollRow = 601
    ActiveWindow.ScrollRow = 603
    ActiveWindow.ScrollRow = 604
    ActiveWindow.ScrollRow = 606
    ActiveWindow.ScrollRow = 608
    ActiveWindow.ScrollRow = 609
    ActiveWindow.ScrollRow = 613
    ActiveWindow.ScrollRow = 614
    ActiveWindow.ScrollRow = 617
    ActiveWindow.ScrollRow = 619
    ActiveWindow.ScrollRow = 622
    ActiveWindow.ScrollRow = 627
    ActiveWindow.ScrollRow = 630
    ActiveWindow.ScrollRow = 635
    ActiveWindow.ScrollRow = 637
    ActiveWindow.ScrollRow = 639
    ActiveWindow.ScrollRow = 640
    ActiveWindow.ScrollRow = 642
    ActiveWindow.ScrollRow = 648
    ActiveWindow.ScrollRow = 653
    ActiveWindow.ScrollRow = 658
    ActiveWindow.ScrollRow = 661
    ActiveWindow.ScrollRow = 663
    ActiveWindow.ScrollRow = 666
    ActiveWindow.ScrollRow = 668
    ActiveWindow.ScrollRow = 671
    ActiveWindow.ScrollRow = 673
    ActiveWindow.ScrollRow = 676
    ActiveWindow.ScrollRow = 677
    ActiveWindow.ScrollRow = 679
    ActiveWindow.ScrollRow = 681
    ActiveWindow.ScrollRow = 684
    ActiveWindow.ScrollRow = 686
    ActiveWindow.ScrollRow = 687
    ActiveWindow.ScrollRow = 690
    ActiveWindow.ScrollRow = 694
    ActiveWindow.ScrollRow = 695
    ActiveWindow.ScrollRow = 697
    ActiveWindow.ScrollRow = 699
    ActiveWindow.ScrollRow = 702
    ActiveWindow.ScrollRow = 707
    ActiveWindow.ScrollRow = 708
    ActiveWindow.ScrollRow = 712
    ActiveWindow.ScrollRow = 713
    ActiveWindow.ScrollRow = 715
    ActiveWindow.ScrollRow = 716
    ActiveWindow.ScrollRow = 718
    ActiveWindow.ScrollRow = 720
    ActiveWindow.ScrollRow = 721
    ActiveWindow.ScrollRow = 725
    ActiveWindow.ScrollRow = 726
    ActiveWindow.ScrollRow = 729
    ActiveWindow.ScrollRow = 733
    ActiveWindow.ScrollRow = 736
    ActiveWindow.ScrollRow = 739
    ActiveWindow.ScrollRow = 744
    ActiveWindow.ScrollRow = 749
    ActiveWindow.ScrollRow = 754
    ActiveWindow.ScrollRow = 759
    ActiveWindow.ScrollRow = 765
    ActiveWindow.ScrollRow = 768
    ActiveWindow.ScrollRow = 772
    ActiveWindow.ScrollRow = 778
    ActiveWindow.ScrollRow = 785
    ActiveWindow.ScrollRow = 791
    ActiveWindow.ScrollRow = 798
    ActiveWindow.ScrollRow = 820
    ActiveWindow.ScrollRow = 827
    ActiveWindow.ScrollRow = 832
    ActiveWindow.ScrollRow = 838
    ActiveWindow.ScrollRow = 843
    ActiveWindow.ScrollRow = 850
    ActiveWindow.ScrollRow = 861
    ActiveWindow.ScrollRow = 872
    ActiveWindow.ScrollRow = 877
    ActiveWindow.ScrollRow = 884
    ActiveWindow.ScrollRow = 892
    ActiveWindow.ScrollRow = 897
    ActiveWindow.ScrollRow = 901
    ActiveWindow.ScrollRow = 906
    ActiveWindow.ScrollRow = 911
    ActiveWindow.ScrollRow = 916
    ActiveWindow.ScrollRow = 918
    ActiveWindow.ScrollRow = 921
    ActiveWindow.ScrollRow = 927
    ActiveWindow.ScrollRow = 931
    ActiveWindow.ScrollRow = 932
    ActiveWindow.ScrollRow = 934
    ActiveWindow.ScrollRow = 937
    ActiveWindow.ScrollRow = 940
    ActiveWindow.ScrollRow = 942
    ActiveWindow.ScrollRow = 945
    ActiveWindow.ScrollRow = 950
    ActiveWindow.ScrollRow = 953
    ActiveWindow.ScrollRow = 958
    ActiveWindow.ScrollRow = 962
    ActiveWindow.ScrollRow = 965
    ActiveWindow.ScrollRow = 966
    ActiveWindow.ScrollRow = 968
    ActiveWindow.ScrollRow = 971
    ActiveWindow.ScrollRow = 973
    ActiveWindow.ScrollRow = 976
    ActiveWindow.ScrollRow = 979
    ActiveWindow.ScrollRow = 983
    ActiveWindow.ScrollRow = 991
    ActiveWindow.ScrollRow = 994
    ActiveWindow.ScrollRow = 1001
    ActiveWindow.ScrollRow = 1005
    ActiveWindow.ScrollRow = 1014
    ActiveWindow.ScrollRow = 1018
    ActiveWindow.ScrollRow = 1023
    ActiveWindow.ScrollRow = 1026
    ActiveWindow.ScrollRow = 1028
    ActiveWindow.ScrollRow = 1031
    ActiveWindow.ScrollRow = 1036
    ActiveWindow.ScrollRow = 1038
    ActiveWindow.ScrollRow = 1041
    ActiveWindow.ScrollRow = 1044
    ActiveWindow.ScrollRow = 1048
    ActiveWindow.ScrollRow = 1052
    ActiveWindow.ScrollRow = 1059
    ActiveWindow.ScrollRow = 1064
    ActiveWindow.ScrollRow = 1070
    ActiveWindow.ScrollRow = 1077
    ActiveWindow.ScrollRow = 1083
    ActiveWindow.ScrollRow = 1091
    ActiveWindow.ScrollRow = 1098
    ActiveWindow.ScrollRow = 1104
    ActiveWindow.ScrollRow = 1108
    ActiveWindow.ScrollRow = 1111
    ActiveWindow.ScrollRow = 1116
    ActiveWindow.ScrollRow = 1121
    ActiveWindow.ScrollRow = 1124
    ActiveWindow.ScrollRow = 1126
    ActiveWindow.ScrollRow = 1130
    ActiveWindow.ScrollRow = 1129
    ActiveWindow.ScrollRow = 1127
    ActiveWindow.ScrollRow = 1126
    ActiveWindow.ScrollRow = 1119
    ActiveWindow.ScrollRow = 1116
    ActiveWindow.ScrollRow = 1114
    ActiveWindow.ScrollRow = 1111
    ActiveWindow.ScrollRow = 1108
    ActiveWindow.ScrollRow = 1106
    ActiveWindow.ScrollRow = 1104
    ActiveWindow.ScrollRow = 1101
    ActiveWindow.ScrollRow = 1100
    ActiveWindow.ScrollRow = 1098
    ActiveWindow.ScrollRow = 1096
    ActiveWindow.ScrollRow = 1093
    ActiveWindow.ScrollRow = 1091
    ActiveWindow.ScrollRow = 1088
    ActiveWindow.ScrollRow = 1085
    ActiveWindow.ScrollRow = 1082
    ActiveWindow.ScrollRow = 1078
    ActiveWindow.ScrollRow = 1074
    ActiveWindow.ScrollRow = 1069
    ActiveWindow.ScrollRow = 1064
    ActiveWindow.ScrollRow = 1059
    ActiveWindow.ScrollRow = 1056
    ActiveWindow.ScrollRow = 1054
    ActiveWindow.ScrollRow = 1044
    ActiveWindow.ScrollRow = 1025
    ActiveWindow.ScrollRow = 1015
    ActiveWindow.ScrollRow = 1010
    ActiveWindow.ScrollRow = 999
    ActiveWindow.ScrollRow = 986
    ActiveWindow.ScrollRow = 949
    ActiveWindow.ScrollRow = 939
    ActiveWindow.ScrollRow = 918
    ActiveWindow.ScrollRow = 854
    ActiveWindow.ScrollRow = 848
    ActiveWindow.ScrollRow = 832
    ActiveWindow.ScrollRow = 786
    ActiveWindow.ScrollRow = 772
    ActiveWindow.ScrollRow = 738
    ActiveWindow.ScrollRow = 718
    ActiveWindow.ScrollRow = 650
    ActiveWindow.ScrollRow = 596
    ActiveWindow.ScrollRow = 552
    ActiveWindow.ScrollRow = 522
    ActiveWindow.ScrollRow = 463
    ActiveWindow.ScrollRow = 405
    ActiveWindow.ScrollRow = 348
    ActiveWindow.ScrollRow = 241
    ActiveWindow.ScrollRow = 203
    ActiveWindow.ScrollRow = 156
    ActiveWindow.ScrollRow = 117
    ActiveWindow.ScrollRow = 82
    ActiveWindow.ScrollRow = 64
    ActiveWindow.ScrollRow = 48
    ActiveWindow.ScrollRow = 39
    ActiveWindow.ScrollRow = 33
    ActiveWindow.ScrollRow = 18
    ActiveWindow.ScrollRow = 1
    Range("D10").Select
    Sheets("MENÚ").Select
    Range("G39").Select
    Application.CutCopyMode = False
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 5296274
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
End Sub
Sub Final_Rev3()
Attribute Final_Rev3.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Final_Rev3 Macro
'

'
    Sheets("3 (4)").Select
    ActiveWindow.ScrollColumn = 2
    ActiveWindow.ScrollColumn = 3
    ActiveWindow.ScrollColumn = 4
    ActiveWindow.ScrollColumn = 5
    ActiveWindow.ScrollColumn = 6
    ActiveWindow.ScrollColumn = 7
    ActiveWindow.ScrollColumn = 8
    ActiveWindow.ScrollColumn = 9
    ActiveWindow.ScrollColumn = 10
    ActiveWindow.ScrollColumn = 11
    ActiveWindow.ScrollColumn = 12
    ActiveWindow.ScrollColumn = 13
    ActiveWindow.ScrollColumn = 15
    ActiveWindow.ScrollColumn = 16
    ActiveWindow.ScrollColumn = 17
    ActiveWindow.ScrollColumn = 18
    ActiveWindow.ScrollColumn = 19
    ActiveWindow.ScrollColumn = 20
    ActiveWindow.ScrollColumn = 21
    ActiveWindow.ScrollColumn = 22
    ActiveWindow.ScrollColumn = 21
    ActiveWindow.ScrollColumn = 20
    ActiveWindow.ScrollColumn = 19
    ActiveWindow.ScrollColumn = 18
    ActiveWindow.ScrollColumn = 17
    ActiveWindow.ScrollColumn = 16
    ActiveWindow.ScrollColumn = 15
    ActiveWindow.ScrollColumn = 14
    ActiveWindow.ScrollColumn = 13
    ActiveWindow.ScrollColumn = 12
    ActiveWorkbook.Worksheets("3 (4)").AutoFilter.Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("3 (4)").AutoFilter.Sort.SortFields.Add2 Key:=Range _
        ("T3:T133"), SortOn:=xlSortOnValues, Order:=xlDescending, DataOption:= _
        xlSortNormal
    With ActiveWorkbook.Worksheets("3 (4)").AutoFilter.Sort
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    ActiveWindow.ScrollColumn = 12
    ActiveWindow.ScrollColumn = 11
    ActiveWindow.ScrollColumn = 10
    ActiveWindow.ScrollColumn = 9
    ActiveWindow.ScrollColumn = 8
    ActiveWindow.ScrollColumn = 7
    ActiveWindow.ScrollColumn = 6
    ActiveWindow.ScrollColumn = 5
    ActiveWindow.ScrollColumn = 4
    ActiveWindow.ScrollColumn = 2
    ActiveWindow.ScrollColumn = 1
    Range("B4").Select
    ActiveCell.FormulaR1C1 = "1"
    Range("B14").Select
    Selection.AutoFill Destination:=Range("B14:B1182")
    Range("B14:B1182").Select
    Range("D4").Select
    Selection.End(xlDown).Select
    Selection.End(xlUp).Select
    Range("D4:D13").Select
    Selection.Copy
    Sheets("MENÚ").Select
    Range("B2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Columns("D:D").EntireColumn.AutoFit
    Columns("H:H").EntireColumn.AutoFit
    Sheets("3 (4)").Select
    Range("E4:I13").Select
    Application.CutCopyMode = False
    Selection.Copy
    Sheets("MENÚ").Select
    Range("D2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("G2:H11").Select
    Range("H2").Activate
    Application.CutCopyMode = False
    Selection.NumberFormat = "0.00"
    Selection.NumberFormat = "0.000"
    Range("G2:G11").Select
    Selection.NumberFormat = "0.00"
    Selection.NumberFormat = "0.0"
    Selection.NumberFormat = "0"
    Range("F2:F11").Select
    Selection.NumberFormat = "0.000"
    Selection.NumberFormat = "0.0000"
    Selection.NumberFormat = "0.000"
    Selection.NumberFormat = "0.00"
    Selection.NumberFormat = "0.0"
    Selection.NumberFormat = "0"
    Range("G2:G11").Select
    Selection.NumberFormat = "0.0"
    Selection.NumberFormat = "0.00"
    Range("J10").Select
    ActiveWindow.SmallScroll Down:=14
    Range("G45").Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .Color = 5296274
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
End Sub
Sub Reinicio_Rev3()
Attribute Reinicio_Rev3.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Reinicio_Rev3 Macro
'

'
    Range("G13:G47").Select
    With Selection.Interior
        .Pattern = xlNone
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("H27").Select
    ActiveWindow.SmallScroll Down:=-5
    Range("B2:B11").Select
    Selection.ClearContents
    Range("D2:H11").Select
    Selection.ClearContents
    Range("G18").Select
    Sheets("Pegar Ordenes").Select
    Range("D1048543").Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Selection.End(xlUp).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Selection.End(xlToLeft).Select
    Columns("B:B").Select
    Selection.Delete Shift:=xlToLeft
    Range("C31").Select
    Sheets("MENÚ").Select
    Range("K5").Select
End Sub
