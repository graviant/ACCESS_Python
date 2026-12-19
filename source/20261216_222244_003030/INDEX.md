# Навигатор по исходникам

Это текстовые копии, не объекты для импорта. Номера строк относятся к файлам из этой папки.

## Modules/modPartiesOps.bas

- 6: Function GetPartyId
- 29: Function EnsurePartyId
- 61: Function QuoteSQL
- 65: Function SqlNumberOrNull

## Modules/modDiagNames.bas

- 22: Sub VerifyAccessNames
- 72: Function ExistsTableMsg
- 76: Function FieldInTableMsg
- 80: Function ControlExistsMsg
- 84: Function ExistsTable
- 92: Function ExistsField
- 98: Function HasControl
- 106: Function GetPrimaryKeyField
- 124: Function GuessBatchFkName
- 153: Function FieldExistsInRecordset

## Forms/F4_GSO_Arrivals.cls

- 9: Sub Form_Load
- 25: Sub cmdMore_Click
- 78: Sub ApplyFilter
- 118: Sub cboIndicator2_AfterUpdate
- 124: Sub cboIndicator2_KeyDown

## Forms/F1_MovementLines_Edit подчиненная форма.cls

- 7: Sub Form_BeforeUpdate
- 82: Sub Form_AfterUpdate
- 108: Sub Form_Current
- 135: Sub TogglePartyInputs
- 156: Sub Количество_Enter
- 161: Sub PrecheckPartyOnFocus
- 207: Function IsLineEmpty
- 218: Function IsLineEmpty2
- 229: Sub Form_Error
- 240: Sub Form_AfterInsert
- 246: Sub RefreshSubformAH_AZ
- 266: Sub cmdEditParty_Click
- 295: Function SavePartyChanges

## Forms/F3_Write_off.cls

- 14: Function WholePositive
- 27: Function ReadId
- 43: Sub CheckLocalTables
- 55: Sub CheckParty
- 78: Function ReadBalance
- 97: Function ReasonName
- 106: Sub Form_Open
- 140: Function OptionalText
- 152: Sub txtComment_DblClick
- 175: Sub cmdCancel_Click
- 180: Function NoteValue
- 199: Function AskWriteOff
- 213: Sub cmdOK_Click

## Forms/F1_Приход.cls

- 7: Sub Form_Current
- 20: Sub TogglePartyInputs
- 34: Sub ShowParty
- 39: Function ReceiptNumber
- 49: Function ShowReceipt
- 134: Sub cmdEditArrival_Click
- 170: Sub Form_Load

## Forms/F1_2_AH_AZ.cls

- 9: Sub Lock_AZ_Field
- 15: Sub Form_Load
- 25: Sub Form_Current
- 35: Sub Form_Dirty
- 53: Sub Edit_AZ_Click
- 88: Sub Form_AfterUpdate
- 98: Sub Form_Close

## Forms/F2_GSO_Browser.cls

- 9: Sub SetupIndicatorList
- 27: Function DayLiteral
- 31: Sub AddCond
- 37: Function ExpiryClause
- 63: Sub ApplyFilter
- 106: Sub Label34_Click
- 134: Sub Form_Load
- 153: Sub fltExpFrom_AfterUpdate
- 162: Sub cboIndicator_AfterUpdate
- 167: Sub fltQtyFrom_AfterUpdate
- 171: Sub fltDateFrom_AfterUpdate
- 175: Sub fltArriveFrom_AfterUpdate

## Forms/F2_2_GSO_List subform.cls

- 4: Sub cmdShowAH_Click
- 19: Sub cmdWriteOff_Click
- 53: Sub cmdArrivals_Click

## Forms/F0_GSO_Add_New.cls

- 6: Sub Form_Load
- 11: Sub Form_Current
- 26: Sub UnlockSelectedControls
- 35: Sub cmdAddChar_Click
- 84: Sub lstChars_KeyDown

## Queries/F0_1_GSO_Char.sql

SQL, отдельный файл.

## Queries/F1_2_AH_AZ.sql

SQL, отдельный файл.

## Queries/F1_MovementLines_Edit.sql

SQL, отдельный файл.

## Queries/F2_2_GSO_List.sql

SQL, отдельный файл.

## Queries/F2_Gso_Quantity.sql

SQL, отдельный файл.

## Queries/F4_GSO_Arrivals_List.sql

SQL, отдельный файл.

## Queries/К1-Найти «не-приход».sql

SQL, отдельный файл.

## Queries/К2-«приход» без поставщика.sql

SQL, отдельный файл.

## Queries/К3-Найти «не-расход».sql

SQL, отдельный файл.

## Queries/К4-Найти «расх» без вида расх.sql

SQL, отдельный файл.
