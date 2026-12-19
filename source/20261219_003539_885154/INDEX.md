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

## Forms/F4_GSO_Arrivals.cls

- 9: Sub Form_Load
- 25: Sub cmdMore_Click
- 78: Sub ApplyFilter
- 118: Sub cboIndicator2_AfterUpdate
- 124: Sub cboIndicator2_KeyDown

## Forms/F1_Приход.cls

- 7: Sub Form_Current
- 21: Sub TogglePartyInputs
- 35: Sub ShowParty
- 40: Function ReceiptNumber
- 50: Function ShowReceipt
- 135: Sub cmdEditArrival_Click
- 171: Sub Form_Load
- 218: Sub Form_BeforeUpdate
- 226: Sub Form_AfterInsert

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
- 173: Sub fltExpFrom_AfterUpdate
- 182: Sub cboIndicator_AfterUpdate
- 187: Sub fltQtyFrom_AfterUpdate
- 191: Sub fltDateFrom_AfterUpdate
- 195: Sub fltArriveFrom_AfterUpdate

## Forms/F2_2_GSO_List subform.cls

- 4: Sub cmdShowAH_Click
- 19: Sub cmdWriteOff_Click
- 53: Sub cmdArrivals_Click

## Forms/F0_GSO_Add_New.cls

- 12: Sub Form_Load
- 19: Sub SetNumberReady
- 29: Function NumberReady
- 34: Sub RefreshPending
- 48: Sub cmdAddChar_Click
- 71: Sub cmdRemoveChar_Click
- 84: Function NumberList
- 95: Sub txtGsoNo_Enter
- 99: Sub txtGsoNo_Change
- 103: Sub Form_Timer
- 131: Function MatchesQuery
- 144: Function CardText
- 150: Function CardCharacteristics
- 171: Sub txtGsoNo_AfterUpdate
- 229: Sub FindMatches
- 250: Sub ShowDuplicate
- 255: Sub cmdSaveCard_Click
- 375: Sub cmdCancelCard_Click

## Forms/F5_Main_Menu.cls

- 7: Sub Form_Load
- 11: Sub Form_Timer
- 15: Sub RefreshTotals
- 72: Sub LaunchTask
- 101: Sub cmdLots_Click
- 105: Sub cmdUnits_Click
- 109: Sub cmdSoon_Click
- 113: Sub cmdPast_Click
- 117: Sub lblInfo_Click
- 121: Sub cmdFind_Click
- 125: Sub cmdDates_Click
- 129: Sub cmdReceipt_Click
- 133: Sub cmdWrite_Click
- 137: Sub cmdJournal_Click
- 141: Sub cmdAdd_Click
- 145: Sub cmdRefresh_Click
- 149: Sub cmdExit_Click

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
