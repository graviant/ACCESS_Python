SELECT *
FROM 10_Движение_Шапка
WHERE [Вид_операции] <> 'Расход' AND NOT IsNull([id_вида_расхода]);
