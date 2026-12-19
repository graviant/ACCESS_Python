SELECT *
FROM 10_Движение_Шапка
WHERE [Вид_операции] = 'Расход' AND IsNull([id_вида_расхода]);
