SELECT *
FROM 10_Движение_Шапка
WHERE [Вид_операции] <> 'Приход' AND NOT IsNull([id_поставщика]);
