SELECT h.Дата AS Дата_прихода, h.Документ AS Документ, sup.Поставщик AS Поставщик, g.[Наименование СО] AS НаименованиеСО, g.[Номер ГСО] AS НомерГСО, p.Номер_партии AS Партия, p.Дата_выпуска AS Дата_выпуска, m.Количество AS Количество, p.ID AS id_партии, p.id_gso AS id_gso, h.ID AS id_движения, m.ID AS id_строки
FROM ((10_Движение_Шапка AS h INNER JOIN 11_Движение_Строки AS m ON h.ID = m.id_движения) INNER JOIN 9_Поставщики AS sup ON h.id_поставщика = sup.ID) INNER JOIN ([5_Партии СО] AS p INNER JOIN [4_Номера и наименования СО] AS g ON p.id_gso = g.ID) ON m.id_партии = p.ID
WHERE h.Вид_операции = "Приход"
ORDER BY h.Дата DESC , g.[Номер ГСО], p.Номер_партии;
