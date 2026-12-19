SELECT g.[Номер ГСО] AS НомерГСО, g.[Наименование СО] AS НаименованиеСО, g.[Обозначение СО] AS ОбозначениеСО, p.ID AS id_партии, p.Номер_партии AS Номер_партии, p.Дата_выпуска AS Дата_выпуска, p.[Срок годности, мес] AS Срок_годности_мес, DateAdd('m',Nz(p.[Срок годности, мес],0),p.Дата_выпуска) AS Дата_окончания, Nz(s.Остаток,0) AS Остаток, g.ID AS id_gso, (SELECT Min(h.Дата)
     FROM [11_Движение_Строки] AS m
          INNER JOIN [10_Движение_Шапка] AS h
              ON m.id_движения = h.ID
     WHERE m.id_партии = p.ID
       AND m.id_gso    = p.id_gso
       AND h.Вид_операции = 'Приход') AS Дата_прихода
FROM [4_Номера и наименования СО] AS g INNER JOIN ([5_Партии СО] AS p LEFT JOIN F2_Gso_Quantity AS s ON (p.ID = s.id_партии) AND (p.id_gso = s.id_gso)) ON g.ID = p.id_gso
ORDER BY g.[Номер ГСО], p.Номер_партии, p.Дата_выпуска;
