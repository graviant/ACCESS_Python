SELECT h.ID AS [ID_движения], m.ID AS [ID_строки], h.[Дата],
       h.[Вид_операции], h.[Документ], m.[id_партии], m.[Количество]
FROM [10_Движение_Шапка] AS h
INNER JOIN [11_Движение_Строки] AS m ON h.ID = m.[id_движения]
WHERE m.[id_партии] = 50
ORDER BY h.[Дата], h.ID, m.ID;
