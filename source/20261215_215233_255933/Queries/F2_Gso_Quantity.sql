SELECT s.id_gso, s.id_партии, Sum(IIf(h.Вид_операции='Расход',-s.Количество,s.Количество)) AS Остаток
FROM 11_Движение_Строки AS s INNER JOIN 10_Движение_Шапка AS h ON s.id_движения = h.ID
GROUP BY s.id_gso, s.id_партии;
