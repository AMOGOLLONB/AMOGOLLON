SELECT transform TRAFO, 
AISLAMIENTO,
CASE 
WHEN clase = 'SUBTERRANEO' THEN 'S' 
WHEN CLASE = 'AEREO' THEN 'A' 
WHEN CLASE IS NULL  AND AISLAMIENTO = 'DESNUDO' THEN 'A' END AS CLASE , 
CASE 
WHEN MATERIAL = 'AL' THEN 'ALUMINIO'
WHEN MATERIAL = 'CU' THEN 'COBRE'
ELSE MATERIAL END AS MATERIAL,
(SUM(longitud)) AS LONGITUD
FROM    (
        SELECT con.nodo_transform_v AS transform, conds.code_conductor AS conductor, con.circuito AS fparent, con.fases AS fase, c.clasificacion_mercado AS poblacion, 
        con.localizacion AS clase, con.tension_secundaria AS nivel_tension, aislamiento, c.observaciones AS user_, c.contrato_instalacion AS descriptio, con.longitud, c.estado,material
        FROM econ_ses_at@GTECH conds 
            JOIN ccomun@GTECH c USING (g3e_fid)
            JOIN cconectividad_e@GTECH con USING (g3e_fid)
        WHERE c.estado = 'OPERACION'
    )    
WHERE transform IN ({})
GROUP BY transform, AISLAMIENTO,MATERIAL,
CASE 
WHEN clase = 'SUBTERRANEO' THEN 'S' 
WHEN CLASE = 'AEREO' THEN 'A' 
WHEN CLASE IS NULL  AND AISLAMIENTO = 'DESNUDO' THEN 'A' END
ORDER BY transform