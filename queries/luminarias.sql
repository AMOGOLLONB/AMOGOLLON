SELECT nodo_transform_v AS TRAFO, SUM(cantidad) cantidad, TECNOLOGIA|| '_'||potencia T_P 
    FROM   (SELECT z.NODO_TRANSFORM_V, ap.medida, AP.TIPO_FUENTE_LUMINICA AS TECNOLOGIA, AP.POTENCIA, COUNT (AP.G3E_FID) as CANTIDAD,
                    CASE WHEN AP.TIPO_FUENTE_LUMINICA IN ('LED') THEN 'LED' ELSE 'CONVENCIONAL'END TIPO
                FROM CCOMUN@GTECH C
                JOIN cconectividad_e@GTECH z ON c.G3E_FID=Z.G3E_FID
                JOIN ELUMINAR_AT@GTECH AP ON c.G3E_FID=AP.G3E_FID
                WHERE C.ESTADO IN ('OPERACION')
                    AND z.NODO_TRANSFORM_V in (SELECT NODO_TRANSFORM_V 
                                                     FROM cconectividad_e@GTECH a, CCOMUN@GTECH b   
                                                     WHERE a.G3E_FID = b.G3E_FID
                                                         --and b.MUNICIPIO = 'CÚCUTA'
                                                         AND A.G3E_FNO = 20400 
                                                         AND A.ESTADO = 'OPERACION')
                GROUP BY Z.NODO_TRANSFORM_V,AP.TIPO_FUENTE_LUMINICA,AP.POTENCIA, ap.medida) A,
            (SELECT MUNICIPIO,CLASIFICACION_MERCADO, ubicacion,NODO_TRANSFORM_V AS nodo2
                FROM ccomun@GTECH  com, cconectividad_e@GTECH con
                WHERE com.g3e_fid = con.g3e_FID
                AND com.g3e_fno = 20400
                AND com.Estado in ('OPERACION')) B
    WHERE A.NODO_TRANSFORM_V =  B.nodo2 
        AND (medida IS NULL OR medida = 'NO') 
        AND  A.NODO_TRANSFORM_V IN ({})
    GROUP BY nodo_transform_v ,  tipo,TECNOLOGIA|| '_'||potencia  