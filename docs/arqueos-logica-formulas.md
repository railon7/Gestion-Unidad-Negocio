# Lógica de la tabla de arqueos diarios (`caja_diaria`)

La hoja **Caja Diaria** es una *tabla estructurada* de Excel llamada `caja_diaria`. Cada fila es el arqueo de un TPV en un día. Mezcla columnas de **entrada manual** (lo que teclea el encargado) y columnas **calculadas** que cuadran la caja y arrastran saldos del día anterior.

> Todo está saneado: el nombre real del centro y de la empresa se han sustituido por marcadores. Los nombres de columnas son términos genéricos de caja y se conservan.


## Columnas de la tabla

| Col | Nombre | Tipo |
|---|---|---|
| B | Mes | Entrada manual |
| C | Dia | Entrada manual |
| D | Nº Tpv | Entrada manual |
| E | Tipo Caja (Manual / CK) | Entrada manual |
| F | Tickets (Junto Venta Total Arqueo) | Entrada manual |
| G | Acuenta | Entrada manual |
| H | Tarjeta Tpv | Entrada manual |
| I | Cobro Tarjeta Credito Cuenta | Entrada manual |
| J | Talón | Entrada manual |
| K | Cobro Talon | Entrada manual |
| L | Concepto de Acuenta / Talon | Entrada manual |
| M | Efectivo Tpv | Entrada manual |
| N | Cobro Efectivo Cuenta | Entrada manual |
| O | Pago Gastos por caja | Entrada manual |
| P | ingreso Cambio Ck (Aumento del Cambio Anterior) | Entrada manual |
| Q | Próximo Cambio | Entrada manual |
| R | Efectivo Real en Mano | Entrada manual |
| S | Recaudación Billetes | Entrada manual |
| T | Ticket Datafono (Cierre Contable) | Entrada manual |
| U | Cambio de la central + Fondo Caja Recibido | Entrada manual |
| V | Enviado a Banco | Entrada manual |
| W | Fondo para compras | Entrada manual |
| X | Cambio fuera maquinas | Entrada manual |
| Y | Pdte.ingreso hoy | Entrada manual |
| Z | NADA | Auxiliar |
| AA | nada 2 | Auxiliar |
| AB | Observaciones | Entrada manual |
| AC | Ventas Brutas | Calculada |
| AD | Ventas Netas | Calculada |
| AE | Caja | Calculada |
| AF | A Cuenta | Calculada |
| AG | Descuadre Efectivo | Auxiliar |
| AH | Descuadre Tarjeta | Calculada |
| AI | Fondo Caja | Calculada |
| AJ | Billetes Centro | Auxiliar |
| AK | Monedas Centro | Auxiliar |
| AL | Dinero Centro | Auxiliar |
| AM | Abierto | Calculada |
| AN | Semana | Calculada |
| AO | Dia semana | Calculada |
| AP | Dentro Maquna Anterior | Calculada |
| AQ | Fondo Compras Anterior | Calculada |
| AR | Cambio fuera maquinas Anterior | Calculada |
| AS | Pdte.ingreso Ayer | Calculada |
| AT | TOTAL CAJA | Calculada |
| AU | Pdte.ingreso bancos total | Calculada |
| AV | Total arqueo | Calculada |
| AW | Falta Dinero | Calculada |
| AX | Sobra Dinero | Calculada |
| AY | FECHA | Calculada |
| AZ | Descuadre Tarjeta Acumulado | Calculada |
| BA | Descuadre Efectivo Acumulado | Calculada |
| BB | Acumulado de Pendientes | Calculada |

## El reto: "valor del día anterior" cuando hay días cerrados

En una caja real no todos los días se abre (festivos, cierres). Una referencia normal a la fila de arriba (`=fila-1`) falla porque la fila anterior puede ser otro TPV o un día cerrado. La solución **no usa referencias relativas**: busca dinámicamente, con `SUMIFS` + `MAXIFS`/`MINIFS`, el **último día abierto del mismo TPV**, con una cascada de respaldo:

```text
PARA la columna "Anterior" de (Mes, Día, Nº Tpv):
  1. Si Día = 1  -> tomar el valor del ÚLTIMO día abierto del mes anterior
                    (MAXIFS sobre Día donde Mes = Mes-1 y Abierto = 1)
  2. Si no, y AYER (Día-1) estaba abierto -> usar AYER
  3. Si ayer estaba cerrado pero anteayer (Día-2) abierto -> usar Día-2
  4. Si no, tomar el último día abierto de la SEMANA anterior
     (MAXIFS sobre "Día semana" donde Semana = Semana-1 y Abierto = 1)
  5. Si no, tomar el PRIMER día abierto del mes (MINIFS)
  6. Si nada aplica -> 0
Todo envuelto en IFERROR y condicionado a que la fila esté "Abierto"=1
y a que la FECHA sea >= fecha de arranque del libro ($AW$5).
```

Este patrón se repite (cambiando solo la columna sumada) en: **Dentro Máquina Anterior**, **Fondo Compras Anterior**, **Cambio fuera máquinas Anterior**, **Pdte. ingreso Ayer**, **Pdte. ingreso bancos total**, y los tres **Acumulados** (Tarjeta, Efectivo, Pendientes).


## Fórmulas calculadas — sencillas


### `AC` — Ventas Brutas

```excel
=IFERROR((caja_diaria[[#This Row],[Acuenta]]+caja_diaria[[#This Row],[Tarjeta Tpv]]+caja_diaria[[#This Row],[Talón]]+caja_diaria[[#This Row],[Efectivo Tpv]]),0)
```


### `AD` — Ventas Netas

```excel
=IFERROR(caja_diaria[[#This Row],[Ventas Brutas]]/1.1,0)
```


### `AE` — Caja

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IFERROR((caja_diaria[[#This Row],[Cobro Efectivo Cuenta]]+caja_diaria[[#This Row],[Efectivo Tpv]]+caja_diaria[[#This Row],[Pago Gastos por caja]]+caja_diaria[[#This Row],[Enviado a Banco]]+caja_diaria[[#This Row],[Cambio de la central + Fondo Caja Recibido]]),0))
```


### `AF` — A Cuenta

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IFERROR((caja_diaria[[#This Row],[Acuenta]]-SUM(caja_diaria[[#This Row],[Cobro Tarjeta Credito Cuenta]],caja_diaria[[#This Row],[Cobro Talon]],caja_diaria[[#This Row],[Cobro Efectivo Cuenta]])),0))
```


### `AH` — Descuadre Tarjeta

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IFERROR((caja_diaria[[#This Row],[Ticket Datafono (Cierre Contable)]]-caja_diaria[[#This Row],[Cobro Tarjeta Credito Cuenta]])-caja_diaria[[#This Row],[Tarjeta Tpv]],0))
```


### `AI` — Fondo Caja

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IFERROR(SUMIFS(Fondo_Caja[Movimiento],Fondo_Caja[Dia],caja_diaria[[#This Row],[Dia]],Fondo_Caja[Mes],caja_diaria[[#This Row],[Mes]]),0))
```


### `AM` — Abierto

```excel
=IFERROR(IF(caja_diaria[[#This Row],[Ventas Netas]]=0,0,1),0)
```


### `AN` — Semana

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IFERROR(WEEKNUM(DATE(Datos!$C$13,caja_diaria[[#This Row],[Mes]],caja_diaria[[#This Row],[Dia]]),2),0))
```


### `AO` — Dia semana

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IFERROR(WEEKDAY(DATE(Datos!$C$13,caja_diaria[[#This Row],[Mes]],caja_diaria[[#This Row],[Dia]]),2),0))
```


### `AY` — FECHA

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IFERROR(IF(AND(caja_diaria[[#This Row],[Mes]]="",caja_diaria[[#This Row],[Dia]]=""),"",DATE(Datos!$C$13,caja_diaria[[#This Row],[Mes]],caja_diaria[[#This Row],[Dia]])),0))
```


## Fórmulas calculadas — patrón "día anterior" (complejas)


### `AP` — Dentro Maquna Anterior

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,0,IFERROR(IF(caja_diaria[[#This Row],[Dia]]=1,SUMIFS(caja_diaria[Próximo Cambio],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Próximo Cambio],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(AND(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=0,SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1),SUMIFS(caja_diaria[Próximo Cambio],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Próximo Cambio],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto], caja_diaria[Dia],_xlfn.MINIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Próximo Cambio],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),0))))),0)))
```


### `AS` — Pdte.ingreso Ayer

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,0,IFERROR(IF(caja_diaria[[#This Row],[Dia]]=1,SUMIFS(caja_diaria[Pdte.ingreso hoy],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso hoy],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(AND(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])="",SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1),SUMIFS(caja_diaria[Pdte.ingreso Ayer],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso hoy],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto], caja_diaria[Dia],_xlfn.MINIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso hoy],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),0))))),0)))
```


### `AT` — TOTAL CAJA

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,0,IFERROR((caja_diaria[[#This Row],[Dentro Maquna Anterior]]+caja_diaria[[#This Row],[Fondo Compras Anterior]]+caja_diaria[[#This Row],[Cambio fuera maquinas Anterior]]+caja_diaria[[#This Row],[Caja]]+IFERROR(IF(caja_diaria[[#This Row],[Dia]]=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(AND(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=0,SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1),SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto], caja_diaria[Dia],_xlfn.MINIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),0))))),0)),0)))
```


### `AU` — Pdte.ingreso bancos total

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,"",IFERROR((IF(caja_diaria[[#This Row],[Enviado a Banco]]="",0,caja_diaria[[#This Row],[Enviado a Banco]])+IF(caja_diaria[[#This Row],[Pdte.ingreso hoy]]="",0,caja_diaria[[#This Row],[Pdte.ingreso hoy]])+IFERROR(IF(caja_diaria[[#This Row],[Dia]]=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),IF(AND(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=0,SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1),SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto], caja_diaria[Dia],_xlfn.MINIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Pdte.ingreso bancos total],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),""))))),"")),"")))
```


### `AV` — Total arqueo

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,"",IFERROR((caja_diaria[[#This Row],[Próximo Cambio]]+caja_diaria[[#This Row],[Fondo para compras]]+caja_diaria[[#This Row],[Cambio fuera maquinas]]+caja_diaria[[#This Row],[Pdte.ingreso bancos total]]),"")))
```


### `AW` — Falta Dinero

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,"",IFERROR(IF(caja_diaria[[#This Row],[TOTAL CAJA]]<caja_diaria[[#This Row],[Total arqueo]],"",caja_diaria[[#This Row],[Total arqueo]]-caja_diaria[[#This Row],[TOTAL CAJA]]),"")))
```


### `AX` — Sobra Dinero

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,0,IFERROR(IF(caja_diaria[[#This Row],[TOTAL CAJA]]>caja_diaria[[#This Row],[Total arqueo]],"",ABS(caja_diaria[[#This Row],[TOTAL CAJA]]-caja_diaria[[#This Row],[Total arqueo]])),"")))
```


### `AZ` — Descuadre Tarjeta Acumulado

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,"",IFERROR((IF(caja_diaria[[#This Row],[Descuadre Tarjeta]]="",0,caja_diaria[[#This Row],[Descuadre Tarjeta]])+IFERROR(IF(caja_diaria[[#This Row],[Dia]]=1,SUMIFS(caja_diaria[Descuadre Tarjeta Acumulado],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Descuadre Tarjeta Acumulado],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),IF(AND(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=0,SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1),SUMIFS(caja_diaria[Descuadre Tarjeta Acumulado],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Descuadre Tarjeta Acumulado],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto], caja_diaria[Dia],_xlfn.MINIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Descuadre Tarjeta Acumulado],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),""))))),"")),"")))
```


### `BA` — Descuadre Efectivo Acumulado

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,"",IFERROR((IF(caja_diaria[[#This Row],[Falta Dinero]]="",0,caja_diaria[[#This Row],[Falta Dinero]])+IF(caja_diaria[[#This Row],[Sobra Dinero]]="",0,caja_diaria[[#This Row],[Sobra Dinero]])+IFERROR(IF(caja_diaria[[#This Row],[Dia]]=1,SUMIFS(caja_diaria[Descuadre Efectivo Acumulado],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Descuadre Efectivo Acumulado],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),IF(AND(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=0,SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1),SUMIFS(caja_diaria[Descuadre Efectivo Acumulado],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Descuadre Efectivo Acumulado],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto], caja_diaria[Dia],_xlfn.MINIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Descuadre Efectivo Acumulado],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),""))))),"")),"")))
```


### `BB` — Acumulado de Pendientes

```excel
=IF(caja_diaria[[#This Row],[Abierto]]=0,"",IF(caja_diaria[[#This Row],[FECHA]]<$AW$5,"",IFERROR((IF(caja_diaria[[#This Row],[A Cuenta]]="",0,caja_diaria[[#This Row],[A Cuenta]])+IFERROR(IF(caja_diaria[[#This Row],[Dia]]=1,SUMIFS(caja_diaria[Acumulado de Pendientes],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Acumulado de Pendientes],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),IF(AND(SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=0,SUMIFS(caja_diaria[Abierto],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1),SUMIFS(caja_diaria[Acumulado de Pendientes],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Dia],caja_diaria[[#This Row],[Dia]]-2,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Acumulado de Pendientes],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]] -1,caja_diaria[Dia semana],_xlfn.MAXIFS(caja_diaria[Dia semana],caja_diaria[Semana],caja_diaria[[#This Row],[Semana]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),IF(SUMIFS(caja_diaria[Abierto], caja_diaria[Dia],_xlfn.MINIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Mes],caja_diaria[[#This Row],[Mes]],caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]])=1,SUMIFS(caja_diaria[Acumulado de Pendientes],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]] -1,caja_diaria[Dia],_xlfn.MAXIFS(caja_diaria[Dia],caja_diaria[Mes],caja_diaria[[#This Row],[Mes]]-1,caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]],caja_diaria[Abierto],1),caja_diaria[Nº Tpv],caja_diaria[[#This Row],[Nº Tpv]]),""))))),"")),"")))
```
