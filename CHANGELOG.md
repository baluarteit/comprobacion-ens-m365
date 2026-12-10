# Cambios

## 0.3.2 (10 dic 2026)
- Primera versión pública. Pie del informe y de la consola con el enlace del proyecto.

## 0.3.1
- La comprobación 01 avisa si la directiva de MFA excluye al rol Administrador global.
- Explica qué cuentas sin licencia quedan en las comprobaciones 03 y 05.

## 0.3
- La comprobación 01 detecta directivas de MFA limitadas por ubicación y roles excluidos (antes podía dar "Cumple" por error).
- Las cuentas se clasifican en persona o servicio, buzón compartido y sala o recurso.

## 0.2
- Solo cuenta las cuentas habilitadas y separa las que tienen licencia.
- Listas completas en `detalle-XX.csv`.
- Nuevas revisiones: SMTP AUTH (02), excepciones de reenvío (08) y corrección concreta por dominio (09).
- Un solo inicio de sesión reutilizado para Exchange y parámetro `-UserPrincipalName`.

## 0.1
- 10 comprobaciones de solo lectura con informe HTML y CSV.
