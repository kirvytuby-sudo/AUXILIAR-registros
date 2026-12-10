@echo off
cd /d "C:\Users\irvin_x1nk6\Desktop\CLAUDE\NOMINA LA SANITARIA"
git add pages/4_Ventas_del_Dia.py
git commit -m "fix: columna cliente r[17] + matching por similitud

- Corrige columna: r[16]=Factura era incorrecto, ahora r[17]=Cliente
- Agrega _match_cliente(): busca por exactitud luego subcadena
  - 'T.EDENRED' -> 'Clientes T.EDENRED' (por subcadena)
  - 'T.EFECTIVALE' -> 'Clientes T.EFECTIVALE' (por subcadena)
  - 'Contado' -> 'Publico en General' (cuenta de efectivo)
  - Nombres exactos siguen funcionando igual
- 21/21 clientes de despachos encuentran cuenta en plantilla"
git push origin main
echo.
echo === LISTO ===
pause
