# VCB_REPORT_APP - base de integracion (Etapa 1)

Esta carpeta consolida V8 corregida (probada por Joseph en Windows) y el publicador V9 (SIN PROBAR). No es un paquete listo para usuarios finales.

## Contenido
- vcb_report_v4.py: Oracle, reglas de proveedores, Excel y auditoria.
- vcb_report_v5.py: generacion local con fecha fiscal.
- vcb_shared_v6.py: exploracion de reportes (lectura).
- vcb_publish_v7.py: validaciones reutilizadas por V8 y V9.
- vcb_local_v8.py: flujo local probado; dry run por defecto.
- vcb_publish_v9.py: publicacion separada, NO VALIDADA; dry run por defecto.
- fiscal_calendar.py, VCBList.sql: calendario y consulta.
- project_manifest.json, variables.json: configuracion inicial de Setup Manager y Email Service.
- requirements.txt: PROVISIONAL; NO instalar dependencias todavia.

## Estado y seguridad
- V8 fue validada en el equipo del desarrollador, no en este entorno ni en otra PC.
- V9 NO ha sido probada. No usar --publish hasta completar pruebas locales de duplicados, integridad y fallos.
- No se incluyen credenciales, reportes financieros, Email Service ni Setup Manager.
- El codigo Oracle actual requiere VCB_ORACLE_USER, VCB_ORACLE_PASSWORD y VCB_ORACLE_DSN; keyring aun NO esta integrado en V8.
- No ejecutar con carpeta corporativa durante esta etapa.

## Primera verificacion sin escritura
Desde PowerShell, en esta carpeta:
  py -3.11 -m py_compile vcb_local_v8.py vcb_publish_v9.py

Desde el repositorio setup_service, ejecutar diagnostico apuntando al project_manifest.json de esta carpeta (sin --apply).

## Pendientes
1. Verificar y completar requirements.txt y distribucion instalable de Email Service.
2. Crear .venv con Setup Manager y validar imports.
3. Integrar keyring para Oracle y configurar DSN por usuario.
4. Probar V9 en carpeta local aislada antes de cualquier publicacion real.
5. Agregar lanzador y API de correo cuando lo anterior este validado.

No renombrar scripts por ahora: sus imports dependen de los nombres actuales.
