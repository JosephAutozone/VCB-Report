# Etapa 2 - Oracle keyring

Actualiza solamente vcb_report_v4.py y agrega vcb_oracle_config.py a VCB_REPORT_APP. Mantener respaldo de V8.

1. Desde VCB_REPORT_APP en PowerShell: .\.venv\Scripts\python.exe vcb_oracle_config.py setup
2. Escribe usuario, DSN y contrasena (oculta). Esto guarda la contrasena en keyring del usuario Windows y usuario/DSN en %LOCALAPPDATA%\VCBListReport\oracle.json.
3. Prueba sin conectar: .\.venv\Scripts\python.exe vcb_oracle_config.py status
4. Prueba conexion (solo SELECT 1 FROM dual): .\.venv\Scripts\python.exe vcb_oracle_config.py check

No correr VCB completo hasta verificar. No compartir el archivo local oracle.json si contiene detalles internos. El backend de keyring debe ser Windows Credential Manager; comprobar en el equipo corporativo. No enviar correo ni publicar.
