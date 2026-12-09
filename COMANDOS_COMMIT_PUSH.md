# Comandos para hacer commit y push

Abre PowerShell en la carpeta del proyecto y ejecuta:

```powershell
cd "C:\Users\HP I5\Documents\Dashboard_Informe_Gerencial"

# Revisa los cambios que se incluirán
git status

# Prepara el dashboard y esta guía
git add .gitignore requirements.txt generar_reporte.py docs/index.html COMANDOS_COMMIT_PUSH.md

# Guarda los cambios en un commit
git commit -m "Agregar dashboard ejecutivo gerencial"

# Publica el commit en GitHub (rama main)
git push origin main
```

Si Git indica que no hay cambios para confirmar, revisa `git status`: puede que los archivos ya estén incluidos en un commit.
