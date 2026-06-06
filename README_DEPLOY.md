# Generador de cuadro Word

App web para subir un Excel de embarque y descargar un Excel con el cuadro final.

## Subir a Vercel

1. Crea un repositorio con estos archivos principales:
   - `app.py`
   - `automatizar_cuadro.py`
   - `requirements.txt`
   - `vercel.json`
   - `.vercelignore`
2. Entra a Vercel y crea un nuevo proyecto desde ese repositorio.
3. No necesitas configurar build command.
4. Deploy.

## Uso

1. Abre la URL de Vercel.
2. Sube el Excel recibido.
3. Descarga el archivo generado.

El archivo descargado incluye:
- `Cuadro_Word`
- `Datos_Contenedores`

En `Datos_Contenedores` se puede completar `TARA MT` o `GROSS MANUAL MT`.

## Nota

El limite de subida configurado en `app.py` es de 8 MB.
