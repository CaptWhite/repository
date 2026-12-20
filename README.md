# React Graph Tutorial

Aplicación React/Vite para consultar recursos de OneDrive mediante Microsoft Graph.

## Ejecución con Docker Compose

El proyecto utiliza el servicio `graph-tutorial` definido en `docker-compose.yml`.

La imagen se construye en dos fases:

1. Node instala las dependencias y compila la aplicación Vite.
2. Nginx sirve el contenido generado de `dist`.

Las variables `VITE_MS_CLIENT_ID` y `VITE_REDIRECT_URI` se utilizan durante la compilación. `VITE_MS_CLIENT_ID` debe estar definida en el fichero `.env` del proyecto:

```env
VITE_MS_CLIENT_ID=TU_APPLICATION_CLIENT_ID
```

Con `npm run dev`, la URI de redirección predeterminada es:

```text
http://localhost:3000/auth/redirect
```

En Docker Compose se utiliza `http://localhost:9090/auth/redirect`, que se pasa automáticamente como argumento de compilación.

Para construir y arrancar el contenedor:

```powershell
docker compose up --build -d
```

La aplicación queda disponible en:

```text
http://localhost:9090
```

El puerto del equipo `9090` se enlaza con el puerto `80` del contenedor:

```yaml
ports:
  - "9090:80"
```

El contenedor se configura con `restart: unless-stopped`, por lo que Docker intentará mantenerlo activo salvo que se detenga explícitamente.

Para consultar el estado:

```powershell
docker compose ps
```

Para ver los registros:

```powershell
docker compose logs -f graph-tutorial
```

Para detenerlo:

```powershell
docker compose down
```

Nginx está configurado para devolver `index.html` cuando se accede directamente a una ruta de React, como `/library`, `/subjects` o `/sciences`.

## Despliegue mediante GitHub Actions

El workflow `.github/workflows/cd-ci-hostinger.yml` pasa las variables de Vite durante la construcción de la imagen:

```yaml
VITE_MS_CLIENT_ID=${{ secrets.VITE_MS_CLIENT_ID }}
VITE_REDIRECT_URI=https://repository.captwhite.com/auth/redirect
```

`VITE_MS_CLIENT_ID` debe existir como secreto del repositorio de GitHub. Estas variables deben estar disponibles durante `docker/build-push-action`; añadirlas únicamente al contenedor después de construir la imagen no modifica el JavaScript ya generado por Vite.
