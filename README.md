# Fútbol con los colegas

App para registrar los partidos de fútbol con amigos: registro de partidos,
clasificación, creador de equipos equilibrados, historial por jugador,
enfrentamientos directos, evolución de puntos y gestión por temporadas.

Los datos se guardan en el propio dispositivo (`localStorage`), no hay
servidor ni base de datos: cada persona que instale la app tiene su propia
copia de los datos en su móvil.

## Desarrollo local

```bash
npm install
npm run dev
```

## Compilar para producción

```bash
npm run build
npm run preview
```

## Desplegar e instalar en el móvil

Ver la guía paso a paso que te dio Claude en la conversación (subir a
GitHub → desplegar en Vercel → "Añadir a pantalla de inicio" desde el
móvil).
