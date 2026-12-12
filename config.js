/* Configuracion de la app (publica). Solo contiene el identificador de aplicacion.
   Las rutas de tus carpetas y Excel viven en tu OneDrive, en el archivo "colecciones.json"
   (por defecto en la carpeta Colecciones de la raiz de tu OneDrive), y no se publican. */
window.GM_CONFIG = {
  clientId: "PEGA-AQUI-EL-ID-DE-APLICACION",
  authority: "https://login.microsoftonline.com/consumers",
  indice: "Colecciones/colecciones.json",
  colecciones: []
};
