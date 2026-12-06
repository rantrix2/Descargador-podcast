<p align="center">
  <img src="podarca.svg" width="120" alt="Logo de PodArca">
</p>

<h1 align="center">PodArca</h1>
<p align="center"><em>Tus podcasts, a salvo.</em></p>

Aplicación de escritorio para guardar en tu equipo canales, listas y episodios sueltos de
[iVoox](https://www.ivoox.com). Pensada para Windows.

Pero si tienes conexion por favor reproducelos desde ivoox para mantener el apoyo a los canales mediante visitas.

Este proyecto empezó como un proyecto personal para mantener copias de seguridad para que nuestros podcast favoritos no terminen en el olvido 

> Proyecto personal, **no afiliado a iVoox**.

## Características

**Qué puedes descargar**
- Canales completos, listas de iVoox (en su orden) y episodios sueltos.
- Todo, los últimos N, un rango de números, un rango de fechas o solo los de mecenas.
- Selección a mano con casillas y buscador.
- Cola de descargas: pega varias URLs, una por línea.

**Descarga fiable**
- Reanuda episodios cortados y se salta los ya descargados.
- *Solo novedades*: al actualizar un canal se detiene al llegar a lo que ya tienes.
- Pausar, continuar, finalizar y *Reintentar fallidos*.
- No deja MP3 a medias: descarga a un `.part` y lo renombra al terminar.

**Ritmo y apagado**
- *Espera entre episodios*: descarga uno, espera el tiempo que elijas (30 s, 2 min, 10 min… o el
  que escribas) y sigue con el siguiente. Se puede cambiar durante la descarga.
- *Al terminar*: no hacer nada, **apagar** o **hibernar** el equipo, con una cuenta atrás de
  60 segundos para cancelar. Si pulsas *Finalizar*, no se apaga. Siempre vuelve a «No hacer nada»
  al abrir el programa. Para hibernar, Windows debe tenerlo activado (`powercfg /h on`).

**Tu biblioteca**
- Vista previa con portada, autor y número de episodios.
- *Biblioteca* con tus canales y listas, y búsqueda de novedades con un clic.
- *Completar datos*: rellena desde iVoox lo que falte en la lista, sin volver a descargar audio.
- Lista `episodios.xlsx` con portadas, fechas, duración, estado, enlaces y la descripción completa de cada episodio.
- Etiquetas ID3 y carátula; numeración y fecha opcionales en el nombre del archivo.

**Episodios para mecenas**
- Si apoyas un canal, puedes iniciar sesión con **tu cuenta** y descargar los episodios
  a los que tienes acceso.
- Sin sesión o sin acceso no se descargan: quedan marcados con 🔒 en la lista.
  Tampoco se guardan las muestras como si fueran el episodio completo.

## Instalación

### Ejecutable para Windows

Descarga `PodArca.exe` desde la página de
[Releases](https://github.com/rantrix2/Descargador-podcast/releases) y ejecútalo.
No necesita Python. Para iniciar sesión se usa el Edge o Chrome que ya tengas instalado.

El ejecutable no está firmado, así que Windows SmartScreen puede mostrar un aviso.
Si prefieres no usarlo, ejecuta o compila el código tú mismo.

### Desde el código

Requiere Python 3.10 o superior.

```bash
git clone https://github.com/rantrix2/Descargador-podcast.git
cd Descargador-podcast
pip install -r requirements.txt
python podarca.py
```

No hace falta ejecutar `playwright install` si tienes Edge o Chrome.

## Uso

1. Copia en iVoox la URL de un canal, una lista o uno o varios episodios.
2. Pégala en **Descargar**.
3. Elige la carpeta de destino y, si quieres, el nombre de la subcarpeta.
4. Elige qué descargar y pulsa **Descargar**.

| Tipo | Cómo es la URL |
|---|---|
| Canal | `…ivoox.com/podcast-nombre_sq_f1234567_1.html` |
| Lista | contiene `_bk_list_` |
| Episodio | contiene `_rf_` |

En las listas, la fecha y si un episodio es de mecenas solo se conocen al abrir cada ficha.

### Sesión de mecenas

En **Ajustes → Iniciar sesión…** se abre una ventana del navegador en la web de iVoox.
La contraseña la escribes allí: el programa no la ve ni la guarda.

Como alternativa puedes cargar las cookies con **Importar** (desde el navegador),
**Pegar…** o **Archivo…**.

### Completar datos de la lista

Si tienes canales descargados con una versión anterior (o episodios con huecos en el Excel),
pulsa **🧩 Completar datos del Excel** en *Descargar*, o **Completar datos** en la tarjeta del canal
en la *Biblioteca*. El programa abre en iVoox la ficha de cada episodio incompleto y rellena lo que
falte (título, fecha, duración, descripción, portada…) **sin volver a descargar el audio** y sin
cambiar lo que ya estaba escrito. Cierra el Excel antes de pulsarlo.

## Qué se guarda y dónde

En cada carpeta de descarga:

| Archivo | Contenido |
|---|---|
| `*.mp3` | Los episodios |
| `episodios.xlsx` (o `.csv`) | Lista de episodios |
| `portadas/` | Imágenes |
| `.ivoox_descargados.txt`, `.ivoox_episodios.json` | Registro para reanudar y generar la lista |
| `ivoox_descarga.log` | Registro de las ejecuciones |

La configuración está en `%APPDATA%\PodArca` (en otros sistemas, `~/.config/PodArca`).
Si activas *Recordar sesión*, las cookies se guardan en `sesion.dat`: en Windows cifradas con
DPAPI para tu usuario; en otros sistemas, **sin cifrar**, con permisos solo para tu usuario.

⚠️ Las cookies dan acceso a tu cuenta. No las compartas ni las adjuntes en una incidencia.

## Crear el ejecutable

En Windows, haz doble clic en `construir.bat`: comprueba que tienes Python 3.10 o superior,
instala las dependencias y compila. O ejecuta a mano:

```bash
pip install -r requirements.txt pyinstaller
pyinstaller --noconfirm podarca.spec
```

El resultado queda en `dist/PodArca.exe`. Publícalo en una *Release* de GitHub; no lo subas al repositorio.

## Problemas frecuentes

| Síntoma | Causa y solución |
|---|---|
| iVoox rechaza la petición (502) | Comprueba que está instalado `curl_cffi` y espera unos minutos. |
| Episodio con 🔒 | Es de mecenas: inicia sesión con una cuenta que apoye el canal y reintenta. |
| La sesión ha caducado | Vuelve a iniciar sesión y continúa la descarga. |
| No se actualiza el Excel | Ciérralo y pulsa **Actualizar Excel**. |
| No funciona **Importar** | Chrome y Edge suelen bloquear la lectura de cookies: usa **Iniciar sesión…**. |
| No se encontraron episodios | Revisa que la URL sea de un canal, lista o episodio. |

## Uso responsable

- Es para **uso personal**: escuchar sin conexión lo que ya tienes derecho a escuchar.
- **No desbloquea contenido de pago**: usa únicamente los permisos de tu propia cuenta.
- No redistribuyas los audios. Los derechos son de sus autores.
- Para conectarse, el programa se identifica como un navegador. Revisa las condiciones de uso
  de iVoox; usarlo es responsabilidad tuya.
- Si iVoox cambia su web, puede dejar de funcionar hasta que se actualice.

## Licencia

[GPL-3.0](LICENSE)
