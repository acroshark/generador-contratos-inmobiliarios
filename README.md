# Generador de contratos inmobiliarios

Aplicación web en Flask que rellena modelos de documentos de alquiler a partir de un
formulario y los descarga en Word (`.docx`), listos para revisar y firmar:

- **Propuesta de arrendamiento**: la oferta del inquilino, con reserva, honorarios y
  el total que debe abonar antes de la firma.
- **Contrato de arrendamiento de temporada**, que sale de los mismos datos de la propuesta.
- **Contrato de arrendamiento de vivienda**, con su propio formulario.

## Para qué sirve

Está pensada para el día a día de una agencia inmobiliaria: en lugar de copiar un modelo y
repasar a mano nombres, importes y fechas, se rellenan los datos una sola vez y la
aplicación compone el documento. Por el camino:

- calcula el total a abonar antes de la firma (rentas adelantadas + fianza + honorarios);
- escribe los importes también en letra («mil doscientos euros»);
- pone las fechas en español («1 de octubre de 2026») y calcula la duración del contrato
  a partir de las fechas de inicio y fin;
- marca las casillas que tocan (vivienda o uso distinto, efectivo o transferencia) y
  prepara el bloque de firmas de las dos partes.

## Cómo funciona

- `app.py` (Flask) sirve los formularios, hechos con plantillas Jinja2 y Bootstrap 5.
- Al enviar un formulario se comprueban los campos obligatorios y python-docx compone el
  documento: márgenes, tipografía, cláusulas numeradas y firmas.
- El documento se crea en memoria y se descarga en el momento: la aplicación no guarda
  datos ni documentos y no usa base de datos.
- Los datos de la agencia mediadora que aparecen en los contratos (nombre, NIF, domicilio,
  representante y ciudad) se leen de variables de entorno. Si no se indican, se usan
  valores ficticios.

| Ruta | Qué hace |
| --- | --- |
| `/` | Elegir el tipo de documento |
| `/propuesta` | Formulario de la propuesta; descarga la propuesta o, con «Generar Contrato», el contrato de temporada |
| `/generar-contrato-arrendamiento` | Compone el contrato de temporada con los datos de la propuesta |
| `/contrato` | Formulario y descarga del contrato de vivienda |

## Puesta en marcha

Hace falta Python 3 (se desarrolló con Python 3.11).

```
python -m venv venv
venv\Scripts\activate            # en Linux o macOS: source venv/bin/activate
pip install -r requirements.txt
copy .env.example .env           # opcional; en Linux o macOS: cp .env.example .env
python app.py
```

Y abrir <http://127.0.0.1:5000> en el navegador.

## Configuración

Todo es opcional. Se puede poner en un fichero `.env` (se parte de `.env.example`, que no
lleva datos reales) o en variables de entorno.

| Variable | Para qué | Por defecto |
| --- | --- | --- |
| `SECRET_KEY` | Firma la sesión, que guarda los avisos de los formularios | Una al azar en cada arranque |
| `AGENCIA_NOMBRE`, `AGENCIA_NIF`, `AGENCIA_DOMICILIO`, `AGENCIA_REPRESENTANTE` | Datos de la agencia mediadora en los contratos | Ficticios |
| `AGENCIA_CIUDAD` | Lugar de firma del contrato de vivienda y jurisdicción si el formulario no la indica | `Ciudad Ejemplo` |
| `HOST`, `PORT` | Dirección y puerto del servidor (`0.0.0.0` lo abre a la red local) | `127.0.0.1`, `5000` |
| `FLASK_DEBUG` | `1` activa el modo de depuración (solo para desarrollar en local) | `0` |

## Estructura

```
app.py              rutas de Flask y composición de los documentos
templates/          formularios (Jinja2 + Bootstrap)
requirements.txt    dependencias de Python
.env.example        configuración de ejemplo, con valores ficticios
```

## Tecnologías

Python · Flask · Jinja2 · python-docx · num2words · python-dotenv · Bootstrap 5 · JavaScript

## Aviso

Los modelos de documento son orientativos y no sustituyen el asesoramiento jurídico:
conviene revisar cada documento antes de firmarlo. Los nombres y datos de ejemplo del
repositorio son ficticios.

## Autor

**Karreflow** · <https://www.karreflow.pro> · [hugo@karreflow.com](mailto:hugo@karreflow.com)

Todos los derechos reservados.
