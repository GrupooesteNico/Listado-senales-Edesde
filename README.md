# Listado de señales

Programa que lee los **esquemas funcionales** (PDF de AutoCAD) o el **tablero de interconexión**
y arma el listado de señales en Excel.

## Qué genera
- **Modo RTAC**: nombres `Campo_kV_Señal` por módulo y canal, offsets DI/DO, pestaña DNP
  (un BO por equipo), hojas listas para pegar en el RTAC y los `.txt` de mapeo.
- **Modo Normalizado**: tags y código SCADA según `reglas.xlsx`.
- Hoja **REVISAR** con lo que hay que decidir, y revisión a mano desde la ventana
  (marcar como bien, editar nombres).

## Cómo armar el programa
1. Descargar los archivos (botón verde **Code → Download ZIP**) y descomprimirlos.
2. Doble clic en `ARMAR_EXE.bat`. La primera vez instala lo necesario (Python, Tesseract) y tarda unos minutos.
3. El programa queda en `dist\ListadoSenales\ListadoSenales.exe`.

Más detalle en `LEEME_PRIMERO.txt` (armado) y `LEEME_USUARIOS.txt` (uso).
