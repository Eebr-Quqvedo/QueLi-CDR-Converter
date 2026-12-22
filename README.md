# QueLi-CDR-Converter
Aplicativo para Windows que convierte archivos CDR (CorelDRAW) a versiones anteriores.


QueLi CDR Converter
Desarrollo: Eber Antonio Quevedo Lizama

Requisitos
Windows 10 u 11, Windows PowerShell 5.1 y una instalación de
CorelDRAW con el componente de automatización COM registrado.

<img width="801" height="896" alt="Captura de pantalla 2026-12-22 104251" src="https://github.com/user-attachments/assets/eb091027-57b2-4cf9-a5e7-33d24d771f27" />


Uso
1. Extrae el ZIP completo.
2. Haz doble clic en Abrir-QueLi-CDR.vbs desde la carpeta extraída.
   La interfaz se abre con PowerShell en segundo plano.
3. Agrega uno o varios archivos .cdr y elige en qué versión quieres abrirlos.
4. Pulsa Convertir archivos. Se guardan en la carpeta del primer archivo,
   o en la que elijas en Carpeta de las copias.
5. Pulsa Ver copias guardadas para encontrarlas.

Un archivo diseño.cdr se guarda como diseño_v17.cdr si eliges X7.
Si ese nombre ya existe, la app agrega un número. Los originales
se conservan y el procesamiento se realiza en tu equipo.

Elige una versión de salida que aparezca en Guardar como en tu
instalación de CorelDRAW. El menú de la app incluye versiones
históricas y cada instalación puede admitir un rango distinto.
CorelDRAW debe poder abrir el archivo de origen. Si ya tienes
abierto ese mismo archivo, ciérralo antes de convertirlo.
Algunas fuentes o efectos pueden verse distintos en versiones
anteriores. Abre la copia en la versión de destino para revisarla.

El iniciador configura la ejecución de scripts solo para la sesión
de PowerShell de la app. Si el equipo tiene una directiva de grupo
que exige scripts firmados, esa directiva sigue teniendo prioridad.

**Full Changelog**: https://github.com/Eebr-Quqvedo/QueLi-CDR-Converter/commits/v1.0

