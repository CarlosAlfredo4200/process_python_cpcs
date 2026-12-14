1. Crear el entorno virtual:    python -m venv .venv
2. Activar el entorno virtual:  .\.venv\Scripts\Activate.ps1
3. Actualizar pip:              python -m pip install --upgrade pip
4. Instalar las librerías:      pip install paramiko openpyxl python-dotenv
    
    Librería	Función
    paramiko	Conectarnos remotamente a los Mac mediante SSH.
    openpyxl	Generar informes de mantenimiento en Excel.
    python-dotenv	Gestionar variables de configuración.

5. Guardar las dependencias:    pip freeze > requirements.txt
6. Verificar la instalación:    pip list

-------  Fase 2 de CPCS Mac Manager: conexión remota con el primer Mac.----------

Vamos a trabajar inicialmente con un solo equipo para comprobar la comunicación antes de administrar toda la sala de sistemas.

1. Crear la estructura del proyecto
Desde la terminal de Visual Studio Code, ejecuta:   mkdir config, scripts, reportes, logs

Crea los siguientes archivos:   New-Item main.py, conexion.py, .env, .gitignore
                                ew-Item config/equipos.json

1. Obtener la dirección IP:     ifconfig | grep "inet "
1. Comprobar la comunicación
Desde la terminal de Visual Studio Code en Windows, ejecuta:    Test-NetConnection 192.168.89.211 -Port 22
2. Conectarnos al Mac desde Windows
Ejecuta en la terminal de Visual Studio Code:   ssh tecnologia262601@192.168.89.211

Probemos algunos comandos remotos
Desde la terminal donde estás conectado, ejecuta los siguientes comandos.

Versión del sistema operativo:  1. Probemos algunos comandos remotos
Desde la terminal donde estás conectado, ejecuta los siguientes comandos.

Versión del sistema operativo:
sw_vers


Información del hardware:
system_profiler SPHardwareDataType


Aplicaciones instaladas:
ls -1 /Applications


Espacio de almacenamiento:
df -h /


Usuarios del computador:
ls -1 /Users


Permisos administrativos:
groups

----------------- 2. Crear el usuario desde Windows ---------------------
Conéctate al Mac desde la terminal de Visual Studio Code:   ssh tecnologia262601@192.168.89.211