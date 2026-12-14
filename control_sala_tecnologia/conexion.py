
import paramiko

from pathlib import Path
from getpass import getpass


def conectar_equipo(equipo, password=None):

    ssh = paramiko.SSHClient()

    ssh.load_system_host_keys()

    known_hosts = Path.home() / ".ssh" / "known_hosts"

    if known_hosts.exists():
        ssh.load_system_host_keys(str(known_hosts))

    ssh.set_missing_host_key_policy(
        paramiko.RejectPolicy()
    )

    if password is None:
        password = getpass(
            f"Contraseña de {equipo['nombre']}: "
        )

    try:

        ssh.connect(
            hostname=equipo["ip"],
            port=equipo.get("puerto", 22),
            username=equipo["usuario"],
            password=password,
            timeout=15,
            auth_timeout=30,
            banner_timeout=30,
            allow_agent=False,
            look_for_keys=False
        )

        ssh.get_transport().set_keepalive(30)

        print(
            f"CONEXION EXITOSA: {equipo['nombre']}"
        )

        return ssh

    except Exception:

        ssh.close()
        raise


def ejecutar_comando(ssh, comando, timeout=180):

    stdin, stdout, stderr = ssh.exec_command(
        comando,
        timeout=timeout
    )

    resultado = stdout.read().decode(
        "utf-8",
        errors="replace"
    )

    error = stderr.read().decode(
        "utf-8",
        errors="replace"
    )

    codigo = stdout.channel.recv_exit_status()

    return {
        "resultado": resultado,
        "error": error,
        "codigo": codigo
    }
