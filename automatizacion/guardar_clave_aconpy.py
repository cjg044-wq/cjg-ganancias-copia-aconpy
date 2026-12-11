"""Guarda el usuario y la clave de Aconpy en el Administrador de credenciales de Windows
(«EstudioCJG Aconpy»), para que la descarga ingrese sola.

Uso (en la terminal de Windows, no desde una sesión de Claude):
    python guardar_clave_aconpy.py            -> pide mail y clave (la clave no se ve al escribir)
    python guardar_clave_aconpy.py --borrar   -> la borra
La clave no se imprime ni se guarda en ningún archivo.
"""
import getpass, sys
import keyring

SERVICIO = "EstudioCJG Aconpy"

if "--borrar" in sys.argv:
    mail = keyring.get_password(SERVICIO, "__usuario__")
    for u in filter(None, [mail, "__usuario__"]):
        try: keyring.delete_password(SERVICIO, u)
        except Exception: pass
    print("Credencial de Aconpy borrada.")
    sys.exit(0)

mail = input("Mail de Aconpy: ").strip()
clave = getpass.getpass("Clave de Aconpy (no se ve al escribir): ")
if not mail or not clave:
    print("Falta el mail o la clave; no se guardó nada."); sys.exit(1)
keyring.set_password(SERVICIO, "__usuario__", mail)
keyring.set_password(SERVICIO, mail, clave)
print(f"Guardado en el Administrador de credenciales de Windows ({SERVICIO}).")
