"""Mini-ayudante: MicroSIP lo ejecuta en cada evento y reenvia el nombre a AutoDial PRO (UDP local)."""
import socket
import sys

if len(sys.argv) > 1:
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    s.sendto(sys.argv[1].lower().encode("ascii", "ignore"), ("127.0.0.1", 47831))
