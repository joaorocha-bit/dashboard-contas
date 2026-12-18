from datetime import datetime
from zoneinfo import ZoneInfo

from app import carregar_dados, registrar_snapshot_historico

TZ_BR = ZoneInfo("America/Sao_Paulo")


def main():
    agora_br = datetime.now(TZ_BR)
    _, base = carregar_dados()
    ok, msg = registrar_snapshot_historico(base, momento=agora_br, forcar=False)
    print(f"[{agora_br.strftime('%Y-%m-%d %H:%M:%S')}] {msg}")


if __name__ == "__main__":
    main()