"""Cliente do gspread que espera quando o Google Sheets recusa por cota.

A cota é por minuto e por conta de serviço, e a mesma conta atende vários
robôs. O 429 significa que o pedido não foi executado, então repetir é seguro
até para gravar e apagar linha. Os outros erros não são repetidos aqui.
"""
import random
import time

from gspread.exceptions import APIError
from gspread.http_client import HTTPClient

ESPERAS = (15, 30, 60, 60, 60)


class ClienteComEspera(HTTPClient):
    def request(self, *args, **kwargs):
        for espera in ESPERAS:
            try:
                return super().request(*args, **kwargs)
            except APIError as e:
                if e.response.status_code != 429:
                    raise
                print(f"cota do Sheets estourada (429); nova tentativa em {espera}s")
                time.sleep(espera + random.random())
        return super().request(*args, **kwargs)
