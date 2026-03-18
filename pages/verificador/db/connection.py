import psycopg2
from contextlib import contextmanager

@contextmanager
def get_conn(db_config: dict):
    conn = psycopg2.connect(**db_config)
    try:
        yield conn
    finally:
        conn.close()
