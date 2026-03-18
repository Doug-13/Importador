# hidden_imports.py
# Não importar pesado no runtime do menu!
# Apenas "referenciar" para o PyInstaller coletar.

if False:  # nunca executa em runtime
    import uuid
    import tkinter.ttk
    import tkinter.font

    import pandas

    import psycopg2
    import psycopg2.sql
    import psycopg2.extras

    import customtkinter
    from PIL import Image

    import openpyxl
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter

    from azure.storage.blob import BlobServiceClient, ContentSettings
