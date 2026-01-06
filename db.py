from datetime import datetime
import os
import sqlite3

def calc_num():

    # Conectar a la base de datos (se crea si no existe)
    conn = sqlite3.connect('app_data.db')
    cursor = conn.cursor()

    global numeros_utilizados
    fecha_actual = datetime.now().strftime('%d.%m.%y')

    # Leer la fecha del último uso desde la base de datos
    cursor.execute('SELECT date FROM date_table WHERE id = 1')
    result = cursor.fetchone()
    fecha_ultimo_uso = result[0] if result else ''

    # Si la fecha ha cambiado, reinicia la lista de números utilizados
    if fecha_actual != fecha_ultimo_uso:
        numeros_utilizados = []
        cursor.execute('REPLACE INTO date_table (id, date) VALUES (1, ?)', (fecha_actual,))
        cursor.execute('DELETE FROM numbers_table')
        conn.commit()

    # Leer los números utilizados desde la base de datos si no están en la lista
    cursor.execute('SELECT number FROM numbers_table')
    numeros_utilizados = [row[0] for row in cursor.fetchall()]

    # Calcular el siguiente número secuencial
    if numeros_utilizados:
        siguiente_numero = max(numeros_utilizados) + 1
    else:
        siguiente_numero = 1

    # Asegurar que el número sea de dos dígitos
    siguiente_numero_str = f'{siguiente_numero:02d}'

    numeros_utilizados.append(siguiente_numero)

    # Guardar los números utilizados en la base de datos
    cursor.execute('INSERT INTO numbers_table (number) VALUES (?)', (siguiente_numero,))
    conn.commit()

    return siguiente_numero_str

