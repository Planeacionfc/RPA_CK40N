import webview  

# Función que importa y ejecuta la función main() de CK40N.py
def run_ck40n(self, ticket, referencias, centros):
    from CK40N import main
    return main(self, ticket, referencias, centros)


# Clase para manejar las funciones desde la interfaz web
class ApiCK40N:
   def process_data_ck40n(self, ticket, referencias, centros):
      # Convertir referencias y centro a listas si no lo son
      if isinstance(referencias, str):
         referencias = referencias.splitlines()
      if isinstance(centros, str):
         centros = centros.split(',')
      return run_ck40n(self, ticket, referencias, centros)

# Función principal
def main():
   api = ApiCK40N()
   webview.create_window(
      'Bot CK40N', 
      html=open('templates/formCK40N.html').read(), 
      js_api=api,
      width=800,
      height=650,
   )
   webview.start()

# Ejecutar la función principal
if __name__ == '__main__':
   main()
