class MiServidorCOM:
    # 1. Configuramos la identidad del servidor
    _reg_progid_ = "Python.MiServidorUtil" # Nombre fácil de recordar
    _reg_clsid_ = "{TU-GUID-AQUÍ}"         # El número que generaste en el Paso 1
    
    # 2. Listamos qué funciones podrá usar el cliente
    _public_methods_ = ['saludar', 'sumar']

    def saludar(self, nombre):
        return f"¡Hola {nombre}! Soy un servidor COM hecho en Python."

    def sumar(self, a, b):
        return a + b

# 3. Código para registrar el servidor en Windows
if __name__ == '__main__':
    import win32com.server.register
    win32com.server.register.UseCommandLine(MiServidorCOM)
