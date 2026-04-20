import win32com.client

# Conectamos con el servidor usando su nombre (ProgID)
asistente = win32com.client.Dispatch("Python.MiServidorUtil")

# Usamos sus métodos como si fueran parte de este programa
print(asistente.saludar("Profe"))
resultado = asistente.sumar(10, 5)
print(f"El servidor sumó por mí: {resultado}")
