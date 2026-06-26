import tkinter as tk
from tkinter import filedialog, messagebox
import win32com.client
import os
import time
import subprocess
import sys


def obtener_ruta_recurso(ruta_relativa):
    try:
        ruta_base = sys._MEIPASS
    except Exception:
        ruta_base = os.path.abspath(".")
    return os.path.join(ruta_base, ruta_relativa)


def limpiar_entorno_autocad():
    CREATE_NO_WINDOW = 0x08000000
    try:
        salida = subprocess.check_output(
            'tasklist', text=True, creationflags=CREATE_NO_WINDOW)
        if 'acad.exe' in salida.lower():
            respuesta = messagebox.askyesno(
                "AutoCAD en ejecución detectado",
                "Se ha detectado que AutoCAD está abierto o hay un proceso bloqueado en segundo plano.\n\n"
                "Para evitar errores, se recomienda forzar su cierre antes de continuar.\n\n"
                "⚠️ ADVERTENCIA: Si tienes otros planos abiertos, perderás los cambios no guardados.\n\n"
                "¿Deseas forzar el cierre de AutoCAD ahora?"
            )
            if respuesta:
                subprocess.call('taskkill /f /im acad.exe',
                                creationflags=CREATE_NO_WINDOW)
                time.sleep(2)
            else:
                return False
    except Exception:
        pass
    return True


def procesar_dwg():
    file_path = filedialog.askopenfilename(
        title="Selecciona el archivo DWG",
        filetypes=[("Archivos DWG", "*.dwg")]
    )
    if not file_path:
        return

    file_path = os.path.normpath(file_path)
    directorio_base = os.path.dirname(file_path)
    nombre_base = os.path.splitext(os.path.basename(file_path))[0]

    txt_path = os.path.join(directorio_base, f"{nombre_base}_textos.txt")
    dwg_residual_path = os.path.join(
        directorio_base, f"{nombre_base}_residual.dwg")

    try:
        with open(file_path, 'a'):
            pass
    except PermissionError:
        messagebox.showwarning(
            "Archivo en Uso / Abierto",
            "El archivo DWG seleccionado ya está abierto o bloqueado por el sistema.\n\n"
            "Por favor, CIERRA el plano completamente antes de ejecutar el programa."
        )
        return
    except Exception as e:
        messagebox.showerror("Error de Archivo",
                             f"No se pudo acceder al archivo:\n{e}")
        return

    if not limpiar_entorno_autocad():
        return

    # --- INICIO DE OPTIMIZACIÓN PURA EN PYTHON ---
    # Usamos un diccionario (Hash Map) para búsquedas instantáneas O(1)
    capas_validas = {f"con{i}": f"Con{i}" for i in range(1, 16)}
    textos_extraidos = {capa: [] for capa in capas_validas.values()}
    entidades_a_borrar = []

    try:
        try:
            acad = win32com.client.GetActiveObject("AutoCAD.Application")
        except Exception:
            acad = win32com.client.Dispatch("AutoCAD.Application")

        try:
            acad.Visible = True
        except Exception:
            pass

        try:
            doc = acad.Documents.Open(file_path)
            time.sleep(1.5)
        except Exception as e:
            messagebox.showerror("Error de Apertura en CAD",
                                 f"AutoCAD no pudo abrir el plano.\nDetalles: {e}")
            return

        model_space = doc.ModelSpace

        # Bucle V1.0 original pero super-optimizado
        for entidad in model_space:
            try:
                # 1. Obtenemos la capa y la pasamos a minúscula (1 sola llamada a AutoCAD)
                capa_lower = entidad.Layer.lower()

                # 2. Búsqueda instantánea en el diccionario de Python (Toma microsegundos)
                if capa_lower in capas_validas:
                    # 3. Solo si es una de nuestras capas, preguntamos qué tipo de objeto es
                    tipo = entidad.EntityName
                    if tipo == "AcDbText" or tipo == "AcDbMText":
                        capa_real = capas_validas[capa_lower]
                        textos_extraidos[capa_real].append(entidad.TextString)
                        entidades_a_borrar.append(entidad)
            except Exception:
                # Cualquier objeto corrupto se salta silenciosamente
                continue

        # --- FIN DE EXTRACCIÓN ---

        hubo_datos = False
        with open(txt_path, 'w', encoding='utf-8') as f:
            for capa in capas_validas.values():
                textos = textos_extraidos[capa]
                if textos:
                    hubo_datos = True
                    f.write(f"{capa}\n")
                    for texto in textos:
                        f.write(f"{texto}\n")
                    f.write(
                        "/-----------------------------------------------------------\n")

        if not hubo_datos:
            if os.path.exists(txt_path):
                os.remove(txt_path)
            doc.Close(False)
            messagebox.showinfo(
                "Sin resultados", "No se encontraron textos en las capas especificadas (Con1 a Con15).")
            return

        # Borrado limpio de las entidades
        for entidad in entidades_a_borrar:
            try:
                entidad.Delete()
            except Exception:
                pass

        if os.path.exists(dwg_residual_path):
            try:
                os.remove(dwg_residual_path)
            except PermissionError:
                messagebox.showerror(
                    "Error", "No se puede sobreescribir el archivo residual anterior porque está abierto. Ciérralo e intenta de nuevo.")
                doc.Close(False)
                return

        doc.SaveAs(dwg_residual_path)
        time.sleep(0.5)
        doc.Close(False)

        messagebox.showinfo(
            "Proceso Completado",
            f"Procedimiento exitoso.\n\nSe han generado:\n- {os.path.basename(txt_path)}\n- {os.path.basename(dwg_residual_path)}"
        )

    except Exception as e:
        messagebox.showerror(
            "Error", f"Ocurrió un problema de comunicación con AutoCAD:\n\n{e}")


def mostrar_ayuda():
    texto_ayuda = (
        "Guía de Uso Rápido:\n\n"
        "1. Asegúrate de que el archivo DWG esté completamente CERRADO en AutoCAD antes de iniciar el proceso.\n\n"
        "2. Haz clic en el botón 'Abrir y ejecutar' para seleccionar tu archivo plano (.dwg).\n\n"
        "3. El programa extraerá de forma automática todos los elementos de texto presentes en las capas predefinidas llamadas (Con1, Con2 a Con15).\n\n"
        "4. Al finalizar, se guardarán dos archivos en el mismo directorio de origen:\n"
        "   - Un archivo de texto (.txt) ordenado con las lecturas de cada capa.\n"
        "   - Un archivo de dibujo (_residual.dwg) que conserva toda la geometría original excepto los textos extraídos.\n\n"
        "Nota: Las capas del espectro Con1-Con15 que no contengan información o no existan en el modelo no serán incluidas en el reporte."
    )
    messagebox.showinfo("Guía del Usuario", texto_ayuda)


def iniciar_interfaz():
    root = tk.Tk()
    root.title("Extractor de Textos CAD")

    try:
        root.iconbitmap(obtener_ruta_recurso('extractor_icon.ico'))
    except Exception:
        pass

    root.geometry("400x150")
    root.resizable(False, False)
    root.eval('tk::PlaceWindow . center')

    etiqueta = tk.Label(
        root,
        text="Lectura y extracción automatizada de textos \nen archivos DWG",
        font=("Arial", 10, "bold"),
        pady=15
    )
    etiqueta.pack()

    frame_botones = tk.Frame(root)
    frame_botones.pack(pady=10)

    boton_ejecutar = tk.Button(
        frame_botones,
        text="Abrir y ejecutar",
        command=procesar_dwg,
        bg="#005A9E",
        fg="white",
        font=("Arial", 10, "bold"),
        padx=15,
        pady=5
    )
    boton_ejecutar.pack(side=tk.LEFT, padx=10)

    boton_ayuda = tk.Button(
        frame_botones,
        text="Ayuda",
        command=mostrar_ayuda,
        bg="#F3F2F1",
        fg="#323130",
        font=("Arial", 10, "bold"),
        padx=15,
        pady=5
    )
    boton_ayuda.pack(side=tk.LEFT, padx=10)

    root.mainloop()


if __name__ == "__main__":
    iniciar_interfaz()
