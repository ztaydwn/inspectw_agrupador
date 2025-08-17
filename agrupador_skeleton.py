"""
agrupador_skeleton.py
======================

Esqueleto de una aplicación de escritorio en Python para procesar
fotos exportadas desde la app InspectW, leer sus descripciones y
permitir al usuario agruparlas manualmente.  El programa utiliza
Tkinter (incluido con Python) y la librería Pillow (PIL) para
cargar y mostrar imágenes JPEG.  El código está organizado en
clases para facilitar su extensión y mantenimiento.  Para crear
un ejecutable de Windows, se pueden seguir las instrucciones
comentadas al final del archivo utilizando PyInstaller.

Nota: Este es sólo un esqueleto.  El programa no implementa todas
las funcionalidades posibles, pero provee la estructura básica para
que añadas la lógica de agrupación y guardado según tus criterios.
"""

import os
import zipfile
from dataclasses import dataclass, field
from typing import List, Dict, Optional
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

try:
    # Pillow (PIL) es necesaria para mostrar archivos JPEG con Tkinter.
    # Debes instalarla con pip: `pip install pillow`.
    from PIL import Image, ImageTk
except ImportError:
    raise SystemExit(
        "No se encontró Pillow. Instálala ejecutando 'pip install pillow' antes de usar esta aplicación."
    )


@dataclass
class PhotoRecord:
    """Representa una foto con su descripción y metadatos."""

    filename: str
    description: str
    taken_at: str
    image: Optional[Image.Image] = field(default=None, repr=False)

    def load_image(self, base_path: str, max_size: int = 512) -> None:
        """Carga la imagen desde disco y ajusta su tamaño para la vista previa.

        Args:
            base_path: Carpeta donde se encuentran las imágenes.
            max_size: Dimensión máxima para la vista previa (conserva la relación de aspecto).
        """
        full_path = os.path.join(base_path, self.filename)
        img = Image.open(full_path)
        # Redimensionar manteniendo proporciones
        img.thumbnail((max_size, max_size))
        self.image = img


class DataManager:
    """Se encarga de cargar los datos desde el ZIP exportado por InspectW."""

    def __init__(self, zip_path: str):
        self.zip_path = zip_path
        self.temp_dir: Optional[str] = None
        self.records: List[PhotoRecord] = []

    def extract_zip(self) -> None:
        """Extrae el archivo ZIP a un directorio temporal y carga los registros."""
        # Crear un directorio temporal dentro de la misma carpeta del ZIP
        base_name = os.path.splitext(os.path.basename(self.zip_path))[0]
        self.temp_dir = os.path.join(os.path.dirname(self.zip_path), f"{base_name}_extracted")
        os.makedirs(self.temp_dir, exist_ok=True)
        with zipfile.ZipFile(self.zip_path, 'r') as z:
            z.extractall(self.temp_dir)
        # Después de extraer, cargar los registros desde el archivo de descripciones
        desc_path = os.path.join(self.temp_dir, 'descriptions.txt')
        if not os.path.isfile(desc_path):
            raise FileNotFoundError(f"No se encontró el archivo descriptions.txt en {desc_path}")
        self.records = self._parse_descriptions(desc_path)

    def _parse_descriptions(self, path: str) -> List[PhotoRecord]:
        """Analiza el archivo descriptions.txt y construye una lista de PhotoRecord."""
        records: List[PhotoRecord] = []
        current_file: Optional[str] = None
        current_desc: str = ''
        current_taken: str = ''
        with open(path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('---'):
                    continue
                # Si la línea empieza por '[' indica el nombre de la foto
                if line.startswith('[') and ']' in line:
                    # Antes de empezar un nuevo registro, guardar el anterior si existe
                    if current_file:
                        records.append(PhotoRecord(current_file, current_desc, current_taken))
                    current_file = line.split(']', 1)[1].strip()
                    current_desc = ''
                    current_taken = ''
                elif line.startswith('Description:'):
                    current_desc = line.split(':', 1)[1].strip()
                elif line.startswith('Taken at:'):
                    current_taken = line.split(':', 1)[1].strip()
        # Guardar el último registro
        if current_file:
            records.append(PhotoRecord(current_file, current_desc, current_taken))
        return records


class GroupManager:
    """Gestiona los grupos de fotos creados por el usuario."""

    def __init__(self, records: List[PhotoRecord]):
        self.groups: Dict[str, List[PhotoRecord]] = {}
        self.unassigned: List[PhotoRecord] = records.copy()

    def add_group(self, name: str) -> None:
        if name not in self.groups:
            self.groups[name] = []

    def assign_to_group(self, record: PhotoRecord, group_name: str) -> None:
        if group_name not in self.groups:
            raise ValueError(f"El grupo '{group_name}' no existe")
        # Eliminar de sin asignar si está presente
        if record in self.unassigned:
            self.unassigned.remove(record)
        self.groups[group_name].append(record)


class App(tk.Tk):
    """Interfaz gráfica principal."""

    def __init__(self):
        super().__init__()
        self.title("Agrupador de fotos InspectW")
        self.state('zoomed')

        self.data_manager: Optional[DataManager] = None
        self.group_manager: Optional[GroupManager] = None

        # Widgets de interfaz
        self.create_widgets()

    def create_widgets(self) -> None:
        """Crea los componentes de la interfaz."""
        # Botón para cargar un ZIP
        load_button = tk.Button(self, text="Cargar ZIP", command=self.load_zip)
        load_button.pack(pady=10)

        # Listbox para fotos sin asignar
        self.unassigned_list = tk.Listbox(self, width=40, exportselection=False)
        self.unassigned_list.pack(side=tk.LEFT, fill=tk.Y, padx=10)
        self.unassigned_list.bind('<<ListboxSelect>>', self.on_select_photo)

        # Panel de imagen y descripción
        self.image_panel = tk.Label(self)
        self.image_panel.pack(side=tk.TOP, padx=10, pady=10)
        self.desc_label = tk.Label(self, text="Descripción:", justify=tk.LEFT, wraplength=400)
        self.desc_label.pack(side=tk.TOP, padx=10, pady=5)

        # Listbox para grupos
        self.group_list = tk.Listbox(self, width=30, exportselection=False)
        self.group_list.pack(side=tk.RIGHT, fill=tk.Y, padx=10)
        self.group_list.bind('<<ListboxSelect>>', self.on_select_group)

        # Botón para crear grupo
        add_group_button = tk.Button(self, text="Crear grupo", command=self.add_group)
        add_group_button.pack(pady=5)

        # Botón para asignar la foto seleccionada al grupo
        self.assign_button = tk.Button(self, text="Asignar al grupo", command=self.assign_to_selected_group, state=tk.DISABLED)
        self.assign_button.pack(pady=5)

    def load_zip(self) -> None:
        """Abre un cuadro de diálogo para seleccionar un ZIP y carga sus contenidos."""
        zip_path = filedialog.askopenfilename(title="Seleccione archivo ZIP", filetypes=[('ZIP', '*.zip')])
        if not zip_path:
            return
        try:
            self.data_manager = DataManager(zip_path)
            self.data_manager.extract_zip()
            # Cargar imágenes en memoria
            photos_folder = self._detect_images_folder()
            for record in self.data_manager.records:
                record.load_image(photos_folder)
            # Inicializar gestor de grupos
            self.group_manager = GroupManager(self.data_manager.records)
            # Poblar la lista de sin asignar
            self.refresh_unassigned_list()
            messagebox.showinfo("Éxito", f"Se cargaron {len(self.data_manager.records)} registros.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _detect_images_folder(self) -> str:
        """Detecta la carpeta que contiene las fotos dentro del directorio extraído."""
        assert self.data_manager is not None
        # Buscar la primera subcarpeta no vacía (puede ser un número o 'ubicacion')
        for name in os.listdir(self.data_manager.temp_dir):
            path = os.path.join(self.data_manager.temp_dir, name)
            if os.path.isdir(path):
                return path
        # Si no se encuentra, devolver el directorio raíz
        return self.data_manager.temp_dir

    def refresh_unassigned_list(self) -> None:
        """Refresca la lista de fotos sin asignar."""
        self.unassigned_list.delete(0, tk.END)
        if self.group_manager:
            for record in self.group_manager.unassigned:
                self.unassigned_list.insert(tk.END, record.filename)

    def refresh_group_list(self) -> None:
        """Refresca la lista de grupos."""
        self.group_list.delete(0, tk.END)
        if self.group_manager:
            for group_name in self.group_manager.groups:
                count = len(self.group_manager.groups[group_name])
                self.group_list.insert(tk.END, f"{group_name} ({count})")

    def on_select_photo(self, event) -> None:
        """Cuando el usuario selecciona una foto, mostrar la vista previa y la descripción."""
        if not self.group_manager:
            return
        selection = event.widget.curselection()
        if not selection:
            return
        index = selection[0]
        record = self.group_manager.unassigned[index]
        # Mostrar imagen
        if record.image:
            photo = ImageTk.PhotoImage(record.image)
            self.image_panel.configure(image=photo)
            self.image_panel.image = photo  # Referencia para evitar GC
        else:
            self.image_panel.configure(image=None)
        # Mostrar descripción
        self.desc_label.configure(text=f"Descripción: {record.description}\nFecha: {record.taken_at}")
        self._update_assign_button_state()

    def on_select_group(self, event) -> None:
        """Callback para cuando se selecciona un grupo."""
        self._update_assign_button_state()

    def _update_assign_button_state(self) -> None:
        """Habilita o deshabilita el botón de asignar según si hay selección."""
        photo_sel = self.unassigned_list.curselection()
        group_sel = self.group_list.curselection()
        if photo_sel and group_sel:
            self.assign_button.config(state=tk.NORMAL)
        else:
            self.assign_button.config(state=tk.DISABLED)

    def add_group(self) -> None:
        """Pide al usuario el nombre de un nuevo grupo y lo agrega."""
        if not self.group_manager:
            messagebox.showwarning("Atención", "Primero cargue un archivo ZIP.")
            return
        name = simpledialog.askstring("Crear grupo", "Nombre del grupo:")
        if name:
            self.group_manager.add_group(name)
            self.refresh_group_list()

    def assign_to_selected_group(self) -> None:
        """Asigna la foto seleccionada al grupo seleccionado."""
        if not self.group_manager:
            messagebox.showwarning("Atención", "Primero cargue un archivo ZIP.")
            return
        # Obtener foto seleccionada
        photo_sel = self.unassigned_list.curselection()
        if not photo_sel:
            messagebox.showinfo("Información", "Seleccione una foto de la lista de sin asignar.")
            return
        record = self.group_manager.unassigned[photo_sel[0]]
        # Obtener grupo seleccionado
        group_sel = self.group_list.curselection()
        if not group_sel:
            messagebox.showinfo("Información", "Seleccione un grupo en la lista de grupos.")
            return
        group_name = self.group_list.get(group_sel[0]).split(' (')[0]
        try:
            self.group_manager.assign_to_group(record, group_name)
            self.refresh_unassigned_list()
            self.refresh_group_list()
            self._update_assign_button_state()
        except ValueError as e:
            messagebox.showerror("Error", str(e))


def main() -> None:
    """Punto de entrada para la aplicación."""
    app = App()
    app.mainloop()


if __name__ == '__main__':
    main()

"""
Instrucciones para empaquetar en Windows
--------------------------------------

1. Instala las dependencias necesarias en tu entorno de Python (Pillow para manejar JPEGs y PyInstaller para empaquetar):
   
   ```bash
   pip install pillow
   pip install pyinstaller
   ```

2. Genera el ejecutable en Windows utilizando PyInstaller. El comando `--windowed` evita que se abra una consola negra, y `--onefile` crea un único archivo `.exe` con todas las dependencias. Según la documentación de PyInstaller, el uso de la opción `--onefile` crea un único archivo ejecutable que empaqueta todas las bibliotecas y recursos【245358188960533†L568-L583】.  Debido a que esta opción aumenta el tiempo de inicio del programa, primero comprueba que el programa funcione bien con un build normal antes de usarla【245358188960533†L589-L592】.

   ```bash
   pyinstaller --windowed --onefile --add-data "ruta\al\zip;." agrupador_skeleton.py
   ```

   Cambia `ruta\al\zip` por el nombre de la carpeta o archivo que necesites incluir.  PyInstaller tomará el script y lo convertirá en un ejecutable.  Para más detalles sobre la instalación de PyInstaller y la creación de builds, consulta la guía de packaging para Tkinter【245358188960533†L115-L133】.  Recuerda que debes ejecutar PyInstaller desde Windows para generar un `.exe`.

3. Después de empaquetar, encontrarás el ejecutable en la carpeta `dist`.  Puedes compartirlo directamente con otros usuarios de Windows.

"""