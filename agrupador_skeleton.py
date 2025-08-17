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
import shutil
import math
import io
from dataclasses import dataclass, field
from typing import List, Dict, Optional
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

# Importaciones para exportar a PowerPoint
try:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.enum.text import PP_ALIGN
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.dml.color import RGBColor
except ImportError:
    # Si python-pptx no está instalado, podemos continuar sin exportar a PPTX
    Presentation = None  # type: ignore
    PP_ALIGN = None  # type: ignore
    Pt = None  # type: ignore
    MSO_SHAPE = None  # type: ignore
    RGBColor = None  # type: ignore

try:
    # Pillow (PIL) es necesaria para mostrar archivos JPEG con Tkinter.
    # Debes instalarla con pip: `pip install pillow`.
    from PIL import Image, ImageTk
except ImportError:
    raise SystemExit(
        "No se encontró Pillow. Instálala ejecutando 'pip install pillow' antes de usar esta aplicación."
    )


def build_groups_model(group_manager: 'GroupManager', data_manager: 'DataManager') -> Dict[str, List[Dict[str, str]]]:
    """Convierte las agrupaciones en un modelo simple de diccionarios para exportación.

    Args:
        group_manager: Instancia de GroupManager con los grupos y registros.
        data_manager: Instancia de DataManager para resolver rutas completas.

    Returns:
        Un diccionario {nombre_grupo: [ {path, filename, description, taken_at}, ... ] }
    """
    model: Dict[str, List[Dict[str, str]]] = {}
    if not group_manager:
        return model
    for gname, records in group_manager.groups.items():
        model[gname] = []
        for r in records:
            model[gname].append({
                "path": data_manager.image_paths.get(r.filename, ""),
                "filename": r.filename,
                "description": r.description or "",
                "taken_at": r.taken_at or "",
                "location": r.location or "",
            })
    return model


def export_groups_to_pptx(groups: Dict[str, List[Dict[str, str]]], output_pptx_path: str,
                          cols: int = 3, rows: int = 2, max_px: int = 1600) -> None:
    """
    Crea un archivo PPTX básico (formato 16:9) con un título por grupo y mosaicos de fotos.

    Este método mantiene la funcionalidad original de exportación en mosaico
    (por defecto 3 columnas × 2 filas) para no romper compatibilidad con
    versiones anteriores del programa. Cada diapositiva incluye un título con
    el nombre del grupo y las fotos distribuidas uniformemente.

    Args:
        groups: diccionario de grupos generado por build_groups_model.
        output_pptx_path: ruta del archivo .pptx que se va a crear.
        cols: número de columnas por diapositiva.
        rows: número de filas por diapositiva.
        max_px: tamaño máximo de la imagen para redimensionar (píxeles).
    """
    if Presentation is None:
        raise RuntimeError("python-pptx no está disponible. Instálalo con 'pip install python-pptx'.")
    prs = Presentation()  # usa la plantilla predeterminada (16:9)
    blank_layout = prs.slide_layouts[6]  # layout vacío
    # Anchos y altos de la diapositiva en pulgadas
    slide_w_in = prs.slide_width / 914400.0
    slide_h_in = prs.slide_height / 914400.0
    margin_in = 0.4
    spacing_in = 0.2
    cell_w_in = (slide_w_in - 2 * margin_in - (cols - 1) * spacing_in) / cols
    cell_h_in = (slide_h_in - 2 * margin_in - (rows - 1) * spacing_in) / rows
    for gname, items in groups.items():
        # Diapositiva de título del grupo
        title_slide = prs.slides.add_slide(prs.slide_layouts[0])
        title_slide.shapes.title.text = gname
        try:
            title_slide.placeholders[1].text = "Generado por Agrupador de fotos InspectW"
        except Exception:
            pass
        per_slide = cols * rows
        total = len(items)
        pages = math.ceil(total / per_slide) if per_slide else 0
        for page in range(pages):
            slide = prs.slides.add_slide(blank_layout)
            chunk = items[page * per_slide:(page + 1) * per_slide]
            for idx, item in enumerate(chunk):
                r = idx // cols
                c = idx % cols
                x = margin_in + c * (cell_w_in + spacing_in)
                y = margin_in + r * (cell_h_in + spacing_in)
                img_path = item.get("path")
                if not img_path or not os.path.exists(img_path):
                    continue
                # Cargar y redimensionar la imagen preservando orientación
                with Image.open(img_path) as im:
                    from PIL import ImageOps
                    im = ImageOps.exif_transpose(im)
                    im.thumbnail((max_px, max_px), Image.LANCZOS)
                    # Convert to RGB if image has alpha channel to avoid JPEG errors
                    if im.mode in ("RGBA", "LA"):
                        im = im.convert("RGB")
                    buffer = io.BytesIO()
                    im.save(buffer, format="JPEG", quality=80, optimize=True)
                    buffer.seek(0)
                # Altura para el pie de foto (reserva 0.35")
                caption_h = 0.35
                pic_h_in = max(0.1, cell_h_in - caption_h)
                # Insertar la imagen
                slide.shapes.add_picture(buffer, Inches(x), Inches(y), width=Inches(cell_w_in), height=Inches(pic_h_in))
                # Pie de foto
                caption_text = item.get("description", "").strip()
                if item.get("taken_at"):
                    caption_text += f" — {item['taken_at']}"
                tx = slide.shapes.add_textbox(Inches(x), Inches(y + pic_h_in), Inches(cell_w_in), Inches(caption_h))
                tf = tx.text_frame
                tf.clear()
                p0 = tf.paragraphs[0]
                p0.text = caption_text
                if PP_ALIGN is not None:
                    p0.alignment = PP_ALIGN.CENTER
                if Pt is not None and p0.runs:
                    p0.runs[0].font.size = Pt(12)
    prs.save(output_pptx_path)


def export_groups_to_pptx_report(groups: Dict[str, List[Dict[str, str]]], output_pptx_path: str,
                                max_px: int = 1600) -> None:
    """
    Crea un archivo PPTX en formato de informe siguiendo el diseño del PDF proporcionado.

    Este formato utiliza una diapositiva vertical (A4) con dos grandes secciones: una
    superior para mostrar hasta 12 fotos en una cuadrícula de 4 columnas × 3 filas, y
    una inferior para enumerar la descripción y ubicación de cada foto. Si un grupo
    tiene más de 12 elementos se crean nuevas diapositivas para ese grupo.

    Args:
        groups: diccionario {grupo: [items]} donde cada item contiene las claves
            'path', 'description', 'taken_at' y 'location'.
        output_pptx_path: ruta de salida del archivo .pptx.
        max_px: resolución máxima en píxeles para las imágenes antes de incrustarlas.
    """
    if Presentation is None:
        raise RuntimeError("python-pptx no está disponible. Instálalo con 'pip install python-pptx'.")

    prs = Presentation()
    # Definir tamaño de la diapositiva en A4 vertical (en pulgadas)
    prs.slide_width = Inches(8.27)
    prs.slide_height = Inches(11.69)
    blank_layout = prs.slide_layouts[6]

    # Definir distribución: 4 columnas, 3 filas de fotografías
    cols = 4
    rows = 3
    # Márgenes y tamaños (en pulgadas)
    margin_x = 0.4
    margin_y_top = 1.2  # espacio superior para encabezados
    margin_y_bottom = 0.4
    enumerated_h = 2.5  # altura del área de descripciones y ubicaciones
    spacing_x = 0.1
    spacing_y = 0.1

    slide_w_in = prs.slide_width / 914400.0
    slide_h_in = prs.slide_height / 914400.0
    # Área para fotografías
    photo_area_h = slide_h_in - margin_y_top - enumerated_h - margin_y_bottom
    cell_w = (slide_w_in - 2 * margin_x - (cols - 1) * spacing_x) / cols
    cell_h = (photo_area_h - (rows - 1) * spacing_y) / rows

    for gname, items in groups.items():
        per_slide = cols * rows
        total = len(items)
        pages = math.ceil(total / per_slide) if per_slide else 0
        for page in range(pages):
            slide = prs.slides.add_slide(blank_layout)
            # Encabezado con el nombre del grupo
            title_box = slide.shapes.add_textbox(Inches(margin_x), Inches(0.3), Inches(slide_w_in - 2 * margin_x), Inches(0.5))
            tf_title = title_box.text_frame
            tf_title.clear()
            p_title = tf_title.paragraphs[0]
            p_title.text = f"Grupo: {gname}"
            if Pt is not None and p_title.runs:
                p_title.runs[0].font.size = Pt(20)
            # Etiqueta “FOTOGRAFÍAS”: situada justo encima de la rejilla, para separar la cabecera del cuerpo
            label_y = margin_y_top - 0.3
            label_box = slide.shapes.add_textbox(Inches(margin_x), Inches(label_y), Inches(3), Inches(0.4))
            tf_label = label_box.text_frame
            tf_label.clear()
            p_label = tf_label.paragraphs[0]
            p_label.text = "FOTOGRAFÍAS:"
            if Pt is not None and p_label.runs:
                run_label = p_label.runs[0]
                run_label.font.bold = True
                run_label.font.size = Pt(12)

            # Lote de fotos para esta diapositiva
            chunk = items[page * per_slide:(page + 1) * per_slide]
            # Insertar fotografías
            for idx, item in enumerate(chunk):
                r = idx // cols
                c = idx % cols
                x = margin_x + c * (cell_w + spacing_x)
                y = margin_y_top + r * (cell_h + spacing_y)
                img_path = item.get("path")
                if not img_path or not os.path.exists(img_path):
                    continue
                with Image.open(img_path) as im:
                    from PIL import ImageOps
                    im = ImageOps.exif_transpose(im)
                    im.thumbnail((max_px, max_px), Image.LANCZOS)
                    # Convert to RGB if image has alpha channel to avoid JPEG errors
                    if im.mode in ("RGBA", "LA"):
                        im = im.convert("RGB")
                    buffer = io.BytesIO()
                    im.save(buffer, format="JPEG", quality=80, optimize=True)
                    buffer.seek(0)
                slide.shapes.add_picture(buffer, Inches(x), Inches(y), width=Inches(cell_w), height=Inches(cell_h))

            # Área inferior para descripciones y ubicaciones
            # Coordenadas de la sección
            enum_y = slide_h_in - enumerated_h - margin_y_bottom
            enum_x = margin_x
            enum_w = slide_w_in - 2 * margin_x
            # Cabecera de enumerados
            header_h = 0.4
            # Sección de texto
            content_h = enumerated_h - header_h
            # Dibujar cabecera con color gris
            # Detalles: ocupa 70% del ancho; recomendaciones 30%
            details_w = enum_w * 0.7
            recom_w = enum_w - details_w
            # Cabecera detalla
            header_det = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(enum_x), Inches(enum_y), Inches(details_w), Inches(header_h)
            )
            header_det.fill.solid()
            header_det.fill.fore_color.rgb = RGBColor.from_string("D9D9D9")
            header_det.line.color.rgb = header_det.fill.fore_color.rgb
            txt_hd = header_det.text_frame
            txt_hd.text = "UBICACIÓN Y DETALLE:"
            if Pt is not None and txt_hd.paragraphs[0].runs:
                txt_hd.paragraphs[0].runs[0].font.bold = True

            # Cabecera recomendaciones
            header_rec = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(enum_x + details_w), Inches(enum_y), Inches(recom_w), Inches(header_h)
            )
            header_rec.fill.solid()
            header_rec.fill.fore_color.rgb = RGBColor.from_string("D9D9D9")
            header_rec.line.color.rgb = header_rec.fill.fore_color.rgb
            txt_hr = header_rec.text_frame
            txt_hr.text = "RECOMENDACIONES:"
            if Pt is not None and txt_hr.paragraphs[0].runs:
                txt_hr.paragraphs[0].runs[0].font.bold = True

            # Cuerpo detalles
            body_det = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(enum_x), Inches(enum_y + header_h), Inches(details_w), Inches(content_h)
            )
            body_det.fill.solid()
            # color blanco
            body_det.fill.fore_color.rgb = RGBColor.from_string("FFFFFF")
            body_det.line.color.rgb = body_det.fill.fore_color.rgb
            tf_det = body_det.text_frame
            tf_det.clear()
            # enumerar descripciones: cada entrada se coloca en un nuevo párrafo.  El párrafo inicial se deja en blanco
            for idx, item in enumerate(chunk, start=1):
                line = f"{idx}. {item.get('description', '').strip()}"
                loc = item.get('location', '').strip()
                if loc:
                    line += f" — {loc}"
                # Crear siempre un nuevo párrafo para evitar mezclar con el primer párrafo vacío
                p = tf_det.add_paragraph()
                p.text = line
                p.level = 0
                # Establecer tamaño de fuente y color legible
                if Pt is not None and p.runs:
                    run = p.runs[0]
                    run.font.size = Pt(10)
                    if RGBColor is not None:
                        run.font.color.rgb = RGBColor(0, 0, 0)

            # Cuerpo recomendaciones (vacío, color verde claro)
            body_rec = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(enum_x + details_w), Inches(enum_y + header_h), Inches(recom_w), Inches(content_h)
            )
            body_rec.fill.solid()
            body_rec.fill.fore_color.rgb = RGBColor.from_string("E2F0D9")
            body_rec.line.color.rgb = body_rec.fill.fore_color.rgb

    prs.save(output_pptx_path)


@dataclass
class PhotoRecord:
    """Representa una foto con su descripción y metadatos."""

    filename: str
    description: str
    taken_at: str
    image: Optional[Image.Image] = field(default=None, repr=False)
    location: Optional[str] = None
    data_manager: 'DataManager' = field(repr=False)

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
        self.image_paths: Dict[str, str] = {}

    def extract_zip(self) -> None:
        """Extrae el archivo ZIP, mapea las rutas de las imágenes y carga los registros."""
        base_name = os.path.splitext(os.path.basename(self.zip_path))[0]
        self.temp_dir = os.path.join(os.path.dirname(self.zip_path), f"{base_name}_extracted")
        os.makedirs(self.temp_dir, exist_ok=True)
        with zipfile.ZipFile(self.zip_path, 'r') as z:
            z.extractall(self.temp_dir)
        
        self._map_image_paths()

        desc_path = os.path.join(self.temp_dir, 'descriptions.txt')
        if not os.path.isfile(desc_path):
            raise FileNotFoundError(f"No se encontró el archivo descriptions.txt en {desc_path}")
        self.records = self._parse_descriptions(desc_path)

    def _map_image_paths(self) -> None:
        """Crea un diccionario que mapea nombres de archivo de imagen a sus rutas completas."""
        assert self.temp_dir is not None
        for root, _, files in os.walk(self.temp_dir):
            for file in files:
                if file.lower().endswith(('.png', '.jpg', '.jpeg')):
                    self.image_paths[file] = os.path.join(root, file)

    def _parse_descriptions(self, path: str) -> List[PhotoRecord]:
        """Analiza descriptions.txt y construye una lista de PhotoRecord, añadiendo la ubicación."""
        records: List[PhotoRecord] = []
        current_file: Optional[str] = None
        current_desc: str = ''
        current_taken: str = ''
        with open(path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith('---'):
                    continue
                if line.startswith('[') and ']' in line:
                    if current_file:
                        records.append(self._create_record(current_file, current_desc, current_taken))
                    current_file = line.split(']', 1)[1].strip()
                    current_desc = ''
                    current_taken = ''
                elif line.startswith('Description:'):
                    current_desc = line.split(':', 1)[1].strip()
                elif line.startswith('Taken at:'):
                    current_taken = line.split(':', 1)[1].strip()
        if current_file:
            records.append(self._create_record(current_file, current_desc, current_taken))
        return records

    def _create_record(self, filename: str, description: str, taken_at: str) -> PhotoRecord:
        """Crea un PhotoRecord y le asigna la ubicación de la imagen."""
        location = None
        full_path = self.image_paths.get(filename)
        if full_path:
            # La ubicación es el nombre de la carpeta padre del archivo
            location = os.path.basename(os.path.dirname(full_path))
            # No queremos que la ubicación sea el directorio raíz extraído
            if location == os.path.basename(self.temp_dir):
                location = "Raíz"

        return PhotoRecord(
            filename=filename,
            description=description,
            taken_at=taken_at,
            location=location,
            data_manager=self
        )


class GroupManager:
    """Gestiona los grupos de fotos creados por el usuario."""

    def __init__(self):
        self.groups: Dict[str, List[PhotoRecord]] = {}
        self.unassigned: List[PhotoRecord] = []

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

        self.all_data_managers: List[DataManager] = []
        self.group_manager: GroupManager = GroupManager()

        # Widgets de interfaz
        self.create_widgets()

    def create_widgets(self) -> None:
        """Crea los componentes de la interfaz."""
        # Botón para cargar un ZIP
        load_button = tk.Button(self, text="Cargar ZIP", command=self.load_zip)
        load_button.pack(pady=10)

        # Listbox para fotos sin asignar
        self.unassigned_list = tk.Listbox(self, width=40, exportselection=False, selectmode=tk.EXTENDED)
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

        # Botón para guardar los grupos
        save_button = tk.Button(self, text="Guardar grupos", command=self.save_groups)
        save_button.pack(pady=5)

        # Botón para exportar a PowerPoint
        export_pptx_button = tk.Button(self, text="Exportar a PPTX", command=self.export_pptx)
        export_pptx_button.pack(pady=5)
        # Botón para exportar informe con formato específico
        export_report_button = tk.Button(self, text="Exportar informe", command=self.export_report_pptx)
        export_report_button.pack(pady=5)

    def load_zip(self) -> None:
        """Abre un cuadro de diálogo para seleccionar un ZIP y carga sus contenidos."""
        zip_path = filedialog.askopenfilename(title="Seleccione archivo ZIP", filetypes=[('ZIP', '*.zip')])
        if not zip_path:
            return
        try:
            # Limpiar solo la lista de fotos sin asignar y la vista previa de la imagen
            self.unassigned_list.delete(0, tk.END)
            if hasattr(self, 'image_panel') and hasattr(self.image_panel, 'image'):
                self.image_panel.configure(image='')
                self.image_panel.image = None
            self.desc_label.configure(text="Descripción:")
            self.assign_button.config(state=tk.DISABLED)

            new_data_manager = DataManager(zip_path)
            new_data_manager.extract_zip()
            self.all_data_managers.append(new_data_manager)

            # Añadir los nuevos registros a la lista de no asignados del GroupManager
            for record in new_data_manager.records:
                self.group_manager.unassigned.append(record)
                # Cargar imágenes en memoria
                # The image is loaded when the record is selected in the listbox, not here.
                # This avoids loading all images from all zips into memory at once.

            self.refresh_unassigned_list()
            self.refresh_group_list()  # Asegura que la lista de grupos se actualice (mostrará los grupos existentes)
            messagebox.showinfo("Éxito", f"Se cargaron {len(new_data_manager.records)} nuevos registros.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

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
        # Mostrar descripción y ubicación
        desc_text = f"Descripción: {record.description}\nFecha: {record.taken_at}"
        if record.location:
            desc_text += f"\nUbicación: {record.location}"
        self.desc_label.configure(text=desc_text)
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
        """Asigna las fotos seleccionadas al grupo seleccionado."""
        if not self.group_manager:
            messagebox.showwarning("Atención", "Primero cargue un archivo ZIP.")
            return
        # Obtener fotos seleccionadas
        photo_sel_indices = self.unassigned_list.curselection()
        if not photo_sel_indices:
            messagebox.showinfo("Información", "Seleccione una o más fotos de la lista de sin asignar.")
            return

        # Obtener grupo seleccionado
        group_sel = self.group_list.curselection()
        if not group_sel:
            messagebox.showinfo("Información", "Seleccione un grupo en la lista de grupos.")
            return
        group_name_with_count = self.group_list.get(group_sel[0])
        # Encontrar el último paréntesis para separar el nombre del contador
        last_paren = group_name_with_count.rfind(' (')
        if last_paren == -1:
            messagebox.showerror("Error", "El formato del nombre del grupo es inválido.")
            return
        group_name = group_name_with_count[:last_paren]

        try:
            records_to_assign = [self.group_manager.unassigned[i] for i in photo_sel_indices]

            for record in records_to_assign:
                self.group_manager.assign_to_group(record, group_name)
            
            self.refresh_unassigned_list()
            self.refresh_group_list()
            self._update_assign_button_state()
        except ValueError as e:
            messagebox.showerror("Error", str(e))

    def save_groups(self) -> None:
        """Guarda las fotos agrupadas en carpetas y crea un archivo de descripción para cada grupo."""
        if not self.group_manager or not self.group_manager.groups or self.data_manager is None:
            messagebox.showwarning("Atención", "No hay grupos para guardar o no se han cargado datos.")
            return

        groups_to_save = {name: recs for name, recs in self.group_manager.groups.items() if recs}
        if not groups_to_save:
            messagebox.showwarning("Atención", "No hay fotos asignadas a ningún grupo.")
            return

        dest_dir = filedialog.askdirectory(title="Seleccione la carpeta de destino para guardar los grupos")
        if not dest_dir:
            return

        try:
            for group_name, records in groups_to_save.items():
                group_dir = os.path.join(dest_dir, group_name)
                os.makedirs(group_dir, exist_ok=True)
                # Crear un archivo de descripciones para este grupo
                desc_file_path = os.path.join(group_dir, "descriptions.txt")
                with open(desc_file_path, 'w', encoding='utf-8') as f:
                    for record in records:
                        # Copiar el archivo de imagen
                        source_path = self.data_manager.image_paths.get(record.filename)
                        if source_path and os.path.exists(source_path):
                            dest_path = os.path.join(group_dir, record.filename)
                            shutil.copy(source_path, dest_path)
                        else:
                            print(f"Advertencia: No se encontró el archivo de origen para {record.filename}")
                        # Escribir la información en el archivo de texto
                        f.write(f"--- {record.filename} ---\n")
                        f.write(f"Descripción: {record.description}\n")
                        f.write(f"Fecha: {record.taken_at}\n")
                        if record.location:
                            f.write(f"Ubicación: {record.location}\n")
                        f.write("\n")
            messagebox.showinfo("Éxito", f"Los grupos se han guardado correctamente en '{dest_dir}'")
        except Exception as e:
            messagebox.showerror("Error al guardar", f"Ocurrió un error inesperado: {e}")

    def export_pptx(self) -> None:
        """Exporta las agrupaciones a un archivo PPTX usando python-pptx."""
        if not self.group_manager or not self.data_manager:
            messagebox.showwarning("Atención", "No hay datos cargados o grupos creados.")
            return
        # Construir modelo
        groups_model = build_groups_model(self.group_manager, self.data_manager)
        if not any(groups_model.values()):
            messagebox.showwarning("Atención", "No hay fotos asignadas a ningún grupo.")
            return
        # Seleccionar destino
        dest_path = filedialog.asksaveasfilename(
            title="Guardar presentación PPTX",
            defaultextension=".pptx",
            filetypes=[("PowerPoint", "*.pptx")]
        )
        if not dest_path:
            return
        try:
            export_groups_to_pptx(groups_model, dest_path)
            messagebox.showinfo("Éxito", f"Presentación guardada en:\n{dest_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Error al exportar a PPTX: {e}")

    def export_report_pptx(self) -> None:
        """Exporta los grupos al formato de informe basado en el PDF, con 12 fotos por hoja."""
        if not self.group_manager or not self.data_manager:
            messagebox.showwarning("Atención", "No hay datos cargados o grupos creados.")
            return
        # Construir modelo
        groups_model = build_groups_model(self.group_manager, self.data_manager)
        if not any(groups_model.values()):
            messagebox.showwarning("Atención", "No hay fotos asignadas a ningún grupo.")
            return
        # Seleccionar destino
        dest_path = filedialog.asksaveasfilename(
            title="Guardar informe PPTX",
            defaultextension=".pptx",
            filetypes=[("PowerPoint", "*.pptx")]
        )
        if not dest_path:
            return
        try:
            export_groups_to_pptx_report(groups_model, dest_path)
            messagebox.showinfo("Éxito", f"Informe guardado en:\n{dest_path}")
        except Exception as e:
            messagebox.showerror("Error", f"Error al exportar el informe: {e}")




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