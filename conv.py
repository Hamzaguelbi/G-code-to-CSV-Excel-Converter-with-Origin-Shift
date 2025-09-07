import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox
import re
import math
import csv
import os

# Pour exporter en Excel (optionnel)
try:
    import openpyxl
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False
    print("⚠️  openpyxl non installé. Export Excel désactivé. (pip install openpyxl)")


# ------------------------------------------------------------
# 1. get_user_parameters() - Demande tous les paramètres
# ------------------------------------------------------------
def get_user_parameters():
    """
    Demande à l'utilisateur tous les paramètres nécessaires :
    - Épaisseur de couche
    - Couches à supprimer (info seulement)
    - Refroidissement
    - Puissance laser
    - Vitesse par défaut
    - Décalage d'origine (X, Y, Z) : position de l'origine pièce sur la machine
    """
    root = tk.Tk()
    root.withdraw()
    params = {}

    try:
        # --- Paramètres existants ---
        layer_thickness = simpledialog.askfloat("Paramètre", "Épaisseur de couche (mm):", initialvalue=0.2)
        if layer_thickness is None:
            raise ValueError("Opération annulée.")
        if layer_thickness <= 0:
            messagebox.showwarning("Avertissement", "Épaisseur positive requise. Utilisation de 0.2 mm.")
            layer_thickness = 0.2
        params['layer_thickness'] = layer_thickness

        layers_to_delete = simpledialog.askinteger("Paramètre", "Nombre de couches initiales à supprimer (non implémenté ici):", initialvalue=0)
        params['layers_to_delete'] = max(0, layers_to_delete or 0)
        if params['layers_to_delete'] > 0:
            messagebox.showinfo("Info", "La suppression par couche n'est pas implémentée dans cette version.\nUtilisez un éditeur G-code si nécessaire.")

        cooling = simpledialog.askinteger("Paramètre", "Vitesse du ventilateur (0-255):", initialvalue=255)
        params['cooling'] = max(0, min(255, cooling or 255))

        power = simpledialog.askfloat("Paramètre", "Puissance laser (W):", initialvalue=200.0)
        if power is None:
            raise ValueError("Opération annulée.")
        if power < 0:
            messagebox.showwarning("Avertissement", "Puissance laser >= 0. Utilisation de 0 W.")
            power = 0.0
        params['power'] = power

        speed = simpledialog.askfloat("Paramètre", "Vitesse par défaut (mm/min):", initialvalue=1500.0)
        if speed is None:
            raise ValueError("Opération annulée.")
        if speed <= 0:
            messagebox.showwarning("Avertissement", "Vitesse > 0. Utilisation de 1500 mm/min.")
            speed = 1500.0
        params['speed'] = speed

        # --- Décalage d'origine ---
        messagebox.showinfo(
            "Origine Pièce",
            "Entrez la position (X, Y, Z) de l'origine de la pièce sur la machine.\n"
            "Le programme recalculera toutes les coordonnées pour que cette origine devienne (0, 0, 0)."
        )

        part_origin_x = simpledialog.askfloat(
            "Origine Pièce",
            "Position X de l'origine de la pièce sur la machine (mm):",
            initialvalue=0.0
        )
        if part_origin_x is None:
            raise ValueError("Opération annulée.")
        params['part_origin_x'] = part_origin_x

        part_origin_y = simpledialog.askfloat(
            "Origine Pièce",
            "Position Y de l'origine de la pièce sur la machine (mm):",
            initialvalue=0.0
        )
        if part_origin_y is None:
            raise ValueError("Opération annulée.")
        params['part_origin_y'] = part_origin_y

        part_origin_z = simpledialog.askfloat(
            "Origine Pièce",
            "Position Z de l'origine de la pièce sur la machine (mm):",
            initialvalue=0.0
        )
        if part_origin_z is None:
            raise ValueError("Opération annulée.")
        params['part_origin_z'] = part_origin_z

    except ValueError as e:
        messagebox.showerror("Erreur", str(e))
        return None
    except Exception as e:
        messagebox.showerror("Erreur", f"Erreur inattendue : {e}")
        return None
    finally:
        root.destroy()

    return params


# ------------------------------------------------------------
# 2. parse_gcode_to_event_series() - Parse + applique décalage
# ------------------------------------------------------------
def parse_gcode_to_event_series(gcode_path, default_speed, part_origin_x, part_origin_y, part_origin_z):
    """
    Parse le G-code et génère une série d'événements avec :
    - Temps
    - Positions (X, Y, Z) recalculées pour que l'origine pièce soit (0,0,0)
    - État ON/OFF (extrusion/laser)
    - Vitesse

    Formule : X_local = X_gcode - part_origin_X
    """
    event_series = []
    x, y, z = 0.0, 0.0, 0.0  # positions actuelles (dans le G-code brut)
    e = 0.0
    current_f = float(default_speed)
    absolute_position = True
    absolute_extrusion = True
    total_time = 0.0

    gmt_code_pattern = re.compile(r'^([GMT]\d+)', re.IGNORECASE)
    arg_pattern = re.compile(r'([XYZEF])\s*([-+]?\d*\.?\d+)', re.IGNORECASE)

    # Lecture du fichier
    lines = []
    encodings = ['utf-8', 'latin-1', 'cp1252']
    for enc in encodings:
        try:
            with open(gcode_path, 'r', encoding=enc) as f:
                lines = f.readlines()
            print(f"✅ Fichier lu avec encodage : {enc}")
            break
        except UnicodeDecodeError:
            continue
        except Exception as e:
            messagebox.showerror("Erreur", f"Impossible d'ouvrir le fichier : {e}")
            return []

    if not lines:
        messagebox.showerror("Erreur", "Impossible de lire le fichier G-code avec les encodages supportés.")
        return []

    print(f"\n🔍 Parsing du G-code : {gcode_path}")
    print(f"📐 Origine pièce sur machine : X={part_origin_x}, Y={part_origin_y}, Z={part_origin_z}")
    print("🔄 Transformation : décalage appliqué pour ramener l'origine pièce en (0,0,0)")

    for line_num, raw_line in enumerate(lines, start=1):
        line = raw_line.strip()
        if not line or line.startswith(';'):
            continue

        code_part = line.split(';', 1)[0].strip()
        if not code_part:
            continue

        gmt_match = gmt_code_pattern.match(code_part)
        g_code = gmt_match.group(1).upper() if gmt_match else None
        if not g_code:
            continue

        tokens = {}
        for match in arg_pattern.finditer(code_part):
            axis = match.group(1).upper()
            try:
                val = float(match.group(2))
                tokens[axis] = val
            except ValueError:
                pass

        # --- Gestion des modes ---
        if g_code == 'G90':
            absolute_position = True
            continue
        elif g_code == 'G91':
            absolute_position = False
            continue
        elif g_code == 'M82':
            absolute_extrusion = True
            continue
        elif g_code == 'M83':
            absolute_extrusion = False
            continue
        elif g_code == 'G92':  # Redéfinit position actuelle
            if 'X' in tokens: x = tokens['X']
            if 'Y' in tokens: y = tokens['Y']
            if 'Z' in tokens: z = tokens['Z']
            if 'E' in tokens: e = tokens['E']
            continue

        # Mise à jour vitesse
        if 'F' in tokens and tokens['F'] > 0:
            current_f = tokens['F']

        # Nouvelles coordonnées
        new_x_raw = x
        new_y_raw = y
        new_z_raw = z
        has_move = False

        if 'X' in tokens:
            new_x_raw = tokens['X'] if absolute_position else x + tokens['X']
            has_move = True
        if 'Y' in tokens:
            new_y_raw = tokens['Y'] if absolute_position else y + tokens['Y']
            has_move = True
        if 'Z' in tokens:
            new_z_raw = tokens['Z'] if absolute_position else z + tokens['Z']
            has_move = True

        # Calcul extrusion
        delta_e = 0.0
        if 'E' in tokens:
            if absolute_extrusion:
                delta_e = tokens['E'] - e
            else:
                delta_e = tokens['E']

        is_extruding = False
        if g_code == 'G1' and delta_e > 1e-6:
            is_extruding = True

        # Calcul temps
        segment_time = 0.0
        if has_move:
            dx = new_x_raw - x
            dy = new_y_raw - y
            dz = new_z_raw - z
            distance = math.sqrt(dx*dx + dy*dy + dz*dz)
            if distance > 1e-6 and current_f > 0:
                speed_per_sec = current_f / 60.0
                segment_time = distance / speed_per_sec

        # 🔑 Transformation : soustraire le décalage pour ramener l'origine en (0,0,0)
        x_out = round(new_x_raw - part_origin_x, 6)
        y_out = round(new_y_raw - part_origin_y, 6)
        z_out = round(new_z_raw - part_origin_z, 6)

        # Ajout événement si changement
        current_state_on = 1 if is_extruding else 0

        if (not event_series or
            abs(x_out - event_series[-1]['x']) > 1e-6 or
            abs(y_out - event_series[-1]['y']) > 1e-6 or
            abs(z_out - event_series[-1]['z']) > 1e-6 or
            current_state_on != event_series[-1]['on']):

            event_series.append({
                'time': round(total_time, 6),
                'x': x_out,
                'y': y_out,
                'z': z_out,
                'on': current_state_on,
                'speed': round(current_f, 3)
            })

        total_time += segment_time
        x, y, z = new_x_raw, new_y_raw, new_z_raw
        if 'E' in tokens:
            e = tokens['E'] if absolute_extrusion else e + tokens['E']

    print(f"✅ {len(event_series)} événements générés (origine pièce ramenée en 0,0,0).")
    return event_series


# ------------------------------------------------------------
# 3. generate_csv_files() - Génère 2 CSV
# ------------------------------------------------------------
def generate_csv_files(event_series, params, output_prefix):
    """
    Génère deux fichiers CSV :
    - *_trajectory_onoff.csv
    - *_laser_power.csv
    """
    if not event_series:
        messagebox.showerror("Erreur", "Aucune donnée à exporter.")
        return

    power_val = params['power']
    cooling_val = params['cooling']

    file1 = f"{output_prefix}_trajectory_onoff.csv"
    file2 = f"{output_prefix}_laser_power.csv"

    try:
        # --- Trajectory CSV ---
        with open(file1, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["Time (s)", "X (mm)", "Y (mm)", "Z (mm)", "ON/OFF State", "Speed (mm/min)", "Cooling (0-255)"])
            for ev in event_series:
                writer.writerow([
                    ev['time'],
                    ev['x'],
                    ev['y'],
                    ev['z'],
                    ev['on'],
                    ev['speed'],
                    cooling_val
                ])
        print(f"📁 CSV Trajectory généré : {file1}")

        # --- Laser Power CSV ---
        with open(file2, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["Time (s)", "X (mm)", "Y (mm)", "Z (mm)", "Power Magnitude (W)"])
            for ev in event_series:
                p = power_val if ev['on'] == 1 else 0.0
                writer.writerow([ev['time'], ev['x'], ev['y'], ev['z'], round(p, 6)])
        print(f"📁 CSV Laser Power généré : {file2}")

    except Exception as e:
        messagebox.showerror("Erreur CSV", f"Échec écriture CSV : {e}")


# ------------------------------------------------------------
# 4. generate_excel_files() - Génère 2 fichiers Excel
# ------------------------------------------------------------
def generate_excel_files(event_series, params, output_prefix):
    """
    Génère deux fichiers Excel si openpyxl est disponible.
    """
    if not EXCEL_AVAILABLE:
        return

    if not event_series:
        return

    power_val = params['power']
    cooling_val = params['cooling']

    file1 = f"{output_prefix}_trajectory_onoff.xlsx"
    file2 = f"{output_prefix}_laser_power.xlsx"

    try:
        # --- Trajectory Excel ---
        wb1 = openpyxl.Workbook()
        ws1 = wb1.active
        ws1.title = "Trajectory"
        ws1.append(["Time (s)", "X (mm)", "Y (mm)", "Z (mm)", "ON/OFF State", "Speed (mm/min)", "Cooling (0-255)"])
        for ev in event_series:
            ws1.append([ev['time'], ev['x'], ev['y'], ev['z'], ev['on'], ev['speed'], cooling_val])
        wb1.save(file1)
        print(f"📊 Excel Trajectory généré : {file1}")

        # --- Laser Power Excel ---
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.title = "Laser Power"
        ws2.append(["Time (s)", "X (mm)", "Y (mm)", "Z (mm)", "Power Magnitude (W)"])
        for ev in event_series:
            p = power_val if ev['on'] == 1 else 0.0
            ws2.append([ev['time'], ev['x'], ev['y'], ev['z'], round(p, 6)])
        wb2.save(file2)
        print(f"📊 Excel Laser Power généré : {file2}")

    except Exception as e:
        messagebox.showerror("Erreur Excel", f"Échec écriture Excel : {e}")


# ------------------------------------------------------------
# 5. main() - Fonction principale
# ------------------------------------------------------------
def main():
    root = tk.Tk()
    root.withdraw()

    try:
        # 1. Choisir G-code
        gcode_path = filedialog.askopenfilename(
            title="Sélectionnez un fichier G-code",
            filetypes=[("G-code", "*.gcode *.gco *.txt"), ("Tous", "*.*")]
        )
        if not gcode_path:
            messagebox.showwarning("Annulé", "Aucun fichier sélectionné.")
            return

        # 2. Paramètres utilisateur
        params = get_user_parameters()
        if params is None:
            return

        # 3. Parser G-code avec décalage (centré sur 0,0,0)
        event_series = parse_gcode_to_event_series(
            gcode_path=gcode_path,
            default_speed=params['speed'],
            part_origin_x=params['part_origin_x'],
            part_origin_y=params['part_origin_y'],
            part_origin_z=params['part_origin_z']
        )
        if not event_series:
            messagebox.showerror("Erreur", "Échec du parsing du G-code.")
            return

        # 4. Nom de sortie
        output_path = filedialog.asksaveasfilename(
            title="Nom de base pour les fichiers de sortie",
            defaultextension=".csv",
            filetypes=[
                ("CSV et Excel", "*.csv *.xlsx"),
                ("CSV", "*.csv"),
                ("Excel", "*.xlsx"),
                ("Tous", "*.*")
            ]
        )
        if not output_path:
            messagebox.showwarning("Annulé", "Aucun nom de sortie.")
            return

        output_prefix = os.path.splitext(output_path)[0]

        # 5. Générer fichiers
        generate_csv_files(event_series, params, output_prefix)
        generate_excel_files(event_series, params, output_prefix)

        messagebox.showinfo(
            "Succès",
            f"✅ Traitement terminé !\n"
            f"{len(event_series)} points générés.\n"
            f"Fichiers créés :\n"
            f"  • {output_prefix}_trajectory_onoff.csv\n"
            f"  • {output_prefix}_laser_power.csv"
            f"{'' if not EXCEL_AVAILABLE else f'\n  • ... et versions Excel'}"
        )

    except Exception as e:
        messagebox.showerror("Erreur", f"Erreur inattendue : {e}")
        print(f"❌ Erreur : {e}")
    finally:
        root.destroy()


# --- Lancement ---
if __name__ == "__main__":
    main()