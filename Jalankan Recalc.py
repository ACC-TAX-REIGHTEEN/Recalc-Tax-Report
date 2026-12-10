import glob
import os
import shutil
import subprocess
import sys


def clean_dapur_folder(folder_path):
    for ext in ("*.xls", "*.xlsx"):
        for file_path in glob.glob(os.path.join(folder_path, ext)):
            try:
                os.remove(file_path)
            except OSError:
                pass


def get_export_files(root_dir, pattern="data_export*.xlsx"):
    matched = glob.glob(os.path.join(root_dir, pattern))
    valid_files = [
        f for f in matched
        if os.path.isfile(f)
        and not os.path.basename(f).startswith("~$")
        and os.path.basename(f).lower() != "data_export_temp.xlsx"
    ]
    return sorted(valid_files)


def validate_requirements(root_dir, dapur_dir, acc_file, export_files, required_scripts):
    missing_items = []

    if not os.path.exists(os.path.join(root_dir, acc_file)):
        missing_items.append(acc_file)

    if not export_files:
        missing_items.append("data_export*.xlsx")

    if not os.path.isdir(dapur_dir):
        missing_items.append("Folder: Dapur")
    else:
        for script_name in required_scripts:
            if not os.path.exists(os.path.join(dapur_dir, script_name)):
                missing_items.append(os.path.join("Dapur", script_name))

    return missing_items


def copy_input_files(root_dir, dapur_dir, acc_file, export_files):
    print(f"--> Menyalin {acc_file} ke Dapur")
    shutil.copy2(os.path.join(root_dir, acc_file), dapur_dir)

    total_export = len(export_files)
    print(f"--> Ditemukan {total_export} file data_export untuk disalin")
    for idx, file_path in enumerate(export_files, start=1):
        print(f"--> Menyalin ({idx}/{total_export}) {os.path.basename(file_path)} ke Dapur")
        shutil.copy2(file_path, dapur_dir)


def run_dapur_scripts(dapur_dir, scripts):
    for script_name in scripts:
        print(f"--> Menjalankan {script_name}")
        subprocess.run([sys.executable, script_name], cwd=dapur_dir, check=True)


def move_result_file(root_dir, dapur_dir, result_filename):
    result_path_dapur = os.path.join(dapur_dir, result_filename)
    result_path_root = os.path.join(root_dir, result_filename)

    if os.path.exists(result_path_dapur):
        print(f"--> Memindahkan hasil: {result_filename}")
        if os.path.exists(result_path_root):
            os.remove(result_path_root)
        shutil.move(result_path_dapur, result_path_root)
    else:
        print(f"--> {result_filename} tidak ditemukan di Dapur setelah proses")


def main():
    root_dir = os.path.dirname(os.path.abspath(__file__))
    dapur_dir = os.path.join(root_dir, "Dapur")
    acc_file = "Bukbes.xls"
    result_filename = "Hasil_Komparasi_Acc_vs_Coretax.xlsx"
    dapur_required_files = [
        "__init__.py",
        "config.conf",
        "1_CleanerBukBesAcc.py",
        "2_CombineDataExport.py",
        "3_AnalyticsAcc.py",
        "4_CompareAccTax.py",
    ]
    execution_scripts = [
        "1_CleanerBukBesAcc.py",
        "2_CombineDataExport.py",
        "3_AnalyticsAcc.py",
        "4_CompareAccTax.py",
    ]

    export_files = get_export_files(root_dir)
    missing_items = validate_requirements(
        root_dir,
        dapur_dir,
        acc_file,
        export_files,
        dapur_required_files,
    )

    if missing_items:
        print("--> Proses Gagal. Item berikut tidak ditemukan:")
        for item in missing_items:
            print(f"--> {item}")
        sys.exit(1)

    try:
        clean_dapur_folder(dapur_dir)
        copy_input_files(root_dir, dapur_dir, acc_file, export_files)
        run_dapur_scripts(dapur_dir, execution_scripts)
        move_result_file(root_dir, dapur_dir, result_filename)
    except subprocess.CalledProcessError as e:
        print(f"--> Error saat menjalankan script di Dapur: {e}")
    except Exception as e:
        print(f"--> Terjadi kesalahan: {e}")
    finally:
        print("--> Membersihkan file Excel di Dapur")
        clean_dapur_folder(dapur_dir)
        print("--> Selesai")


if __name__ == "__main__":
    main()