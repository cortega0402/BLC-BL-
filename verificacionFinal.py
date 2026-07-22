import sys
import os
import decimal
from datetime import datetime

def verificar_asientos(file_path):
    """
    Realiza una verificación de los asientos contables en un archivo BLC.

    Args:
        file_path (str): La ruta al archivo BLC a verificar.
    """
    now = datetime.now()
    log_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "05-log")
    os.makedirs(log_dir, exist_ok=True)
    log_filename = os.path.join(log_dir, f"log_verificacion_{now.strftime('%Y%m%d_%H%M%S')}.txt")

    print(f"\nIniciando verificación del archivo '{os.path.basename(file_path)}'...")
    print(f"Se generará un log detallado en: '{log_filename}'")

    errores_encontrados = 0

    try:
        # Abrir el archivo especificando el salto de línea para Windows
        with open(log_filename, "w", encoding="utf-8", newline='\r\n') as f_log:
            f_log.write(f"--- Verificación del archivo {os.path.basename(file_path)} ---\n")
            f_log.write(f"--- Fecha y Hora: {now.strftime('%Y-%m-%d %H:%M:%S')} ---\n\n")

            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    lines = f.readlines()
            except FileNotFoundError:
                error_msg = f"ERROR: No se pudo encontrar el archivo {file_path}."
                print(error_msg)
                f_log.write(error_msg)
                return

            asientos = []
            current_asiento = None
            for line in lines:
                parts = line.strip().split(';')
                if not parts or not parts[0]: continue # Skip empty lines

                if parts[0] == '0':
                    if current_asiento:
                        asientos.append(current_asiento)
                    current_asiento = {'header': line.strip(), 'details': []}
                elif parts[0] == '1':
                    if current_asiento:
                        current_asiento['details'].append(line.strip())
            if current_asiento:
                asientos.append(current_asiento)

            if not asientos:
                print("No se encontraron asientos contables en el archivo.")
                f_log.write("No se encontraron asientos contables en el archivo.")
                return

            for i, asiento in enumerate(asientos):
                monto_global_liq = decimal.Decimal('0.0')
                desc_liq = ""
                monto_1_21 = decimal.Decimal('0.0')
                monto_1_20 = decimal.Decimal('0.0')
                monto_8_10 = decimal.Decimal('0.0')
                monto_8_10_090 = decimal.Decimal('0.0')
                monto_8_10_010 = decimal.Decimal('0.0')
                monto_2_30 = decimal.Decimal('0.0')
                monto_2_30_13 = decimal.Decimal('0.0')
                monto_2_30_35 = decimal.Decimal('0.0')
                monto_4_30 = decimal.Decimal('0.0')

                for detail in asiento['details']:
                    parts = detail.split(';')
                    account = parts[1].strip()
                    try:
                        amount_str = parts[-1].strip()
                        if amount_str:
                            amount = decimal.Decimal(amount_str)
                        else:
                            amount = decimal.Decimal('0.0')
                    except (ValueError, decimal.InvalidOperation):
                        amount = decimal.Decimal('0.0')

                    if account in ('1-13-030-01-01-00', '1-13-030-02-01-00'):
                        monto_global_liq = amount
                        desc_liq = parts[4].strip()
                    elif account == '1-21-010-01-02-00':
                        monto_1_21 = amount
                    elif account in ('1-20-060-01-01-00', '1-20-060-02-01-00'):
                        monto_1_20 += amount
                    elif account == '8-10-020-01-11-00':
                        monto_8_10 += amount
                    elif account in ('8-10-090-01-01-00', '8-10-090-02-01-00'):
                        monto_8_10_090 += amount
                    elif account == '8-10-010-01-10-00':
                        monto_8_10_010 += amount
                    elif account == '2-30-060-02-23-00':
                        monto_2_30 += amount # Sumar ajustes
                    elif account == '2-30-060-02-13-00':
                        monto_2_30_13 += amount
                    elif account == '2-30-060-02-35-00':
                        monto_2_30_35 += amount
                    elif account == '4-30-030-03-00-00':
                        monto_4_30 += amount

                # Suma de todos los créditos (excluyendo 'liq' que es el objetivo)
                total_otros_creditos = (
                    monto_1_21 +
                    monto_8_10 +
                    monto_8_10_090 +
                    monto_2_30_13
                )

                # Suma de todos los débitos
                total_debitos = (
                    abs(monto_1_20) + # 1-20-060 es un débito (valor negativo)
                    abs(monto_8_10_010) + # 8-10-010 es un débito (valor negativo)
                    abs(monto_2_30_35) + # 2-30-060-02-35-00 (valor negativo)
                    abs(monto_4_30) # 4-30-030-03-00-00 (valor negativo)
                )

                # El 'calculated_total' representa el monto que debería tener 'liq' para balancear
                # (Débitos - Otros Créditos)
                calculated_total = total_debitos - total_otros_creditos

                # Si hay un ajuste (2-30-060-02-23-00), se aplica a la diferencia
                calculated_total -= monto_2_30

                difference = monto_global_liq - calculated_total

                f_log.write("**********\n")
                f_log.write(f"Comprobación Asiento #{i+1}: {desc_liq}\n")
                f_log.write(f"Monto Global LIQ (1-13): {monto_global_liq:.2f} (Crédito)\n")   
                f_log.write("-" * 20 + "\n")
                f_log.write(f"Débitos:\n")
                f_log.write(f"  - Total Facturas (1-20): {abs(monto_1_20):.2f}\n")
                f_log.write(f"  - Contrapartida s/IVA (8-10-010): {abs(monto_8_10_010):.2f}\n")
                f_log.write(f"  - Total Débitos: {total_debitos:.2f}\n")
                f_log.write("-" * 20 + "\n")
                f_log.write(f"Créditos (sin LIQ):\n")
                f_log.write(f"  - Retención IVA (1-21): {monto_1_21:.2f}\n")
                f_log.write(f"  - Comisiones (8-10): {monto_8_10:.2f}\n")
                f_log.write(f"  - Monto s/IVA (8-10-090): {monto_8_10_090:.2f}\n")
                f_log.write(f"  - Otros (IVA Ajustes, etc. 2-30-13): {monto_2_30_13:.2f}\n")
                f_log.write(f"  - Total Otros Créditos: {total_otros_creditos:.2f}\n")
                f_log.write("-" * 20 + "\n")
                f_log.write(f"Ajuste Neto (2-30): {monto_2_30:.2f}\n")
                f_log.write(f"Monto Calculado (Débitos - Otros Créditos - Ajuste): {calculated_total:.2f}\n")
                f_log.write(f"Diferencia (Monto Global LIQ - Monto Calculado): {difference:.2f}\n")

                if abs(difference) < decimal.Decimal('0.01'):
                    resultado = "Exitoso"
                    f_log.write(f"Resultado: {resultado}\n")
                else:
                    resultado = f"ERROR. Liquidado: {monto_global_liq:.2f}, Calculado: {calculated_total:.2f}, Diferencia: {difference:.2f}"
                    f_log.write(f"Resultado: {resultado}\n")
                    errores_encontrados += 1
                
                print(f"  - Asiento #{i+1} ({desc_liq}): {resultado}")
                f_log.write("***********\n\n")

            f_log.write("--- Verificación completada ---")
            if errores_encontrados > 0:
                f_log.write(f"\nResumen: Se encontraron {errores_encontrados} asientos con errores.")
            else:
                f_log.write("\nResumen: Todos los asientos cuadraron correctamente.")

    except Exception as e:
        error_msg = f"Ocurrió un error inesperado durante la verificación: {e}"
        print(error_msg)
        try:
            with open(log_filename, "a", encoding="utf-8", newline='\r\n') as f_log:
                f_log.write(f"\n\n--- ERROR INESPERADO ---\n{error_msg}")
        except:
            pass
    
    print("\nVerificación finalizada.")
    if errores_encontrados > 0:
        print(f"¡Se encontraron {errores_encontrados} errores!")
    else:
        print("Todos los asientos cuadraron correctamente.")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Uso: py verificacionFinal.py <ruta_del_archivo_a_verificar>")
        sys.exit(1)

    file_to_check = sys.argv[1]
    verificar_asientos(file_to_check)