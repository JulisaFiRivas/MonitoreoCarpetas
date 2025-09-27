# 📑 Sistema de Monitoreo de Contratos (Carpeta Local Sincronizada)

Este proyecto permite **automatizar el monitoreo de contratos** almacenados en una carpeta local sincronizada con Google Drive o OneDrive.  
Cada vez que se ingresa un archivo en la carpeta, el sistema registra la información en un **Excel** con el nombre del archivo y la fecha de ingreso.  

Ideal para **auditorías internas**, control de pólizas de seguro, boletas de garantía, licitaciones y cualquier otro documento contractual.  

---

## 🚀 Características
- Monitorea una carpeta local en busca de **nuevos archivos**.  
- Genera un reporte en **Excel (`reporte_contratos.xlsx`)** con:  
  - Nombre del archivo  
  - Ruta del archivo  
  - Fecha de ingreso (momento en que se detectó)  
- El Excel se actualiza automáticamente cada vez que se detecta un cambio.  

---

## 📂 Requisitos

1. Tener instalada y sincronizada una carpeta de **Google Drive** o **OneDrive** en tu PC.  
   - Ejemplo de ruta:  
     - `C:/Users/TU_USUARIO/Google Drive/Contratos/`  
     - `C:/Users/TU_USUARIO/OneDrive/Contratos/`  

2. Instalar **Python 3.10 o superior**  
   - [Descargar Python](https://www.python.org/downloads/)

3. Instalar **Visual Studio Code**  
   - [Descargar VS Code](https://code.visualstudio.com/)

4. Instalar dependencias necesarias:  
   Abre la terminal en VS Code y ejecuta:  
   ```bash
   pip install watchdog openpyxl pandas
