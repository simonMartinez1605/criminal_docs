import os
from dotenv import load_dotenv
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.client_credential import ClientCredential

# 1. Cargar variables de entorno
load_dotenv()

# Variables de autenticación (Método B)
sharepoint_url = os.getenv('SHARE_POINT_URL')
client_id = os.getenv('CLIENT_ID')
client_secret = os.getenv('CLIENT_SECRET')
tenant_id = os.getenv('TENANT_ID')

# Variables de SharePoint
library_name = os.getenv('LIBRARY_NAME')
list_name = os.getenv('LIST_NAME')


def sharepoint(file_path: str, file_name: str, alien_number: str, site_name: str, case_type: str):
    """
    Sube un archivo a SharePoint y actualiza sus metadatos usando
    autenticación moderna (Client ID y Client Secret).
    """
    
    print("Iniciando proceso de carga a SharePoint...")
    
    try:
        # --- 1. CONSTRUCCIÓN DE URL Y AUTENTICACIÓN ---
        # (Se respeta tu formato de URL: base_url + /sites/ + site_name)
        site_url = f"{sharepoint_url}/sites/{site_name}"
        
        # Se crea la credencia        
        # Se obtiene el contexto del sitio
        ctx = ClientContext(site_url).with_client_credentials(client_id=client_id, client_secret=client_secret)
        
        # Prueba de conexión
        web = ctx.web.get().execute_query()
        print(f"✅ Conexión exitosa al sitio: {web.title}")

        # --- 2. SUBIR EL ARCHIVO ---
        # (Usa la variable LIBRARY_NAME del .env)

        target_list = ctx.web.lists.get_by_title(list_name)

        target_folder = target_list.root_folder
        ctx.load(target_folder)
        ctx.execute_query()
        
        with open(file_path, "rb") as f:
            file_content = f.read()

        uploaded_file = target_folder.upload_file(file_name, file_content)
        ctx.execute_query()

        print("✅ Documento subido exitosamente.")

    except Exception as e:
        print(f"❌ ERROR: Ocurrió un problema durante el proceso.")
        print(f"Detalle: {e}")
        print("---")
        print("Revisa estos puntos:")
        print("1. ¿Son correctos CLIENT_ID, CLIENT_SECRET, y TENANT_ID en tu .env?")
        print("2. ¿El 'Registro de Aplicación' en Azure tiene permisos 'Sites.ReadWrite.All'?")
        print("3. ¿Un administrador concedió 'consentimiento de administrador' para esos permisos?")
        print(f"4. ¿Existen el sitio '{site_name}' y la biblioteca '{library_name}'?")
        print(f"5. ¿Existen las columnas 'AlienNumber' y 'CaseType' en la lista '{list_name}'?")


if __name__ == "__main__":
    
    # --- ESTA ES LA PARTE A CORREGIR ---
    
    # 1. Define la RUTA COMPLETA de tu archivo local
    #    (Usar r"..." es crucial en Windows)
    doc_path_completa = r"C:/Users/SimonMartinez/Documents/8de29b9f-fa6b-4788-a9a0-d21c1bba87db.pdf"
    
    # 2. Define el NOMBRE que quieres que tenga el archivo EN SHAREPOINT
    #    Puedes usar el mismo nombre del archivo o uno nuevo.
    doc_nombre_en_sharepoint = "8de29b9f-fa6b-4788-a9a0-d21c1bba87db.pdf"
    
    # ------------------------------------

    # Validar que las variables de entorno principales se cargaron
    if not all([sharepoint_url, client_id, client_secret, tenant_id]):
        print("❌ ERROR: Faltan variables de autenticación en .env")
        print("Asegúrate de tener SHARE_POINT_URL, CLIENT_ID, CLIENT_SECRET, y TENANT_ID.")
    else:
        # Se llama a la función principal con las variables correctas
        sharepoint(
            file_path=doc_path_completa,  # <-- Ruta completa
            file_name=doc_nombre_en_sharepoint, # <-- Nombre en la nube
            alien_number="245-282-251", 
            site_name="Testing", 
            case_type="test"
        )