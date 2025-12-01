 #streamlit run c:\acf\STD_0.py
 
import streamlit as st

import pandas as pd
#import numpy as np
from datetime import date, datetime, timedelta #SI ES NECESARIO AUNQUE SPIDER DA ALERTA DE QUE NO ES NECESARIO
#from pickle import FALSE

import BUSCA_STREAMLIT


cabecera= '' #VARIABLE QUE ALMACENA LA CABECERA DEL INFORME
tipo = ''    #VARIABLE PARA SABER QUE BOTON PULSAMOS (SI METEMOS LA ORDEN DENTRO DE LA COLUMNA IMPRIME EL RESULTADO EN LA COLUMNA)
archivo_ASS = ''
archivo_STD =''
def busca(compuesto, producto):
    
    solucion =''
    
    # Subir archivo
   

    #path = 'G:\ACF\STD\STD en uso principios activos y productos técnicos\Estándares oficiales en uso\LISTADO ESTANDARES.xls'
    resultado = pd.concat(pd.read_excel(archivo_ASS,sheet_name = None, header = 3), ignore_index = True)
    
    lista_estandares =[] #Lista que guarda los nombres de los estándares para ver que no repite los de la table de IR
                         # Si la defino como global antes de las funciones no la reinicializa y al no estar vacia la segunda vez que se pulsa un boton sale todo en blanco                        
    for a in range (0,resultado.index.stop):
         
       #Quito la lineas en blanco, los que tienen 'ESTÁNDAR' que estan en la cabecera de los del IR y los del IR que estrán repetidos.                       
         if  pd.isna(resultado['ESTÁNDAR'] [a])== False and resultado['ESTÁNDAR'] [a] != 'ESTÁNDAR' and (resultado['ESTÁNDAR'] [a]).lower() not in lista_estandares:#quito las filas en blanco y la cabecear de los de IR     
            cadena = (resultado['ESTÁNDAR'] [a]).lower()
            lista_estandares.append((resultado['ESTÁNDAR'] [a]).lower())
            try:  
                cadenaProducto = (resultado['PRODUCTO'] [a]).lower()
            #print(cadena)       
            
                if cadena.find(compuesto)>= 0 and cadenaProducto.find(producto)>= 0:
               
                    try:#SI LA FECHA DE CADUCIDAD ES INCORRECTAN DA UN ERROR Y EL PROGRAMA NO SEGUIRÍA
                        fCaducidad = datetime.date(resultado['FECHA RECONTROL'] [a])
                    except:
                        fCaducidad = f"Fecha de Caducidad Incorrecta.-  {resultado['FECHA RECONTROL'] [a]}"                     
                
                    solucion = solucion + f" {resultado['ESTÁNDAR'] [a]} Lote: { resultado['LOTE Nº'] [a]} Riqueza:  {resultado['RIQ. USO (%)'] [a]}%  Caducidad: {fCaducidad}" +'\n\n'
            except:
                    print(f"Repetido: {resultado['LOTE Nº']}")     
                
    if producto == 'ass':#si pongo ASS como producto me imprime los lotes y concentracion de las soluciones A y B
          solucion = solucion + f"\n SASA-21.02.25 1.0001 - 1.0000" +" \n\n SASB-07.04.25 1.0002"
    
    return (solucion)
     
def ordena():
   
   lista_estandares =[] #Lista que guarda los nombres de los estándares para ver que no repite los de la table de IR
   solucion = ''
   #path = 'G:\ACF\STD\STD en uso principios activos y productos técnicos\Estándares oficiales en uso\LISTADO ESTANDARES.xls'
   resultado = pd.concat(pd.read_excel(archivo_ASS,sheet_name = None, header = 3), ignore_index = True)
   print(type(resultado))
   
   
  
   for a in range (0,resultado.index.stop):
           
           print (resultado['FECHA RECONTROL'][a])
           if (resultado['FECHA RECONTROL'][a]) == 'FECHA RECONTROL':#Como lee la cabecera de los de IR 'FECHA RECONTROL' no es una fecha y da error
               resultado['FECHA RECONTROL'][a] = datetime.strptime('31-08-2131', '%d-%m-%Y')#Ponemos en esa fila una fecha muy alta para que salga el último
           if  (type(resultado['FECHA RECONTROL'][a])) ==  float:
               resultado['FECHA RECONTROL'][a] = datetime.strptime('01-01-0002', '%d-%m-%Y')#Si no tiene una fecha valida ponemo 01.01.0001 para que salga el primero
               
   
   try: #ORDENO POR FECHA DE RECONTROL // SI LA FECHA DE RECONTROL NO ES VALIDA DA ERROR Y NO SEGUIRÍA 
       ordenados = resultado.sort_values('FECHA RECONTROL')
       ordenados.reset_index(drop=True, inplace=True)#si no hago esto mantiene los indices y en el bucle for me los saca sin ordenar 
      
       
       for a in range (0,resultado.index.stop):
       
       #PONGO UN MENSAJE EN EL QUE TIENE FECHA DE RECOTROL ERRONEA
      #☻     if (ordenados['FECHA RECONTROL'][a]) == '01-01-0002':
        #       ordenados['FECHA RECONTROL'][a] = "Fecha incorrecta" NO FUNCIONA
       #Quito los que tienen 'ESTÁNDAR' que estan en la cabecera de los del IR y los del IR que estrán repetidos.                       
           if  pd.isna(ordenados['ESTÁNDAR'] [a])== False and (ordenados['ESTÁNDAR'] [a]).lower() not in lista_estandares:
               lista_estandares.append((ordenados['ESTÁNDAR'] [a]).lower())      
              
                 
               solucion = solucion + f"Compuesto: {ordenados['ESTÁNDAR'] [a]} Lote: { ordenados['LOTE Nº'] [a]} Riqueza:  {ordenados['RIQ. USO (%)'] [a]}%  Caducidad: {datetime.date(ordenados['FECHA RECONTROL'] [a])}" +'\n\n'
   except Exception as e:
       solucion ="Alguna fechas de caducidad no es correcta. Liste todos los estándares para ver cual no es correcta"
       solucion = (f"Ocurrió un error: {e}")       
   print (lista_estandares)
   
   return(solucion) 

def calibraciones():
    equipos = ''
    path = 'G:\AINOA\Equipos\Equipos Unidad Calidad_2024.xlsx'
    resultado  = pd.read_excel(path, sheet_name='CALIBRACIÓN', header=0)
    
   
    for a in range(0, resultado.index.stop):

        if pd.isna(resultado['EQUIPO '][a]) == False:
            
            if str(resultado['ESTADO CALIBRACIÓN'] [a]).find('PENDIENTE') >= 0 and str(resultado['COMENTARIOS'] [a]).find('FUERA DE USO') < 0:
                
                equipos = equipos  + f" {resultado['EQUIPO '][a]} - { resultado['MODELO'][a]} - {resultado['ESTADO CALIBRACIÓN'][a]} - {resultado['RESPONSABLE EQUIPO'][a]}" +'\n\n'
    for a in range(0, resultado.index.stop):                
                     
        if pd.isna(resultado['EQUIPO '][a]) == False:
            
            
            if str(resultado['ESTADO CALIBRACIÓN'] [a]).find('VENCIMIENTO PRÓXIMO') >= 0:
                equipos = equipos  + f" {resultado['EQUIPO '][a]} - { resultado['MODELO'][a]} - {resultado['ESTADO CALIBRACIÓN'][a]} - {resultado['RESPONSABLE EQUIPO'][a]}"+ '\n\n'
    return(equipos)
   

def main():
    
    global archivo_STD
    global archivo_ASS
    global tipo
    st.title("LISTADO ESTANDARES QC_LF1")
    #form = st.form(key= "my_form" ) 
    #ass = form.form_submit_button(label= "BUSCADESTINO" )
   # compuesto = str(form.text_input(label= "Escriba el nombre del Compuesto") ).lower()
    #producto = str(form.text_input(label= "Escriba el nombre del Producto") ).lower()
    archivo_ASS = st.file_uploader("Selecciona el archivo de nuestreo de ASS  G:\ACF\STD\STD en uso principios activos y productos técnicos\Estándares oficiales en uso\LISTADO ESTANDARES.xls", type=["xlsx", "xls"])
    archivo_STD = st.file_uploader("Selecciona el archivo de estándares m:\Muestreo ASS\DESTINO Lotes ASS.xlsx", type=["xlsx", "xls"])
    compuesto = str(st.text_input("Escriba el nombre del Compuesto")).lower()
    producto = str(st.text_input("Escriba el nombre del Producto")).lower()
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        
        if st.button("BUSCAR"):
            tipo = "BUSCAR"
        with col2:
            if st.button("ORDENAR"):
                tipo = "ORDENAR"
        with col3:
           if st.button("BUCAR LOTES ASS MUESTREADOS"):
              tipo = "ASS"
        #with col4:
         #   if st.button("CALIBRACIONES"):
          #     tipo = "CALIBRACIONES"      
    st.write(cabecera)
    
    if tipo == "BUSCAR":
        
        st.header("Resultado de la búsqueda")
        st.write( busca(compuesto, producto) ) 
       
    if tipo == "ORDENAR":
        st.header("Estándares ordenados por fecha caducidad")
        st.write(ordena() ) 
    if tipo == "ASS":
        #BUSCA_STREAMLIT.corre("m:\Muestreo ASS\DESTINO Lotes ASS.xlsx" ) 
        BUSCA_STREAMLIT.corre(archivo_STD ) 
        st.header(BUSCA_STREAMLIT.texto)
        st.dataframe(data=BUSCA_STREAMLIT.df1)
        st.header('Lotes muestreados por días')
        col_A, col_B = st.columns([2,6])
        with col_B:
                st.bar_chart(data= BUSCA_STREAMLIT.df_resumen2)
        with col_A:        
                st.dataframe(data= BUSCA_STREAMLIT.df_resumen) 
    if tipo == "CALIBRACIONES":
        st.header("Calibración de equipos")
        st.write(calibraciones() )     
    
if __name__ == "__main__":
    main()