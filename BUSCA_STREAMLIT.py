 #streamlit run c:\acf\busca_streamlit.py
 
import streamlit as st

import pandas as pd
import numpy as np
from datetime import date, datetime, timedelta
#from pickle import FALSE


df_resumen = pd.DataFrame()
df1 = pd.DataFrame()
df_resumen2 = pd.DataFrame()
df2 = pd.DataFrame()
texto = ''



def corre(path):
   
    ns = pd.read_excel(path, header = 0)
    global df1
    df1 = pd.DataFrame(columns=['numero', 'Fecha', 'lote', 'codigo','tipo', 'Destino'])    
    
    a= 0    
    tipo =''
    fecha =''
    destino =''
    lote=''
    codigo =''
    lotesHoy= 0
    #inicio =  datetime.now() + timedelta(days=-100)
    #fin =  datetime.now()
    lista =[]
      
    for a in range (len(ns)):
      
      if pd.isnull(ns['FECHA'] [a]) == True:
          
          if pd.isnull(ns['BIG-BAGS'] [a]) == False:
              tipo = f"Bigbags: {str(int(ns['BIG-BAGS'] [a])).rjust(3,' ')}"
          elif pd.isnull(ns['BARRILES'] [a]) == False:    
              tipo = f"Barriles:{str(int(ns['BARRILES'] [a])).rjust(3,' ')}"
          else:
              tipo = "Envase no disponible"
            
            
      else:
        
        hoy = datetime.date(ns['FECHA'] [a].to_pydatetime())#Tengo que transforma el pandas.timestamp en datetime.date para que los compare bien
       

        if (hoy  == datetime.now().date()):
            lotesHoy = lotesHoy +1
        if pd.isnull(ns['BIG-BAGS'] [a]) == False:
            tipo = f"{str(int(ns['BIG-BAGS'] [a])).rjust(3,' ')} Bigbags"
        elif pd.isnull(ns['BARRILES'] [a]) == False:    
            tipo = f"{str(int(ns['BARRILES'] [a])).rjust(3,' ')} Barriles"
        else:
            tipo = "Envase no disponible"
            
        #print (ns['Nº LOTE'] [a])
        if pd.isnull(ns['Nº LOTE'] [a]):
            lote = ''
        else:
            lote = f"{ns['Nº LOTE'] [a]}"
            
        if pd.isnull(ns['CÓDIGO PRODUCTO'] [a]):
            codigo = ''
        else:
            codigo = f"{str(int(ns['CÓDIGO PRODUCTO'] [a])).rjust(8,'0')}"    
        
        if pd.isnull(ns['DESTINO'] [a]):
            destino = '          '
        else:
            destino = f"{ns['DESTINO'] [a]} "
        
        if  pd.isnull(ns['FECHA'] [a]) or ns['FECHA'] [a] =='NaT':
            fecha = "              "
            #print(ns['Nº LOTE'] [a-1])
        else:
            fecha = ns['FECHA'] [a].strftime('%Y-%m-%d')#LO PONGO EN ESTE FORMATO PARA QUE EN EL RESUMEN PUEDA ORDENARLOS POR LA FECHA
          
            lista.append(a)
            lista.append(fecha) 
            lista.append(lote) 
            lista.append(codigo) 
            lista.append(tipo) 
            lista.append(destino)
            df1.loc[a] = lista
            lista.clear()
            a= a+1
    
    global texto
    texto = f"Hoy tenemos {lotesHoy} lotes para muestrear"    
    df1.sort_values('numero', ascending=False, inplace=True)
  

    # Agrupamos los datos en función de la columna 'Fecha'
    global df_resumen
    df_resumen = df1.groupby('Fecha').size() #el df_resumen creado es una seri de index el primer campo (Fecha) y Value el segundo (suma de los que hay en cada fecha)
    df_resumen.sort_index(ascending=False, inplace=True)# ordeno por index que se corresponde a la fecha
    # Obtener la fecha de hoy
    hoy = datetime.today()

    # Restar 30 días a la fecha de hoy
    inicio = hoy - timedelta(days=30)
    
    mask = (df1['Fecha'] >=  str(inicio)) #Creanos uno nuevo a partir del de Anexos, filtrando por la fecha (me sale más facil con "mask")
   
    
   
    global ns1
    ns1 = df1.loc[mask]
    global df_resumen2
    df_resumen2 = ns1.groupby('Fecha').size()

def main():
    
    st.title("BUSCA DESTINO")
    form = st.form(key= "my_form" ) 
    review = str(form.text_input(label= "Escriba la dirección del archivo de datos",value = "m:\Muestreo ASS\DESTINO Lotes ASS.xlsx" ) )
    iniciar = form.form_submit_button(label= "INICIAR" )
    
    
    if iniciar:
      
       corre(review) 
       st.header(texto)
       st.dataframe(data=df1)
       st.header('Lotes muestreados por días')
       st.dataframe(data= df_resumen) 
       st.bar_chart(data= df_resumen2)
if __name__ == "__main__":
    main()