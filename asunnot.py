import json
import os
import requests

from folium import Marker, Map, Circle, Popup
from folium.plugins import BeautifyIcon
from branca.element import MacroElement
from folium.elements import JSCSSMixin
from jinja2 import Template

import pandas as pd

from workbook_export import create_workbook
from locations import LOCATIONS

URL = "https://asunnot.oikotie.fi/vuokra-asunnot"
API_URL = "https://asunnot.oikotie.fi/api/cards"

PARAMS = {'cardType':101,
          'limit':1000, # cardType 101 for rentals, 100 for sale
          'locations':json.dumps(LOCATIONS, ensure_ascii=False),
          'offset':0, 
          'constructionYear[max]':2026,
          'roomCount[]':[3,4],
          'price[min]':800, 
          'price[max]':1900, 
          'size[min]':55, 
          'size[max]':250, 
          'sortBy':"published_sort_desc"} 

def get_headers():
    r = requests.get(url=URL)
    for r in r.text.split('\n'):
        if (r[:30] == '<meta name="api-token" content'):
            token = (r[32:-2])
        if (r[:28] == '<meta name="loaded" content='):
            loaded = r[29:-2]
        if (r[:26] == '<meta name="cuid" content='):
            cuid = r[27:-2]
    headers = {"OTA-cuid":cuid, "OTA-loaded":loaded, "OTA-token":token}
    return headers

def request_data(headers):
    r = requests.get(url=API_URL, params=PARAMS, headers=headers)
    data=r.json()
    return data

def create_datalist(data):
    fields = ["url","rooms","roomConfiguration","price","published","size","latitude","longitude","coordinates","buildingData"] # URL, huoneet, otsikko, hinta, päivämäärä, pinta-ala ja buildingData, jonka sisältö määritellään if-lauseessa
    datalist = []
    for i in data['cards']:
        row = []
        for j in i:
            if j in fields:
                if (j == "buildingData"):
                    row.append(i[j]['address'])
                    row.append(i[j]['district'])
                    row.append(i[j]['city'])
                    row.append(i[j]['year'])
                elif (j == "coordinates"):
                    row.append(i[j]['latitude'])
                    row.append(i[j]['longitude'])
                else:
                    row.append(i[j])
        datalist.append(row)
    return datalist

def create_dataframe(datalist):        
    df = pd.DataFrame(datalist, columns = ['url', 'rooms', 'roomConfiguration', 'price', 'published', 'size', 'address', 'district', 'city', 'buildYear', 'latitude', 'longitude'])
    return df

def create_generated_files_directory():
    if not os.path.exists('generated_files/'):
        os.makedirs('generated_files/')
        
def create_excel_workbook(df):
    return create_workbook(df.to_dict(orient='records'))

def calculate_persqm(df):
    df['price'] = df['price'].replace(to_replace = "[^0-9]", value = "", regex = True)
    df['price'] = df['price'].apply(pd.to_numeric)
    df['perSquareMetre'] = df['price']/df['size']
    return df

def calculate_quintile(df):
    df['quintile'] = pd.qcut(df['perSquareMetre'], 5, labels=False)
    return df
    
def calculate_mean_rent(df):
    mean_rent = df['price'].mean() # For later implementations
    return mean_rent

class OpenFreeMap(JSCSSMixin, MacroElement):
    """Vector basemap that can load from a standalone local HTML file."""

    default_js = [
        ('maplibre_gl', 'https://cdn.jsdelivr.net/npm/maplibre-gl@4.7.1/dist/maplibre-gl.js'),
        ('maplibre_leaflet', 'https://cdn.jsdelivr.net/npm/@maplibre/maplibre-gl-leaflet@0.0.22/leaflet-maplibre-gl.js'),
    ]
    default_css = [
        ('maplibre_css', 'https://cdn.jsdelivr.net/npm/maplibre-gl@4.7.1/dist/maplibre-gl.css'),
    ]
    _template = Template('''
        {% macro script(this, kwargs) %}
        L.maplibreGL({
            style: 'https://tiles.openfreemap.org/styles/liberty',
            attribution: '<a href="https://openfreemap.org/">OpenFreeMap</a> | '
                + '<a href="https://openmaptiles.org/">&copy; OpenMapTiles</a> | '
                + '<a href="https://www.openstreetmap.org/copyright">&copy; OpenStreetMap contributors</a>'
        }).addTo({{ this._parent.get_name() }});
        {% endmacro %}
    ''')


def create_base_map():
    base_map = Map([60.1718, 24.933], zoom_start=14, tiles=None)
    OpenFreeMap().add_to(base_map)
    return base_map

def public_transport_map(base_map):
    stations_df = pd.read_csv("templates/hsl_stops.csv")
    
    metro_stations = stations_df.loc[stations_df['VERKKO'] == 2]
    tram_stations = stations_df.loc[stations_df['VERKKO'] == 3]
    train_stations = stations_df.loc[stations_df['VERKKO'] == 4]

    for i, v in metro_stations.iterrows():
        Circle(location=[v['Y-koord.'], v['X-koord.']],
                        radius=15,
                        color='#FF6633',
                        fill_color='#FF6633',
                        fill=True).add_to(base_map)
    
    for i, v in tram_stations.iterrows():
        Circle(location=[v['Y-koord.'], v['X-koord.']],
                            radius=7,
                            color='#009966',
                            fill_color='#009966',
                            fill=True).add_to(base_map)
        
    for i, v in train_stations.iterrows():
        Circle(location=[v['Y-koord.'], v['X-koord.']],
                            radius=15,
                            color='#993399',
                            fill_color='#993399',
                            fill=True).add_to(base_map)
        
    return base_map
    
def apartments_to_map(df, apartment_map):
    for i in range(len(df)):
        coords = [df.iloc[i]['latitude'], df.iloc[i]['longitude']]
        nametag = df.iloc[i]['address']
        nametag_url = df.iloc[i]['url']
        nametag_price = df.iloc[i]['price']
        nametag_size = df.iloc[i]['size']
        
        match df.iloc[i]['quintile']:
            case 0:
                colour = '#00A6A8'
            case 1:
                colour = '#0092BA'
            case 2:
                colour = '#007DBC'
            case 3:
                colour = '#0065AE'
            case 4:
                colour = '#4A4B92'
            case _:
                colour = 'black'
        
        popup = Popup(max_width=800, 
                      html=(
                            '<a href={}>{}</a><br>'
                            '{} €/kk<br>'
                            '{} m^2'
                            ).format(
                                nametag_url, 
                                nametag, 
                                nametag_price, 
                                nametag_size)
                      )
        
        Marker(location=coords, 
               popup = popup,
                    
               icon=BeautifyIcon(prefix='fa',
                                icon='house', 
                                icon_shape='circle',
                                border_width=0,
                                background_color='transparent',
                                text_color=colour,
                                inner_icon_style="font-size:20px")
                ).add_to(apartment_map)

    return apartment_map

def save_map(map):
    map.save('generated_files/asunnot.html')
    
def main():
    if not LOCATIONS:
        raise SystemExit('Enable at least one area in locations.py by removing its leading #.')
    headers = get_headers()
    data = request_data(headers)
    datalist = create_datalist(data)
    df = create_dataframe(datalist)
    create_generated_files_directory()
    create_excel_workbook(df)
    df = calculate_persqm(df)
    df = calculate_quintile(df)
    base_map = create_base_map()
    transport_map = public_transport_map(base_map)
    apartment_map = apartments_to_map(df, transport_map)
    save_map(apartment_map)


if __name__ == '__main__':
    main()
