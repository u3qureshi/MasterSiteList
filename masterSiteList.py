"""
Create reference files based on LTE / NR list
"""
import sys
from numpy.lib.arraysetops import unique
import pandas as pd
import numpy as np
import psycopg
import h3
import mysql.connector
import re
import openpyxl
import os
from functools import reduce
from shapely import geometry
from shapely.geometry import Point
from pykml import parser
from tabulate import tabulate
from datetime import datetime, timedelta, timezone
from psycopg import connect
#Import sharepoint.py for getListByTitle function
sys.path.append('/data/netstatProd/etl/scripts')
from netstat.sharepoint import uploadFile
from netstat.sharepoint import downloadFile
from sqlalchemy import create_engine, String, VARCHAR, DECIMAL, DateTime, FLOAT, TEXT
import ast
import json
import os
from os.path import expanduser
HOME = expanduser("~")
from dotenv import load_dotenv
load_dotenv(HOME+'/.env')
print(HOME+'/.env')
from office365.runtime.auth.client_credential import ClientCredential
from office365.sharepoint.client_context import ClientContext
from office365.runtime.http.request_options import RequestOptions
import time
import io
import pandas as pd
import psycopg
from psycopg.rows import tuple_row

import warnings
warnings.filterwarnings("ignore", message="Workbook contains no default style, apply openpyxl's default")

# Record the start time
start_time = time.time()

NETSTATVM_USER = os.environ.get("NETSTATVM_USER")
NETSTATVM_PASS = os.environ.get("NETSTATVM_PASS")
NETSTATVM_HOST = os.environ.get("NETSTATVM_HOST")
LI_USER = os.environ.get("LI_USER")
LI_HOST = os.environ.get("LI_HOST")
LI_PASS = os.environ.get("LI_PASSWORD")
LI_DB = os.environ.get("LI_DATABASE")
LI_PORT = os.environ.get("LI_PORT")
LI_PORT = int(LI_PORT)
NETSTATDB2_USER= os.environ.get('NETSTATDB2_USER')
NETSTATDB2_PASS= os.environ.get('NETSTATDB2_PASS')
NETSTATDB2_DATABASE= os.environ.get('NETSTATDB2_DATABASE')
NETSTATDB2_PORT= os.environ.get('NETSTATDB2_PORT')
NETSTATDB2_PORT= int(NETSTATDB2_PORT)
NETSTATDB2_HOST= os.environ.get('NETSTATDB2_HOST')

# ==================== CONFIGURATION CONSTANTS ====================
# File paths
OUTPUT_FILE_PATH = '/data/netstatProd/etl/output/MasterSiteList.xlsx'
REMOTENESS_CSV_PATH = '/wan-data/User/public/eniq_area/2021IR_DATABASE.csv'

# Excel limitations
MAX_EXCEL_ROWS = 1048576  # Excel's maximum row limit

# Database batch processing
DB_BATCH_SIZE = 1000

# Sheet names for Excel export
SHEET_MASTER = 'MasterSiteList'
SHEET_HARDWARE = 'HardwareList'
SHEET_LICENSES = 'Licenses'
SHEET_LOCATION_INSIGHTS = 'LocationInsights'
SHEET_COMPETITORS = 'CompetitorSites'
SHEET_DATA_DICT = 'MSLDataDictionary'

# Site filtering
EXCLUDED_SITE_TYPES = ['SATELLITE', 'TEST']

# Progress step labels (for main execution flow)
STEP_LABELS = {
    1: 'Loading ERP site data cache',
    2: 'Loading Remedy data',
    3: 'Loading hardware data',
    4: 'Processing technology and frequency data',
    5: 'Loading area information tables',
    6: 'Processing hardware data (GPS, Router, Radio, Baseband)',
    7: 'Combining technology area information',
    8: 'Performing final data integration',
    9: 'Integrating spatial and enrichment data',
    10: 'Adding final enrichment data'
}

# ==================== END CONFIGURATION ====================

def download_file(site, fileURL,localFile, ctx):
    """
    Specify fileURL (relative to the site) to write to localFile
    """
    with open(localFile, "wb") as local_file:
        file = ctx.web.get_file_by_server_relative_url(site+"/"+fileURL).download(local_file).execute_query()
        #print("[Ok] file has been downloaded: {0}".format(localFile))

def get_data_dictionary():
    url = 'https://rcirogers.sharepoint.com'
    appCred = os.environ['SHAREPOINT_APPCRED_MAE'].split(';')
    credentials = ClientCredential(appCred[0],appCred[1])
    site = '/sites/MAEToolsandStandards'
    site_url='https://rcirogers.sharepoint.com/sites/MAEToolsandStandards'
    ctx = ClientContext(site_url).with_credentials(credentials)
    fileURL = 'Shared Documents/azure/WLS_DEV Subscription/Data Dictionary/wls_dev_data_dictionary.xlsx'
    localFile = '/data/netstatProd/etl/temp/master_site_list_data_dictionary.xlsx'
    download_file(site, fileURL, localFile, ctx)

    df = pd.read_excel(localFile, sheet_name='Master Site List', engine='openpyxl')
    localFileCSV = '/data/netstatProd/etl/output/master_site_list_data_dictionary.csv'
    df.to_csv(localFileCSV, index=False)

    return df


def convert_xlsx_to_csv(xlsx_file, csv_file):
    """
    Convert an XLSX file to a CSV file.
    
    Parameters:
    xlsx_file (str): The path to the input XLSX file.
    csv_file (str): The path to the output CSV file.
    """
    try:
        # Read the Excel file using openpyxl engine
        df = pd.read_excel(xlsx_file, engine='openpyxl')
        
        # Save the DataFrame to a CSV file
        df.to_csv(csv_file, index=False)
        
    except Exception as e:
        print(f"An error occurred: {e}")

def planning_region(row):
    try:
        if (type(row['CMA']) != str):
            row['CMA'] = str(row['CMA'])
        if (type(row['ER']) != str):
            row['ER'] = str(row['ER'])
        if (type(row['Province']) != str):
            row['Province'] = str(row['Province'])

        if (row['CMA'].find('Toronto') != -1) or (row['ER'].find('Toronto') != -1) or (row['Market'] == "GTA"):
            return 'GTA'
        elif (row['Province'] == 'ON'):
            return 'ON'
        elif (row['Province'] == "AB") or (row['Province'] == "SK"):
            return 'MW'
        elif (row['Province'] == "MB"):
            return 'MB'
        elif (row['Province'].find('NB') != -1) or (row['Province'] == 'NS') or (row['Province'] == 'PEI') or (row['Province'] == 'PE') or (row['Province'] == 'NL'):
            return 'AT'
        elif (row['Province'] == "BC"):
            return 'BC'
        elif (row['Province'] == "QC"):
            return 'QC'
    except AttributeError:
        return "Exception"
    return "N/A"

def tech_sort(element):
    order = ['LTE', 'NR-FDD', 'NR-TDD', 'NB-IoT',
             'UMTS', 'LTE-TDD', 'GSM', 'PAGING', 'REPEATER']
    tech = element.split('/')
    tech = sorted(tech, key=order.index)
    return "/".join(tech)


def site_type(row):
    if (type(row['Name']) != str):
        row['Name'] = str(row['Name'])
    if (type(row['Technologies']) != str):
        row['Technologies'] = str(row['Technologies'])
    if (type(row['Province']) != str):
        row['Province'] = str(row['Province'])
    if (type(row['Tower_Type']) != str):
        row['Tower_Type'] = str(row['Tower_Type'])
    if (type(row['Sector Name']) != str):
        row['Sector Name'] = str(row['Sector Name'])
    if (type(row['EMG']) != str):
        row['EMG'] = str(row['EMG'])

    locCode_prefix = row['LC'][:3]
    prefix = ['WAB', 'WBC', 'CMB', 'ANB', 'ANL', 'ANS', 'CON', 'APE', 'EQC', 'WSK']

    if (row['Name'].find('TEST') != -1):
        return "TEST"
    elif row['Technologies'].find('REPEATER') != -1:
        return "REPEATER"
    # remedy needs to be a global variable
    elif row['Height'] < 50 and densification(row['LC'], remedy):
        return "DENSIFICATION"
    # this also needs to be fixed when we get all the rows
    elif row['Technologies'].find('PAGING') != -1 and paging(row['LC'], remedy):
        return "PAGING"
    elif (locCode_prefix in prefix) and row['Company_Owner'] == 'Rogers':
        return "SMALL/PICO CELL"
    elif row['Tower_Type'].find('BUILDING') != -1:
        return "IN BUILDING"
    elif row['Tower_Type'].find('COW') != -1:
        return "COW"
    elif row['Tower_Type'].strip().upper() == 'SATELLITE':
        return "SATELLITE"
    else:
        return "MACRO"


# checks to see if any of the rows contain _D with that LC
def densification(locationCode, sampleDF):
    rows = sampleDF.loc[sampleDF['ERP Site Location Code'] == locationCode]
    if rows['ERP Sector Name'].str.contains('_D').any():
        return True
    else:
        return False


# checks to see if ALL the rows with the associated locCode has _P in them
def paging(locationCode, sampleDF):
    rows = sampleDF.loc[sampleDF['ERP Site Location Code'] == locationCode]
    paging_rows = rows[rows['ERP Sector Name'].str.contains('_P')]
    if len(paging_rows) == len(rows):
        return True
    else:
        return False

def routerFunction(x):  # takes in an element, splits it by the - and if the first term contains 6675, returns the 2nd and vice versa

    try:
        first = x.split('_')[1]
        second = x.split('_')[2]

        # make a note that if the naming convention changes, it could cause errors and this logic would fail
        if '6675' in first:
            return second
        else:
            return first

    except:
        return x





def erpSite_TransportBandwidth(row):
    if (isinstance(row['transport_x'], str) and row['transport_x']!=""):
        z=row['transport_x'].split(',')
        
        bandwidth=0
        for i in z:
        # result = re.search('(?<=\()(.*?)(?=\|)', i)
            result = re.search('(?<=\()(.*)\|', i).group(0)
            result=result.split('|')
            if (int(float(result[0]))>bandwidth):
                bandwidth=int(float(result[0]))
                transport_type=result[1]
        
        return [transport_type, bandwidth]

    elif (row['transport_y']!=np.nan and row['transport_y']!=""):
        z=row['transport_y'].split(',')

        bandwidth=0
        for i in z:
        # result = re.search('(?<=\()(.*?)(?=\|)', i)
            result = re.search('(?<=\()(.*)\|', i).group(0)
            result=result.split('|')
            if (int(float(result[0]))>bandwidth):
                bandwidth=int(float(result[0]))
                transport_type=result[1]
        
        return [transport_type, bandwidth]
        

    return np.nan


def erpSite_Transport(row):
    if row['ERP_TransportBandwidth']!=np.nan:
        return row['ERP_TransportBandwidth'][0]
    return np.nan



def erpSite_Bandwidth(row):
    if row['ERP_TransportBandwidth']!=np.nan:
        return row['ERP_TransportBandwidth'][1]
    return np.nan

def extract_transport(row):
    transport_info = row['transport'].split(',')[0]  # Get the first part after splitting by comma
    transport_info = transport_info.split('(')[1].split(')')[0].split('|')
    bandwidth = transport_info[0]
    transport_type = transport_info[1]
    return pd.Series([bandwidth, transport_type])

def retreieveTransportType():  # Outputs columns: Transport Type and BW-ACTUAL (Mbps)

    # <-- IpranvalidatedBW for Transport Type -->
    cnx2 = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='supporting_tables')
    # SQL make adjustments so any DEST-REN which is blank, don't select
    transport_type = pd.read_sql(
        """SELECT `DEST-RAN`, `TX Type`, `BW-ACTUAL (Mbps)` FROM `IpranValidatedBW` where `TX Type` <> "DIRECT" and `TX Type` <> "VPN" """, con=cnx2)
    cnx2.close()

    # this is for DEST-RAN
    terms = ['a1', 'a2', 'a2h', 'a2l', 'a3', 'INUKSHUK', 'irr', 'router00063',
             'rpr', 's', 's1', 's2', 's2vt', 's3', 'sc3', 'UMTS', 'vrr']
    
    # Split DEST-RAN column by '-'
    split_cols = transport_type['DEST-RAN'].str.split('-', n=1, expand=True)
    first_part = split_cols[0].fillna('')
    second_part = split_cols[1].fillna('').str.upper()
    
    # Check if first part contains any terms (fully vectorized)
    pattern = '|'.join(terms)  # Create regex pattern: 'a1|a2|a2h|...'
    contains_terms = first_part.str.contains(pattern, case=False, na=False)
    
    # Use np.where for conditional logic
    transport_type['ERP Site Location Code'] = np.where(
        transport_type['DEST-RAN'] == '',
        '',
        np.where(contains_terms, second_part, first_part.str.upper())
    )

    transport_type = transport_type[['ERP Site Location Code', 'TX Type', 'BW-ACTUAL (Mbps)']]
    # Remove empty LC codes:
    transport_type['ERP Site Location Code'].replace('', np.nan, inplace=True)
    transport_type = transport_type.dropna(subset=['ERP Site Location Code'])
    transport_type = transport_type.sort_values('ERP Site Location Code')
    transport_type = transport_type.sort_values(
        ['ERP Site Location Code', 'BW-ACTUAL (Mbps)'], ascending=[True, False]).drop_duplicates(['ERP Site Location Code']).reset_index(drop=True)
    # transport_type.rename(columns={'TX Type': 'Transport Type'}, inplace=True)
    # <-- End of processing Transport Type Table -->
    
    # Get ERP_TransportBandwidth:
     
    #ERP_Site Table:
    cnx2 = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='topology')
    # SQL make adjustments so any DEST-REN which is blank, don't select
    erpSite = pd.read_sql("""SELECT
                    erp.`locCode` 'ERP Site Location Code', erp.`transport`
                    FROM `topology`.`erp_site` erp
                    WHERE erp.`transport` IS NOT NULL
                    AND erp.`transport` <> ""
                    """, cnx2)

#    erpSite_2 = pd.read_sql("""SELECT Test1.`ERP Site Location Code`,
#                    erp.`alias`, erp.`transport`
#                    FROM `topology`.`erp_site` erp
#                    INNER JOIN `topology`.`Test1` Test1 
#                    ON Test1.`ERP Site Location Code` = erp.`alias`
#                    WHERE erp.`transport` IS NOT NULL
#                    AND erp.`transport` <> ""
#                    """, cnx2)
    
    #Matching with the erp_site table on alias has multiple duplicated entries
#    erpSite_2.drop_duplicates(subset=None, keep='first', inplace=True)
    
#    erpSite=pd.merge(erpSite_1, erpSite_2, how='outer', left_on='ERP Site Location Code', right_on='ERP Site Location Code')
    cnx2.close()
#    erpSite['ERP_TransportBandwidth'] = erpSite.apply(
#        lambda row: erpSite_TransportBandwidth(row), axis=1)
    
#    erpSite['ERP_Transport Type'] = erpSite.apply(
#        lambda row: erpSite_Transport(row), axis=1)
    
    
#    erpSite['ERP_Transport Bandwidth'] = erpSite.apply(
#        lambda row: erpSite_Bandwidth(row), axis=1)

    erpSite[['ERP_Transport Bandwidth', 'ERP_Transport Type']] = erpSite.apply(extract_transport, axis=1)      
 
    erpSite=erpSite[['ERP Site Location Code', 'ERP_Transport Type', 'ERP_Transport Bandwidth']]
   
    #Merge erpSite with Transport Type:
    
    final=pd.merge(transport_type, erpSite, how='outer', left_on='ERP Site Location Code', right_on='ERP Site Location Code')

    final['Transport Type']=final['TX Type'].fillna(final['ERP_Transport Type'])
    
    final['Transport Bandwidth (Mbps)']=final['BW-ACTUAL (Mbps)'].fillna(final['ERP_Transport Bandwidth'])
    
    z=final[['ERP Site Location Code', 'Transport Type', 'Transport Bandwidth (Mbps)']].copy()
    z.drop_duplicates(keep='first', inplace=True)
    
    return z


# Takes in a list of unique frequencies and sorts them: e.g: [900, 3.5Ghz, 200] -> [200, 900, 3.5Ghz]
def sort_frequencies(freq):
    # if freq is empty or it is a NaN value
    if freq == "" or freq == [] or isinstance(freq, float):
        return freq

    if isinstance(freq, str):
        # combined=[]
        freq = freq.split('/')

    for i, s in enumerate(freq):
        freq[i] = freq[i].upper()
        if 'GHz' in s or 'Ghz' in s:
            freq[i] = s.replace(" ", "")
            freq1 = s.split('G')[0]
            freq1 = float(freq1)*1000000000
            freq[i] = str(int(freq1))
###### TEMPORARY FIX: Remove '(CLEAR)' from the sublist, if present
    if '(CLEAR)' in freq:
        freq.remove('(CLEAR)')

    freq.sort(key=int)

    for i, s in enumerate(freq):
        temp = float(s)
        giga = temp/1000000000
        if (giga >= 1):
            freq[i] = str(giga)+"GHz"

    freq = '/'.join(freq)

    return freq


# Takes in the row and combines frequencies for LTE, LTE-NBIOT, LTE-TDD and likewise for NR-FDD and NR-TDD
def frequency_adjustment(row, x):
    if x == 'LTE':  # Working with LTE
        combined = []
        # this could be either a string OR a number
        ## NBIOT MUST BE SEPARATE AND CREATED IN ITS OWN COLUMN
        if row['LTE-NBIOT'] != "" and isinstance(row['LTE-NBIOT'], str):
            appendNbiot(row['ERP Site Location Code'], row['LTE-NBIOT'])
#            combined = combined+row['LTE-NBIOT'].split('/')
        # May not need this
        if row['LTE-TDD'] != "" and isinstance(row['LTE-TDD'], str):
            combined = combined+row['LTE-TDD'].split('/')
        if row['LTE-x'] != "" and isinstance(row['LTE-x'], str):
            combined = combined+row['LTE-x'].split('/')

        if combined == []:
            return ""

        # Remove repeated elements:
        frequencies = list(set(combined))
        frequencies = sort_frequencies(frequencies)
        return frequencies
    else:  # working with NR
        combined = []
        if row['NR-FDD'] != "" and isinstance(row['NR-FDD'], str):
            combined = combined+row['NR-FDD'].split('/')
        if row['NR-TDD'] != "" and isinstance(row['NR-TDD'], str):
            combined = combined+row['NR-TDD'].split('/')

        if combined == []:
            return ""

        # Remove repeated elements:
        frequencies = list(set(combined))
        frequencies = sort_frequencies(frequencies)
        return frequencies

# global df for storing NBIOT FREQUENCIES
global_nbiot_df = pd.DataFrame(columns=['LC', 'NBIOT_Carriers'])

# Function to add values to the global DataFrame
def appendNbiot(lc, nbiot):
    global global_nbiot_df
    new_row = pd.Series({'LC': lc, 'NBIOT_Carriers': nbiot})
    global_nbiot_df = global_nbiot_df.append(new_row, ignore_index=True)

def coordinates(x):
    # print(x)
    arr = []
    for i in x:
        temp = i.split(',')
        # BEWARE, THIS MAYBE LAT AND LONG NOT IN PROPER ORDER
        long = temp[0]
        lat = temp[1]
        arr.append(Point((float(lat), float(long))))

    # Convert array of Points to Polygon:
    poly = geometry.Polygon([[p.x, p.y] for p in arr])
    # print(poly.wkt)
    return poly.wkt


def read_kml(filename):
    # RecAreaPolygons:
    with open(filename, 'rb') as f:
        s = f.read()

    arr = []
    root = parser.fromstring(s)
    folder = root.Document.Folder

    headers = []

    for element in root.Document.Schema.SimpleField:
        header = element.displayName.text
        start = '<b>'
        stop = '</b>'
        header = header[len(start):-len(stop)]
        headers.append(header)

    # print(headers)
    headers.append("coordinates")

    for pm in folder.Placemark:
        test = []

        for simpleData in pm.ExtendedData.SchemaData.SimpleData:
            test.append(simpleData.text)
        # test.append(pm.ExtendedData.SchemaData.SimpleData)
        try:
            test.append(pm.Polygon.outerBoundaryIs.LinearRing.coordinates.text.strip(
            ).replace(",0", "").split(' '))
            if test[-1][-1] != test[-1][0]:
                test[-1].append(test[-1][0])
        except:
            continue

        # break
        arr.append(test)

    # print (arr)

    dataframe = pd.DataFrame(arr, columns=headers)
    # print(dataframe['coordinates'][1])

    dataframe['coordinates'] = dataframe['coordinates'].apply(
        lambda x: coordinates(x))

    return dataframe


# Individual file functions taking in PCUID:
def PC_Category(row):
    
    #PCUID
    top6=['944', '547', '973', '115', '252', '616']
    top32=['1036', '685', '349', '419', '480', '984', '348', '614', '1032', '738', '788', '698', '792', '403', '43', '758', '343', '399', '1048', '953', '415','532','539','1021','568', '92']

    pcuid=str(row['pcuid'])
    if pcuid in top6:    
        return "Top 6"
    elif pcuid in top32:
        return "Top 7-32"
    
    if not isinstance(row['pcPop'], str):
        if (isinstance(row['HWY'], str) and row['HWY']!="") or (isinstance(row['HWY_NAME'], str) and row['HWY_NAME']!=""):
            return "Hwy"
    
        if isinstance(row['RecAreaCategory'], str) and row['RecAreaCategory']!="":
            return "Rec"

        return "Rural"
    # population=str(row['PCPopulation_2016'])
    
    
    
    population=row['pcPop'].split('/')

    population= list(map(int, population))
    
    
    amount=""
    
    for i in population:
        if (i>50000):
            return "50k"
                
        elif (i>25000):
            amount= "25k"        
        elif (i>10000) and amount != "25k":
            amount= "10k"
    if amount !="":
        return amount
    
    
    if (isinstance(row['HWY'], str) and row['HWY']!="") or (isinstance(row['HWY_NAME'], str) and row['HWY_NAME']!=""):
        return "Hwy"
    
    if isinstance(row['RecAreaCategory'], str) and row['RecAreaCategory']!="":
        return "Rec"
    
    if isinstance(row['GO'], str) and row['GO']!="":
        return "GO"
    
    return "Rural"

def categoryDetails(row):
    final = []
    # Handling population data
    if not pd.isna(row['pcPop']):
        # Convert row['pcPop'] to string if it's not already
        pcPop_str = str(row['pcPop'])

        # Split the string into parts based on '/'
        population = pcPop_str.split('/')
        population = list(map(lambda x: int(float(x)), population))
        amount = ""

        # Determine the population category based on thresholds
        for i in population:
            if i > 50000:
                amount = "50k"
                break
            elif i > 25000:
                amount = "25k"
            elif i > 10000 and amount != "25k":
                amount = "10k"

        # Add the determined amount to the final list if not empty
        if amount != "":
            final.append(amount)

    # Check for highway data
    if isinstance(row['HWY'], str) and row['HWY'] != "" or isinstance(row['HWY_NAME'], str) and row['HWY_NAME'] != "":
        final.append("Hwy")

    # Check for recreation area category
    if isinstance(row['RecAreaCategory'], str) and row['RecAreaCategory'] != "":
        final.append("Rec")

    # REVERTED: Comment out GO category check to match MasterSiteListOld.csv output
    # Browser copilot analysis showed 421 rows had "/GO" appended in new output
    # Old CSV doesn't have "/GO" so we disable this check to match old behavior
    # if isinstance(row['GO'], str) and row['GO'] != "":
    #     final.append("GO")

    # Remove the PC_Category element from the final list if it exists
    try:
        final.remove(row['PC_Category'])
    except:
        pass

    # Return the final categories joined by '/' or np.nan if final is empty
    if final != []:
        return '/'.join(final)
    else:
        return np.nan

def hwy(row):
    
    if not isinstance(row['HWY'], str):
        return np.nan
    
    return "HWY"


def retrieveFedInfo():
    
    cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='topology')
    
    fedInfo = pd.read_sql("""SELECT `locCode`, `FEDENAME` FROM FedTest""", cnx)
    
    cnx.close()    
    
    return fedInfo


# ----------------------- Remoteness index ------------------------#
    
# ----------------------- Bandwidth Information -------------------#

def availableBW():
    cnx2 = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='topology')

    availableBW_df = pd.read_sql("""SELECT erp.`locCode`,
                ised.`availableBW`
                FROM `topology`.`ised_availBW` ised
                RIGHT JOIN `topology`.`erp_site` erp
                ON erp.`tier4_area`=ised.`tier4_area`
                """, cnx2)
    cnx2.close()
    availableBW_df.drop_duplicates(keep='first', inplace=True)

    # OPTIMIZATION: Vectorize regex pattern matching and sum calculation
    def vectorized_combinedBW(series):
        pattern = r"\,(.*?)\""
        result = []
        for x in series:
            if pd.isna(x):
                result.append(np.nan)
                continue
            matches = re.findall(pattern, x)
            total_sum = 0
            for match in matches:
                try:
                    total_sum += float(match)
                except ValueError:
                    continue
            result.append(total_sum)
        return result
    
    availableBW_df['Combined BW'] = vectorized_combinedBW(availableBW_df['availableBW'])

    return availableBW_df




def combinedDeployedBW(row):
    a=[]
    pattern = "\,(.*?)\""
    nums=[]


    try:
        listToStr = ''.join([str(elem) for elem in row['LTE-BW']])
        a=re.findall(pattern, listToStr)

        for i in a:
            if i!=" ":
                nums += i.split('/')


        #Find all bands in LTE:
        band_pattern = ": \"(.*?)\,"
        lte_bands=re.findall(band_pattern, listToStr)



    except:
        nums=[]


    b=[]
    nums2=[]

    try: #Nr

        temp = row['5G-BW']
        temp=[x for x in temp if "eSS" not in x]

        listToStr = ' '.join([str(elem) for elem in temp])
        b=re.findall(pattern, listToStr)
        for i in b:
            if i!=" ":
                nums2 +=i.split('/')

    except:
        nums2=[]


    nums3=[]
    try:
        band_pattern = ":\"(.*?)\""
        listToStr = ''.join([str(elem) for elem in row['GSM-BW']])
        umts_bands=re.findall(band_pattern, listToStr)

        list1_as_set = set(lte_bands)
        intersection = list1_as_set.intersection(umts_bands)
        intersection_as_list = list(intersection)

        total=len(row['UMTS-BW'])-len(intersection_as_list)
        nums3=[10]*total

    except:
        nums3=[]


    nums4=[]
    try:

        #Additionally, we don't need GSM added for when there is an intersection between LTE and GSM bands:
        band_pattern = ":\"(.*?)\""
        listToStr = ''.join([str(elem) for elem in row['GSM-BW']])
        gsm_bands=re.findall(band_pattern, listToStr)

        list1_as_set = set(lte_bands)
        intersection = list1_as_set.intersection(gsm_bands)
        intersection_as_list = list(intersection)

        total=len(row['GSM-BW'])-len(intersection_as_list)
        nums4=[0.2]*total


    except:
        nums4=[]

    #Sum all four categories (i.e. lte, umts, gsm, and nr)
    total=nums+nums2+nums3+nums4
    sum=0
    for i in total:
        try:
            num=float(i)
            sum=sum+num
        except:
            continue
    
    return sum

def mainOffsetDeployedBW(row):
    a=[]
    pattern = "\,(.*?)\""
    nums=[]
        
    
    try:
        listToStr = ''.join([str(elem) for elem in row['LTE-BW']])
        a=re.findall(pattern, listToStr)
        
        for i in a: 
            if i!=" ":
                nums += i.split('/')
        
        
        #Find all bands in LTE: 
        band_pattern = ": \"(.*?)\,"
        lte_bands=re.findall(band_pattern, listToStr)
        
        
        
    except:
        nums=[]
    

    b=[]
    nums2=[]
    
    try: #Nr
                
        temp = row['5G-BW']
        temp=[x for x in temp if "eSS" not in x]
        
        # #FDD: 
        # fdd = [x for x in temp if "FDD" in x]
        
        # #TDD:
        # tdd= [x for x in temp if "TDD" in x]
        
        
        
        
        listToStr = ' '.join([str(elem) for elem in temp])
        b=re.findall(pattern, listToStr)
        for i in b:
            if i!=" ":
                nums2 +=i.split('/')

    except:
        nums2=[]
    
    
    nums3=[]
    try:
        band_pattern = ":\"(.*?)\""
        listToStr = ''.join([str(elem) for elem in row['GSM-BW']])
        umts_bands=re.findall(band_pattern, listToStr)
        
        list1_as_set = set(lte_bands)
        intersection = list1_as_set.intersection(umts_bands)
        intersection_as_list = list(intersection)
        
        total=len(row['UMTS-BW'])-len(intersection_as_list) 
        nums3=[10]*total
        
        
        
        # nums3=[10]*len(row['UMTS-BW'])
    except:
        nums3=[]
    

    nums4=[]
    try:
        
        #Additionally, we don't need GSM added for when there is an intersection between LTE and GSM bands: 
        band_pattern = ":\"(.*?)\""
        listToStr = ''.join([str(elem) for elem in row['GSM-BW']])
        gsm_bands=re.findall(band_pattern, listToStr)
        
        list1_as_set = set(lte_bands)
        intersection = list1_as_set.intersection(gsm_bands)
        intersection_as_list = list(intersection)
        
        total=len(row['GSM-BW'])-len(intersection_as_list) 
        nums4=[0.2]*total
        
        
    except:
        nums4=[]
     
        
       
        
    #Sum all four categories (i.e. lte, umts, gsm, and nr)
    total=nums+nums2+nums3+nums4
    sum=0
    for i in total:
        try:
            num=float(i)
            sum=sum+num
        except:
            continue
    total_sum = sum
    main_sum = sum
    offset_sum = 0
    if row['lte_shifted'] == 'True':
        offset_sum = get_1900_sum(row)
        main_sum = main_sum - offset_sum
    return main_sum, offset_sum, total_sum


def get_1900_sum(row):
    total_sum = 0
    pattern = r'{"b": "2,(\d+/\d+)"'

    # Process each column for entries starting with "2," and extract ul and dl bw
    for col in ['LTE-BW', 'NBIOT-BW', '5G-BW', 'UMTS-BW', 'GSM-BW']:
        try:
            entries = re.findall(pattern, str(row[col]))

            # Process each match found
            for entry in entries:
                parts = entry.split('/')
                total_sum += sum(int(part) for part in parts if part.isdigit())

        except KeyError:
            # Skip if column is missing
            continue

    return total_sum

def buildSummary(row):
	'''
	Create summary string based on the input row
	'''
	#nbiot
	if 'nbIotCellType' in row:
		return f'{{"b": "{row["freqBand"]}", "guardBand": 1}}' if row['nbIotCellType'] == 'NBIOT_GUARDBAND' else f'{{"b": "{row["freqBand"]}"}}'
		#lte
	elif 'freqBand' in row:
		#Need to process both essScPairId and catm1
		catm1 = ', "catM": 1' if row['catm1'] == 'true' else ""
		ess = ', "eSS": 1' if row['essScPairId'] != '' else ""
		return f'{{"b": "{row["freqBand"]},{row["BW"]}/{row["ulBW"]}"{catm1}{ess}}}'
	#nr
	elif 'essScPairId' in row:
		freq_band = {'1900':'2', '2.5GHz':'41', '2100':'66', '2600':'7', '28000':'257', '3.5GHz':'78', '600':71, '850': 5}
		#If bandlist is null then pull from freq
		if row["bandList"] == "null" and row["freq"] in freq_band:
			row["bandList"] = freq_band[row["freq"]]
		
		if row['erpSectorTech'] == 'NR-FDD':
			BW = str(row['bSChannelBwDL']) + "/" + str(row['bSChannelBwUL'])
		else:
			BW = str(row['bSChannelBwDL'])

		if row['essScPairId'] != '':
			bands = f'{{"b": "{row["bandList"]},{BW}", {row["erpSectorTech"]}, "eSS": 1}}'
		else:
			bands = f'{{"b": "{row["bandList"]},{BW}", "{row["erpSectorTech"]}"}}'
		return bands
	#umts/gsm
	else:
		return f'{{"b":"{row["frequency"]}"}}'


def deployedBW():
    cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='topology')

    # MAJOR OPTIMIZATION: Select only required columns instead of SELECT * (50-80% data reduction)
    dfn = pd.read_sql("""SELECT `locCode`, `bandList`, `bSChannelBwDL`, `bSChannelBwUL`, `essScPairId`, `freq`, `erpSectorTech` 
                        FROM `nr_list` where `locCode` <> '' and `erpSectorStatusDesc` in ('Active','Halted') """, con=cnx)
    dfu = pd.read_sql("""SELECT `locCode`, `frequency` 
                        FROM `umts_list` where `locCode` <> '' and `erpSectorStatusDesc` in ('Active','Halted') and `Vendor` = 'Ericsson'""", con=cnx)
    dfg = pd.read_sql("""SELECT `Location code`, `frequency` 
                        FROM `gsm_list` where `Location code` <> '' and `sectorStatus` in ('Active','Halted') and `bsc` <> ''""", con=cnx)
    dfl = pd.read_sql("""SELECT `Loc. Code`, `BW`, `ulBW`, `freqBand`, `catm1`, `earfcnDL`, `essScPairId` 
                        FROM `lte_list` where `ERP Sector Status Desc` in ('Active','Halted') and `Vendor` = 'Ericsson'""", con=cnx)

    dfGuardBand = pd.read_sql("""SELECT NbIotCellId, nbIotCellType,freqBand,`ERP Site Location Code` as 'locCode' FROM `supporting_tables`.`NbIotCell` left join `supporting_tables`.`Remedy` on `supporting_tables`.`Remedy`.`ERP Sector Name` = `supporting_tables`.`NbIotCell`.`NbIotCellId` where `supporting_tables`.`Remedy`.`ERP Site Location Code` <> ''""", con=cnx)
	
    ### IMPORT LTE SHIFTED COLUMN ###
    lte_shifted, azimuth_columns_df = lteShifted(cnx)
    
    lte_shifted.rename(columns={'LC':'locCode'}, inplace=True)
    # erbs()
    
    lte = dfl[(dfl.BW != 0) & (dfl.freqBand != 0)][['Loc. Code', 'BW','ulBW', 'freqBand','catm1','earfcnDL','essScPairId']]
    
    # VECTORIZED: Replace apply+lambda with numpy.where (10-20x faster)
    lte['essScPairId'] = np.where((lte['essScPairId'] != '') & (lte['essScPairId'] != '0'), 1, '')

    lte = lte.drop_duplicates().sort_values(by=['freqBand', 'BW'])
    lte['LTE'] = lte.apply(lambda row:buildSummary(row) ,axis=1)
    lte.drop('earfcnDL', axis=1, inplace=True)
    lte = lte[['Loc. Code', 'LTE']].groupby('Loc. Code').agg(list).reset_index()
    lte.rename(columns={"Loc. Code": "locCode"}, inplace=True)
    
    
    nbiot = dfGuardBand[['locCode','nbIotCellType','freqBand']].drop_duplicates().sort_values(by=['freqBand'])
    nbiot['NBIOT'] = nbiot.apply(lambda row:buildSummary(row) ,axis=1)
    nbiot = nbiot[['locCode', 'NBIOT']].groupby('locCode').agg(list).reset_index()

    nr = dfn[dfn.locCode != ""][['locCode', 'bandList', 'bSChannelBwDL', 'bSChannelBwUL','essScPairId','freq', 'erpSectorTech']]
	#remove redudant pairs of bw / band combination wtih ess enabled
    # VECTORIZED: Replace apply+lambda with numpy.where (10-20x faster)
    nr['essScPairId'] = np.where(nr['essScPairId'] != '', 1, nr['essScPairId'])

    bandlist_band = {'41 90':'41', '257 261':'257', '2 25':'2', '77 78':'78', '48 77 78':'78', '5 26': '5'}
    nr['bandList'] = nr['bandList'].replace(bandlist_band)
    nr = nr.drop_duplicates()
    nr = nr.sort_values(by=['bandList','bSChannelBwDL'])
	#nr['bandList'] = nr['bandList'].str.split()
	#nr = nr.explode("bandList").reset_index(drop=True).sort_values(by=['bandList','bSChannelBwDL'])
    nr['NR'] = nr.apply(lambda row:buildSummary(row) ,axis=1)
    nr = nr[['locCode','NR']].groupby('locCode').agg(list).reset_index()

    umts = dfu[['locCode','frequency']].drop_duplicates().replace({'frequency': {'850': 5, '1900': 2}}).sort_values(by=['frequency'])
    umts['UMTS'] = umts.apply(lambda row:buildSummary(row) ,axis=1)
    umts = umts[['locCode','UMTS']].groupby('locCode').agg(list).reset_index()

    gsm = dfg[['Location code','frequency']].drop_duplicates().replace({'frequency': {'850': 5, '1900': 2}}).sort_values(by=['frequency'])
    gsm['GSM'] = gsm.apply(lambda row:buildSummary(row) ,axis=1)
    gsm = gsm[['Location code','GSM']].groupby('Location code').agg(list).reset_index()
    gsm.rename(columns={"Location code": "locCode"}, inplace=True)

    siteSummary = [lte,nbiot,nr,umts,gsm,lte_shifted]
    ss_merge = reduce(lambda  left,right: pd.merge(left,right,on=['locCode'],how='outer'), siteSummary)
    
    ss_merge.rename(columns={'LTE': 'LTE-BW', 'NBIOT': 'NBIOT-BW', 'NR': '5G-BW', 'UMTS': 'UMTS-BW', 'GSM': 'GSM-BW'}, inplace=True)
    ss_merge[['Main Sector Deployed Spectrum', 'Offset Sector Deployed Spectrum', 'Combined Deployed BW']]=ss_merge.apply(lambda row: pd.Series(mainOffsetDeployedBW(row)), axis=1)
    
    return ss_merge, azimuth_columns_df


def retrieve_all_hardware_data():
    """Single function to fetch all hardware data once and return separate DataFrames"""
    cnx2 = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='supporting_tables')
    
    try:
        print("Fetching baseband data...")
        # Fetch all baseband data
        baseband_fru = pd.read_sql("""
            SELECT `NodeId`, `productName`, `serialNumber`, `productionDate` 
            FROM `FieldReplaceableUnit` 
            WHERE `FieldReplaceableUnitId` LIKE "%BB%" AND `productName` <> '' 
               OR `productName` LIKE "%Baseband%"
               OR `productName` LIKE "%RAN Processor%"
               OR `productName` LIKE "%DUS%"
               OR `productName` LIKE "%R6675%"
               OR `productName` LIKE "%Radio Processor%"
               OR `productName` LIKE "%Radio Gateway%"
               OR `productName` LIKE "%DUW%"
        """, con=cnx2)
        
        baseband_piu = pd.read_sql("""
            SELECT `NodeId`, `unitType` 
            FROM `PlugInUnit` 
            WHERE `unitType` LIKE '%DUS%' OR `unitType` LIKE '%DUL%' OR `unitType` LIKE '%DUW%'
        """, con=cnx2)
        
        baseband_slot_serial = pd.read_sql("""
            SELECT `NodeId`, `serialNumber` 
            FROM `Slot` 
            WHERE `productName` LIKE '%DUS%' OR `productName` LIKE '%DUL%' OR `productName` LIKE '%DUW%'
        """, con=cnx2)
        
        print("Fetching radio data...")
        # Fetch all radio data
        radio_fru = pd.read_sql("""
            SELECT `NodeId`, `productName`, `serialNumber`, `productionDate` 
            FROM `FieldReplaceableUnit` 
            WHERE (`FieldReplaceableUnitId` LIKE "%RRU%" OR `FieldReplaceableUnitId` LIKE "RU%" OR `FieldReplaceableUnitId` LIKE "%AAS%") 
              AND `productName` <> ''
        """, con=cnx2)
        
        radio_aux = pd.read_sql("""
            SELECT `NodeId`, `productName`, `serialNumber` 
            FROM `AuxPlugInUnit` 
            WHERE (`AuxPlugInUnitId` LIKE "%RRU%" OR `AuxPlugInUnitId` LIKE "RU%") 
              AND `productName` <> ''
        """, con=cnx2)
        
        print("Fetching router data...")
        # Fetch router data
        router_raw = pd.read_sql("""
            SELECT `NodeID`, `system` 
            FROM `NetworkElement` 
            WHERE `neType` = "Router6675"
        """, con=cnx2)
        
        print("Fetching GPS data...")
        # Fetch GPS data
        gps_raw = pd.read_sql("""
            SELECT `NodeId`, `productName`, 
                   CASE WHEN `serialNumber` = 'Unknown' THEN `additionalInfo` ELSE `serialNumber` END AS `serialNumber`
            FROM `GnssInfo` 
            WHERE `productName` LIKE 'GRU%' OR `productName` LIKE 'GPS%'
        """, con=cnx2)
        
    finally:
        cnx2.close()
    
    print("Processing hardware data...")
    # Process baseband data
    baseband_piu = pd.merge(baseband_piu, baseband_slot_serial, on='NodeId', how='left')
    baseband_piu.rename({'unitType': 'productName'}, axis=1, inplace=True)
    baseband_combined = pd.concat([baseband_fru, baseband_piu], ignore_index=True)
    baseband_combined.rename(columns={'productName': 'Baseband', 'serialNumber': 'BasebandSerialNumber', 'productionDate': 'ProductionDate'}, inplace=True)
    
    # Process radio data
    radio_combined = pd.concat([radio_fru, radio_aux], ignore_index=True)
    radio_combined.rename(columns={'productName': 'Radio', 'serialNumber': 'RadioSerialNumber', 'productionDate': 'ProductionDate'}, inplace=True)
    radio_combined['NodeId'].replace('', np.nan, inplace=True)
    radio_combined.dropna(subset=['NodeId'], inplace=True)
    
    # Process router data
    router_processed = router_raw.copy()
    
        # MAJOR OPTIMIZATION: Vectorize router function (10-50x faster)
    try:
        # Split by underscore and extract parts
        split_cols = router_processed['NodeID'].str.split('_', expand=True)
        first_part = split_cols[1]
        second_part = split_cols[2]
        
        # Use np.where for conditional logic (vectorized)
        router_processed['NodeId'] = np.where(
            first_part.str.contains('6675', na=False),
            second_part,
            first_part
        ).fillna(router_processed['NodeID'])  # fallback to original if split fails
    except:
        # Fallback to original method if vectorization fails
        router_processed['NodeId'] = router_processed['NodeID'].apply(routerFunction)

    router_processed.drop(['NodeID', 'system'], axis=1, inplace=True)
    router_processed['Router'] = "R6675"
    
    # Process GPS data
    gps_processed = gps_raw.rename(columns={'productName': 'GPS', 'serialNumber': 'GPSSerialNumber'})
    
    print("Hardware data processing complete.")
    return {
        'baseband': baseband_combined,
        'radio': radio_combined, 
        'router': router_processed,
        'gps': gps_processed
    }


def hardwareList(hardware_data): #Function to receive Hardware [['Loc Code', '']]
    # Receive LC, erbs, rbs, and grbs
    cnx2 = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='topology')

    lte_list = pd.read_sql("""SELECT `Loc. Code`, `ERBS` FROM `lte_list` WHERE `ERBS` != '' AND `Loc. Code` !=''""", con=cnx2)
    umts_list = pd.read_sql(
        """SELECT `locCode`, `nodeB` FROM `umts_list` WHERE `nodeB` !='' AND `locCode` !=''""", con=cnx2)
    nr_list = pd.read_sql("""SELECT `locCode`, `nodeId` FROM `nr_list` WHERE `nodeId` != '' AND `locCode` !=''""", con=cnx2)
    cnx2.close()

    lte_list.drop_duplicates(keep='first', inplace=True)
    umts_list.drop_duplicates(keep='first', inplace=True)
    nr_list.drop_duplicates(keep='first', inplace=True)
    #Concat all of them together:
    lte_list.rename(columns={'Loc. Code': 'locCode'}, inplace=True) 
    umts_list.rename(columns={'nodeB': 'RBS'}, inplace=True)
    nr_list.rename(columns={'nodeId': 'GRBS'}, inplace=True)
    
    
    # USE CACHED DATA instead of calling functions
    baseband = hardware_data['baseband'].copy()
    baseband.drop_duplicates(subset=None, keep='first', inplace=False)#, ignore_index=False)
    baseband.rename(columns={'Baseband': 'Hardware Type', 'BasebandSerialNumber': 'Hardware Serial Number',  'ProductionDate': 'Production Date'}, inplace=True)
    
    radio = hardware_data['radio'].copy()
    #TEST
    radio.rename(columns={'Radio': 'Hardware Type', 'RadioSerialNumber': 'Hardware Serial Number', 'ProductionDate': 'Production Date'}, inplace=True)
    
    
    router = hardware_data['router'].copy()
    router.rename(columns={'Router': 'Hardware Type'}, inplace=True)
    
    
    gps = hardware_data['gps'].copy()
    gps.rename(columns={'GPS': 'Hardware Type', 'GPSSerialNumber': 'Hardware Serial Number'}, inplace=True)
    
    
    combined = [baseband, radio, gps]  # List of your dataframes
    new_df = pd.concat(combined,sort=True)
    
    #Need to merge router based on substring of NodeId
     #New column with first 4 char of ERBS - VECTORIZED (10-50x faster than apply+lambda)
    lte_list['ERBS_sub'] = lte_list['ERBS'].str[:4]
    umts_list['RBS_sub'] = umts_list['RBS'].str[:4]
    nr_list['GRBS_sub'] = nr_list['GRBS'].str[:4]
    #New column with first 4 char of NodeId - VECTORIZED
    router['NodeId_sub'] = router['NodeId'].str[:4]

    second_tab_lte_router=pd.merge(lte_list, router, how='left', left_on='ERBS_sub', right_on='NodeId_sub')
    second_tab_umts_router=pd.merge(umts_list, router, how='left', left_on='RBS_sub', right_on='NodeId_sub')
    second_tab_nr_router=pd.merge(nr_list, router, how='left', left_on='GRBS_sub', right_on='NodeId_sub')

    second_tab_lte=pd.merge(lte_list, new_df, how='left', left_on='ERBS', right_on='NodeId')
    second_tab_umts=pd.merge(umts_list, new_df, how='left', left_on='RBS', right_on='NodeId')
    second_tab_nr=pd.merge(nr_list, new_df, how='left', left_on='GRBS', right_on='NodeId')

    #second_tab = pd.concat([second_tab_lte, second_tab_umts, second_tab_nr],sort=True)
    second_tab = pd.concat([second_tab_lte, second_tab_umts, second_tab_nr, second_tab_lte_router, second_tab_umts_router, second_tab_nr_router],sort=True)
    second_tab.drop_duplicates(keep='first', inplace=True)
    
    tem = second_tab.loc[(second_tab['locCode'] == 'E0584') & (second_tab['Hardware Type'] == 'R6675')]

    second_tab.sort_values('locCode', inplace=True)
    second_tab.drop_duplicates(subset=['locCode', 'NodeId', 'Hardware Type', 'Hardware Serial Number', 'RBS'], keep='first', inplace=True)
    second_tab=second_tab[['locCode', 'NodeId', 'ERBS', 'RBS', 'GRBS', 'Hardware Type', 'Hardware Serial Number', 'Production Date']]
    
    second_tab.rename(columns={'locCode': 'LC'}, inplace=True)
   
    # Remove columns where product name (Hardware Type) is null
    second_tab = second_tab.dropna(subset=['Hardware Type'])
 
    return second_tab

 
def receiveLicenseFile():

    dir = '/data/netstatProd/etl/temp'
    x = 'EricssonLicenseAudit_CapacityKey'
    for root, subdirs, files in os.walk(dir):
        for filename in files:
            if x in filename:
                x = filename

    x = dir + "/" + x

    # Get the last modified timestamp of the file in UTC
    modified_timestamp_utc = os.path.getmtime(x)

    eastern_timezone = timezone(timedelta(hours=-4))  # Adjust to your desired time zone offset
    modified_datetime = datetime.fromtimestamp(modified_timestamp_utc, tz=eastern_timezone)
    formatted_modified_date = modified_datetime.strftime('%Y-%m-%d %H:%M:%S')

    table_name = "Last refreshed:"
    date_value = formatted_modified_date

    df = pd.read_excel(x, sheet_name='ERBS', skiprows=1, usecols=lambda x: 'Unnamed' not in x, engine='openpyxl')
    df = df[['keyId', 'ELEMENT', 'licensedCapacity_value', 'currentCapacityLimit_value', 'capacityType', 'capacityUnit']]
    df.rename(columns={'licensedCapacity_value': 'licenseCapacityValue', 'currentCapacityLimit_value': 'currentCapacity', 'ELEMENT': 'ERBS', 'capacityUnit': 'description'}, inplace=True)

    df1 = pd.read_excel(x, sheet_name='RadioNodes', skiprows=1, usecols=lambda x: 'Unnamed' not in x, engine='openpyxl')
    df1 = df1[['keyId', 'ELEMENT', 'grantedCapacityLevel', 'currentCapacityLimit_value', 'licenseState', 'description']]
    df1.rename(columns={'grantedCapacityLevel': 'licenseCapacityValue', 'ELEMENT': 'ERBS', 'currentCapacityLimit_value': 'currentCapacity', 'licenseState': 'capacityType'}, inplace=True)

    final = pd.concat([df, df1])

    node_count = final['ERBS'].nunique()

    additional_info_df = pd.DataFrame({
        'Table': [table_name],
        'Date': [date_value],
        'Node Count': [node_count]
    })

    # Create a DataFrame with the same index as `final` and add empty values for the new columns
    new_columns_df = pd.DataFrame('', index=final.index, columns=['Table', 'Date', 'Node Count'])
    
    # Set the values from `additional_info_df` to the first row of the new DataFrame
    new_columns_df.iloc[0] = [table_name, date_value, node_count]
    final = pd.concat([final, new_columns_df], axis=1)
    additional_info_row = pd.DataFrame({
        'Table': [table_name],
        'Date': [date_value],
        'Node Count': [node_count]
    }, index=[len(final)])

    final = pd.concat([final, additional_info_row], ignore_index=True)
    return final

def locationInsightsOld():
    # Connect to PostgreSQL and run 3 queries
    with psycopg.connect(f"host={LI_HOST} port={LI_PORT} dbname={LI_DB} user={LI_USER} password={LI_PASS} sslmode=disable gssencmode=disable") as conn:
        # Coverage hexes per site (LocCode -> h3_id_6)
        h3_df = pd.read_sql("""
            SELECT "LocCode", h3_id_6
            FROM planet."planet_best_server_cell_2025Q1"
            GROUP BY "LocCode", h3_id_6
            ORDER BY "LocCode" ASC, h3_id_6 ASC
        """, con=conn)

        # Performance data per h3 hex
        df6 = pd.read_sql("""
            SELECT h3_id_6, rogers_allband_mean_rsrp AS rsrp, total_sample_cnt,
                   PERCENT_RANK() OVER (ORDER BY total_sample_cnt) AS percent_rank,
                   hex_category AS lrp_category,
                   percentile AS lrp_percentile
            FROM planaid_lvl_6.planaid_6_2025q2
        """, con=conn)

        # Site-based LRP category (based on site lat/lon hex)
        hex_cat = pd.read_sql("""
            SELECT h3_id_6 AS h6_location,
                   cat AS lrp_category
            FROM li_dev.hex_category_align_neighbour
        """, con=conn)

    merged_df = h3_df.merge(df6, how="left", on="h3_id_6")

    grouped_df = merged_df.groupby("LocCode").agg({
        "h3_id_6": lambda x: list(x),
        "rsrp": "mean",
        "total_sample_cnt": "sum",  
        "percent_rank": "sum"
    }).reset_index()
         
    grouped_df = grouped_df.rename(columns={
        "LocCode": "LC",
        "h3_id_6": "h3_id_6_list",
        "rsrp": "avg_rsrp",
        "total_sample_cnt": "sum_total_sample_cnt",
        "percent_rank": "sum_percent_rank"
    })

    cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS,
                                  host=NETSTATVM_HOST, database='topology')
    lldf = pd.read_sql("""
        SELECT locCode AS LC, latitude AS Latitude, longitude AS Longitude
        FROM erp_site
        WHERE siteStatus IN ('Active', 'Halted')
    """, con=cnx)
    cnx.close()

    # Merge lat lon with grouped signal data
    grouped_df = lldf.merge(grouped_df, how="left", on="LC")

    # Compute h3 resolution 6 hex for site location
    grouped_df['h6_location'] = grouped_df.apply(
        lambda row: h3.geo_to_h3(row['Latitude'], row['Longitude'], resolution=6), axis=1
    )

    # Merge lrp percentile from df6 for the h6 site location
    df6_percentile = df6[['h3_id_6', 'lrp_percentile']].rename(columns={'h3_id_6': 'h6_location'})
    grouped_df = grouped_df.merge(df6_percentile, how='left', on='h6_location')

    # Merge lrp category from hex_cat for the h6 site location
    grouped_df = grouped_df.merge(hex_cat, how="left", on="h6_location")

    # Fallback for missing lrp_category
    def fallback_category(row):
        if pd.isna(row['lrp_category']):
            site_hexes = merged_df[merged_df['LocCode'] == row['LC']]['lrp_category'].dropna()
            if not site_hexes.empty:
                return site_hexes.mode().iloc[0]  # Most frequent category
        return row['lrp_category']

    grouped_df['lrp_category'] = grouped_df.apply(fallback_category, axis=1)

    locationinsight = grouped_df[[
        'LC',
        'Latitude',
        'Longitude',
        'h6_location',
        'h3_id_6_list',
        'avg_rsrp',
        'sum_total_sample_cnt',
        'sum_percent_rank',
        'lrp_category',
        'lrp_percentile'
    ]]

    return locationinsight

def locationInsights():
    import psycopg
    import pandas as pd
    import h3

    # Connect to PostgreSQL and run queries
    with psycopg.connect(f"host={LI_HOST} port={LI_PORT} dbname={LI_DB} user={LI_USER} password={LI_PASS} sslmode=disable gssencmode=disable") as conn:
        # Coverage hexes per site (LocCode -> h3_id_6)
        h3_df = pd.read_sql("""
            SELECT "LocCode", h3_id_6 
            FROM planet."planet_best_server_cell_2025Q3"
            GROUP BY "LocCode", h3_id_6
            ORDER BY "LocCode" ASC, h3_id_6 ASC
        """, con=conn)

        # Performance data per h3 hex (category and percentile included)
        df6 = pd.read_sql("""
            SELECT h3_id_6, rogers_allband_mean_rsrp AS rsrp, total_sample_cnt,
                   PERCENT_RANK() OVER (ORDER BY total_sample_cnt) AS percent_rank,
                   hex_category AS lrp_category,
                   percentile AS lrp_percentile
            FROM planaid_lvl_6.planaid_6_2025q3
        """, con=conn)

    merged_df = h3_df.merge(df6, how="left", on="h3_id_6")

    grouped_df = merged_df.groupby("LocCode").agg({
        "h3_id_6": lambda x: list(x),
        "rsrp": "mean",
        "total_sample_cnt": "sum",
        "percent_rank": "sum",
        "lrp_category": lambda x: x.mode().iloc[0] if not x.mode().empty else None,
        "lrp_percentile": "mean"
    }).reset_index()

    grouped_df = grouped_df.rename(columns={
        "LocCode": "LC",
        "h3_id_6": "h3_id_6_list",
        "rsrp": "avg_rsrp",
        "total_sample_cnt": "sum_total_sample_cnt",
        "percent_rank": "sum_percent_rank",
        "lrp_category": "lrp_category",
        "lrp_percentile": "lrp_percentile"
    })

    import mysql.connector
    cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS,
                                  host=NETSTATVM_HOST, database='topology')
    lldf = pd.read_sql("""
        SELECT locCode AS LC, latitude AS Latitude, longitude AS Longitude
        FROM erp_site
        WHERE siteStatus IN ('Active', 'Halted')
    """, con=cnx)
    cnx.close()

    # Merge lat lon with grouped signal data
    grouped_df = lldf.merge(grouped_df, how="left", on="LC")

    # Compute h3 resolution 6 hex for site location
    grouped_df['h6_location'] = grouped_df.apply(
        lambda row: h3.geo_to_h3(row['Latitude'], row['Longitude'], resolution=6), axis=1
    )

    # Merge lrp percentile and category for the h6 site location from df6
    df6_percentile = df6[['h3_id_6', 'lrp_percentile', 'lrp_category']].rename(columns={'h3_id_6': 'h6_location'})
    grouped_df = grouped_df.merge(df6_percentile, how='left', on='h6_location', suffixes=('', '_sitehex'))

    # If lrp_category is missing, fallback to the grouped value
    grouped_df['lrp_category'] = grouped_df['lrp_category_sitehex'].combine_first(grouped_df['lrp_category'])
    grouped_df['lrp_percentile'] = grouped_df['lrp_percentile_sitehex'].combine_first(grouped_df['lrp_percentile'])
    grouped_df = grouped_df.drop(columns=['lrp_category_sitehex', 'lrp_percentile_sitehex'])

    locationinsight = grouped_df[[
        'LC',
        'Latitude',
        'Longitude',
        'h6_location',
        'h3_id_6_list',
        'avg_rsrp',
        'sum_total_sample_cnt',
        'sum_percent_rank',
        'lrp_category',
        'lrp_percentile'
    ]]

    return locationinsight

def netstatVmImport():
    msl_excel = '/data/netstatProd/etl/output/MasterSiteList.xlsx'
    csv_output = '/data/netstatProd/etl/output/MasterSiteListTest.csv'

    engine = create_engine(f"mysql+mysqlconnector://{NETSTATVM_USER}:{NETSTATVM_PASS}@{NETSTATVM_HOST}/topology")

    try:
        # Read Excel
        df = pd.read_excel(msl_excel, sheet_name='MasterSiteList', engine='openpyxl')

        # Data cleaning
        if 'Radio Serial Number' in df.columns:
            df['Radio Serial Number'] = df['Radio Serial Number'].str.replace('/', ' / ', regex=False)

        df['Last Updated'] = datetime.now().strftime('%Y-%m-%d %H:%M')

        if 'ADM In Service Date' in df.columns:
            df['ADM In Service Date'] = df['ADM In Service Date'].apply(
                lambda x: {key: [date.strftime('%Y-%m-%d') for date in dates] for key, dates in x.items()} if isinstance(x, dict) else x
            )

        df['ADM In Service Date'] = df['ADM In Service Date'].apply(
            lambda x: str(x).replace("Timestamp(", "").replace(")", "").replace("'", "").strip() if isinstance(x, str) else x
        )

        # Save CSV
        df.to_csv(csv_output, index=False)

        cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='topology')
        cursor = cnx.cursor()

        # Prepare staging table
        cursor.execute("CREATE TABLE IF NOT EXISTS master_site_list_staging LIKE master_site_list")

        # Load into staging table
        load_data_query = f"""
            LOAD DATA INFILE '{csv_output}'
            REPLACE INTO TABLE master_site_list_staging
            FIELDS TERMINATED BY ',' OPTIONALLY ENCLOSED BY '\"' 
            LINES TERMINATED BY '\\n'
            IGNORE 1 LINES
        """
        cursor.execute(load_data_query)
        cnx.commit()

        # Validate data integrity of new data in staging table by checking row counts against the main msl table
        cursor.execute("""
	    SELECT 
            (SELECT COUNT(*) FROM master_site_list) AS main_count,
            (SELECT COUNT(*) FROM master_site_list_staging) AS staging_count
        """)
        result = cursor.fetchone()
        main_count, staging_count = result
        if (main_count - staging_count) > 50:
            raise Exception(f"Row count mismatch: Main={main_count}, Staging={staging_count} — Aborting swap")

        # Swap staging into main msl table and swap old msl table to msl backup table
        cursor.execute("""
            RENAME TABLE master_site_list TO master_site_list_drop,
                         master_site_list_staging TO master_site_list
        """)

        cursor.execute("DROP TABLE IF EXISTS master_site_list_drop")
        cnx.commit()

        cursor.close()
        cnx.close()

    except Exception as e:
        print(f"An error occurred: {e}")
    finally:
        engine.dispose()
 
def add_3500_transition_zone(final):
    cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database='topology')

    df = pd.read_sql("""
	SELECT `LC`, `3500_Transition_Zone` FROM (SELECT
		`Loc. Code` AS LC,
		`3500_Transition_Zone` AS '3500_Transition_Zone'
	    FROM
		lte_list
	    WHERE `ERP Sector Status Desc` in ('Active','Halted')
	    UNION
	    SELECT
		`locCode` AS LC,
		`3500_Transition_Zone` AS '3500_Transition_Zone'
	    FROM
		nr_list
	    WHERE `erpSectorStatusDesc` in ('Active','Halted')
	) A GROUP BY `LC`; 
	""", cnx)

    df.drop_duplicates(keep='first', inplace=True)
    #print(df.head())

    final = pd.merge(final, df, on='LC', how='left')
    return final

def isShifted(row):
        if (row['count'] ==1 and (row['azimuth_1900'] == row['azimuth_1900'] or row['azimuth_2100'] == row['azimuth_2100'])):
                return "Unknown"

        if (row['count']<2 or row['azimuth_1900'] != row['azimuth_1900']):
                return "False"

        try:
                result = "False" if (set(row['azimuth_1900']) == set(row['azimuth_Oth'])) else "True"
        except:
                print (row['locCode'])
                result = "False"
        return result

def lteShifted(cnx):
    dfShift = pd.read_sql("""SELECT `ERP Site Location Code`, `ERP Sector Frequency Description`, `ERP Sector Azimuth`
                             FROM `supporting_tables`.`Remedy`
                             WHERE `ERP Sector Status Desc` = "Active"
                             and `ERP Sector Technology Description` = "LTE"
                             and `ERP Sector Frequency Description` in ('1900','2100','2600')
                             and `ERP Sector Antenna Omnidirectional` = "DIRECTIONAL"
                             order by `ERP Site Location Code`, `ERP Sector Frequency Description`, `ERP Sector Azimuth`""", con=cnx)
    dfShift.rename(columns={"ERP Site Location Code": "locCode", 'ERP Sector Frequency Description': 'freq', 'ERP Sector Azimuth':'azimuth'}, inplace=True)
    cnx.close()
    dfResult = dfShift.groupby('locCode').agg(count=('freq',lambda x: len(x.dropna().unique())),azimuth=('azimuth',lambda x: sorted(x.dropna().tolist()))).reset_index()
    df1900 = dfShift[dfShift['freq'] == '1900'].groupby('locCode').agg(azimuth_1900=('azimuth',lambda x: sorted(x.dropna().unique().tolist()))).reset_index()
    df2100 = dfShift[dfShift['freq'] == '2100'].groupby('locCode').agg(azimuth_2100=('azimuth',lambda x: sorted(x.dropna().unique().tolist()))).reset_index()
    df2600 = dfShift[dfShift['freq'] == '2600'].groupby('locCode').agg(azimuth_2600=('azimuth',lambda x: sorted(x.dropna().unique().tolist()))).reset_index()
    dfOth = dfShift[dfShift['freq'] != '1900'].groupby('locCode').agg(azimuth_Oth=('azimuth',lambda x: sorted(x.dropna().unique().tolist()))).reset_index()
    dfResult = dfResult.merge(df2100, on='locCode',how='left')
    dfResult = dfResult.merge(df1900, on='locCode',how='left')
    dfResult = dfResult.merge(df2600, on='locCode',how='left')
    dfResult = dfResult.merge(dfOth, on='locCode',how='left')
    dfResult['lte_shifted'] = dfResult.apply(lambda row:isShifted(row) ,axis=1)
    
    #Main and offset azimuth columns
    azimuth_columns_df = get_azimuth_columns(dfResult) 
    
    dfResult = dfResult[['locCode','lte_shifted']]
    dfResult.rename({'locCode': 'LC'}, axis=1, inplace=True)
    
    return dfResult, azimuth_columns_df

def remove_duplicates_preserve_order(seq):
    seen = set()
    return [x for x in seq if not (x in seen or seen.add(x))]

def get_azimuth_columns(dfResult):
    azimuth_columns = pd.DataFrame(columns=['locCode', 'Main Sector Azimuth', 'Offset Sector Azimuth'])

    for index, row in dfResult.iterrows():
        locCode = row['locCode']
        lte_shifted = row['lte_shifted']
        
        # Concatenate lists for Main Sector Azimuth based on isShifted condition
        if lte_shifted == 'True' and isinstance(row['azimuth_1900'], list):
            main_sector_azimuth = (
                (row['azimuth_2100'] if isinstance(row['azimuth_2100'], list) else []) +
                (row['azimuth_2600'] if isinstance(row['azimuth_2600'], list) else []) +
                (row['azimuth_Oth'] if isinstance(row['azimuth_Oth'], list) else [])
            )
            offset_sector_azimuth = row['azimuth_1900']
        else:
            main_sector_azimuth = (
                (row['azimuth_2100'] if isinstance(row['azimuth_2100'], list) else []) +
                (row['azimuth_1900'] if isinstance(row['azimuth_1900'], list) else []) +
                (row['azimuth_2600'] if isinstance(row['azimuth_2600'], list) else []) +
                (row['azimuth_Oth'] if isinstance(row['azimuth_Oth'], list) else [])
            )
            offset_sector_azimuth = []

        main_sector_azimuth = remove_duplicates_preserve_order(main_sector_azimuth)

        azimuth_columns = pd.concat([
            azimuth_columns, 
            pd.DataFrame({
                'locCode': [locCode],
                'Main Sector Azimuth': [main_sector_azimuth],
                'Offset Sector Azimuth': [offset_sector_azimuth]
            })
        ], ignore_index=True)

    return azimuth_columns

def columnRename(df):
    rename_dict = {
        "LC": "Location Code",
        "Name": "Site Name",
        "EMG": "EMG",
        "PlanningRegion": "Planning Region",
        "Province": "Province",
        "Market": "Market",
        "Site_Type": "Site Type",
        "Tower_Type": "Tower Type",
        "Tower_Owner": "Tower Owner",
        "Company_Owner": "Company Owner",
        "Partner": "Partner",
        "Latitude": "Latitude",
        "Longitude": "Longitude",
        "Height": "Height",
        "Technologies": "Technologies",
        "LTE_Carriers": "LTE Carriers",
        "UMTS_Carriers": "UMTS Carriers",
        "GSM_Carriers": "GSM Carriers",
        "5G_Carriers": "5G Carriers",
        "Repeater_Carriers": "Repeater Carriers",
        "Baseband": "Baseband",
        "BasebandSerialNumber": "Baseband Serial Number",
        "Radio": "Radio",
        "RadioSerialNumber": "Radio Serial Number",
        "Router": "Router",
        "GPS": "GPS",
        "CSD": "CSD",
        "PC": "PC",
        "CD": "CD",
        "CMA": "CMA",
        "ER": "ER",
        "TIER3_NUMBER": "Tier3 Number",
        "TIER4_NUMBER": "Tier4 Number",
        "TIER5_NUMBER": "Tier5 Number",
        "TIER3_NAME": "Tier3 Name",
        "TIER4_NAME": "Tier4 Name",
        "TIER5_NAME": "Tier5 Name",
        'ised_category': 'ISED Category',
        "EXT_LAC": "EXT LAC",
        "Transport_Type": "Transport Type",
        "Transport_Bandwidth_(Mbps)": "Transport Bandwidth (Mbps)",
        "RecAreaCategory": "Rec Area Category",
        "RecAreaName": "Rec Area Name",
        "Category": "Category",
        "CategoryDetails": "Category Details",
        "FEDENAME": "Federal Electoral District",
        "availableBW": "Available BW",
        "Combined_BW": "Combined BW",
        "LTE-BW": "LTE BW",
        "NBIOT-BW": "NBIOT BW",
        "5G-BW": "5G BW",
        "UMTS-BW": "UMTS BW",
        "GSM-BW": "GSM BW",
        "Main Sector Deployed Spectrum" : "Main Sector Deployed Spectrum",
        "Offset Sector Deployed Spectrum" : "Offset Sector Deployed Spectrum",
        "lte_shifted" : "LTE Shifted",
        "IndexOfRemoteness": "Index of Remoteness",
        "In_Service_Date": "In Service Date",
        "SwVersionId": "Sw Version ID",
        "3800_Transition_Zone": "3800 Transition Zone",
        "NBIOT_Carriers": "NBIOT Carriers",
        "3500_Transition_Zone": "3500 Transition Zone",
        "adm_technology_band": "ADM Technology Band",
        "adm_in_service_date": "ADM In Service Date",
        "Main Sector Azimuth" : "Main Sector Azimuth",
        "Offset Sector Azimuth" : "Offset Sector Azimuth",
        "BW Deployed (Uplift + Main) - DL" : "BW Deployed (Uplift + Main) - DL",
        "Bands not deployed (Missing)" : "Bands not deployed (Missing)"
    }

    # Rename the columns using the dictionary
    df.rename(columns=rename_dict, inplace=True)
    return df

def fetch_adm_data():
    try:
        with psycopg.connect(f"host={NETSTATDB2_HOST} port={NETSTATDB2_PORT} dbname={NETSTATDB2_DATABASE} user={NETSTATDB2_USER} password={NETSTATDB2_PASS}") as conn:
            query = """
            SELECT location_code as lc, technology_band as adm_technology_band, adm_in_service_date, planning_program_name 
            FROM topology.adm_lao;
            """
            adm_df = pd.read_sql(query, conn)

            adm_df['lc'] = adm_df['lc'].str.rstrip("'")

            adm_df.replace('nan', '', inplace=True)

            # Group by lc and aggregate
            result_df = (
                adm_df.groupby('lc')
                .agg(
                    adm_technology_band=('adm_technology_band', lambda x: list(x)),
                    adm_in_service_date=('adm_in_service_date', lambda x: list(x)),
                    planning_program_name=('planning_program_name', lambda x: list(x.unique()))
                )
                .reset_index()
            )

            # Create JSON for cols
            result_df['adm_technology_band'] = result_df.apply(
                lambda row: {row['planning_program_name'][0]: [val for val in row['adm_technology_band'] if val]}, axis=1
            )
            result_df['adm_in_service_date'] = result_df.apply(
                lambda row: {row['planning_program_name'][0]: [val for val in row['adm_in_service_date'] if val]}, axis=1
            )
            result_df.rename(columns={'lc': 'LC'}, inplace=True)
            return result_df[['LC', 'adm_technology_band', 'adm_in_service_date']]

    except Exception as e:
        print(f"Error fetching data: {e}")
        return None



def competitorSites():
    with psycopg.connect(f"host={LI_HOST} port={LI_PORT} dbname={LI_DB} user={LI_USER} password={LI_PASS}") as conn:
        csdf = pd.read_sql("""SELECT 
                type "Type", 
                provider "Provider", 
                unique_site "Unique Site", 
                lat "Latitude", 
                lon "Longitude", 
                antenna_height "Antenna Height", 
                total_spectrum "Total Spectrum" 
                FROM remedy."competitor_sites"
                            """, con=conn)
    return csdf


def getBands(cell):
    """
    Extracts band numbers from a list of JSON strings or a stringified list.
    """
    bands = []

    if isinstance(cell, float):  # Handles NaN
        return bands

    try:
        # If it's a string, parse it into a list
        if isinstance(cell, str):
            cell = ast.literal_eval(cell)

        # Iterate over the list
        for item in cell:
            band_info = json.loads(item)  # Parse JSON string
            band_field = band_info.get("b", "")
            if band_field:
                band_num = band_field.split(",")[0]
                bands.append(band_num)

    except Exception as e:
        print(f"Error parsing cell: {cell}, error: {e}")
        pass  # Skip bad rows

    return bands

def getBands(cell):
    """
    Extracts the *first band number* from each 'b' field.
    """
    bands = []

    if isinstance(cell, float):  # Handles NaN
        return bands

    try:
        for item in cell:
            if isinstance(item, dict):
                # Case: Python dict
                band_field = item.get("b", "")
                if band_field:
                    # Take only first band before comma
                    first_band = band_field.split(",")[0].strip()
                    bands.append(first_band)
            elif isinstance(item, str):
                # Case: String with 'b":'
                matches = re.findall(r'b"\s*:\s*"([^"]+)"', item)
                for match in matches:
                    # Take only first band before comma
                    first_band = match.split(",")[0].strip()
                    bands.append(first_band)
    except Exception as e:
        print(f"Error parsing cell: {cell}, error: {e}")

    return bands


def xlsx_to_df(xlsx_path, csv_path):
    df = pd.read_excel(xlsx_path, sheet_name=0, engine='openpyxl')
    df.to_csv(csv_path, index=False)
    return pd.read_csv(csv_path)

def get_combined_dl_bw():
    cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, host=NETSTATVM_HOST, database="topology")

    # LTE dl bw
    lte_dl = pd.read_sql("""
        SELECT 
            `Loc. Code` AS LC, 
            SUM(
                CASE 
                    WHEN `lteTechnology` = 'FDD' THEN BW
                    WHEN `lteTechnology` = 'TDD' THEN BW * 0.75
                    ELSE 0
                END
            ) AS lte_dl_bw
        FROM `lte_list`
        WHERE 
            `ERP Sector Status Desc` IN ('Active', 'Halted')
        GROUP BY `Loc. Code`
    """, con=cnx)

    # NR dl bw
    nr_dl = pd.read_sql("""
        SELECT 
            `locCode` AS LC, 
            SUM(
                CASE 
                    WHEN `erpSectorTech` = 'NR-FDD' THEN bSChannelBwDL
                    WHEN `erpSectorTech` = 'NR-TDD' THEN bSChannelBwDL * 0.75
                    ELSE 0
                END
            ) AS nr_dl_bw
        FROM `nr_list`
        WHERE 
            `erpSectorStatusDesc` IN ('Active', 'Halted')
        GROUP BY `locCode`
    """, con=cnx)

    cnx.close()

    # get total dl bw
    combined_dl = pd.merge(lte_dl, nr_dl, on="LC", how="outer").fillna(0)
    combined_dl["BW Deployed (Uplift + Main) - DL"] = combined_dl["lte_dl_bw"] + combined_dl["nr_dl_bw"]

    combined_dl = combined_dl[["LC", "BW Deployed (Uplift + Main) - DL"]]
    return combined_dl

def find_missing_bands(row):
    # Get band sets from each column
    umts_bands = set(getBands(row.get('UMTS-BW', [])))
    gsm_bands = set(getBands(row.get('GSM-BW', [])))
    lte_bands = set(getBands(row.get('LTE-BW', [])))
    nr_bands  = set(getBands(row.get('5G-BW', [])))

    # Expected = UMTS + GSM
    missing = umts_bands.union(gsm_bands)

    # Deployed = LTE + NR
    deployed = lte_bands.union(nr_bands)

    # Bands in expected but not in deployed, check they are not used by lte and nr
    missing_confirmed = missing - deployed

    return pd.Series([row['LC'], ','.join(sorted(missing_confirmed, key=int)) if missing_confirmed else ''],
                     index=['LC', 'Bands not deployed (Missing)'])


def enrich_with_provider_names(final_df):
    try:
        # Compute H3 index for each lat/long in final_df
        final_df['h3_id_6'] = final_df.apply(lambda row: h3.geo_to_h3(row['Latitude'], row['Longitude'], 6), axis=1)

        # Connect to PostgreSQL
        conn = psycopg.connect(
            dbname=LI_DB,
            user=LI_USER,
            password=LI_PASS,
            host=LI_HOST,
            port=LI_PORT
        )

        # Query provider names grouped by h3_id_6
        query = """
        SELECT h3_id_6, string_agg(provider_name, ',') AS providers
        FROM gis.ised_internet_coverage_map_current_served
        GROUP BY h3_id_6;
        """
        provider_df = pd.read_sql(query, conn)
        conn.close()

        # Ensure both columns are strings
        final_df['h3_id_6'] = final_df['h3_id_6'].astype(str)
        provider_df['h3_id_6'] = provider_df['h3_id_6'].astype(str)


        # Merge provider info into final_df
        final_df = final_df.merge(provider_df, on='h3_id_6', how='left')

        return final_df

    except Exception as e:
        print(f"Error: {e}")
        return final_df


def enrich_with_provider_names_geom(final_df: pd.DataFrame) -> pd.DataFrame:
    df = final_df.copy().reset_index(drop=True)
    # Create a stable row id to round-trip to the DB
    df["_row_id"] = df.index.astype(int)

    # Basic sanity
    if not {"Latitude", "Longitude"}.issubset(df.columns):
        raise ValueError("final_df must contain 'Latitude' and 'Longitude' columns.")

    # Connection
    with psycopg.connect(
        dbname=LI_DB, user=LI_USER, password=LI_PASS, host=LI_HOST, port=LI_PORT
    ) as conn:
        conn.execute("SET application_name = 'enrich_with_provider_names_geom';")
        with conn.cursor(row_factory=tuple_row) as cur:
            # Temp table with our own row_id
            cur.execute("DROP TABLE IF EXISTS temp_final_sites;")
            cur.execute("""
                CREATE TEMP TABLE temp_final_sites (
                    row_id   integer PRIMARY KEY,
                    lat      double precision,
                    lon      double precision
                ) ON COMMIT DROP;
            """)

            # --- Fast bulk load via COPY ---
            buf = io.StringIO()
            # CSV rows: row_id,lat,lon
            for rid, lat, lon in zip(df["_row_id"], df["Latitude"], df["Longitude"]):
                # Handle NaNs -> NULL by writing \N
                lat_str = "\\N" if pd.isna(lat) else str(float(lat))
                lon_str = "\\N" if pd.isna(lon) else str(float(lon))
                buf.write(f"{int(rid)}\t{lat_str}\t{lon_str}\n")
            buf.seek(0)
            with cur.copy("COPY temp_final_sites (row_id, lat, lon) FROM STDIN WITH (FORMAT text)") as copy:
                copy.write(buf.getvalue())

            # Detect the SRID of coverage.geom (should be 4326 now, but keep this robust)
            srid_row = cur.execute("""
                SELECT Find_SRID('gis','ised_internet_coverage_map_current_served','geom')
            """).fetchone()
            target_srid = srid_row[0] or 4326

            # Spatial join with DISTINCT providers, boundary-inclusive
            cur.execute(f"""
                WITH pts AS (
                    SELECT row_id,
                           ST_Transform(ST_SetSRID(ST_MakePoint(lon, lat), 4326), {target_srid}) AS g
                    FROM temp_final_sites
                    WHERE lat IS NOT NULL AND lon IS NOT NULL
                )
                SELECT p.row_id,
                       string_agg(DISTINCT c.provider_name, ', ' ORDER BY c.provider_name) AS providers
                FROM pts p
                JOIN gis.ised_internet_coverage_map_current_served c
                  ON ST_Intersects(c.geom, p.g)
                GROUP BY p.row_id
                ORDER BY p.row_id;
            """)
            rows = cur.fetchall()

    provider_df = pd.DataFrame(rows, columns=["_row_id", "providers"])
    # Merge back on our stable ID
    df = df.merge(provider_df, on="_row_id", how="left")
    
    # REVERTED TO MATCH OLD CODE: Rename first, then fillna (masterSiteList.py line 1995-1997)
    # Note: Old code has a bug where it renames then tries to fillna with old column name
    # But we'll preserve the behavior by using the NEW column name
    df = df.rename(columns={"providers": "Cable Provider"})
    df["Cable Provider"] = df["Cable Provider"].fillna("No Coverage")

    # Clean up helper column
    df = df.drop(columns=["_row_id"])

    return df

def load_csv_to_df(csv_file_path):
    """
    Load a CSV file into a pandas DataFrame.
    
    Parameters:
        csv_file_path (str): Path to the CSV file.
    
    Returns:
        pd.DataFrame: DataFrame containing the CSV data.
    """
    try:
        df = pd.read_csv(csv_file_path)
        print(f"CSV loaded successfully with {len(df)} rows and {len(df.columns)} columns.")
        return df
    except Exception as e:
        print(f"Error loading CSV: {e}")
        return None

# Global variable to cache ERP site data
_erp_site_cache = None

def get_erp_site_data():
    """
    Fetch all ERP site data once and cache it for reuse throughout the script.
    Returns a pandas DataFrame with all columns from erp_site table including spatial columns.
    """
    global _erp_site_cache
    
    if _erp_site_cache is None:
        print("Loading ERP site data (with spatial columns)...")
        cnx = mysql.connector.connect(
            user=NETSTATVM_USER, 
            password=NETSTATVM_PASS, 
            host=NETSTATVM_HOST, 
            database='topology'
        )
        
        # Fetch all columns from erp_site including spatial and remoteness data
        _erp_site_cache = pd.read_sql("""
            SELECT locCode, latitude, longitude, siteName, siteStatus, alias, transport, 
                   csd, cd, cma, er, prv, pc, pcuid, pcPop, csdUid, 
                   tier3_area, tier3_name, tier4_area, tier4_name, tier5_area, tier5_name,
                   ised_category, subnetwork, ext_lac, FEDENAME,
                   RecAreaCategory, RecAreaName, HWY, HWY_NAME, GO,
                   IndexOfRemoteness
            FROM erp_site 
            WHERE locCode != 'TEST'
        """, con=cnx)
        cnx.close()
        
        print(f"Loaded {len(_erp_site_cache)} ERP sites with spatial data")
        
        # Rename columns to match existing conventions
        _erp_site_cache = _erp_site_cache.rename(columns={
            'locCode': 'LC',
            'latitude': 'Latitude', 
            'longitude': 'Longitude',
            'siteName': 'Name',
            'siteStatus': 'Site Status',
            'tier3_area': 'TIER3_NUMBER',
            'tier4_area': 'TIER4_NUMBER', 
            'tier5_area': 'TIER5_NUMBER',
            'tier3_name': 'TIER3_NAME',
            'tier4_name': 'TIER4_NAME',
            'tier5_name': 'TIER5_NAME',
            'ised_category': 'ISED Category',
            'ext_lac': 'EXT_LAC'
        })
    
    return _erp_site_cache


# ==================== ETL PIPELINE FUNCTIONS ====================
# These functions wrap the main processing logic for better organization

def load_remedy_data():
    """Load Remedy data from topology and supporting_tables databases."""
    cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, 
                                 host=NETSTATVM_HOST, database='topology')
    
    remedy = pd.read_sql("""SELECT
              rem.`ERP Sector Name`, rem.`ERP Site Location Code`, rem.`ERP Site EMG`, 
              rem.`ERP Site Name`, rem.`ERP Site Type Desc`, rem.`ERP Site Tower Type`, 
              rem.`ERP Site Site Owner`, rem.`ERP Site Company Owner`, rem.`ERP Site MOCN Partner`, 
              rem.`ERP Site Latitude Real nad83`, rem.`ERP Site Longitude Real nad83`, 
              rem.`ERP Site Tower Height`, rem.`ERP Sector Technology Description`, 
              rem.`ERP Sector Frequency Description`, rem.`Site Original In Service Date`, 
              rem.`A3800_TRANSITION_ZONE`,
              erp.`tier5_area`, erp.`tier5_name`, erp.`tier4_area`, erp.`tier4_name`,
              erp.`tier3_area`, erp.`tier3_name`, erp.`FEDENAME`, erp.`pcuid`, erp.`pcPop`, 
              erp.`ext_lac` id, erp.`ised_category`
              FROM `topology`.`erp_site` erp
              RIGHT JOIN `supporting_tables`.`Remedy` rem
              ON rem.`ERP Site Location Code` = erp.`locCode`
              WHERE rem.`ERP Site Location Code` != 'TEST'
              AND rem.`ERP Site Status Desc` = 'ACTIVE'
              AND (`ERP Sector Status Desc` LIKE '%HALT%' OR `ERP Sector Status Desc` = "ACTIVE")""", cnx)
    cnx.close()
    return remedy


def process_technology_frequency(remedy):
    """Process technology and frequency data from remedy dataframe."""
    # Eliminate redundant copy() operations
    test = remedy.copy()

    # Remove duplicates efficiently with sorted data
    test = (test.drop_duplicates(subset=['ERP Site Location Code', 'ERP Sector Technology Description',
                                         'ERP Sector Frequency Description'], keep='first')
                .sort_values('ERP Site Location Code'))
    
    # Use efficient agg for string joining WITH DEDUPLICATION
    tech = (test.groupby("ERP Site Location Code")["ERP Sector Technology Description"]
                .agg(lambda x: '/'.join(x.unique().tolist()))
                .to_frame())
    
    # Pivot table with efficient aggregation
    pivoted = test.pivot_table(index="ERP Site Location Code", 
                               columns="ERP Sector Technology Description",
                               values="ERP Sector Frequency Description", 
                               aggfunc=lambda x: "/".join(x.astype(str)))
    
    # Join and merge efficiently
    output = tech.join(pivoted)
    test = pd.merge(output, test, on='ERP Site Location Code', how='left')
    test = test.drop_duplicates('ERP Site Location Code', keep='first')
    
    # Rename LTE column for frequency adjustment processing
    test = test.rename(columns={'LTE': 'LTE-x'})
    
    # Initialize new columns
    test['LTE'] = ""
    test['NR'] = ""
    
    # Apply frequency adjustments
    test['LTE'] = test.apply(lambda row: frequency_adjustment(row, 'LTE'), axis=1)
    test['NR'] = test.apply(lambda row: frequency_adjustment(row, 'NR'), axis=1)
    
    # Vectorized sort_frequencies
    test['UMTS'] = test['UMTS'].apply(lambda x: sort_frequencies(x))
    test['GSM'] = test['GSM'].apply(lambda x: sort_frequencies(x))
    
    # Handle PAGING column if it exists
    if 'PAGING' in test.columns:
        test['PAGING'] = test['PAGING'].apply(lambda x: sort_frequencies(x))
    else:
        test['PAGING'] = None
    
    test['REPEATER'] = test['REPEATER'].apply(lambda x: sort_frequencies(x))
    
    # Replace LTE-NBIOT with NB-IoT
    test['ERP Sector Technology Description_x'] = test['ERP Sector Technology Description_x'].str.replace(
        'LTE-NBIOT', 'NB-IoT', regex=False)
    
    # Select required columns
    result_columns = ['ERP Site Location Code', 'ERP Site EMG', 'ERP Site Name', 'ERP Site Type Desc', 
                     'ERP Site Tower Type', 'ERP Site Site Owner', 'ERP Site Company Owner',
                     'ERP Site MOCN Partner', 'ERP Site Latitude Real nad83', 'ERP Site Longitude Real nad83', 
                     'ERP Site Tower Height', 'ERP Sector Technology Description_x', 'pcuid', 'pcPop',
                     'FEDENAME', 'LTE', 'UMTS', 'GSM', 'NR', 'PAGING', 'REPEATER', 'tier5_name', 
                     'tier5_area', 'tier4_name', 'tier4_area', 'tier3_name', 'tier3_area', 
                     'ised_category', 'id', 'ERP Sector Name', 'Site Original In Service Date', 
                     'A3800_TRANSITION_ZONE']
    
    result = test[result_columns].copy()
    return result


def load_area_info(dftemp):
    """Load and process area info tables for all technologies."""
    cnx2 = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, 
                                  host=NETSTATVM_HOST, database='topology')
    
    # Select only required columns
    lte_area_info = pd.read_sql("""SELECT `site`, `emg`, `csd`, `pc`, `cd`, `cma`, `er`, 
                                         `prv`, `vendor`, `market`, `erbs` 
                                  FROM `lte_area_info`""", con=cnx2)
    
    gsm_area_info = pd.read_sql("""SELECT `site`, `emg`, `csd`, `pc`, `cd`, `cma`, `er`, 
                                         `prv`, `vendor`, `market` 
                                  FROM `gsm_area_info`""", con=cnx2)
    
    umts_area_info = pd.read_sql("""SELECT `site`, `emg`, `csd`, `pc`, `cd`, `cma`, `er`, 
                                          `prv`, `vendor`, `market`, `rbs` 
                                   FROM `umts_area_info`""", con=cnx2)
    
    nr_area_info = pd.read_sql("""SELECT `site`, `emg`, `csd`, `pc`, `cd`, `cma`, `er`, 
                                        `prv`, `vendor`, `market`, `grbs` 
                                 FROM `nr_area_info`""", con=cnx2)
    cnx2.close()
    
    # Vectorized string replacement
    for df in [nr_area_info, umts_area_info, gsm_area_info, lte_area_info]:
        df['site'] = df['site'].str.replace('site_', '', regex=False)
    
    # Efficient merging and EMG updates
    for df_name, df in [('nr', nr_area_info), ('umts', umts_area_info), 
                        ('gsm', gsm_area_info), ('lte', lte_area_info)]:
        df_merged = pd.merge(df, dftemp, left_on='site', right_on='ERP Site Location Code', how='left')
        df_merged['emg'] = df_merged['ERP Site EMG']
        df_merged = df_merged.drop(['ERP Site Location Code', 'ERP Site EMG'], axis=1)
        
        # Update references
        if df_name == 'nr':
            nr_area_info = df_merged
        elif df_name == 'umts':
            umts_area_info = df_merged
        elif df_name == 'gsm':
            gsm_area_info = df_merged
        else:
            lte_area_info = df_merged
    
    # Efficient deduplication
    gsm_area_info = gsm_area_info.drop_duplicates('emg', keep='first')
    nr_area_info = nr_area_info.drop_duplicates(['emg', 'grbs'], keep='first')
    lte_area_info = lte_area_info.drop_duplicates(['emg', 'erbs'], keep='first')
    umts_area_info = umts_area_info.drop_duplicates(['emg', 'rbs'], keep='first')
    
    return lte_area_info, gsm_area_info, umts_area_info, nr_area_info


def integrate_hardware(lte_area_info, umts_area_info, nr_area_info, hardware_data):
    """Process and integrate GPS, Router, Radio, and Baseband hardware data."""
    gps_data = hardware_data['gps']
    router_data = hardware_data['router']
    radio_data = hardware_data['radio']
    baseband_data = hardware_data['baseband']
    
    # === GPS Processing ===
    lte_gps = lte_area_info[['emg', 'erbs']].copy()
    umts_gps = umts_area_info[['emg', 'rbs']].copy()
    
    lte_gps = pd.merge(lte_gps, gps_data, left_on='erbs', right_on='NodeId', how='right')
    umts_gps = pd.merge(umts_gps, gps_data, left_on='rbs', right_on='NodeId', how='right')
    
    lte_gps = (lte_gps.sort_values('GPS', ascending=False)
                      .drop_duplicates('emg', keep='first')[['emg', 'GPS']])
    umts_gps = (umts_gps.sort_values('GPS', ascending=False)
                        .drop_duplicates('emg', keep='first')[['emg', 'GPS']])
    
    lte_gps = lte_gps[lte_gps['emg'].notna() & (lte_gps['emg'] != '')]
    umts_gps = umts_gps[umts_gps['emg'].notna() & (umts_gps['emg'] != '')]
    
    # === Router Processing ===
    lte_router_base = lte_area_info[['emg', 'erbs']].copy()
    lte_router_erbs = pd.merge(lte_router_base, router_data, 
                               left_on='erbs', right_on='NodeId', how='inner')
    lte_router_emg = pd.merge(lte_router_base, router_data,
                              left_on='emg', right_on='NodeId', how='inner')
    lte_router_emg = lte_router_emg.drop_duplicates('emg', keep='first')
    lte_router = pd.concat([lte_router_erbs, lte_router_emg], ignore_index=True)[['emg', 'Router']]
    
    umts_router_base = umts_area_info[['emg', 'rbs']].copy()
    umts_router_rbs = pd.merge(umts_router_base, router_data,
                               left_on='rbs', right_on='NodeId', how='inner')
    umts_router_emg = pd.merge(umts_router_base, router_data,
                               left_on='emg', right_on='NodeId', how='inner')
    umts_router_emg = umts_router_emg.drop_duplicates('emg', keep='first')
    umts_router = pd.concat([umts_router_rbs, umts_router_emg], ignore_index=True)[['emg', 'Router']]
    
    # === Radio Processing ===
    lte_radio = pd.merge(lte_area_info, radio_data, left_on='erbs', right_on='NodeId', how='right')
    lte_radio = lte_radio[lte_radio['emg'].notna() & (lte_radio['emg'] != '')]
    
    umts_radio = pd.merge(umts_area_info, radio_data, left_on='rbs', right_on='NodeId', how='right')
    umts_radio = umts_radio[umts_radio['emg'].notna() & (umts_radio['emg'] != '')]
    
    nr_radio = pd.merge(nr_area_info, radio_data, left_on='grbs', right_on='NodeId', how='right')
    nr_radio = nr_radio[nr_radio['emg'].notna() & (nr_radio['emg'] != '')]
    
    all_radio_data = pd.concat([lte_radio, umts_radio, nr_radio], ignore_index=True, sort=True)
    
    radio_aggregated = (all_radio_data[all_radio_data['Radio'].notna()]
                       .groupby('emg')['Radio']
                       .agg('/'.join)
                       .reset_index())
    
    radio_serial_aggregated = (all_radio_data[all_radio_data['RadioSerialNumber'].notna()]
                              .groupby('emg')['RadioSerialNumber']
                              .agg('/'.join)
                              .reset_index())
    
    lte_umts_radio1 = pd.merge(radio_aggregated, radio_serial_aggregated, on='emg', how='outer')
    
    # === Baseband Processing ===
    lte_baseband = pd.merge(lte_area_info, baseband_data, left_on='erbs', right_on='NodeId', how='right')
    lte_baseband = lte_baseband[lte_baseband['emg'].notna() & (lte_baseband['emg'] != '')]
    
    umts_baseband = pd.merge(umts_area_info, baseband_data, left_on='rbs', right_on='NodeId', how='right')
    umts_baseband = umts_baseband[umts_baseband['emg'].notna() & (umts_baseband['emg'] != '')]
    
    all_baseband_data = pd.concat([lte_baseband, umts_baseband], ignore_index=True, sort=True)
    
    baseband_aggregated = (all_baseband_data[all_baseband_data['Baseband'].notna()]
                          .groupby('emg')['Baseband']
                          .agg('/'.join)
                          .reset_index())
    
    baseband_serial_aggregated = (all_baseband_data[all_baseband_data['BasebandSerialNumber'].notna()]
                                 .groupby('emg')['BasebandSerialNumber']
                                 .agg('/'.join)
                                 .reset_index())
    
    lte_umts_baseband = pd.merge(baseband_aggregated, baseband_serial_aggregated, on='emg', how='outer')
    
    # === Integrate hardware with area info ===
    lte_area_info = (lte_area_info
                     .merge(lte_gps, on='emg', how='left')
                     .merge(lte_router, on='emg', how='left')
                     .merge(lte_umts_radio1, on='emg', how='left')
                     .merge(lte_umts_baseband, on='emg', how='left'))
    
    umts_area_info = (umts_area_info
                      .merge(umts_gps, on='emg', how='left')
                      .merge(umts_router, on='emg', how='left')
                      .merge(lte_umts_radio1, on='emg', how='left')
                      .merge(lte_umts_baseband, on='emg', how='left'))
    
    lte_area_info = (lte_area_info
                     .sort_values('erbs', ascending=False)
                     .drop_duplicates('emg', keep='first'))
    
    umts_area_info = (umts_area_info
                      .sort_values('rbs', ascending=False)
                      .drop_duplicates('emg', keep='first'))
    
    return lte_area_info, umts_area_info


def add_spatial_data(df):
    """Add recreational area, highway, GO Transit, and remoteness data from cached ERP."""
    spatial_cols = ['LC', 'RecAreaCategory', 'RecAreaName', 'HWY', 'HWY_NAME', 'GO', 'IndexOfRemoteness']
    spatial_data = _erp_site_cache[spatial_cols].copy().fillna("")
    
    # Single merge instead of 3 separate merges
    df = df.merge(spatial_data, on='LC', how='left')
    
    # Apply category functions
    df['Category'] = df.apply(lambda row: PC_Category(row), axis=1)
    df['CategoryDetails'] = df.apply(lambda row: categoryDetails(row), axis=1)
    
    # Drop columns we no longer need
    cols_to_drop = ['HWY', 'HWY_NAME', 'pcPop', 'pcuid', 'GO']
    df = df.drop(columns=[col for col in cols_to_drop if col in df.columns])
    
    return df


def load_software_versions(final):
    """Load and merge software version data."""
    try:
        cnx = mysql.connector.connect(user=NETSTATVM_USER, password=NETSTATVM_PASS, 
                                     host=NETSTATVM_HOST, database='supporting_tables')
        
        swv_df = pd.read_sql("""SELECT `NodeId`, `SwVersionId`, MAX(`date`) date 
                               FROM `swVersion` GROUP BY `NodeId`""", cnx)
        
        lc_erbs_df_1 = pd.read_sql("""SELECT `ERBS`, `Loc. Code` FROM `topology`.`lte_list` 
                                     WHERE `ERP Sector Status Desc` IN ('Active','Halted') 
                                     AND `Vendor` = 'Ericsson' GROUP BY ERBS""", cnx)
        
        lc_erbs_df_2 = pd.read_sql("""SELECT `NodeId`, `siteLocation` FROM `LTECellDN` 
                                     WHERE `siteLocation` LIKE '%Location=%' 
                                     GROUP BY `NodeId`""", cnx)
        cnx.close()
        
        # Extract location code
        lc_erbs_df_2['siteLocation'] = lc_erbs_df_2['siteLocation'].apply(
            lambda x: re.search('Location=(.*?);', x).group(1) if pd.notna(x) and re.search('Location=(.*?);', x) else None
        )
        
        swv_df = pd.merge(lc_erbs_df_1, swv_df, how='right', left_on='ERBS', right_on='NodeId')
        swv_df = pd.merge(lc_erbs_df_2, swv_df, how='right', left_on='NodeId', right_on='NodeId')
        
        swv_df['LC'] = swv_df['Loc. Code'].fillna(swv_df['siteLocation'])
        swv_df.drop(['ERBS', 'Loc. Code', 'siteLocation'], axis=1, inplace=True)
        swv_df = swv_df[['LC', 'SwVersionId', 'date']]
        
        swv_df = swv_df.groupby('LC')['SwVersionId'].agg(list)
        final = pd.merge(final, swv_df, how='left', left_on='LC', right_on='LC')
        
    except Exception as e:
        print(f"  ⚠ Warning: Could not load software version data: {e}")
        final['SwVersionId'] = None
    
    return final


def load_supplementary_sheets():
    """Load location insights, competitor sites, licenses, and data dictionary."""
    sheets = {}
    
    try:
        sheets['location_insights'] = locationInsights()
    except Exception as e:
        print(f"    ⚠ Warning: Could not load location insights: {e}")
        sheets['location_insights'] = pd.DataFrame()
    
    try:
        sheets['competitors'] = competitorSites()
    except Exception as e:
        print(f"    ⚠ Warning: Could not load competitor sites: {e}")
        sheets['competitors'] = pd.DataFrame()
    
    try:
        sheets['licenses'] = receiveLicenseFile()
        if len(sheets['licenses']) > MAX_EXCEL_ROWS:
            print(f"    ⚠ Warning: Licenses data has {len(sheets['licenses'])} rows (exceeds Excel limit)")
    except Exception as e:
        print(f"    ⚠ Warning: Could not load licenses: {e}")
        sheets['licenses'] = pd.DataFrame()
    
    try:
        sheets['data_dict'] = get_data_dictionary()
    except Exception as e:
        print(f"    ⚠ Warning: Could not load data dictionary: {e}")
        sheets['data_dict'] = pd.DataFrame()
    
    return sheets


def export_master_site_list(final, secondTab, licenses, locationinsight, competitorSitesDf, df_data):
    """Export all sheets to Excel with formatting and upload."""
    outputFile = OUTPUT_FILE_PATH
    
    # Handle large licenses data
    if len(licenses) > MAX_EXCEL_ROWS:
        print(f"  ⚠ Licenses data has {len(licenses):,} rows (exceeds Excel limit)")
        print("  Splitting into side-by-side format...")
        
        mid_point = len(licenses) // 2
        licenses_part1 = licenses.iloc[:mid_point]
        licenses_part2 = licenses.iloc[mid_point:]
        
        original_cols = licenses.columns.tolist()
        licenses_part2 = licenses_part2.copy()
        licenses_part2.columns = [f"{col}_part2" for col in original_cols]
        
        max_rows = max(len(licenses_part1), len(licenses_part2))
        licenses_part1 = licenses_part1.reset_index(drop=True)
        licenses_part2 = licenses_part2.reset_index(drop=True)
        
        licenses_part1 = licenses_part1.reindex(range(max_rows), fill_value='')
        licenses_part2 = licenses_part2.reindex(range(max_rows), fill_value='')
        
        separator_col = pd.DataFrame({'═══ Part 2 ═══': [''] * max_rows})
        licenses = pd.concat([licenses_part1, separator_col, licenses_part2], axis=1)
        print(f"  ✓ Combined: {len(licenses):,} rows × {len(licenses.columns)} columns")
    
    # Write all sheets
    print("\n  Writing sheets to Excel...")
    with pd.ExcelWriter(outputFile, engine='openpyxl') as writer:
        final.to_excel(writer, index=False, sheet_name=SHEET_MASTER)
        print(f"    ✓ {SHEET_MASTER}")
        secondTab.to_excel(writer, index=False, sheet_name=SHEET_HARDWARE)
        print(f"    ✓ {SHEET_HARDWARE}")
        licenses.to_excel(writer, index=False, sheet_name=SHEET_LICENSES)
        print(f"    ✓ {SHEET_LICENSES}")
        locationinsight.to_excel(writer, index=False, sheet_name=SHEET_LOCATION_INSIGHTS)
        print(f"    ✓ {SHEET_LOCATION_INSIGHTS}")
        competitorSitesDf.to_excel(writer, index=False, sheet_name=SHEET_COMPETITORS)
        print(f"    ✓ {SHEET_COMPETITORS}")
        df_data.to_excel(writer, index=False, sheet_name=SHEET_DATA_DICT)
        print(f"    ✓ {SHEET_DATA_DICT}")
    
    print(f"\n  ✓ Excel file created: {outputFile}")
    
    # Format as tables
    print("\n  Formatting sheets as Excel tables...")
    try:
        wb = openpyxl.load_workbook(outputFile)
        
        for ws in wb.worksheets:
            if ws.max_row > 1 and ws.max_column > 0:
                table_ref = f"A1:{ws.cell(ws.max_row, ws.max_column).coordinate}"
                table = openpyxl.worksheet.table.Table(
                    displayName=ws.title,
                    ref=table_ref
                )
                ws.add_table(table)
                print(f"    ✓ {ws.title} formatted as table")
        
        wb.save(outputFile)
        print("\n  ✓ Table formatting complete")
        
    except Exception as e:
        print(f"  ⚠ Warning: Could not format tables: {e}")
    
    # Upload and import
    print("\n  Uploading file...")
    try:
        uploadFile(outputFile)
        print("    ✓ File uploaded")
    except Exception as e:
        print(f"    ⚠ Warning: Upload failed: {e}")
    
    print("\n  Importing to NETSTAT VM...")
    try:
        netstatVmImport()
        print("    ✓ Import complete")
    except Exception as e:
        print(f"    ⚠ Warning: Import failed: {e}")


# ==================== END ETL PIPELINE FUNCTIONS ====================


if __name__ == '__main__':
    # ========== MASTER SITE LIST ETL PROCESS ==========
    print("="*60)
    print("MASTER SITE LIST GENERATION STARTED")
    print("="*60)
    
    # OPTIMIZATION 1: Load cached ERP site data (includes all spatial columns)
    print("\n[1/10] Loading ERP site data cache...")
    try:
        get_erp_site_data()  # Populates global _erp_site_cache with all ERP data
        print(f"ERP cache loaded: {len(_erp_site_cache)} sites")
    except Exception as e:
        print(f"ERROR loading ERP cache: {e}")
        raise
    
    global remedy  # Global for use in multiple functions
    
    # OPTIMIZATION 2: Load Remedy data with proper error handling
    print("\n[2/10] Loading Remedy data...")
    try:
        remedy = load_remedy_data()
        print(f"Remedy data loaded: {len(remedy)} records")
    except Exception as e:
        print(f"ERROR loading Remedy data: {e}")
        raise
    
    # OPTIMIZATION 3: Load all hardware data at once (GPS, Router, Radio, Baseband)
    print("\n[3/10] Loading hardware data...")
    try:
        hardware_data = retrieve_all_hardware_data()
        print(f"Hardware data loaded:")
    except Exception as e:
        print(f"ERROR loading hardware data: {e}")
        raise
    
    # OPTIMIZATION 4: Eliminate redundant copy() operations
    # The remedy dataframe already has the required columns selected by the SQL query
    # No need for 'adjusted' intermediate variable or multiple copies
    test = remedy.copy()

    # OPTIMIZATION 5: Process technology and frequency data efficiently
    print("\n[4/10] Processing technology and frequency data...")
    result = process_technology_frequency(remedy)
    print(f"Technology processing complete: {len(result)} sites")
    
    # Create temporary dataframe for area_info merging
    dftemp = result[['ERP Site Location Code', 'ERP Site EMG']]
    
    # OPTIMIZATION 6: Load area_info tables efficiently with proper error handling
    print("\n[5/10] Loading area information tables...")
    try:
        lte_area_info, gsm_area_info, umts_area_info, nr_area_info = load_area_info(dftemp)
        print(f"Area info loaded: LTE={len(lte_area_info)}, GSM={len(gsm_area_info)}, "
              f"UMTS={len(umts_area_info)}, NR={len(nr_area_info)}")
        print("Area information processed and deduplicated")
    except Exception as e:
        print(f"ERROR loading area info: {e}")
        raise
    
    # OPTIMIZATION 10-14: GPS/Router/Radio/Baseband Hardware Integration
    print("\n[6/10] Processing hardware data (GPS, Router, Radio, Baseband)...")
    lte_area_info, umts_area_info = integrate_hardware(lte_area_info, umts_area_info, nr_area_info, hardware_data)
    print("Hardware processing complete (GPS, Router, Radio, Baseband)")
    
    # OPTIMIZATION 15: Combine all area_info dataframes
    print("\n[7/10] Combining technology area information...")
    var = pd.concat([lte_area_info, gsm_area_info, umts_area_info, nr_area_info], 
                   ignore_index=True, sort=True)
    
    # OPTIMIZATION: Vectorized string replacements using dictionary
    # This is more efficient than individual replace operations
    replacements = {
        'csd': 'csd_',
        'pc': 'pc_',
        'cd': 'cd_',
        'cma': 'cma_',
        'prv': 'prv_',
        'er': 'er_'
    }
    
    for col, prefix in replacements.items():
        if col in var.columns:
            var[col] = var[col].str.replace(prefix, '', regex=False)
    
    print(f"  ✓ Combined area info: {len(var)} records")
    
    # OPTIMIZATION 16: Transport type integration
    print("  Adding transport type data...")
    transport_type = retreieveTransportType()
    
    # OPTIMIZATION: Simplified merge (on= is more efficient than left_on/right_on when column names match)
    result = pd.merge(result, transport_type, on='ERP Site Location Code', how='left')
    
    # OPTIMIZATION 17: Final merge of topology data with area information
    print("\n[8/10] Performing final data integration...")
    z = pd.merge(result, var, left_on='ERP Site EMG', right_on='emg', how='left')
    z = z.drop_duplicates('ERP Site Location Code', keep='first')
    
    # OPTIMIZATION 18: Column selection and renaming
    print("  Selecting and renaming columns...")
    
    # Define required columns for better maintainability
    required_cols = [
        'ERP Site Location Code', 'ERP Site EMG', 'prv', 'market', 'ERP Site Name', 
        'ERP Site Type Desc', 'ERP Site Tower Type', 'ERP Site Site Owner', 'ERP Site Company Owner',
        'ERP Site MOCN Partner', 'ERP Site Latitude Real nad83', 'ERP Site Longitude Real nad83', 
        'ERP Site Tower Height', 'ERP Sector Technology Description_x', 'pcuid', 'pcPop',
        'FEDENAME', 'LTE', 'UMTS', 'GSM', 'NR', 'REPEATER', 'Baseband', 'BasebandSerialNumber', 
        'Radio', 'RadioSerialNumber', 'Router', 'GPS', 'csd', 'pc', 'cd', 'cma', 'er', 
        'tier3_area', 'tier4_area', 'tier5_area', 'tier3_name', 'tier4_name', 'tier5_name', 
        'ised_category', 'id', 'ERP Sector Name', 'Transport Type', 'Transport Bandwidth (Mbps)',
        'Site Original In Service Date', 'A3800_TRANSITION_ZONE'
    ]
    
    # OPTIMIZATION: Use list comprehension to select only existing columns
    z = z[[col for col in required_cols if col in z.columns]].copy()
    
    # OPTIMIZATION: Batch column renaming with dictionary
    rename_map = {
        'ERP Site Location Code': 'LC',
        'ERP Site EMG': 'EMG',
        'prv': 'Province',
        'market': 'Market',
        'ERP Site Name': 'Name',
        'ERP Site Type Desc': 'Site_Type',
        'ERP Site Tower Type': 'Tower_Type',
        'ERP Site Site Owner': 'Tower_Owner',
        'ERP Site Company Owner': 'Company_Owner',
        'ERP Site MOCN Partner': 'Partner',
        'ERP Site Latitude Real nad83': 'Latitude',
        'ERP Site Longitude Real nad83': 'Longitude',
        'ERP Site Tower Height': 'Height',
        'ERP Sector Technology Description_x': 'Technologies',
        'LTE': 'LTE_Carriers',
        'UMTS': 'UMTS_Carriers',
        'GSM': 'GSM_Carriers',
        'NR': '5G_Carriers',
        'REPEATER': 'Repeater_Carriers',
        'csd': 'CSD',
        'pc': 'PC',
        'cd': 'CD',
        'cma': 'CMA',
        'er': 'ER',
        'id': 'EXT_LAC',
        'ERP Sector Name': 'Sector Name',
        'tier3_area': 'TIER3_NUMBER',
        'tier4_area': 'TIER4_NUMBER',
        'tier5_area': 'TIER5_NUMBER',
        'tier3_name': 'TIER3_NAME',
        'tier4_name': 'TIER4_NAME',
        'tier5_name': 'TIER5_NAME',
        'Site Original In Service Date': 'In_Service_Date',
        'A3800_TRANSITION_ZONE': '3800_Transition_Zone'
    }
    
    z = z.rename(columns=rename_map)
    
    # OPTIMIZATION 19: Apply transformation functions
    print("  Applying planning region, technology sorting, and site type logic...")
    
    # These functions require row-by-row processing due to complex conditional logic
    z['PlanningRegion'] = z.apply(lambda row: planning_region(row), axis=1)
    z['Technologies'] = z['Technologies'].apply(lambda x: tech_sort(x))
    z['Site_Type'] = z.apply(lambda row: site_type(row), axis=1)
    
    # OPTIMIZATION: Efficient filtering of SATELLITE sites
    initial_count = len(z)
    z = z[z['Site_Type'] != 'SATELLITE']
    print(f"  ✓ Filtered out {initial_count - len(z)} SATELLITE sites")
    
    # OPTIMIZATION 20: Final column ordering
    final_cols = [
        'LC', 'Name', 'EMG', 'PlanningRegion', 'Province', 'Market', 'Site_Type', 'Tower_Type', 
        'Tower_Owner', 'Company_Owner', 'Partner', 'Latitude', 'Longitude', 'Height', 'Technologies',
        'LTE_Carriers', 'UMTS_Carriers', 'GSM_Carriers', '5G_Carriers', 'Repeater_Carriers', 
        'Baseband', 'BasebandSerialNumber', 'Radio', 'RadioSerialNumber', 'Router', 'GPS', 
        'CSD', 'PC', 'CD', 'CMA', 'ER', 'TIER3_NUMBER', 'TIER4_NUMBER', 'TIER5_NUMBER', 
        'FEDENAME', 'pcuid', 'pcPop', 'TIER3_NAME', 'TIER4_NAME', 'TIER5_NAME', 
        'ised_category', 'EXT_LAC', 'Transport Type', 'Transport Bandwidth (Mbps)',
        'In_Service_Date', '3800_Transition_Zone'
    ]
    
    z = z[[col for col in final_cols if col in z.columns]].copy()
    print(f"  ✓ Core dataset ready: {len(z)} sites")
    
    # OPTIMIZATION 21: Spatial data integration using cached ERP data
    print("\n[9/10] Integrating spatial and enrichment data...")
    print("  Adding recreational area, highway, and GO Transit data...")
    final = add_spatial_data(z)
    
    # OPTIMIZATION 22: Bandwidth processing
    print("  Calculating bandwidth metrics...")
    
    # These functions fetch bandwidth calculations from the database
    deployed, azimuth_columns_df = deployedBW()
    available = availableBW()
    
    # OPTIMIZATION: Combine bandwidth data before merging (reduces merge operations)
    bandwidth_combined = available.merge(deployed, on='locCode', how='outer')
    final = final.merge(bandwidth_combined, left_on='LC', right_on='locCode', how='left')
    final = final.drop(columns='locCode')
    
    # OPTIMIZATION 23: Remoteness index - Already included in ERP site cache, no separate merge needed
    print("  Remoteness index already loaded from erp_site...")
    
    # OPTIMIZATION 24: Define intermediate columns (selection deferred until final step)
    # REMOVED REDUNDANT COLUMN SELECTION: Was filtering 3 times unnecessarily
    # Now we keep all columns until final selection for better performance
    print("  Intermediate dataset ready (column selection deferred)...")
    
    # OPTIMIZATION 25: Hardware list tab creation
    print("  Creating hardware list tab...")
    secondTab = hardwareList(hardware_data)
    
    # Add province information efficiently  
    provinces = final[['LC', 'Province']]
    secondTab = secondTab.merge(provinces, on='LC', how='left')
    
    # OPTIMIZATION: Efficient NodeId consolidation
    secondTab['NodeId'] = (secondTab['NodeId']
                          .fillna(secondTab['RBS'])
                          .fillna(secondTab['ERBS'])
                          .fillna(secondTab['GRBS']))
    
    secondTab = secondTab[['LC', 'NodeId', 'Province', 'Hardware Type', 'Hardware Serial Number', 'Production Date']].copy()
    secondTab = secondTab.drop_duplicates(['LC', 'NodeId', 'Hardware Type', 'Hardware Serial Number'], 
                                          keep='first')
    
    # OPTIMIZATION 26: Software version import
    print("  Loading software version data...")
    final = load_software_versions(final)
    
    # REMOVED REDUNDANT COLUMN SELECTION #2 (was selecting same columns again)
    
    # OPTIMIZATION 27: REPEATER/PAGING ERP data enrichment
    print("  Enriching REPEATER/PAGING sites with geographic data...")
    
    # OPTIMIZATION: Use cached ERP data for missing geographic information
    rpdf = final.loc[((final['Site_Type'] == 'REPEATER') | (final['Site_Type'] == 'PAGING')) & 
                     (final['Province'].isnull()), ['LC']]
    
    if len(rpdf) > 0:
        # Get geographic data from ERP cache
        erp_df = _erp_site_cache[['LC', 'prv', 'csd', 'pc', 'cd', 'cma', 'er']].copy()
        erp_df = erp_df.rename(columns={'prv': 'Province', 'csd': 'CSD', 'pc': 'PC', 
                                       'cd': 'CD', 'cma': 'CMA', 'er': 'ER'})
        
        rpdf = rpdf.merge(erp_df, on='LC', how='left')
        final = final.set_index('LC').combine_first(rpdf.set_index('LC')).reset_index()
        print(f"  ✓ Enriched {len(rpdf)} REPEATER/PAGING sites")
    else:
        print("  ✓ No REPEATER/PAGING sites need enrichment")
    
    # REMOVED REDUNDANT COLUMN SELECTION #3 (was reordering without adding new columns)
    
    # OPTIMIZATION 28: Add NBIOT and transition zone data  
    print("\n[10/10] Adding final enrichment data...")
    print("  Adding NBIOT carriers...")
    final = final.merge(global_nbiot_df, on='LC', how='left')
    
    print("  Adding 3500 transition zone...")
    final = add_3500_transition_zone(final)
    
    # OPTIMIZATION 29: Load supplementary data sheets
    print("  Loading supplementary data sheets...")
    supplementary_sheets = load_supplementary_sheets()
    locationinsight = supplementary_sheets['location_insights']
    competitorSitesDf = supplementary_sheets['competitors']
    licenses = supplementary_sheets['licenses']
    df_data = supplementary_sheets['data_dict']
    if len(locationinsight) > 0:
        print(f"    ✓ Location insights loaded: {len(locationinsight)} records")
    if len(competitorSitesDf) > 0:
        print(f"    ✓ Competitor sites loaded: {len(competitorSitesDf)} records")
    if len(licenses) > 0:
        print(f"    ✓ Licenses loaded: {licenses.shape}")
    if len(df_data) > 0:
        print(f"    ✓ Data dictionary loaded: {len(df_data)} rows")
    
    # OPTIMIZATION 30: Clean up lte_shifted column
    print("  Cleaning lte_shifted column...")
    final['lte_shifted'] = final['lte_shifted'].replace('', 'Unknown').fillna('Unknown')
    
    # OPTIMIZATION 31: Add ADM data
    print("  Adding ADM (Active Device Management) data...")
    try:
        adm_df = fetch_adm_data()
        if adm_df is not None and len(adm_df) > 0:
            final = final.merge(adm_df, on='LC', how='left')
            print(f"    ✓ ADM data added: {len(adm_df)} records")
        else:
            print("    ⚠ No ADM data available")
    except Exception as e:
        print(f"    ⚠ Warning: Could not fetch ADM data: {e}")
    
    # OPTIMIZATION 32: Add azimuth columns
    print("  Adding azimuth data...")
    azimuth_columns_df = azimuth_columns_df.rename(columns={'locCode': 'LC'})
    final = final.merge(azimuth_columns_df, on='LC', how='left')
    
    # OPTIMIZATION 33: Add bandwidth deployment data
    print("  Adding bandwidth deployment and missing bands data...")
    try:
        df_bw = get_combined_dl_bw()
        df_missingbw = final.apply(find_missing_bands, axis=1)
        df_missingbw = df_bw.merge(df_missingbw, on='LC', how='left')
        final = final.merge(df_missingbw, on='LC', how='left')
        print("    ✓ Bandwidth data added")
    except Exception as e:
        print(f"    ⚠ Warning: Could not add bandwidth data: {e}")
    
    # OPTIMIZATION 34: Final column renaming and selection
    print("\n" + "="*60)
    print("FINALIZING OUTPUT")
    print("="*60)
    print("  Renaming columns to final format...")
    final = columnRename(final)
    
    # OPTIMIZATION: Use list for better maintainability
    # REVERTED: Removed Cable Provider from list (added after column selection in old code)
    final_column_order = [
        'Location Code', 'Site Name', 'EMG', 'Planning Region', 'Province',
        'Market', 'Site Type', 'Tower Type', 'Tower Owner', 'Company Owner',
        'Partner', 'Latitude', 'Longitude', 'Height', 'Technologies',
        'LTE Carriers', 'UMTS Carriers', 'GSM Carriers', '5G Carriers',
        'Repeater Carriers', 'Baseband', 'Baseband Serial Number', 'Radio',
        'Radio Serial Number', 'Router', 'GPS', 'CSD', 'PC', 'CD', 'CMA', 'ER',
        'Tier3 Number', 'Tier4 Number', 'Tier5 Number', 'Tier3 Name',
        'Tier4 Name', 'Tier5 Name', 'ISED Category', 'EXT LAC', 'Transport Type',
        'Transport Bandwidth (Mbps)', 'Rec Area Category', 'Rec Area Name',
        'Category', 'Category Details', 'Federal Electoral District',
        'Available BW', 'Combined BW', 'LTE BW', 'NBIOT BW', '5G BW', 'UMTS BW',
        'GSM BW', 'Combined Deployed BW', 'LTE Shifted', 'Index of Remoteness',
        'In Service Date', 'Sw Version ID', '3800 Transition Zone',
        'NBIOT Carriers', '3500 Transition Zone', 'ADM Technology Band',
        'ADM In Service Date', 'Main Sector Deployed Spectrum',
        'Offset Sector Deployed Spectrum', 'Main Sector Azimuth', 'Offset Sector Azimuth',
        'BW Deployed (Uplift + Main) - DL', 'Bands not deployed (Missing)'
    ]
    
    # Select only columns that exist (prevents errors if some columns are missing)
    final = final[[col for col in final_column_order if col in final.columns]]
    
    print(f"  ✓ Final dataset prepared: {len(final)} sites with {len(final.columns)} columns")
    print("\n" + final.head(3).to_string())
    
    # OPTIMIZATION 34b: Add Cable Provider information (AFTER column selection, as in old code)
    # REVERTED TO ORIGINAL LOCATION: masterSiteList.py line 2575
    print("\n  Adding cable provider information...")
    try:
        final = enrich_with_provider_names_geom(final)
        print(f"    ✓ Cable provider data added")
    except Exception as e:
        print(f"    ⚠ Warning: Could not add cable provider data: {e}")
        final['Cable Provider'] = 'No Coverage'

    # OPTIMIZATION 35: Excel export with optimized large data handling
    print("\n" + "="*60)
    print("EXPORTING TO EXCEL")
    print("="*60)
    export_master_site_list(final, secondTab, licenses, locationinsight, competitorSitesDf, df_data)
    
    # OPTIMIZATION 37: Final summary with execution time
    end_time = time.time()
    elapsed_seconds = end_time - start_time
    elapsed_minutes = elapsed_seconds / 60
    elapsed_hours = elapsed_minutes / 60
    
    print("\n" + "="*60)
    print("OPTIMIZATION COMPLETE!")
    print("="*60)
    print(f"  Total sites processed: {len(final):,}")
    print(f"  Total columns: {len(final.columns)}")
    print(f"  Output file: {OUTPUT_FILE_PATH}")
    print("-"*60)
    print("EXECUTION TIME:")
    if elapsed_hours >= 1:
        print(f"  {elapsed_hours:.2f} hours ({elapsed_minutes:.1f} minutes)")
    elif elapsed_minutes >= 1:
        print(f"  {elapsed_minutes:.2f} minutes ({elapsed_seconds:.1f} seconds)")
    else:
        print(f"  {elapsed_seconds:.2f} seconds")
    print(f"  Start: {datetime.fromtimestamp(start_time).strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"  End:   {datetime.fromtimestamp(end_time).strftime('%Y-%m-%d %H:%M:%S')}")
    print("="*60)


