import requests
import csv
from openpyxl import Workbook
import json

URL = "https://api.openweathermap.org/data/2.5/weather"

CSV_FILE = r"Weather-Reporter\weather.csv"
JSON_FILE = r"Weather-Reporter\weather.json"
EXCEL_FILE = r"Weather-Reporter\weather.xlsx"

API_KEY = "a96da6010e89543456b6b67738e74e1c"

FIELDNAMES = [
    "Temperature",
    "Weather description",
    "Humidity",
    "Wind speed"
]




def get_weather():

    url = URL

    city = input("enter the city name: ")

    weather_data = []


    params = {
        "q" : city,
        "appid" : API_KEY,
        "units" : "metric"
    }

    response = requests.get(url , params=params)

    if response.status_code != 200:
        print(response.json()["message"])
        exit()


    data = response.json()


    temperature = data["main"]["temp"]

    weather_description = data["weather"][0]["description"]

    humidity = data["main"]["humidity"]

    wind_speed = data["wind"]["speed"]


    weather_data.append({
        "Temperature" : temperature,
        "Weather description" : weather_description,
        "Humidity" : humidity,
        "Wind speed" : wind_speed
    })


    return weather_data

def save_csv(weather_data):

    with open(CSV_FILE , "w" , newline="" , encoding="utf-8") as file:

        writer = csv.DictWriter(
            file,
            fieldnames= FIELDNAMES
        )

        writer.writeheader()

        writer.writerows(weather_data)


def save_json(weather_data):

    with open(JSON_FILE , "w" , encoding="utf-8") as file:

        json.dump(weather_data , file)


def save_excel(weather_data):

    workbook = Workbook()

    sheet = workbook.active

    sheet.append(FIELDNAMES)

    for weather in weather_data:

        sheet.append([weather["Temperature"] , weather["Weather description"] , weather["Humidity"] , weather["Wind speed"]])

        
    workbook.save(EXCEL_FILE)    




def main():

    weather_data = get_weather()

    save_csv(weather_data)
    save_json(weather_data)
    save_excel(weather_data)



if __name__ == "__main__":
    main()