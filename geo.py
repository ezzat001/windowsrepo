import requests

# Replace with your actual API key
API_KEY = "97c2d79c7d9d627464772763227994b2c792b4b"

# Example addresses to geocode
addresses = [
    "1600 Pennsylvania Ave NW, Washington, DC 20500",
    "6004 91st St Ct E #99, Puyallup, WA 98371"
]

for address in addresses:
    url = f"https://api.geocod.io/v1.7/geocode?q={address}&api_key={API_KEY}"
    
    response = requests.get(url)
    if response.status_code == 200:
        data = response.json()
        if data.get("results"):
            result = data["results"][0]
            lat = result["location"]["lat"]
            lng = result["location"]["lng"]
            print(f"Address: {address}")
            print(f"Lat: {lat}, Lng: {lng}\n")
        else:
            print(f"No results for: {address}")
    else:
        print(f"Error {response.status_code}: {response.text}")
