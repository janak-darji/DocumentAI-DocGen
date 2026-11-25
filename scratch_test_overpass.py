import urllib.request, urllib.parse, json

lat, lon = -27.4611383, 153.0136408
q = f"""[out:json][timeout:15];
(
  node["amenity"="hospital"](around:15000,{lat},{lon});
  way["amenity"="hospital"](around:15000,{lat},{lon});
  node["amenity"="clinic"](around:10000,{lat},{lon});
  way["amenity"="clinic"](around:10000,{lat},{lon});
);
out center 15;"""

req = urllib.request.Request(
    'https://overpass-api.de/api/interpreter',
    data=urllib.parse.urlencode({'data': q}).encode('utf-8'),
    headers={'User-Agent': 'HazardEye/1.0'}
)
try:
    with urllib.request.urlopen(req, timeout=15) as resp:
        data = json.loads(resp.read().decode())
        print('OVERPASS RESULTS COUNT:', len(data.get('elements', [])))
        for el in data.get('elements', [])[:10]:
            tags = el.get('tags', {})
            if tags.get('name'):
                print(' -', tags.get('amenity'), ':', tags.get('name'), '|', tags.get('addr:street'), tags.get('addr:suburb'))
except Exception as e:
    print('OVERPASS ERROR:', e)
