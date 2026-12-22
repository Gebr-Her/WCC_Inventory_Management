import json

text = open("standard.json", encoding="utf-8-sig").read().lstrip()
data, end = json.JSONDecoder().raw_decode(text)

print("resources:", len(data["resources"]), " items:", len(data["items"]))
print("ትርፍ ቁምፊዎች:", len(text) - end)
print("የትርፉ መጀመሪያ:", text[end:end+300])

with open("standard_fixed.json", "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False)