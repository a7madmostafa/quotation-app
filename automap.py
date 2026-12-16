import re

# code -> accepted block names (add your designers' names here)
ALIASES = {
    "E01": "SOCKET|SKT|POWER SOCKET|بريزة|برايز|فيش",
    "E02": "DATA|TEL|TELEPHONE|TV|DATA SOCKET|تيار خفيف",
    "E03": "LIGHT|LAMP|LIGHT POINT|انارة|إنارة",
    "E04": "SWITCH|SW|LIGHT SWITCH|مفتاح",
    "E05": "AC|AC POINT|تكييف",
    "E07": "DB|DB 36|لوحة توزيع",
    "E08": "MDB|MAIN DB|لوحة رئيسية",
    "E10": "HEATER|PUMP|سخان|طلمبة",
    "P01": "BATHROOM|BATH ROOM|حمام",
    "P02": "BASIN|WASH BASIN|مغسلة",
    "P03": "KITCHEN|مطبخ",
    "P04": "GROUND TANK|خزان ارضي|خزان أرضي",
    "SKIP": "TITLE FRAME|TITLE BLOCK|NORTH|NORTH ARROW|FURNITURE|DOOR|WINDOW",
}
LOOKUP = {n: code for code, names in ALIASES.items() for n in names.split("|")}

def guess(block):
    name = " ".join(re.sub(r"[_\-]+", " ", block).split()).upper()
    return LOOKUP.get(name) or LOOKUP.get(re.sub(r" ?\d+$", "", name))
