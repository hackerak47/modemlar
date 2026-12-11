# DIQQAT: bu skript modemlar.xlsx ni QAYTA YOZADI. Faqat boshlang'ich jadvalni yaratish uchun.
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
COLS = ["ID","Marka","Model","Yorliq nomi","Turi","Narx (so'm)","Qisqacha","Asosiy belgilar",
 "Texnologiya","Internet tezligi","SIM karta","Optik port","LAN portlar","Wi-Fi standarti","Wi-Fi diapazoni",
 "Wi-Fi tezligi","Antennalar","Telefon (VoIP)","USB","Ulanadigan qurilmalar","Rejimlar",
 "Qo'shimcha imkoniyatlar","O'lchami","Quvvat","Rasm fayli"]
D = [
 dict(ID="bt-321xr-xpon", Marka="BT-PON", Model="BT-321XR-XPON", **{"Yorliq nomi":"BT-321XR-XPON",
  "Turi":"Optik modem (XPON)","Narx (so'm)":300000,
  "Qisqacha":"Optik tolali uy interneti uchun hamyonbop modem — Wi-Fi va uy telefoni porti bilan.",
  "Asosiy belgilar":"Optik tola, Wi-Fi 4, Telefon porti",
  "Texnologiya":"XPON (GPON + EPON, avtomatik tanlaydi)","Optik port":"1 × SC (Class B+ / C+)",
  "LAN portlar":"4 ta: 1 × Gigabit (1000 Mbit/s) + 3 × 100 Mbit/s",
  "Wi-Fi standarti":"Wi-Fi 4 (802.11 b/g/n)","Wi-Fi diapazoni":"2.4 GHz","Antennalar":"Tashqi antennalar",
  "Telefon (VoIP)":"Bor — 1 × RJ-11 (uy telefoni ulanadi)","USB":"1 × USB",
  "Rejimlar":"Router va Bridge; PPPoE / DHCP / Static IP",
  "Qo'shimcha imkoniyatlar":"IPv4 va IPv6; firewall; VLAN va QoS; masofadan sozlash (TR-069)",
  "Quvvat":"100–240 V adapter (12 V, 1.5 A)"}),
 dict(ID="huawei-eg8145v5", Marka="Huawei", Model="EG8145V5", **{"Yorliq nomi":"Huawei EG8145V5",
  "Turi":"Optik modem (GPON)","Narx (so'm)":500000,
  "Qisqacha":"Optik tolali internet uchun ishonchli modem: ikki diapazonli Wi-Fi va 4 ta Gigabit port.",
  "Asosiy belgilar":"Optik tola, Wi-Fi 5, 4 × Gigabit",
  "Texnologiya":"GPON","Optik port":"1 × SC (Class B+)","LAN portlar":"4 × Gigabit (1000 Mbit/s)",
  "Wi-Fi standarti":"Wi-Fi 5 (802.11 a/b/g/n/ac)","Wi-Fi diapazoni":"2.4 GHz + 5 GHz",
  "Wi-Fi tezligi":"300 Mbit/s (2.4 GHz) + 867 Mbit/s (5 GHz)","Antennalar":"4 ta tashqi antenna (5 dBi)",
  "Telefon (VoIP)":"Bor — 1 × RJ-11 (uy telefoni ulanadi)","USB":"1 × USB 2.0",
  "Rejimlar":"Router; PPPoE / DHCP / Static IP",
  "Qo'shimcha imkoniyatlar":"IPv4 va IPv6; ota-ona nazorati; IPTV; mehmon Wi-Fi",
  "O'lchami":"173 × 120 × 30 mm","Quvvat":"100–240 V adapter (12 V, 1.5 A)"}),
 dict(ID="cpf101-e8", Marka="4G LTE router", Model="CPF101-E8", **{"Yorliq nomi":"CPF101-E8",
  "Turi":"4G router (SIM kartali)","Narx (so'm)":800000,
  "Qisqacha":"SIM karta qo'yiladi — kabel tortish shart emas. Uy, dacha va kichik ofis uchun.",
  "Asosiy belgilar":"4G LTE, SIM karta, Wi-Fi 4",
  "Texnologiya":"4G LTE (Cat 4), 3G WCDMA","Internet tezligi":"Yuklab olish 150 Mbit/s gacha, yuklash 50 Mbit/s gacha",
  "SIM karta":"1 × micro-SIM","LAN portlar":"3 ta Ethernet port",
  "Wi-Fi standarti":"Wi-Fi 4 (802.11 b/g/n)","Wi-Fi diapazoni":"2.4 GHz","Wi-Fi tezligi":"300 Mbit/s gacha",
  "Antennalar":"Ichki antennalar (Wi-Fi qamrovi 20–30 m)","Ulanadigan qurilmalar":"32 tagacha",
  "Qo'shimcha imkoniyatlar":"Oddiy sozlash: SIM kartani qo'ying va yoqing","Quvvat":"Adapter 12 V, 1 A"}),
 dict(ID="zte-g5c", Marka="ZTE", Model="G5C", **{"Yorliq nomi":"ZTE G5C",
  "Turi":"5G router (SIM kartali)","Narx (so'm)":1700000,
  "Qisqacha":"5G tarmog'ida juda tez internet va zamonaviy Wi-Fi 6. Kabel internetni ham ulash mumkin.",
  "Asosiy belgilar":"5G, Wi-Fi 6, Ekran, NFC",
  "Texnologiya":"5G (NSA / SA), 4G LTE, 3G","Internet tezligi":"Yuklab olish 3.4 Gbit/s gacha, yuklash 230 Mbit/s gacha",
  "SIM karta":"1 × nano-SIM","LAN portlar":"2 × Gigabit (1 tasi WAN/LAN — kabel internet uchun)",
  "Wi-Fi standarti":"Wi-Fi 6 (802.11ax), AX1800","Wi-Fi diapazoni":"2.4 GHz + 5 GHz",
  "Wi-Fi tezligi":"574 Mbit/s (2.4 GHz) + 1201 Mbit/s (5 GHz)","Antennalar":"4 ta ichki antenna (4 dBi)",
  "Telefon (VoIP)":"Bor — 1 × RJ-11","USB":"1 × USB","Ulanadigan qurilmalar":"32 tagacha",
  "Rejimlar":"Router va Bridge rejimi",
  "Qo'shimcha imkoniyatlar":"2.44 dyuymli ekran; NFC — telefonni tekkizib Wi-Fi'ga ulanish; ota-ona nazorati; firewall; VPN (L2TP); ZTE Smart Life ilovasi",
  "O'lchami":"172 × 110 × 62.5 mm, 378 g","Quvvat":"Adapter 12 V, 1.5 A"}),
 dict(ID="5g-cpe-m55", Marka="5G Indoor CPE", Model="M55", **{"Yorliq nomi":"5G Indoor CPE M55",
  "Turi":"5G router (SIM kartali)","Narx (so'm)":1950000,
  "Qisqacha":"SIM kartali 5G router — uy va ofis uchun, ikki diapazonli Wi-Fi va Gigabit portlar.",
  "Asosiy belgilar":"5G, SIM karta, Wi-Fi 5",
  "Texnologiya":"5G (NSA / SA), 4G LTE, 3G","SIM karta":"SIM karta uyasi",
  "LAN portlar":"Gigabit (1000 Mbit/s) portlar","Wi-Fi standarti":"Wi-Fi 5 (802.11ac), AC1200",
  "Wi-Fi diapazoni":"2.4 GHz + 5 GHz","Ulanadigan qurilmalar":"64 tagacha",
  "Qo'shimcha imkoniyatlar":"Firewall; WPS tugmasi","O'lchami":"205 × 106 × 84 mm","Quvvat":"220 V tarmoqdan"}),
 dict(ID="zte-mc7500-t3000", Marka="ZTE", Model="MC7500 + T3000", **{"Yorliq nomi":"ZTE MC7500 + T3000",
  "Turi":"5G tashqi modem + Wi-Fi 6 router (komplekt)","Narx (so'm)":2050000,
  "Qisqacha":"Tashqariga o'rnatiladigan kuchli 5G modem va uy ichidagi Wi-Fi 6 router. Signal kuchsiz joylar uchun eng yaxshi tanlov.",
  "Asosiy belgilar":"5G, Tashqi o'rnatish, Wi-Fi 6, IP65",
  "Texnologiya":"5G (NSA / SA, 3GPP Rel.16), 4G LTE","Internet tezligi":"Yuklab olish 2.86 Gbit/s gacha",
  "SIM karta":"SIM karta tashqi blokka qo'yiladi",
  "LAN portlar":"MC7500: 1 × 2.5 Gigabit (PoE — bitta kabel orqali quvvat va internet); T3000: 4 ta RJ45 port",
  "Wi-Fi standarti":"Wi-Fi 6 (802.11ax), AX3000 (T3000)","Wi-Fi diapazoni":"2.4 GHz + 5 GHz",
  "Antennalar":"MC7500: 11 dBi gacha kuchaytirilgan antenna; T3000: 4 × 7 dBi tashqi antenna",
  "Ulanadigan qurilmalar":"128 tagacha",
  "Qo'shimcha imkoniyatlar":"IP65 — yomg'ir va changdan himoyalangan; −40 °C dan +55 °C gacha ishlaydi; EasyMesh, MU-MIMO, OFDMA; VPN"}),
]
wb=Workbook(); ws=wb.active; ws.title="Modemlar"; ws.append(COLS)
for d in D: ws.append([d.get(c,"") for c in COLS])
for c in ws[1]:
    c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="1A4A80")
    c.alignment=Alignment(wrap_text=True,vertical="center")
for col in ws.columns: ws.column_dimensions[col[0].column_letter].width=26
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
    row[5].number_format='# ##0'
ws.freeze_panes="D2"; wb.save("modemlar.xlsx"); print("modemlar.xlsx:",len(D))
