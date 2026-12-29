"""Country names, dialling codes and phone normalization for sikkabook_wrapper.py.

Standard library only. National number lengths are typical ranges; they decide whether a
number written without "+" already carries its country code.
"""
import re
import unicodedata

# ISO | dialling code | national length (min-max, without trunk prefix) | trunk prefix | name
# trunk "-" means none. "keep0" means a leading 0 is part of the number.
_TABLE = """
AD|376|6-9|-|Andorra
AE|971|8-9|0|United Arab Emirates
AF|93|9|0|Afghanistan
AG|1|10|1|Antigua and Barbuda
AI|1|10|1|Anguilla
AL|355|8-9|0|Albania
AM|374|8|0|Armenia
AO|244|9|-|Angola
AR|54|10|0|Argentina
AS|1|10|1|American Samoa
AT|43|7-13|0|Austria
AU|61|9|0|Australia
AW|297|7|-|Aruba
AX|358|6-11|0|Aland Islands
AZ|994|9|0|Azerbaijan
BA|387|8-9|0|Bosnia and Herzegovina
BB|1|10|1|Barbados
BD|880|8-10|0|Bangladesh
BE|32|8-9|0|Belgium
BF|226|8|-|Burkina Faso
BG|359|7-9|0|Bulgaria
BH|973|8|-|Bahrain
BI|257|8|-|Burundi
BJ|229|8-10|keep0|Benin
BL|590|9|0|Saint Barthelemy
BM|1|10|1|Bermuda
BN|673|7|-|Brunei
BO|591|8|0|Bolivia
BQ|599|7|-|Caribbean Netherlands
BR|55|10-11|0|Brazil
BS|1|10|1|Bahamas
BT|975|7-8|-|Bhutan
BW|267|7-8|-|Botswana
BY|375|9|80|Belarus
BZ|501|7|-|Belize
CA|1|10|1|Canada
CC|61|9|0|Cocos Islands
CD|243|9|0|DR Congo
CF|236|8|-|Central African Republic
CG|242|9|keep0|Republic of the Congo
CH|41|9|0|Switzerland
CI|225|10|keep0|Ivory Coast
CK|682|5|-|Cook Islands
CL|56|9|-|Chile
CM|237|9|-|Cameroon
CN|86|10-11|0|China
CO|57|10|-|Colombia
CR|506|8|-|Costa Rica
CU|53|8|0|Cuba
CV|238|7|-|Cape Verde
CW|599|7-8|-|Curacao
CX|61|9|0|Christmas Island
CY|357|8|-|Cyprus
CZ|420|9|-|Czechia
DE|49|7-12|0|Germany
DJ|253|8|-|Djibouti
DK|45|8|-|Denmark
DM|1|10|1|Dominica
DO|1|10|1|Dominican Republic
DZ|213|8-9|0|Algeria
EC|593|8-9|0|Ecuador
EE|372|7-8|-|Estonia
EG|20|8-10|0|Egypt
EH|212|9|0|Western Sahara
ER|291|7|0|Eritrea
ES|34|9|-|Spain
ET|251|9|0|Ethiopia
FI|358|6-11|0|Finland
FJ|679|7|-|Fiji
FK|500|5|-|Falkland Islands
FM|691|7|-|Micronesia
FO|298|6|-|Faroe Islands
FR|33|9|0|France
GA|241|8-9|keep0|Gabon
GB|44|9-10|0|United Kingdom
GD|1|10|1|Grenada
GE|995|9|0|Georgia
GF|594|9|0|French Guiana
GG|44|10|0|Guernsey
GH|233|9|0|Ghana
GI|350|8|-|Gibraltar
GL|299|6|-|Greenland
GM|220|7|-|Gambia
GN|224|8-9|-|Guinea
GP|590|9|0|Guadeloupe
GQ|240|9|-|Equatorial Guinea
GR|30|10|-|Greece
GS|500|5|-|South Georgia
GT|502|8|-|Guatemala
GU|1|10|1|Guam
GW|245|9|-|Guinea-Bissau
GY|592|7|-|Guyana
HK|852|8|-|Hong Kong
HN|504|8|-|Honduras
HR|385|8-9|0|Croatia
HT|509|8|-|Haiti
HU|36|8-9|06|Hungary
ID|62|9-12|0|Indonesia
IE|353|7-9|0|Ireland
IL|972|8-9|0|Israel
IM|44|10|0|Isle of Man
IN|91|10|0|India
IO|246|7|-|British Indian Ocean Territory
IQ|964|8-10|0|Iraq
IR|98|10|0|Iran
IS|354|7|-|Iceland
IT|39|6-11|keep0|Italy
JE|44|10|0|Jersey
JM|1|10|1|Jamaica
JO|962|8-9|0|Jordan
JP|81|9-10|0|Japan
KE|254|9|0|Kenya
KG|996|9|0|Kyrgyzstan
KH|855|8-9|0|Cambodia
KI|686|5-8|-|Kiribati
KM|269|7|-|Comoros
KN|1|10|1|Saint Kitts and Nevis
KP|850|8-10|0|North Korea
KR|82|8-10|0|South Korea
KW|965|8|-|Kuwait
KY|1|10|1|Cayman Islands
KZ|7|10|8|Kazakhstan
LA|856|8-10|0|Laos
LB|961|7-8|0|Lebanon
LC|1|10|1|Saint Lucia
LI|423|7|-|Liechtenstein
LK|94|9|0|Sri Lanka
LR|231|7-9|0|Liberia
LS|266|8|-|Lesotho
LT|370|8|8|Lithuania
LU|352|6-11|-|Luxembourg
LV|371|8|-|Latvia
LY|218|9|0|Libya
MA|212|9|0|Morocco
MC|377|8-9|-|Monaco
MD|373|8|0|Moldova
ME|382|8|0|Montenegro
MF|590|9|0|Saint Martin
MG|261|9|0|Madagascar
MH|692|7|-|Marshall Islands
MK|389|8|0|North Macedonia
ML|223|8|-|Mali
MM|95|7-10|0|Myanmar
MN|976|8|-|Mongolia
MO|853|8|-|Macau
MP|1|10|1|Northern Mariana Islands
MQ|596|9|0|Martinique
MR|222|8|-|Mauritania
MS|1|10|1|Montserrat
MT|356|8|-|Malta
MU|230|7-8|-|Mauritius
MV|960|7|-|Maldives
MW|265|7-9|0|Malawi
MX|52|10|-|Mexico
MY|60|8-10|0|Malaysia
MZ|258|8-9|-|Mozambique
NA|264|8-9|0|Namibia
NC|687|6|-|New Caledonia
NE|227|8|-|Niger
NF|672|6|-|Norfolk Island
NG|234|8-10|0|Nigeria
NI|505|8|-|Nicaragua
NL|31|9|0|Netherlands
NO|47|8|-|Norway
NP|977|8-10|0|Nepal
NR|674|7|-|Nauru
NU|683|4-7|-|Niue
NZ|64|8-10|0|New Zealand
OM|968|8|-|Oman
PA|507|7-8|-|Panama
PE|51|8-9|0|Peru
PF|689|8|-|French Polynesia
PG|675|7-8|-|Papua New Guinea
PH|63|8-10|0|Philippines
PK|92|9-10|0|Pakistan
PL|48|9|-|Poland
PM|508|6|0|Saint Pierre and Miquelon
PN|64|8-9|0|Pitcairn Islands
PR|1|10|1|Puerto Rico
PS|970|8-9|0|Palestine
PT|351|9|-|Portugal
PW|680|7|-|Palau
PY|595|7-9|0|Paraguay
QA|974|8|-|Qatar
RE|262|9|0|Reunion
RO|40|9|0|Romania
RS|381|8-10|0|Serbia
RU|7|10|8|Russia
RW|250|9|0|Rwanda
SA|966|9|0|Saudi Arabia
SB|677|5-7|-|Solomon Islands
SC|248|7|-|Seychelles
SD|249|9|0|Sudan
SE|46|7-10|0|Sweden
SG|65|8|-|Singapore
SH|290|5|-|Saint Helena
SI|386|8|0|Slovenia
SJ|47|8|-|Svalbard and Jan Mayen
SK|421|9|0|Slovakia
SL|232|8|0|Sierra Leone
SM|378|8-10|keep0|San Marino
SN|221|9|-|Senegal
SO|252|7-9|0|Somalia
SR|597|6-7|-|Suriname
SS|211|9|0|South Sudan
ST|239|7|-|Sao Tome and Principe
SV|503|8|-|El Salvador
SX|1|10|1|Sint Maarten
SY|963|8-9|0|Syria
SZ|268|8|-|Eswatini
TC|1|10|1|Turks and Caicos Islands
TD|235|8|-|Chad
TG|228|8|-|Togo
TH|66|8-9|0|Thailand
TJ|992|9|-|Tajikistan
TK|690|4-7|-|Tokelau
TL|670|7-8|-|Timor-Leste
TM|993|8|8|Turkmenistan
TN|216|8|-|Tunisia
TO|676|5-7|-|Tonga
TR|90|10|0|Turkey
TT|1|10|1|Trinidad and Tobago
TV|688|5-7|-|Tuvalu
TW|886|8-9|0|Taiwan
TZ|255|9|0|Tanzania
UA|380|9|0|Ukraine
UG|256|9|0|Uganda
US|1|10|1|United States
UY|598|8|0|Uruguay
UZ|998|9|-|Uzbekistan
VA|39|6-11|keep0|Vatican City
VC|1|10|1|Saint Vincent and the Grenadines
VE|58|10|0|Venezuela
VG|1|10|1|British Virgin Islands
VI|1|10|1|US Virgin Islands
VN|84|9-10|0|Vietnam
VU|678|5-7|-|Vanuatu
WF|681|6|-|Wallis and Futuna
WS|685|5-7|-|Samoa
XK|383|8|0|Kosovo
YE|967|7-9|0|Yemen
YT|262|9|0|Mayotte
ZA|27|9|0|South Africa
ZM|260|9|0|Zambia
ZW|263|9|0|Zimbabwe
"""

_ALIASES = {
    "usa": "US", "u s a": "US", "u s": "US", "united states of america": "US", "america": "US",
    "uk": "GB", "u k": "GB", "great britain": "GB", "britain": "GB", "england": "GB",
    "scotland": "GB", "wales": "GB", "northern ireland": "GB",
    "uae": "AE", "emirates": "AE", "czech republic": "CZ", "turkiye": "TR", "holland": "NL",
    "the netherlands": "NL", "russian federation": "RU", "korea": "KR", "republic of korea": "KR",
    "viet nam": "VN", "burma": "MM", "swaziland": "SZ", "cabo verde": "CV", "macedonia": "MK",
    "cote d ivoire": "CI", "cote divoire": "CI", "drc": "CD", "congo kinshasa": "CD",
    "democratic republic of the congo": "CD", "democratic republic of congo": "CD",
    "congo": "CG", "congo brazzaville": "CG", "the gambia": "GM", "east timor": "TL",
    "macao": "MO", "bosnia": "BA", "vatican": "VA", "holy see": "VA", "lao": "LA",
    "republic of ghana": "GH", "ksa": "SA", "trinidad": "TT",
}


def fold(text):
    """Lower case, accents and punctuation removed: 'Côte d'Ivoire' -> 'cote d ivoire'."""
    s = unicodedata.normalize("NFKD", str(text or "").lower())
    s = "".join(c for c in s if not unicodedata.combining(c))
    return " ".join(re.sub(r"[\W_]+", " ", s).split())


COUNTRIES = {}   # iso -> {"iso", "dial", "min", "max", "trunk", "name"}
_BY_NAME = {}
_BY_DIAL = {}
for _line in _TABLE.strip().splitlines():
    _iso, _dial, _len, _trunk, _name = _line.split("|")
    _lo, _, _hi = _len.partition("-")
    COUNTRIES[_iso] = {"iso": _iso, "dial": _dial, "min": int(_lo), "max": int(_hi or _lo),
                       "trunk": "" if _trunk == "-" else _trunk, "name": _name}
    _BY_NAME[fold(_name)] = _iso
    _BY_DIAL.setdefault(_dial, COUNTRIES[_iso])
_BY_NAME.update(_ALIASES)


def find_country(text):
    """Country record for a name, alias or ISO code, or None."""
    key = fold(text)
    if not key:
        return None
    iso = _BY_NAME.get(key) or (key.upper() if len(key) == 2 and key.upper() in COUNTRIES else None)
    return COUNTRIES.get(iso)


def _fits(n, c):
    return c["min"] <= len(n) <= c["max"]


def _strip_trunk(n, c):
    t = c["trunk"]
    if not t or t == "keep0":
        return n
    if t == "0":
        return n[1:] if n.startswith("0") else n
    if n.startswith(t) and _fits(n[len(t):], c):
        return n[len(t):]
    if c["iso"] == "LT" and n.startswith("0") and _fits(n[1:], c):
        return n[1:]
    return n


def _international(d, home):
    """Digits that start with a country code -> canonical digits."""
    for size in (1, 2, 3):
        c = home if home and home["dial"] == d[:size] else _BY_DIAL.get(d[:size])
        if c:
            rest = d[size:]
            if c["trunk"] == "0" and rest.startswith("0"):
                rest = rest[1:]
            return c["dial"] + rest
    return d


_SPLIT = re.compile(r"\s*(?:[,;|\n]|\s/\s|\bor\b|\band\b)\s*", re.I)
_EXT = re.compile(r"\s*(?:ext\.?|extension|x|#)\s*\d+\s*$", re.I)


def normalize_phone(raw, country=None):
    """Digits-only international form ('024 123 4567' in Ghana -> '233241234567'), or None."""
    c = country if isinstance(country, dict) else find_country(country)
    for part in _SPLIT.split(str(raw or "")):
        part = _EXT.sub("", part.strip().lstrip("'"))
        if "/" in part and len(re.sub(r"\D", "", part)) > 13:
            part = part.split("/")[0]
        d = "".join(str(unicodedata.decimal(ch)) for ch in part if ch.isdecimal())
        if not d or len(set(d)) == 1:
            continue
        plus = re.match(r"^[^\d]*\+", part) is not None
        if plus:
            out = _international(d, c)
        elif d.startswith("00"):
            out = _international(d[2:], c)
        elif c and c["dial"] == "1" and d.startswith("011"):
            out = _international(d[3:], c)
        elif c:
            dial = c["dial"]
            national = _strip_trunk(d, c)
            rest = _strip_trunk(d[len(dial):], c) if d.startswith(dial) else ""
            if rest and _fits(rest, c) and not _fits(national, c):
                out = dial + rest
            else:
                out = dial + national
        else:
            out = d
        if c and c["iso"] == "GH" and out.startswith("233") and len(out) != 12:
            continue
        if 8 <= len(out) <= 15 or (c and c["min"] < 6 and 7 <= len(out) <= 15):
            return out
    return None
