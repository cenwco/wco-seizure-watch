"""Extraction par règles : articles bruts (data/raw/articles.jsonl) -> cas de saisie (events JSON).

Chaque règle est lisible et relue dans un fichier Excel du dossier sources/ :
  - DimCommodityKeywords.xlsx : mots-clés -> marchandise CEN (et catégorie / niveau 1 pour les drogues)
  - DimEcommerceSignals.xlsx  : signaux e-commerce (score 0 à 3)
  - Source_Registry_v2.xlsx et DimMediaOutlets.xlsx : nature et pays de la source
  - WCO_Dashboard_Translations_Template.xlsx, feuille DimCountry : noms de pays EN / FR / ES
Le pays, le transport, les quantités et les alias d'agences sont dans les tables de ce fichier,
commentées pour être justifiables ; ils peuvent migrer vers Excel quand ils se stabilisent.

Aucune validation humaine n'est faite : un cas est une interprétation automatique d'un titre et d'un
résumé. Le même événement rapporté par plusieurs médias est regroupé (clé pays + marchandise +
quantité, à trois jours près) ; le nombre d'articles regroupés est gardé dans le champ "n".

Usage : python scripts/extract_rules.py data/raw/articles.jsonl data/processed/events_latest.json
"""
import sys, re, json, pathlib, unicodedata, datetime as dt, urllib.parse
import pandas as pd

ROOT = pathlib.Path(__file__).resolve().parents[1]
SRC = ROOT / "sources"


def fold(s):
    """Minuscules sans accents, pour comparer des noms de pays et de villes."""
    return "".join(c for c in unicodedata.normalize("NFD", str(s or "").lower()) if unicodedata.category(c) != "Mn")


# ---------------------------------------------------------------- 1. filtre « saisie »
# Un article n'est retenu que si son titre (ou, à défaut, son résumé) contient un verbe de saisie
# dans l'une des langues collectées. Les faux amis connus sont exclus (crise d'épilepsie, prise de pouvoir).
SEIZE = re.compile(
    r"seiz|confiscat|intercept|\bbust|\bhaul\b|nabbed|impound|caught\s+with|smuggl|contraband|"       # en
    r"\bsaisi|d[eé]mant[eè]l|contrebande|"                                                               # fr
    r"incaut|decomis|asegur[oa]n?\b|confisc|desarticul|hallan|contrabando|"                              # es
    r"apreen|"                                                                                           # pt
    r"beschlagnahm|sichergestellt|schmuggel|"                                                             # de
    r"onderschept|in\s?beslag|smokkel|"                                                                   # nl
    r"sequestr|"                                                                                          # it
    r"ele\s+geçir|yakalan|yakaland|kaçak|"                                                                # tr
    r"ضبط|إحباط|مصادرة|تهريب|"                                                                              # ar
    r"изъя|конфиск|задержа|контрабанд|"                                                                   # ru
    r"查获|缴获|截获|走私|"                                                                                  # zh
    r"जब्त|बरामद|तस्करी|"                                                                                  # hi
    r"bắt giữ|thu giữ|buôn lậu", re.I)
NOT_SEIZE = re.compile(r"epilep|seizure\s+disorder|febrile\s+seizure|seize[sd]?\s+the\s+(?:day|moment|opportunity|chance|initiative|control)|"
                       r"seized\s+power|seizes?\s+control|\bcoup\b|cardiac|stroke|seiz\w*\s+(?:of\s+)?(?:lands?|property|properties|assets|homes?|bank\s+accounts?|crypto)|asset\s+seizure|foreclos", re.I)

# ---------------------------------------------------------------- 2. pays
ALIASES = {  # formes courantes qui ne figurent pas telles quelles dans la liste officielle
    "United States": r"\bu\.?s\.?a?\b|united\s+states|\bamerican?\b|estados\s+unidos|[eé]tats-?unis|\bcbp\b|\bdea\b|\bhsi\b|\bice\b\s+(?:agents?|officers?)|border\s+patrol|homeland\s+security|texas|california|florida|arizona|new\s+york|puerto\s+rico|alabama|alaska|arkansas|colorado|connecticut|delaware|\\bgeorgia\\s+(?:state|bureau|sheriff)|hawaii|idaho|illinois|indiana\\b|\\biowa\\b|kansas|kentucky|louisiana|\\bmaine\\b|maryland|massachusetts|michigan|minnesota|mississippi|missouri|montana|nebraska|nevada|new\\s+hampshire|new\\s+jersey|new\\s+mexico|north\\s+carolina|north\\s+dakota|\\bohio\\b|oklahoma|oregon|pennsylvania|rhode\\s+island|south\\s+carolina|south\\s+dakota|tennessee|\\butah\\b|vermont|virginia|washington\\s+state|west\\s+virginia|wisconsin|wyoming|sheriff'?s?\\s+office|state\\s+troopers?|\\bu\\.?s\\.?\\s+(?:customs|border|attorney|marshals)|homeland\\s+security\\s+investigations|\\bnypd\\b|\\blapd\\b",
    "United Kingdom": r"\bu\.?k\.?\b|united\s+kingdom|\bbritain|\bbritish\b|\bengland|\bscotland|\bwales\b|northern\s+ireland|\bhmrc\b|\bnca\b|border\s+force|royaume-?uni|reino\s+unido|heathrow|dover|felixstowe",
    "India": r"\bindia|\bindian\b|\bdri\b|\bncb\b|\bcbic\b|\bbsf\b|mumbai|delhi|chennai|kolkata|hyderabad|bengaluru|bangalore|nhava\s+sheva|gujarat|kerala|assam|manipur|mizoram",
    "Nigeria": r"\bnigeria|\bndlea\b|\blagos\b|\btin\s+can\b|\bapapa\b|\bkano\b|\babuja\b",
    "Brazil": r"\bbrazil|\bbrasil|\bbrazilian|receita\s+federal|pol[ií]cia\s+(?:federal|rodovi[aá]ria)|\bsantos\b|s[aã]o\s+paulo|\brio\s+de\s+janeiro|paranagu[aá]|guarulhos",
    "Mexico": r"\bm[eé]xico|\bmexican|\bsat\b|guardia\s+nacional|sonora|tijuana|manzanillo|l[aá]zaro\s+c[aá]rdenas|sinaloa|jalisco|chihuahua|tamaulipas",
    "Colombia": r"\bcolombia|\bcolombian|\bdian\b|cartagena|buenaventura|bogot[aá]|medell[ií]n|barranquilla|\bcali\b",
    "Peru": r"\bper[uú]\b|\bperuvian|\bsunat\b|\bcallao\b|\blima\b|\bpaita\b",
    "Ecuador": r"\becuador|\becuatorian|guayaquil|\bquito\b|\bmanta\b",
    "Spain": r"\bspain|\bspanish|\bespa[ñn]a|\bespagne|guardia\s+civil|polic[ií]a\s+nacional|algeciras|valencia|barcelona|madrid|barajas|m[aá]laga|c[aá]diz|canarias|canary|baleares|ceuta|melilla",
    "France": r"\bfrance\b|\bfrench\b|\bfran[cç]ais|douanes?\s+fran|\bparis\b|roissy|\bcdg\b|marseille|le\s+havre|\blyon\b|\bcalais\b|bordeaux|\bnice\b",
    "Belgium": r"\bbelgi|\bbelgian|antwerp|anvers|zaventem|brussels|bruxelles|li[eè]ge",
    "Netherlands": r"netherlands|\bdutch\b|\bholland|pays-?bas|pa[ií]ses\s+bajos|rotterdam|schiphol|amsterdam|\bfiod\b|\bkmar\b|marechaussee",
    "Germany": r"\bgerman|\bdeutsch|allemagne|alemania|\bzoll|hamburg|frankfurt|\bbremen|m[uü]nchen|munich|berlin|d[uü]sseldorf",
    "Italy": r"\bitaly|\bitalian|\bitalia\b|italie|guardia\s+di\s+finanza|carabinieri|gioia\s+tauro|\bgenoa|\bgenova|\bnaples|napoli|milan|\broma\b|\brome\b|trieste|livorno",
    "Portugal": r"\bportugal\b|lisbo[an]|\bsines\b|\bleix[oõ]es|\bfaro\b",
    "Türkiye": r"\bturkey\b|\bt[uü]rkiye|\bturkish|\bturqu|\bistanbul|\bmersin\b|\bizmir\b|\bankara\b|hatay|gaziantep|\bjandarma|\bemniyet",
    "Russian Federation": r"\brussia|\brussian|россия|росси|\bmoscow|москв|\bfsb\b|таможн",
    "China": r"\bchina\b|\bchinese\b|\bchine\b|中国|海关|shenzhen|shanghai|guangzhou|\byunnan|\bguangxi|\bxiamen|\bningbo|\bqingdao|\btianjin|\bkunming",
    "Hong Kong, China": r"hong\s*kong|香港",
    "Macau, China": r"\bmacau|\bmacao|澳门",
    "Viet Nam": r"\bviet\s*nam|vietnam|\bvietnamese|hải\s+quan|hà\s+nội|hanoi|ho\s+chi\s+minh|hải\s+phòng|haiphong|đà\s+nẵng",
    "Philippines": r"philippin|\bpdea\b|\bpnp\b|\bmanila|\bcebu\b|\bdavao\b|\bmindanao|\bluzon\b|\bncr\b|\bboc\b",
    "Thailand": r"\bthailand|\bthai\b|bangkok|chiang\s+rai|chiang\s+mai|\bonc?b\b|phuket",
    "Malaysia": r"\bmalaysia|\bmalaysian|kuala\s+lumpur|\bklia\b|\bjohor|\bsarawak|\bpenang|\bselangor|port\s+klang",
    "Indonesia": r"\bindonesia|\bbea\s+cukai|\bbnn\b|jakarta|\bbali\b|surabaya|\bmedan\b|\bbatam\b|\briau\b",
    "Singapore": r"\bsingapore|\bsingapura|\bcnb\b",
    "Pakistan": r"\bpakistan|\bpakistani|\banf\b|karachi|lahore|peshawar|islamabad|balochistan|baluchistan|quetta|gwadar|\bkhyber|torkham|chaman",
    "Bangladesh": r"\bbangladesh|\bdhaka|\bchittagong|chattogram|\bbenapole|cox'?s\s+bazar",
    "Sri Lanka": r"\bsri\s+lanka|\blankan|colombo",
    "Nepal": r"\bnepal|kathmandu|\bbirgunj",
    "Afghanistan": r"\bafghan",
    "Iran": r"\biran\b|\biranian|tehran|\bbandar\s+abbas",
    "Iraq": r"\biraq|baghdad|\bbasra",
    "Saudi Arabia": r"\bsaudi|\bjeddah|\briyadh|\bdammam|\bzatca\b|السعودية|جدة|الرياض",
    "United Arab Emirates": r"\bu\.?a\.?e\.?\b|emirates|\bemirati|\bdubai|abu\s+dhabi|sharjah|jebel\s+ali|الإمارات|دبي",
    "Qatar": r"\bqatar|\bdoha|قطر",
    "Kuwait": r"\bkuwait|الكويت",
    "Oman": r"\boman\b|\bomani|muscat|عمان|مسقط",
    "Bahrain": r"\bbahrain|البحرين",
    "Jordan": r"\bjordan\b|\bjordanian|\bamman|الأردن",
    "Lebanon": r"\blebanon|\blebanese|beirut|لبنان|بيروت",
    "Syria": r"\bsyria|سوريا|سورية",
    "Egypt": r"\begypt|\bcairo|alexandria|port\s+said|مصر|القاهرة|الإسكندرية",
    "Morocco": r"\bmorocc|\bmaroc|marruecos|casablanca|tangier|tanger|\bnador|المغرب",
    "Algeria": r"\balgeria|\balg[eé]rie|argelia|الجزائر",
    "Tunisia": r"\btunisia|\btunisie|t[uú]nez|تونس",
    "Libya": r"\blibya|\blibye|ليبيا",
    "Senegal": r"\bsenegal|s[eé]n[eé]gal|\bdakar",
    "Côte d'Ivoire": r"ivory\s+coast|c[oô]te\s+d'ivoire|\bivoirien|abidjan",
    "Ghana": r"\bghana|\baccra|\btema\b|\bnacoc\b",
    "Kenya": r"\bkenya|nairobi|mombasa|\bkra\b",
    "Tanzania": r"\btanzania|dar\s+es\s+salaam|zanzibar",
    "Uganda": r"\buganda|kampala|entebbe",
    "Ethiopia": r"\bethiopia|addis",
    "South Africa": r"south\s+africa|\bsars\b|durban|johannesburg|\bo\.?r\.?\s+tambo|cape\s+town",
    "Mozambique": r"\bmozambi|maputo",
    "Cameroon": r"\bcameroo?n|douala|yaound",
    "Democratic Republic of the Congo": r"\bdrc\b|\brdc\b|\bcongo|kinshasa",
    "Angola": r"\bangola|luanda",
    "Zambia": r"\bzambia|lusaka",
    "Zimbabwe": r"\bzimbabwe|harare",
    "Australia": r"\baustralia|\baustralian|\babf\b|australian\s+federal\s+police|sydney|melbourne|brisbane|\bperth\b|adelaide|queensland|new\s+south\s+wales|\bnsw\b|victoria\s+police",
    "New Zealand": r"new\s+zealand|\bkiwi\b|auckland|wellington|christchurch",
    "Canada": r"\bcanada|\bcanadian|\bcbsa\b|\brcmp\b|\bgrc\b|toronto|vancouver|montr[eé]al|ontario|qu[eé]bec|alberta|british\s+columbia|\bb\.c\.\b",
    "Argentina": r"\bargentin|\bafip\b|\barca\b|gendarmer[ií]a|buenos\s+aires|rosario|\bmisiones\b|\bsalta\b|\bjujuy",
    "Chile": r"\bchile\b|\bchilean|\bchileno|santiago|valpara[ií]so|iquique|\barica\b|antofagasta|\bpdi\b",
    "Bolivia": r"\bbolivia|\bfelcn\b|santa\s+cruz|la\s+paz|cochabamba",
    "Paraguay": r"\bparagua|\bsenad\b|asunci[oó]n|ciudad\s+del\s+este",
    "Uruguay": r"\burugua|montevideo",
    "Venezuela": r"\bvenezuel|caracas|maracaibo",
    "Panama": r"\bpanam[aá]|\bcol[oó]n\b|\bsenan\b",
    "Costa Rica": r"costa\s+rica|\blim[oó]n\b|\bcaldera\b",
    "Guatemala": r"\bguatemal",
    "Honduras": r"\bhondur",
    "El Salvador": r"\bsalvador\b",
    "Nicaragua": r"\bnicaragua",
    "Dominican Republic": r"\bdominican|\brep[uú]blica\s+dominicana|\bdncd\b|santo\s+domingo|\bcaucedo",
    "Jamaica": r"\bjamaica|kingston|montego",
    "Trinidad and Tobago": r"\btrinidad",
    "Cuba": r"\bcuba\b|\bcuban\b|\bhavana|la\s+habana",
    "Haiti": r"\bhaiti|port-au-prince",
    "Poland": r"\bpoland|\bpolish|\bpolska|warsaw|gda[nń]sk",
    "Czechia": r"\bczech|prague|\bpraha",
    "Austria": r"\baustria|\bvienna|\bwien\b",
    "Switzerland": r"\bswitzerland|\bswiss\b|\bsuisse|\bschweiz|zurich|z[uü]rich|gen[eè]v",
    "Sweden": r"\bsweden|\bswedish|stockholm|g[oö]teborg|gothenburg|\btullverket",
    "Norway": r"\bnorway|\bnorwegian|\boslo\b",
    "Denmark": r"\bdenmark|\bdanish|copenhagen",
    "Finland": r"\bfinland|\bfinnish|helsinki",
    "Ireland": r"\bireland|\birish\b|dublin|rosslare|\bcork\b",
    "Greece": r"\bgreece|\bgreek\b|athens|piraeus|thessaloniki",
    "Bulgaria": r"\bbulgaria|\bsofia\b|\bkapitan\s+andreevo",
    "Romania": r"\bromania|bucharest|constan[tț]a",
    "Serbia": r"\bserbia|belgrade",
    "Hungary": r"\bhungar|budapest",
    "Croatia": r"\bcroatia|zagreb|\bploce",
    "Albania": r"\balbania|tirana|durr[eë]s",
    "Ukraine": r"\bukrain|україн|kyiv|odesa|odessa|\blviv",
    "Georgia": r"\bgeorgia\b(?!\s+(?:state|usa))|tbilisi|batumi",
    "Kazakhstan": r"\bkazakh|almaty|astana",
    "Uzbekistan": r"\buzbek|tashkent",
    "Kyrgyzstan": r"\bkyrgyz|bishkek",
    "Tajikistan": r"\btajik|dushanbe",
    "Azerbaijan": r"\bazerbaijan|\bbaku\b",
    "Armenia": r"\barmenia|yerevan",
    "Japan": r"\bjapan|\bjapanese|tokyo|\bnarita|\bosaka|\bkansai|\bnagoya",
    "Korea (Republic of)": r"south\s+korea|\bkorean?\b(?!\s+north)|\bseoul|incheon|\bbusan|\bkcs\b",
    "Taiwan": r"\btaiwan|\btaipei|kaohsiung",
    "Cambodia": r"\bcambodia|phnom\s+penh|sihanoukville",
    "Lao PDR": r"\blaos?\b|\bvientiane",
    "Myanmar": r"\bmyanmar|\bburma|\byangon|\bmandalay|\bshan\s+state",
    "Mongolia": r"\bmongolia|ulaanbaatar",
    "Israel": r"\bisrael|tel\s+aviv|\bashdod|\bhaifa",
    "Maldives": r"\bmaldiv",
    "Mauritius": r"\bmauriti",
    "Madagascar": r"\bmadagascar",
    "Fiji": r"\bfiji\b",
    "Papua New Guinea": r"papua\s+new\s+guinea|\bpng\b|port\s+moresby",
}

# Noms de pays dans les écritures non latines des éditions collectées (arabe, hindi, russe, turc, chinois,
# vietnamien) : complètent le glossaire, qui ne couvre que EN / FR / ES.
EXTRA_NAMES = {
    "Egypt": r"مصر|المصري|الشرقية|الجيزة|القاهرة|الإسكندرية|الاسكندرية|أسوان|اسوان|المنيا|سوهاج|قنا\\b|الدقهلية|الغربية|المنوفية|البحيرة|كفر الشيخ|دمياط|بورسعيد|الإسماعيلية|الاسماعيلية|السويس|مطروح|الفيوم|بني سويف|أسيوط|اسيوط|الأقصر|الاقصر|ميناء سفاجا|نويبع|مكافحة المخدرات المصرية", "Saudi Arabia": r"السعودي|Suudi|Ả Rập Xê Út|沙特|جدة|الرياض|الدمام|جازان|نجران|تبوك|الطائف|المدينة المنورة|مكة المكرمة|حائل|القصيم|عسير|ميناء جدة|منفذ الحديثة|منفذ البطحاء|الزكاة والضريبة والجمارك|هيئة الزكاة", "United Arab Emirates": r"الإمارات|الامارات|دبي|BAE\b|Dubai|Dubai|अमीरात|दुबई|阿联酋|迪拜|ОАЭ|Дуба[йя]",
    "Kuwait": r"الكويت|Kuveyt|科威特", "Qatar": r"قطر|Katar|卡塔尔", "Oman": r"سلطنة عمان|Umman|阿曼", "Bahrain": r"البحرين|Bahreyn|巴林", "Jordan": r"الأردن|الاردن|Ürdün|约旦",
    "Lebanon": r"لبنان|Lübnan|黎巴嫩|Ливан", "Syria": r"سوريا|سورية|Suriye|叙利亚|Сири[яи]", "Iraq": r"العراق|Irak\b|伊拉克|Ирак", "Yemen": r"اليمن|Yemen|也门|Йемен",
    "Libya": r"ليبيا|Libya|利比亚|Ливи", "Tunisia": r"تونس|Tunus|突尼斯|Тунис", "Algeria": r"الجزائر|Cezayir|阿尔及利亚|Алжир", "Morocco": r"المغرب|Fas\b|摩洛哥|Марокко",
    "Sudan": r"السودان|Sudan|苏丹|Судан", "Somalia": r"الصومال|Somali|索马里", "Mauritania": r"موريتانيا", "Palestine": r"فلسطين|غزة|Filistin|巴勒斯坦",
    "France": r"فرنسا|Fransa|फ्रांस|法国|Франци|Pháp\b", "Spain": r"إسبانيا|اسبانيا|İspanya|स्पेन|西班牙|Испани|Tây Ban Nha", "Italy": r"إيطاليا|ايطاليا|İtalya|इटली|意大利|Итали|Ý\b",
    "Germany": r"ألمانيا|المانيا|Almanya|जर्मनी|德国|Германи|Đức\b", "Belgium": r"بلجيكا|Belçika|बेल्जियम|比利时|Бельги|Bỉ\b", "Netherlands": r"هولندا|Hollanda|नीदरलैंड|荷兰|Нидерланд|Голланди|Hà Lan",
    "United Kingdom": r"بريطانيا|المملكة المتحدة|İngiltere|Birleşik Krallık|ब्रिटेन|英国|Великобритани|Британи|Anh\b", "United States": r"أمريكا|الولايات المتحدة|ABD\b|Amerika|अमेरिका|美国|США|Америк|Mỹ\b|Hoa Kỳ",
    "Türkiye": r"تركيا|तुर्की|土耳其|Турци|Thổ Nhĩ Kỳ", "Greece": r"اليونان|Yunanistan|希腊|Греци", "Bulgaria": r"بلغاريا|Bulgaristan|保加利亚|Болгари", "Georgia": r"Gürcistan|格鲁吉亚|Грузи",
    "Russian Federation": r"روسيا|Rusya|रूस|俄罗斯|Nga\b", "Ukraine": r"أوكرانيا|Ukrayna|यूक्रेन|乌克兰|Украин", "Kazakhstan": r"Казахстан|казахстан|Kazakistan|哈萨克斯坦|Астан|Алмат", "Uzbekistan": r"Узбекистан|Özbekistan|乌兹别克斯坦|Ташкент",
    "Kyrgyzstan": r"Кыргызстан|Киргизи|Kırgızistan|吉尔吉斯斯坦|Бишкек", "Tajikistan": r"Таджикистан|Tacikistan|塔吉克斯坦|Душанбе", "Belarus": r"Беларус|Белорусси|Belarus|白俄罗斯|Минск", "Moldova": r"Молдов|Moldova|摩尔多瓦",
    "Azerbaijan": r"Азербайджан|Azerbaycan|阿塞拜疆|Баку", "Armenia": r"Армени|Ermenistan|亚美尼亚|Ереван", "Iran": r"إيران|ايران|İran|ईरान|伊朗|Иран", "Afghanistan": r"أفغانستان|افغانستان|Afganistan|अफगानिस्तान|阿富汗|Афганистан",
    "Pakistan": r"باكستان|पाकिस्तान|巴基斯坦|Пакистан", "India": r"الهند|Hindistan|भारत|印度|Инди[яи]|Ấn Độ", "Bangladesh": r"بنغلاديش|बांग्लादेश|孟加拉", "Nepal": r"नेपाल|尼泊尔|Непал", "Sri Lanka": r"سريلانكا|श्रीलंका|斯里兰卡|Шри-Ланк",
    "Myanmar": r"म्यांमार|缅甸|Мьянм|Myanmar", "China": r"الصين|Çin\b|चीन|Кита[йя]|Trung Quốc", "Hong Kong, China": r"هونغ كونغ|香港|Гонконг|Hồng Kông", "Macau, China": r"澳门|Макао|Ma Cao", "Taiwan": r"台湾|臺灣|Тайван|Đài Loan",
    "Japan": r"اليابان|Japonya|जापान|日本|Япони|Nhật Bản", "Korea (Republic of)": r"كوريا الجنوبية|Güney Kore|दक्षिण कोरिया|韩国|Коре[яи]|Hàn Quốc", "Viet Nam": r"فيتنام|越南|Вьетнам|Việt Nam|Vietnam",
    "Thailand": r"تايلاند|Tayland|थाईलैंड|泰国|Таиланд|Thái Lan", "Malaysia": r"ماليزيا|Malezya|मलेशिया|马来西亚|Малайзи|Malaysia", "Singapore": r"سنغافورة|Singapur|सिंगापुर|新加坡|Сингапур|Singapore", "Indonesia": r"إندونيسيا|Endonezya|इंडोनेशिया|印尼|印度尼西亚|Индонези",
    "Philippines": r"الفلبين|Filipinler|फिलीपींस|菲律宾|Филиппин|Philippines", "Cambodia": r"كمبوديا|Kamboçya|कंबोडिया|柬埔寨|Камбодж|Campuchia", "Lao PDR": r"لاوس|Laos|लाओस|老挝|Лаос|Lào\b", "Mongolia": r"蒙古|Монголи",
    "Australia": r"أستراليا|استراليا|Avustralya|ऑस्ट्रेलिया|澳大利亚|Австрали|Úc\b", "New Zealand": r"نيوزيلندا|新西兰|Новая Зеланди", "Canada": r"كندا|Kanada|कनाडा|加拿大|Канад",
    "Mexico": r"المكسيك|Meksika|मेक्सिको|墨西哥|Мексик", "Brazil": r"البرازيل|Brezilya|ब्राजील|巴西|Бразили", "Colombia": r"كولومبيا|Kolombiya|कोलंबिया|哥伦比亚|Колумби", "Peru": r"بيرو|秘鲁|Перу", "Ecuador": r"الإكوادور|Ekvador|厄瓜多尔|Эквадор",
    "Argentina": r"الأرجنتين|Arjantin|阿根廷|Аргентин", "Chile": r"تشيلي|Şili|智利|Чили", "Venezuela": r"فنزويلا|委内瑞拉|Венесуэл", "Bolivia": r"بوليفيا|玻利维亚|Боливи", "Panama": r"بنما|巴拿马|Панам", "Dominican Republic": r"الدومينيكان|多米尼加",
    "Nigeria": r"نيجيريا|Nijerya|नाइजीरिया|尼日利亚|Нигери", "Kenya": r"كينيا|肯尼亚|Кени", "South Africa": r"جنوب أفريقيا|جنوب افريقيا|Güney Afrika|दक्षिण अफ्रीका|南非|ЮАР|Южная Африк", "Ethiopia": r"إثيوبيا|اثيوبيا|Etiyopya|埃塞俄比亚|Эфиопи",
    "Ghana": r"غانا|加纳|Ган[аы]\b", "Senegal": r"السنغال|塞内加尔|Сенегал", "Tanzania": r"تنزانيا|坦桑尼亚|Танзани", "Uganda": r"أوغندا|乌干达|Уганд", "Mozambique": r"موزمبيق|莫桑比克|Мозамбик", "Cameroon": r"الكاميرون|喀麦隆|Камерун",
    "Poland": r"بولندا|Polonya|波兰|Польш", "Czechia": r"التشيك|Çekya|捷克|Чехи", "Romania": r"رومانيا|Romanya|罗马尼亚|Румыни", "Serbia": r"صربيا|Sırbistan|塞尔维亚|Серби", "Hungary": r"المجر|Macaristan|匈牙利|Венгри",
    "Austria": r"النمسا|Avusturya|奥地利|Австри", "Switzerland": r"سويسرا|İsviçre|瑞士|Швейцари", "Sweden": r"السويد|İsveç|瑞典|Швеци", "Norway": r"النرويج|Norveç|挪威|Норвеги", "Denmark": r"الدنمارك|Danimarka|丹麦|Дани[яи]\b",
    "Finland": r"فنلندا|Finlandiya|芬兰|Финлянди", "Ireland": r"أيرلندا|İrlanda|爱尔兰|Ирланди", "Portugal": r"البرتغال|Portekiz|葡萄牙|Португали", "Albania": r"ألبانيا|Arnavutluk|阿尔巴尼亚|Албани", "Croatia": r"كرواتيا|Hırvatistan|克罗地亚|Хорвати",
    "Israel": r"إسرائيل|اسرائيل|İsrail|以色列|Израил", "Maldives": r"المالديف|मालदीव|马尔代夫|Мальдив",
}
for _k, _rx in EXTRA_NAMES.items():
    ALIASES[_k] = (ALIASES[_k] + "|" + _rx) if _k in ALIASES else _rx

# Repli par domaine national du média ; .gov et .mil = États-Unis. Pas de repli pour .com, .net, .org, .info.
TLD_COUNTRY = {"ae": "United Arab Emirates", "af": "Afghanistan", "al": "Albania", "am": "Armenia", "ao": "Angola", "ar": "Argentina", "at": "Austria", "au": "Australia", "az": "Azerbaijan", "ba": "Bosnia and Herzegovina", "bd": "Bangladesh", "be": "Belgium", "bg": "Bulgaria", "bh": "Bahrain", "bo": "Bolivia", "br": "Brazil", "by": "Belarus", "ca": "Canada", "ch": "Switzerland", "cl": "Chile", "cm": "Cameroon", "cn": "China", "co": "Colombia", "cr": "Costa Rica", "cu": "Cuba", "cy": "Cyprus", "cz": "Czechia", "de": "Germany", "dk": "Denmark", "do": "Dominican Republic", "dz": "Algeria", "ec": "Ecuador", "ee": "Estonia", "eg": "Egypt", "es": "Spain", "et": "Ethiopia", "fi": "Finland", "fr": "France", "ge": "Georgia", "gh": "Ghana", "gr": "Greece", "gt": "Guatemala", "hk": "Hong Kong, China", "hn": "Honduras", "hr": "Croatia", "hu": "Hungary", "id": "Indonesia", "ie": "Ireland", "il": "Israel", "in": "India", "iq": "Iraq", "ir": "Iran", "is": "Iceland", "it": "Italy", "jm": "Jamaica", "jo": "Jordan", "jp": "Japan", "ke": "Kenya", "kg": "Kyrgyzstan", "kh": "Cambodia", "kr": "Korea (Republic of)", "kw": "Kuwait", "kz": "Kazakhstan", "lb": "Lebanon", "lk": "Sri Lanka", "lt": "Lithuania", "lv": "Latvia", "ly": "Libya", "ma": "Morocco", "md": "Moldova", "mk": "North Macedonia", "mm": "Myanmar", "mn": "Mongolia", "mo": "Macau, China", "mt": "Malta", "mu": "Mauritius", "mv": "Maldives", "mx": "Mexico", "my": "Malaysia", "mz": "Mozambique", "ng": "Nigeria", "ni": "Nicaragua", "nl": "Netherlands", "no": "Norway", "np": "Nepal", "nz": "New Zealand", "om": "Oman", "pa": "Panama", "pe": "Peru", "ph": "Philippines", "pk": "Pakistan", "pl": "Poland", "pt": "Portugal", "py": "Paraguay", "qa": "Qatar", "ro": "Romania", "rs": "Serbia", "ru": "Russian Federation", "sa": "Saudi Arabia", "sd": "Sudan", "se": "Sweden", "sg": "Singapore", "si": "Slovenia", "sk": "Slovakia", "sn": "Senegal", "sv": "El Salvador", "sy": "Syria", "th": "Thailand", "tj": "Tajikistan", "tn": "Tunisia", "tr": "Türkiye", "tt": "Trinidad and Tobago", "tw": "Taiwan", "tz": "Tanzania", "ua": "Ukraine", "ug": "Uganda", "uk": "United Kingdom", "uy": "Uruguay", "uz": "Uzbekistan", "ve": "Venezuela", "vn": "Viet Nam", "ye": "Yemen", "za": "South Africa", "zm": "Zambia", "zw": "Zimbabwe", "gov": "United States", "mil": "United States"}
# Repli par édition Google News, seulement pour les langues parlées dans un seul pays de la liste
EDITION_COUNTRY = {"IN:hi": "India", "VN:vi": "Viet Nam", "TR:tr": "Türkiye", "CN:zh-Hans": "China", "HK:zh-Hant": "Hong Kong, China", "BR:pt-419": "Brazil", "PT:pt-150": "Portugal", "NL:nl": "Netherlands", "SK:sk": "Slovakia", "SE:sv": "Sweden", "DK:da": "Denmark", "NO:no": "Norway", "JP:ja": "Japan", "KR:ko": "Korea (Republic of)", "TH:th": "Thailand", "ID:id": "Indonesia", "PL:pl": "Poland", "CZ:cs": "Czechia", "HU:hu": "Hungary", "RO:ro": "Romania", "GR:el": "Greece", "IL:he": "Israel", "FI:fi": "Finland", "UA:uk": "Ukraine", "BG:bg": "Bulgaria", "RS:sr": "Serbia", "IT:it": "Italy"}

REGIONS = {'India': 'odisha|orissa|bihar|uttar\\s+pradesh|madhya\\s+pradesh|andhra|telangana|tamil\\s+nadu|karnataka|rajasthan|haryana|jharkhand|chhattisgarh|uttarakhand|himachal|tripura|meghalaya|nagaland|arunachal|sikkim|goa\\b|jammu|kashmir|ladakh|west\\s+bengal|siliguri|guwahati|imphal|aizawl|agartala|lucknow|patna|bhopal|jaipur|chandigarh|ahmedabad|surat|pune|nagpur|visakhapatnam|kochi|cochin|thiruvananthapuram|coimbatore|madurai|bhubaneswar|ranchi|raipur|indore|amritsar|ludhiana|attari|wagah|\\bcrore|\\blakh|\\brs\\.?\\s*\\d|₹', 'Nigeria': '\\bogun\\b|\\boyo\\b|\\bondo\\b|\\bekiti\\b|\\bosun\\b|\\bedo\\b|\\bdelta\\s+state|\\brivers\\s+state|\\bimo\\b|\\babia\\b|\\banambra\\b|\\benugu\\b|\\bebonyi\\b|\\bcross\\s+river|\\bakwa\\s+ibom|\\bbayelsa|\\bkaduna|\\bkatsina|\\bkebbi|\\bsokoto|\\bzamfara|\\bjigawa|\\bbauchi|\\bgombe|\\bborno|\\byobe|\\badamawa|\\btaraba|\\bplateau\\s+state|\\bnasarawa|\\bniger\\s+state|\\bkwara|\\bkogi|\\bbenue|\\bfct\\b|\\bseme\\b|\\bidiroko|\\bnaira|\\bn\\d[\\d,.]*\\s*(?:million|billion|m\\b|bn\\b)|\\bcustoms\\s+area\\s+command|\\bfou\\s+zone|\\bcomptroller', 'Brazil': '\\bpar[aá]\\b|\\bparaná|\\bamazonas|\\bamap[aá]|\\brond[oô]nia|\\broraima|\\bacre\\b|\\btocantins|\\bmaranh[aã]o|\\bpiau[ií]|\\bcear[aá]|\\brio\\s+grande|\\bpara[ií]ba|\\bpernambuco|\\balagoas|\\bsergipe|\\bbahia|\\bminas\\s+gerais|\\besp[ií]rito\\s+santo|\\bmato\\s+grosso|\\bgoi[aá]s|\\bsanta\\s+catarina|\\bfoz\\s+do\\s+igua[cç]u|\\bcorumb[aá]|\\bponta\\s+por[aã]|\\bmanaus|\\bbel[eé]m|\\bfortaleza|\\brecife|\\bsalvador\\b|\\bcuritiba|\\bporto\\s+alegre|\\bgoi[aâ]nia|\\bcampinas|\\br\\$', 'Mexico': '\\bsonora|\\bsinaloa|\\bchihuahua|\\bcoahuila|\\bnuevo\\s+le[oó]n|\\btamaulipas|\\bbaja\\s+california|\\bjalisco|\\bmichoac[aá]n|\\bguanajuato|\\bquer[eé]taro|\\bveracruz|\\boaxaca|\\bchiapas|\\bguerrero|\\bpuebla|\\bhidalgo|\\byucat[aá]n|\\bquintana\\s+roo|\\bcampeche|\\btabasco|\\bzacatecas|\\bdurango|\\bnayarit|\\bcolima|\\bmorelos|\\btlaxcala|\\baguascalientes|\\bedomex|\\bcdmx|\\bmonterrey|\\bguadalajara|\\bciudad\\s+ju[aá]rez|\\bnogales|\\breynosa|\\bmatamoros|\\bnuevo\\s+laredo|\\bmexicali|\\bfgr\\b|\\bsedena|\\bsemar\\b|\\bguardia\\s+nacional', 'Colombia': '\\bantioquia|\\bvalle\\s+del\\s+cauca|\\bnari[ñn]o|\\bcauca\\b|\\bmeta\\b|\\bsantander|\\bboyac[aá]|\\bcundinamarca|\\btolima|\\bhuila|\\bc[oó]rdoba\\b|\\bsucre\\b|\\bbol[ií]var|\\bmagdalena|\\bla\\s+guajira|\\bcesar\\b|\\batl[aá]ntico|\\bcaquet[aá]|\\bputumayo|\\bchoc[oó]|\\barauca|\\bcasanare|\\bvichada|\\bguaviare|\\btumaco|\\bbuenaventura|\\bc[uú]cuta|\\bbucaramanga|\\bpereira|\\bmanizales|\\bsanta\\s+marta|\\bej[eé]rcito\\s+nacional|\\barmada\\s+(?:de\\s+)?colombia|\\bpolic[ií]a\\s+antinarc[oó]ticos', 'Argentina': '\\bbuenos\\s+aires|\\bc[oó]rdoba\\b|\\bsanta\\s+fe\\b|\\bmendoza|\\btucum[aá]n|\\bsalta\\b|\\bjujuy|\\bmisiones|\\bcorrientes|\\bentre\\s+r[ií]os|\\bchaco\\b|\\bformosa|\\bsantiago\\s+del\\s+estero|\\bcatamarca|\\bla\\s+rioja|\\bsan\\s+juan\\b|\\bsan\\s+luis|\\bneuqu[eé]n|\\br[ií]o\\s+negro|\\bchubut|\\bsanta\\s+cruz\\b|\\btierra\\s+del\\s+fuego|\\bla\\s+pampa|\\brosario|\\bgendarmer[ií]a\\s+nacional|\\bprefectura\\s+naval|\\baduana\\s+argentina', 'Canada': '\\bontario|\\bqu[eé]bec|\\bquebec|\\balberta|\\bbritish\\s+columbia|\\bmanitoba|\\bsaskatchewan|\\bnova\\s+scotia|\\bnew\\s+brunswick|\\bnewfoundland|\\bprince\\s+edward|\\byukon|\\bnunavut|\\bhalifax|\\bwinnipeg|\\bcalgary|\\bedmonton|\\bottawa|\\bsurrey\\b|\\bbrampton|\\bmississauga|\\bhamilton\\s+police|\\bpeel\\s+(?:police|regional)|\\byork\\s+regional|\\bopp\\b|\\bsq\\b|\\bs[uû]ret[eé]\\s+du\\s+qu[eé]bec', 'Türkiye': '\\badana|\\badıyaman|\\bafyon|\\bağrı|\\baksaray|\\bamasya|\\bankara|\\bantalya|\\bardahan|\\bartvin|\\baydın|\\bbalıkesir|\\bbartın|\\bbatman|\\bbayburt|\\bbilecik|\\bbingöl|\\bbitlis|\\bbolu|\\bburdur|\\bbursa|\\bçanakkale|\\bçankırı|\\bçorum|\\bdenizli|\\bdiyarbakır|\\bdüzce|\\bedirne|\\belazığ|\\berzincan|\\berzurum|\\beskişehir|\\bgaziantep|\\bgiresun|\\bgümüşhane|\\bhakkari|\\bhatay|\\bığdır|\\bısparta|\\bistanbul|\\bizmir|\\bkahramanmaraş|\\bkarabük|\\bkaraman|\\bkars\\b|\\bkastamonu|\\bkayseri|\\bkilis|\\bkırıkkale|\\bkırklareli|\\bkırşehir|\\bkocaeli|\\bkonya|\\bkütahya|\\bmalatya|\\bmanisa|\\bmardin|\\bmersin|\\bmuğla|\\bmuş\\b|\\bnevşehir|\\bniğde|\\bordu\\b|\\bosmaniye|\\brize|\\bsakarya|\\bsamsun|\\bsiirt|\\bsinop|\\bsivas|\\bşanlıurfa|\\bşırnak|\\btekirdağ|\\btokat|\\btrabzon|\\btunceli|\\buşak|\\bvan\\b(?=.*(?:uyuşturucu|kaçak|ele geçir))|\\byalova|\\byozgat|\\bzonguldak|\\bkapıkule|\\bhabur|\\bcilvegözü|\\bkaçakçılık', 'Pakistan': '\\bsindh|\\bbalochistan|\\bkhyber\\s+pakhtunkhwa|\\bkpk\\b|\\bgilgit|\\bazad\\s+kashmir|\\bhyderabad\\s+(?:sindh|police)|\\bsukkur|\\bmultan|\\bfaisalabad|\\brawalpindi|\\bgujranwala|\\bsialkot|\\bdera\\s+ismail|\\bturbat|\\bpanjgur|\\bmakran|\\bpasni|\\bjiwani|\\bcoastguards?\\b|\\bfrontier\\s+corps|\\bexcise\\s+(?:and\\s+taxation\\s+)?(?:police|department)|\\brs\\s*\\d[\\d,.]*\\s*(?:million|billion|crore|lakh)', 'Iraq': '\\bal-?anbar|\\banbar\\b|\\bbasra|\\bnineveh|\\bmosul|\\bkirkuk|\\berbil|\\bsulaymaniyah|\\bdohuk|\\bduhok|\\bdiyala|\\bkarbala|\\bnajaf|\\bwasit|\\bmaysan|\\bdhi\\s+qar|\\bmuthanna|\\bbabil|\\bbabylon|\\bsalah\\s+al-?din|\\bديالى|\\bالأنبار|\\bالبصرة|\\bنينوى|\\bكركوك|\\bأربيل|\\bكربلاء|\\bالنجف|\\bواسط|\\bميسان|\\bذي قار|\\bالمثنى|\\bبابل|\\bصلاح الدين|\\bالسليمانية|\\bدهوك', 'Oman': '\\bsalalah|\\bsohar|\\bmusandam|\\bdhofar|\\bduqm|\\bsur\\b|\\bibri|\\bnizwa|\\bصلالة|\\bصحار|\\bمسندم|\\bظفار|\\bالدقم|\\bشرطة عمان|\\bالجمارك العمانية', 'Malta': '\\bmalta|\\bmaltese|\\bgozo', 'Philippines': '\\bquezon|\\bcavite|\\blaguna|\\bbatangas|\\bpampanga|\\bbulacan|\\brizal\\b|\\bzamboanga|\\bcagayan|\\biloilo|\\bbacolod|\\bbaguio|\\bpalawan|\\bleyte|\\bsamar|\\bnegros|\\bbohol|\\bsulu\\b|\\btawi-?tawi|\\bmaguindanao|\\bcotabato|\\bgeneral\\s+santos|\\bpasay|\\bparañaque|\\bmakati|\\btaguig|\\bcaloocan|\\bvalenzuela|\\bmarikina|\\bshabu|\\bbarangay|\\b₱|\\bphp\\s*\\d', 'Indonesia': '\\bjawa|\\bjava\\b|\\bsumatra|\\bsumatera|\\bkalimantan|\\bsulawesi|\\bpapua\\b|\\baceh|\\bbanten|\\blampung|\\bbengkulu|\\bjambi|\\bmaluku|\\bntt\\b|\\bntb\\b|\\bbandung|\\bsemarang|\\byogyakarta|\\bmakassar|\\bpalembang|\\bpekanbaru|\\bpontianak|\\bbanjarmasin|\\bbalikpapan|\\bsamarinda|\\bmanado|\\bdenpasar|\\bsoekarno-?hatta|\\btanjung\\s+priok|\\bpolri|\\bpolda\\b|\\bpolres|\\bbnn\\b|\\brp\\s*\\d', 'Peru': '\\btrujillo|\\bchiclayo|\\bpiura|\\barequipa|\\bcusco|\\bcuzco|\\bpuno\\b|\\btacna|\\btumbes|\\bhuancayo|\\bayacucho|\\bvraem|\\bpucallpa|\\biquitos|\\btarapoto|\\bhu[aá]nuco|\\bapur[ií]mac|\\bica\\b|\\bchimbote|\\bjorge\\s+ch[aá]vez|\\bdirandro|\\bpnp\\b|\\bs\\/\\s*\\d', 'Chile': '\\bantofagasta|\\biquique|\\barica|\\bcalama|\\bcopiap[oó]|\\bla\\s+serena|\\bcoquimbo|\\bvalpara[ií]so|\\bvi[ñn]a\\s+del\\s+mar|\\bsan\\s+antonio\\b|\\brancagua|\\btalca|\\bconcepci[oó]n|\\btemuco|\\bpuerto\\s+montt|\\bpunta\\s+arenas|\\bchacalluta|\\bcolchane|\\bcarabineros|\\bpdi\\b|\\bfiscal[ií]a\\s+regional', 'Ecuador': '\\bguayas|\\bmanab[ií]|\\besmeraldas|\\bel\\s+oro\\b|\\blos\\s+r[ií]os|\\bpichincha|\\bazuay|\\bcuenca|\\bmachala|\\bmanta\\b|\\bportoviejo|\\bdur[aá]n|\\bposorja|\\bcontecon|\\bfuerzas\\s+armadas\\s+del\\s+ecuador|\\bpolic[ií]a\\s+nacional\\s+del\\s+ecuador', 'Dominican Republic': '\\bban[ií]\\b|\\bsantiago\\s+de\\s+los\\s+caballeros|\\bpuerto\\s+plata|\\bla\\s+romana|\\bsan\\s+pedro\\s+de\\s+macor[ií]s|\\bhig[uü]ey|\\bbarahona|\\bpedernales|\\bdajab[oó]n|\\bmontecristi|\\bsaman[aá]|\\bsan\\s+crist[oó]bal|\\bboca\\s+chica|\\bpunta\\s+cana|\\bhaina|\\bcaucedo|\\bmultimodal\\s+caucedo|\\bdncd\\b|\\bcesfront', 'Spain': '\\bgalicia|\\bandaluc[ií]a|\\bcatalu[ñn]a|\\bcataluña|\\bcatalunya|\\bvalenciana|\\bmurcia|\\bextremadura|\\bcastilla|\\barag[oó]n|\\bnavarra|\\bpa[ií]s\\s+vasco|\\beuskadi|\\bcantabria|\\basturias|\\bla\\s+rioja|\\bbaleares|\\bmallorca|\\bibiza|\\bcanarias|\\btenerife|\\bgran\\s+canaria|\\blanzarote|\\bfuerteventura|\\bc[aá]diz|\\bhuelva|\\bsevilla|\\bm[aá]laga|\\bgranada|\\balmer[ií]a|\\bmarbella|\\bestepona|\\bla\\s+l[ií]nea|\\bsanl[uú]car|\\bbarbate|\\bvigo|\\bcoru[ñn]a|\\bpontevedra|\\bbilbao|\\bzaragoza|\\balicante|\\bcastell[oó]n|\\btarragona|\\bgirona|\\blleida|\\bguardia\\s+civil|\\bpolic[ií]a\\s+nacional|\\bmossos|\\bertzaintza|\\bagencia\\s+tributaria|\\bvigilancia\\s+aduanera', 'Egypt': '|\\bgovernorate|\\bcairo|\\bgiza|\\balexandria|\\bsuez|\\bismailia|\\bport\\s+said|\\bdamietta|\\bsohag|\\bqena|\\bluxor|\\baswan|\\bminya|\\bassiut|\\basyut|\\bbeni\\s+suef|\\bfayoum|\\bsharqia|\\bgharbia|\\bdakahlia|\\bmenoufia|\\bbeheira|\\bkafr\\s+el-?sheikh|\\bmatrouh|\\bsalloum|\\bnuweiba|\\bsafaga|\\bain\\s+sokhna|\\bel\\s+dabaa|\\bhalayeb'}
for _k, _rx in REGIONS.items():
    _rx = _rx.lstrip('|')
    ALIASES[_k] = (ALIASES[_k] + '|' + _rx) if _k in ALIASES else _rx

AGENCY_WORDS = re.compile(r"customs|douane|aduana|alf[aâ]ndega|zoll|gümrük|海关|جمارك|таможн|police|polic[ií]a|polizei|gendarmerie|border|frontera|fronti[eè]re", re.I)


def load_countries():
    """Liste officielle (DimCountry) + alias ; retourne [(Name_EN, regex)] ordonnée des plus précis aux noms."""
    d = pd.read_excel(SRC / "WCO_Dashboard_Translations_Template.xlsx", sheet_name="DimCountry", keep_default_na=False)
    pats = []
    for _, r in d.iterrows():
        names = set()
        for col in ("Name_EN", "Name_FR", "Name_ES"):
            n = str(r[col]).strip()
            if not n: continue
            names.add(n)
            short = re.split(r"\s*[,(]", n)[0].strip()           # "Afghanistan, Islamic Republic of" -> "Afghanistan"
            if len(short) > 3: names.add(short)
        rx = "|".join(r"\b" + re.escape(fold(n)) + r"\b" for n in sorted(names, key=len, reverse=True) if len(n) > 3)
        extra = ALIASES.get(r["Name_EN"]) or ALIASES.get(re.split(r"\s*[,(]", r["Name_EN"])[0])
        if extra: rx = extra + "|" + rx
        if rx: pats.append((r["Name_EN"], re.compile(rx, re.I)))
    # Les alias restants (noms non présents sous cette forme dans DimCountry)
    known = {p[0] for p in pats}
    for name, rx in ALIASES.items():
        if name not in known and not any(fold(name) == fold(k) for k in known):
            pats.append((name, re.compile(rx, re.I)))
    return pats


def find_country(title, summary, cpats):
    """Pays de la saisie : premier pays nommé dans le titre, sinon dans le résumé."""
    for txt in (fold(title), fold(summary)):
        best = None
        for name, rx in cpats:
            m = rx.search(txt)
            if m and (best is None or m.start() < best[0]):
                best = (m.start(), name)
        if best: return best[1]
    return None


# ---------------------------------------------------------------- 3. transport, quantité
TRANSPORT = [  # ordre = priorité ; libellés = clés déjà traduites dans le glossaire
    ("Post/express", r"\bparcels?\b|\bmail\b|postal|\bpost\s+office|courier\s+(?:parcel|package|company)|express\s+(?:cargo|consignment|parcel|shipment)|\bcolis\b|paquete\s+postal|encomienda|correos?\b|\bpackages?\b|\bdhl\b|fedex|\bups\b|\bems\b|\baramex|bpost|royal\s+mail|la\s+poste|auspost|canada\s+post|pakete?\b|poststück|postsendung|طرد|طرود|بريد سريع|شحنة بريدية|посылк|почтов|бандерол|\bkargo\b|posta gönderisi|快递|包裹|邮包|पार्सल|कूरियर|डाक|bưu phẩm|bưu kiện|chuyển phát nhanh|pacc[oh]i?\s+postal|postale|pakket|postpakket|encomendas?\b|paqueter[ií]a"),
    ("Air - passenger", r"passenger|traveller|traveler|luggage|baggage|suitcase|swallowed|body\s+pack|ingested|capsules?\s+in|voyageur|valise|bagage|pasajer|maleta|equipaje|passageir|bagagem|yolcu|bavul|مسافر|حقيبة|пассажир|багаж|乘客|行李"),
    ("Sea - container", r"container|conteneur|contenedor|cont[eê]iner|konteyner|حاوية|контейнер|集装箱|货柜"),
    ("Sea - vessel/small craft", r"\bboat|\bvessel|speedboat|fishing\s+(?:boat|vessel|trawler)|\byacht|\bdhow\b|narco-?sub|semi-?submersible|\blancha|embarcaci|\bbateau|\bnavire|go-?fast|\bcanoe|pirogue|\bskiff|\bsailboat|\bvoilier|\btrawler|\btanker|\bship\b|\bcargo\s+ship|\bbuque|\bnavio|\bgemi|سفينة|قارب|судн|船"),
    ("Air", r"airport|a[eé]roport|aeropuerto|aeroporto|havaliman|air\s+cargo|air\s+freight|fret\s+a[eé]rien|carga\s+a[eé]rea|\bflight|\bvol\s+(?:en\s+provenance|à\s+destination)|\bvuelo|\bvoo\b|مطار|аэропорт|机场|航班"),
    ("Sea - cargo (other)", r"\bports?\b|seaport|\bpuerto|\bporto\b|harbou?r|\bdocks?\b|\bwharf|\bliman|\bميناء|\bпорт|港口|码头"),
    ("Rail", r"\btrain\b|railway|\brail\b|ferrovi|ferrocarril|\btren\b|\bgare\b|\bestaci[oó]n\s+de\s+tren|поезд|火车"),
    ("Road", r"\btrucks?\b|\blorr(?:y|ies)|\btrailer|\bbus\b|\bcars?\b|\bvehicle|\bvan\b|\bcamion|cami[oó]n|caminh[aã]o|carretera|highway|motorway|autoroute|border\s+(?:crossing|post|checkpoint)|checkpoint|poste\s+fronti|paso\s+fronterizo|\btir\b|\bkamyon|\bara[cç]\b|شاحنة|сиденье|грузовик|卡车|货车"),
]
TRANSPORT = [(k, re.compile(p, re.I)) for k, p in TRANSPORT]

NUM = r"(\d{1,3}(?:[ ,.\u202f]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)"
ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")
QTY = re.compile(NUM + r"\s*(kilogram(?:me)?s?|kilos?|quilos?|\bkg\b|kgs\b|tonnes?|toneladas?|\btons?\b|\bt\b|grams?|gramm?[eo]s?|\bgr\b|\bg\b|pounds?|\blbs?\b|libras?|million\s+cigarettes|cigarettes|sticks|tablets?|pills|comprim[eé]s|pastillas|pilules|pieces?|pi[eè]ces|unidades|units?|litres?|liters?|litros?|كيلو\s?جرام|كيلوجرام|كيلوغرام|كيلو|كجم|كغم|كلغ|طن|جرام|غرام|किलोग्राम|किलो|क्विंटल|टन|ग्राम|кг|килограмм\w*|кило|тонн\w*|грамм\w*|公斤|千克|公吨|吨|克|キロ|トン|tấn|kilôgam)", re.I)
TO_KG = {"kg": 1, "kgs": 1, "kilo": 1, "kilos": 1, "kilogram": 1, "kilograms": 1, "kilogramme": 1, "kilogrammes": 1, "quilo": 1, "quilos": 1,
         "t": 1000, "ton": 1000, "tons": 1000, "tonne": 1000, "tonnes": 1000, "tonelada": 1000, "toneladas": 1000,
         "g": .001, "gr": .001, "gram": .001, "grams": .001, "gramme": .001, "grammes": .001, "gramo": .001, "gramos": .001,
         "pound": .4536, "pounds": .4536, "lb": .4536, "lbs": .4536, "libra": .4536, "libras": .4536,
         "كيلو جرام": 1, "كيلوجرام": 1, "كيلوغرام": 1, "كيلو": 1, "كجم": 1, "كغم": 1, "كلغ": 1, "طن": 1000, "جرام": .001, "غرام": .001,
         "किलोग्राम": 1, "किलो": 1, "क्विंटल": 100, "टन": 1000, "ग्राम": .001, "кг": 1, "кило": 1, "公斤": 1, "千克": 1, "公吨": 1000, "吨": 1000, "克": .001, "キロ": 1, "トン": 1000, "tấn": 1000, "kilôgam": 1}


def to_num(s):
    s = s.replace("\u202f", "").replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", "") if re.search(r",\d{3}(?:,\d{3})*$", s) else s.replace(",", ".")
    elif re.search(r"\.\d{3}(?:\.\d{3})*$", s):
        s = s.replace(".", "")
    try: return float(s)
    except ValueError: return None


def quantity(txt):
    """Plus grande quantité en kg trouvée dans le texte (les articles donnent souvent plusieurs chiffres),
    et à défaut la plus grande quantité en unités (comprimés, cigarettes, pièces)."""
    kg, other = None, None
    for m in QTY.finditer(txt.translate(ARABIC_DIGITS)):
        v, u = to_num(m[1]), m[2].lower()
        if u.startswith("килограмм") or u.startswith("кило"): u = "кг"
        elif u.startswith("тонн"): u = "طن"
        elif u.startswith("грамм"): u = "جرام"
        if v is None: continue
        if u in TO_KG:
            v *= TO_KG[u]
            if v < 20000 or u.startswith("t"):            # un chiffre aberrant en kg est presque toujours une autre grandeur
                kg = max(kg or 0, v)
        else:
            if u.startswith("million"): v *= 1e6; u = "cigarettes"
            other = max(other or (0, u), (v, u), key=lambda x: x[0])
    return (round(kg, 3) if kg else None), other


# ---------------------------------------------------------------- 4. tables Excel
def load_keywords():
    d = pd.read_excel(SRC / "DimCommodityKeywords.xlsx", keep_default_na=False)
    d = d[d["Status"].astype(str).str.lower() != "inactive"]
    return [(r["Commodity CEN"], r["Drug category"] or None, r["Drug level 1"] or None, r["Label"], re.compile(r["Pattern"], re.I)) for _, r in d.iterrows()]


def load_signals():
    d = pd.read_excel(SRC / "DimEcommerceSignals.xlsx", keep_default_na=False)
    return [(r["Signal"], re.compile(r["Pattern"], re.I)) for _, r in d.iterrows() if r["Signal"] != "coded_postal"]


OFFICIAL = re.compile(r"customs|douane|aduana|police|polizei|policia|gendarmerie|\.gov\b|\.gob\.|\.gc\.ca|revenue|hmrc|cbp\.|guardia|carabinieri|finanz|zoll|interpol|europol|unodc|olaf|\.mil\b|\.go\.[a-z]{2}\b|\.gov\.[a-z]{2}\b", re.I)


def load_sources():
    """Domaine -> (nom, pays, nature) depuis le registre et la liste des médias."""
    out = {}
    R = pd.read_excel(SRC / "Source_Registry_v2.xlsx", keep_default_na=False)
    for _, r in R.iterrows():
        cat = str(r["Source category"])
        out[str(r["Domain"]).lower()] = (r["Organization"] or r["Domain"], r["Country"], "customs" if cat.startswith(("Tier 1", "Tier 2")) else "media")
    M = pd.read_excel(SRC / "DimMediaOutlets.xlsx", keep_default_na=False)
    for _, r in M.iterrows():
        out.setdefault(str(r["Domain"]).lower(), (r["Domain"], r["Main seizure country"], "media"))
    return out


# ---------------------------------------------------------------- 5. extraction d'un article
SCRIPTS = [("ar", re.compile(r"[\u0600-\u06FF]")), ("hi", re.compile(r"[\u0900-\u097F]")), ("ru", re.compile(r"[\u0400-\u04FF]")), ("zh", re.compile(r"[\u4E00-\u9FFF]")), ("ja", re.compile(r"[\u3040-\u30FF]")), ("ko", re.compile(r"[\uAC00-\uD7AF]")), ("th", re.compile(r"[\u0E00-\u0E7F]")), ("he", re.compile(r"[\u0590-\u05FF]")), ("el", re.compile(r"[\u0370-\u03FF]"))]
def lang_of(a):
    """Langue de l'article : l'écriture du titre prime sur la langue de l'édition qui l'a renvoyé."""
    t = a.get("title", "")
    for code, rx in SCRIPTS:
        if rx.search(t): return code
    return a.get("lang")


def extract(a, kw, sig, cpats, sources, cat_label):
    title, summary = a.get("title", ""), a.get("summary", "")
    probe = title if SEIZE.search(title) else (summary if SEIZE.search(summary) else None)
    if probe is None or NOT_SEIZE.search(title): return None
    txt = f"{title} {summary}"
    hit = next((k for k in kw if k[4].search(title)), None) or next((k for k in kw if k[4].search(summary)), None)
    if not hit: return None
    commodity, dcat, dl1, label, _ = hit
    dom = a.get("domain") or urllib.parse.urlparse(a.get("link", "")).netloc.lower().replace("www.", "")
    if dom == "news.google.com" and a.get("source_domain"): dom = a["source_domain"]     # média réel derrière la redirection
    src_name, src_country, nature = sources.get(dom, (a.get("source") or dom, a.get("src_country") or "", "customs" if OFFICIAL.search(dom + " " + str(a.get("source", ""))) else "media"))
    country, cf = find_country(title, summary, cpats), "text"
    if not country and src_country not in ("", "International"):
        country, cf = src_country, "source"           # repli 1 : pays de la source (douane nationale, média local connu)
    if not country:
        tld = dom.rsplit(".", 1)[-1] if "." in dom else ""
        if tld in TLD_COUNTRY: country, cf = TLD_COUNTRY[tld], "domain"      # repli 2 : domaine national du média (.eg, .in, .vn ...)
    if not country:
        ed = str(a.get("query", "")).split(" | ")[0]
        if ed in EDITION_COUNTRY: country, cf = EDITION_COUNTRY[ed], "edition"   # repli 3 : édition Google News à langue nationale
    cv = next((k for k, rx in TRANSPORT if rx.search(txt)), None)
    kg, other = quantity(txt)
    found = {name for name, rx in sig if rx.search(txt)}
    if cv == "Post/express": found.add("postal_express")
    score = min(3, len(found))
    row = {"d": a.get("date"), "c": country, "co": commodity, "c1": cat_label.get(dcat, dcat) if dcat else label, "c2": dl1, "c3": label,
           "cv": cv, "q": kg, "u": "kg" if kg else None, "q2": other[0] if other else None, "u2": other[1] if other else None,
           "e": 1 if score >= 2 else 0, "es": score, "er": sorted(found) or None,
           "url": a.get("link"), "src": src_name, "st": nature, "mo": title[:160], "lang": lang_of(a), "n": 1, "cf": cf if country else None, "_dom": (a.get("source") or dom).lower()}
    if commodity != "Drugs":
        row["c1"] = label; row["c2"] = None
    return row


def merge_duplicates(rows):
    """Même pays, même marchandise, même quantité (à 10 % près) à trois jours d'écart = même saisie.
    On garde le premier article (source officielle de préférence) et on compte les reprises dans n."""
    rows.sort(key=lambda r: (r["d"] or "", 0 if r["st"] == "customs" else 1))
    kept, index = [], {}
    for r in rows:
        if not r["d"]: kept.append(r); continue
        key = (r["c"], r["c3"], round((r["q"] or r["q2"] or 0) ** 0.5))     # racine : tolérance proportionnelle
        d = dt.date.fromisoformat(r["d"])
        prev = index.get(key)
        if prev and abs((d - dt.date.fromisoformat(prev["d"])).days) <= 3 and (r["q"] or r["q2"]) is not None:
            prev["n"] += 1
            if r["st"] == "customs" and prev["st"] != "customs": prev.update({k: r[k] for k in ("url", "src", "st", "mo")})
            continue
        index[key] = r; kept.append(r)
    return kept


def main(raw, out):
    kw, sig, cpats, sources = load_keywords(), load_signals(), load_countries(), load_sources()
    c = pd.read_excel(SRC / "DimSeizureWatchDrugs.xlsx", sheet_name="CEN_categories", keep_default_na=False)
    cat_label = dict(zip(c["CEN_category"], c["Label_EN"]))      # "Psy drugs" -> "Psychotropic substances"
    rows, n_art = [], 0
    for line in open(raw, encoding="utf-8"):
        try: a = json.loads(line)
        except Exception: continue
        n_art += 1
        r = extract(a, kw, sig, cpats, sources, cat_label)
        if r: rows.append(r)
    # Repli 4, appris sur l'archive : un média dont au moins 70 % des cas datés (pays lu dans le texte)
    # concernent un même pays est traité comme média local de ce pays (au moins 8 cas). Marqué cf = "outlet".
    by_dom = {}
    for r in rows:
        if r.get("cf") == "text" and r.get("c"):
            by_dom.setdefault(r["_dom"], []).append(r["c"])
    local = {}
    for dom, cs in by_dom.items():
        top, n = max(((c, cs.count(c)) for c in set(cs)), key=lambda x: x[1])
        if len(cs) >= 8 and n / len(cs) >= 0.7: local[dom] = top
    for r in rows:
        if not r.get("c") and r["_dom"] in local:
            r["c"], r["cf"] = local[r["_dom"]], "outlet"
    for r in rows: r.pop("_dom", None)
    n_before = len(rows)
    rows = merge_duplicates(rows)
    rows = [{k: v for k, v in r.items() if v not in (None, "", 0) or k == "e"} for r in rows]
    pathlib.Path(out).parent.mkdir(parents=True, exist_ok=True)
    json.dump(rows, open(out, "w"), ensure_ascii=False, separators=(",", ":"))
    dist = {}
    for r in rows: dist[r.get("es", 0)] = dist.get(r.get("es", 0), 0) + 1
    print(f"{n_art} articles read, {n_before} seizure cases extracted, {len(rows)} after merging duplicates -> {out}")
    print("e-commerce score distribution:", dict(sorted(dist.items())), "| with country:", sum(1 for r in rows if r.get("c")), "| with kg:", sum(1 for r in rows if r.get("q")))


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else str(ROOT / "data/raw/articles.jsonl"),
         sys.argv[2] if len(sys.argv) > 2 else str(ROOT / "data/processed/events_latest.json"))
