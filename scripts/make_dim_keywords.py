"""Construit sources/DimCommodityKeywords.xlsx : mots-clés multilingues -> marchandise CEN.

Une ligne par motif (expression régulière, insensible à la casse). Les colonnes drogue ne sont
remplies que pour la marchandise Drugs. L'ordre des lignes est l'ordre de priorité : le premier
motif trouvé dans le titre l'emporte, d'où les drogues précises avant les termes génériques.
Le fichier est relu par extract_rules.py ; il peut être complété à la main (colonne Status).
"""
import pandas as pd, pathlib

OUT = pathlib.Path(__file__).resolve().parents[1] / "sources" / "DimCommodityKeywords.xlsx"

# (Commodity CEN, Drug category CEN, Drug level 1, Label, pattern)
ROWS = [
    # Drogues : niveau 1 précis d'abord
    ("Drugs", "Cocaine", "Cocaine", "Cocaine", r"cocain|coca[ií]n|cocaína|kokain|cocaina|كوكايين|кокаин|可卡因|कोकीन|crack\b"),
    ("Drugs", "Opioids and Opiates", "Heroin", "Heroin", r"heroin|h[ée]ro[ií]n|eroin|هيروين|героин|海洛因|हेरोइन"),
    ("Drugs", "Opioids and Opiates", "Opium", "Opium", r"\bopium|\bopio\b|opyum|أفيون|опиум|鸦片|अफीम"),
    ("Drugs", "Opioids and Opiates", "Morphine", "Morphine", r"morphin|morfin|مورفين|морфин"),
    ("Drugs", "Opioids and Opiates", "Fentanyl", "Fentanyl", r"fentanyl|fentanil|فنتانيل|фентанил|芬太尼"),
    ("Drugs", "Opioids and Opiates", "Tramadol", "Tramadol", r"tramadol|ترامادول|трамадол|曲马多"),
    ("Drugs", "New Psychoactive Substances", "Synthetic opioids", "Nitazenes", r"nitazene|isotonitazene|metonitazene"),
    ("Drugs", "Psy drugs", "Captagon", "Captagon", r"captagon|fenetylline|kaptagon|كبتاجون|كابتاجون|كبتاغون|كابتاغون|каптагон"),
    ("Drugs", "Psy drugs", "Methamphetamine", "Methamphetamine", r"meth(?:amphetamin|anfetamin|amfetamin)|crystal\s*meth|\bmeth\b|\bice\b(?=.*(?:drug|seiz|bust))|shabu|\btina\b|yaba|ميثامفيتامين|метамфетамин|冰毒|甲基苯丙胺"),
    ("Drugs", "Psy drugs", "Amphetamine", "Amphetamine", r"(?<!meth)amphetamin|anfetamin|amfetamin|امفيتامين|أمفيتامين|(?<!мет)амфетамин|\bspeed\b"),
    ("Drugs", "Psy drugs", "MDMA", "MDMA / ecstasy", r"\bmdma\b|ecstasy|[eé]xtasis|ekstazi|اكستاسي|экстази|摇头丸|\bmolly\b|\bxtc\b"),
    ("Drugs", "Psy drugs", "Ketamine", "Ketamine", r"ketamin|кетамин|كيتامين|氯胺酮"),
    ("Drugs", "New Psychoactive Substances", "Synthetic cannabinoids", "Synthetic cannabinoids", r"synthetic\s+cannabinoid|\bspice\b|\bk2\b|cannabino[ií]des?\s+sint[eé]ticos?|спайс"),
    ("Drugs", "New Psychoactive Substances", "Cathinones", "Cathinones / mephedrone", r"cathinone|mephedrone|methylone|\bmdpv\b|alpha-?pvp|flakka|bath\s+salts|\b[34]-?mmc\b|мефедрон|卡西酮"),
    ("Drugs", "Psy drugs", "LSD", "LSD", r"\blsd\b|\bacid\s+tabs?\b"),
    ("Drugs", "Psy drugs", "Pregabalin", "Pregabalin", r"pregabalin|lyrica"),
    ("Drugs", "Cannabis", "Cannabis resin", "Cannabis resin / hashish", r"hashish|haschich|hach[ií]s|hasch|\bhash\b|resin[ae]?\s+de\s+cannabis|cannabis\s+resin|حشيش|гашиш|大麻脂|चरस"),
    ("Drugs", "Cannabis", "Cannabis herb", "Cannabis / marijuana", r"cannabis|marijuana|marihuana|maconha|ganja|\bweed\b|\bskunk\b|\bkush\b|\bbhang\b|esrar|ماريجوانا|قنب|марихуан|конопл|大麻|गांजा"),
    ("Drugs", "Khat", "", "Khat", r"\bkhat\b|\bqat\b|\bmiraa\b|القات|кат\b"),
    ("Drugs", "Psy drugs", "", "Psychotropic tablets", r"psychotropic|psicotr[oó]pic|psychotrope|tablets?\s+of|comprim[eé]s|pastillas|diazepam|alprazolam|clonazepam|benzodiazepin"),
    ("Drugs", "New Psychoactive Substances", "", "New psychoactive substance", r"synthetic\s+opioid|new\s+psychoactive|\bnps\b|nouvelles?\s+substances?\s+psychoactives?|nuevas?\s+sustancias?\s+psicoactivas?"),
    ("Drugs", "", "", "Drugs (type not stated)", r"narcotic|\bdrugs?\b|stup[eé]fiant|\bdroga|drogue|betäubungsmittel|rauschgift|uyuşturucu|مخدرات|наркотик|毒品|मादक|narc[oó]tic"),
    # Précurseurs et produits chimiques
    ("Drug precursor chemicals", "", "", "Precursor chemicals", r"precursor|pr[eé]curseur|precursores|ephedrin|pseudoephedrin|\bbmk\b|\bpmk\b|acetic\s+anhydride|anhydride\s+ac[eé]tique|sassafras|safrole|clandestine\s+(?:drug\s+)?lab"),
    ("Hazardous materials", "", "", "Hazardous chemicals", r"hazardous\s+(?:chemical|waste)|toxic\s+chemical|illegal\s+pesticide|pesticides?\s+(?:ill[eé]ga|contrefa)|plaguicidas|refrigerant|\bhfc\b|ozone-?depleting|ammonium\s+nitrate|mercury\s+(?:smuggl|seiz)|mercurio|d[eé]chets?\s+dangereux|residuos\s+peligrosos|e-?waste"),
    # Armes
    ("Weapons and explosives", "", "", "Weapons and ammunition", r"firearm|\bweapons?\b|\bguns?\b|\brifles?\b|pistol|ammunition|\bammo\b|explosive|grenade|armes?\s+(?:à|a)\s+feu|munitions?|armas?\s+de\s+fuego|municiones|arsenal|silah|mühimmat|أسلحة|ذخيرة|оружи|боеприпас|枪支|弹药|हथियार"),
    # Tabac et alcool
    ("Tobacco", "", "", "Cigarettes and tobacco", r"cigarette|cigarro|cigarrillo|\btobacco\b|\btabac\b|tabaco|sigara|tütün|shisha|chicha|hookah|\bvapes?\b|e-?cigarette|vaping|nicotine|تبغ|سجائر|сигарет|табак|香烟|烟草|सिगरेट"),
    ("Beverages", "", "", "Alcohol", r"\balcohol\b|\balcool\b|\bliquor\b|\bwhisky\b|\bwhiskey\b|\bvodka\b|\bbeer\b|\bwine\b|spiritueux|bebidas\s+alcoh[oó]licas|licor|\bbooze\b"),
    # Faune et flore
    ("Fauna and flora", "", "", "Ivory", r"\bivory\b|ivoire|marfil|marfim|elfenbein|fildişi|عاج|слоновая\s+кость|象牙|हाथी\s*दांत|tusks?"),
    ("Fauna and flora", "", "", "Rhino horn", r"rhino(?:ceros)?\s+horns?|cornes?\s+de\s+rhinoc[eé]ros|cuernos?\s+de\s+rinoceronte|犀牛角"),
    ("Fauna and flora", "", "", "Pangolin", r"pangolin|穿山甲"),
    ("Fauna and flora", "", "", "Protected timber", r"rosewood|red\s+sanders|\bkosso\b|mukula|bois\s+de\s+rose|bois\s+de\s+v[eè]ne|palissandre|palo\s+de\s+rosa|madera\s+(?:protegida|ilegal)|illegal\s+(?:timber|logging)|\btimber\b|\blogs\b|sandalwood|santal|agarwood|ébène|ebony|teak|红木|紫檀"),
    ("Fauna and flora", "", "", "Wildlife", r"wildlife|\bcites\b|protected\s+species|esp[eè]ces?\s+prot[eé]g[eé]es?|especies?\s+protegidas?|fauna\s+silvestre|faune\s+sauvage|exotic\s+(?:animal|bird|pet)|animaux\s+exotiques|reptiles?|tortoise|turtles?|tortue|parrots?|perroquet|loros?|shark\s+fins?|aletas?\s+de\s+tibur[oó]n|glass\s+eels?|civelles?|angulas|seahorse|hippocampe|sea\s+cucumber|totoaba|tiger\s+(?:skin|bone)|leopard\s+skin|bear\s+bile|coral|corail|cactus|orchid|succulent|野生动物|वन्यजीव"),
    # Biens culturels
    ("Cultural objects", "", "", "Cultural property", r"antiquit|antiq[uü]edad|artefacts?|artifacts?|archaeolog|arch[eé]olog|arqueol[oó]g|cultural\s+(?:property|heritage|goods)|biens?\s+culturels?|bienes\s+culturales|patrimoine|patrimonio|looted|idols?\s+(?:recovered|seized)|ancient\s+coins|stolen\s+(?:painting|artwork)|fossils?|fossile|f[oó]sil|manuscripts?|relics?|文物"),
    # Contrefaçons
    ("IPR", "", "", "Counterfeit goods", r"counterfeit|contrefa[cç]|falsificad|falsificação|\bfakes?\b|fake\s+(?:goods|products|branded)|knock-?offs?|piracy|pirated|imitation\s+goods|sahte|taklit|مقلدة|контрафакт|假冒|仿冒|नकली"),
    # Médicaments
    ("Medicine and pharmaceutical products", "", "", "Medicines", r"\bmedicines?\b|m[eé]dicaments?|medicamentos?|pharmaceutical|pharmaceutique|farmac[eé]utic|\bpills\b|\bviagra\b|sildenafil|anabolic|steroids?|st[eé]ro[ií]des?|esteroides|doping|dopage|\bsyrups?\b|codeine|cod[eé]ine|codeína|\bvaccines?\b|covid\s+test|أدوية|лекарств|药品|दवा"),
    # Devises et or
    ("Currency", "", "", "Currency and gold", r"\bcurrency\b|\bcash\b|banknotes?|bank\s+notes?|devises?|billets?\s+de\s+banque|divisas?|dinero\s+en\s+efectivo|efectivo|undeclared\s+(?:cash|money)|argent\s+liquide|\bgold\b|\bor\b\s+(?:saisi|de\s+contrebande)|\boro\b|\bouro\b|lingots?|bullion|gold\s+bars|precious\s+(?:metals?|stones?)|diamonds?|diamants?|diamantes|altın|döviz|ذهب|عملة|золот|валют|黄金|外币|सोना"),
    # Véhicules
    ("Other prohibitions and restrictions", "", "", "Stolen vehicles", r"stolen\s+(?:vehicles?|cars?|motorc)|v[eé]hicules?\s+vol[eé]s?|veh[ií]culos?\s+robados?|carros?\s+roubados?|ve[ií]culos?\s+roubados?|car\s+theft\s+ring"),
    # Carburant et fraude fiscale
    ("Tax and duty evasion", "", "", "Fuel", r"\bfuel\b|\bdiesel\b|\bpetrol\b|gasoline|carburant|gazole|combustible|gasolina|\boil\s+smuggl|contrebande\s+de\s+carburant|kerosene"),
    # Autres catégories fréquentes
    ("Other prohibitions and restrictions", "", "", "Sugar, rice, food", r"\bsugar\b|\brice\b|\bsucre\b|\briz\b|az[uú]car|arroz|\bflour\b|farine|harina|cooking\s+oil|huile\s+alimentaire|aceite\s+comestible|frozen\s+(?:chicken|meat)|poulet\s+congel|carne\s+congelad|foodstuffs?|denr[eé]es"),
    ("Other prohibitions and restrictions", "", "", "Fireworks", r"fireworks?|feux\s+d'artifice|fuegos\s+artificiales|pyrotechnic|p[eé]tards?|petardos?"),
]

df = pd.DataFrame(ROWS, columns=["Commodity CEN", "Drug category", "Drug level 1", "Label", "Pattern"])
df.insert(0, "Rule id", [f"KW-{i+1:03d}" for i in range(len(df))])
df["Status"] = "proposed"
df.to_excel(OUT, index=False, sheet_name="Keywords")
print(len(df), "rules ->", OUT)
