import openpyxl

headers = [
    "TC ID", "Input length type", "Input", "Expected output", "Actual output", 
    "Status", "Singlish input types covered", "Evidence or rationale for the input type covered"
]

data = [
    # 1) Question forms
    ["Neg_0001", "S", "oya aeka daekkadaa?", "ඔයා ඒක දැක්කද?", "", "", "Question forms", "The overall message is a question"],
    ["Neg_0002", "M", "kohomaadaa oyaage amma daen saaneepayen innawaadaa?", "කොහොමද ඔයාගේ අම්මා දැන් සනීපයෙන් ඉන්නවාද?", "", "", "Question forms", "The overall message is a question"],
    
    # 2) Command forms
    ["Neg_0003", "S", "ikmaanata methaanata ennaa", "ඉක්මනට මෙතැනට එන්න", "", "", "Command forms", "The message is a direct command"],
    ["Neg_0004", "M", "kathaa karannaa epaa kauruwath saadda nathuwa innaa", "කතා කරන්න එපා කවුරුවත් සද්ද නැතුව ඉන්න", "", "", "Command forms", "The message is a direct command"],
    
    # 3) Greetings
    ["Neg_0005", "S", "suubha udeesaanaak wewaa oyaalaataa", "සුභ උදෑසනක් වේවා ඔයාලට", "", "", "Greetings", "The message is a greeting"],
    ["Neg_0006", "M", "theruwaan saraanaai obaataa sahaa oyaage pawule saamaataa", "තෙරුවන් සරණයි ඔබට සහ ඔයාගේ පවුලේ සැමට", "", "", "Greetings", "The message is a greeting"],
    
    # 4) Requests
    ["Neg_0007", "S", "karunaakaraa maataa me deyaak dennaa", "කරුණාකර මට මේ දෙයක් දෙන්න", "", "", "Requests", "The message is a request for help"],
    ["Neg_0008", "M", "oyaataa puluwaannaam e saalli tikaa hetaa ewaannaa", "ඔයාට පුලුවන්නම් ඒ සල්ලි ටික හෙට එවන්න", "", "", "Requests", "The message makes a polite request"],
    
    # 5) Responses
    ["Neg_0009", "S", "oow maang aekaa kaalin daekkaa", "ඔව් මං ඒක කලින් දැක්කා", "", "", "Responses", "The message is a direct response"],
    ["Neg_0010", "S", "naae maang aada ennee naae", "නෑ මං අද එන්නේ නෑ", "", "", "Responses", "The message is a response in negative"],
    
    # 6) Repeated Words
    ["Neg_0011", "S", "aapi heemiin heemiin yamu mehemaa", "අපි හෙමින් හෙමින් යමු මෙහෙම", "", "", "Repeated Words", "The word 'hemin' is repeated"],
    ["Neg_0012", "S", "aekaa thiyennee uudaa uudaa thaama neda", "ඒක තියෙන්නේ උඩ උඩ තමා නේද", "", "", "Repeated Words", "The word 'uda' is repeated"],
    
    # 7) Inputs with Punctuation Marks
    ["Neg_0013", "M", "maataa epaa welaa thiyennee! monawaada me?", "මට එපා වෙලා තියෙන්නේ! මොනවද මේ?", "", "", "Inputs with Punctuation Marks", "Uses exclamation mark and question mark"],
    ["Neg_0014", "M", "aekaa, dekaa, thunaa... mamaa enawaa yaaluwaa!", "එක, දෙක, තුන... මම එනවා යාළුවා!", "", "", "Inputs with Punctuation Marks", "Uses commas, ellipsis and exclamation mark"],
    
    # 8) Romanization / Spelling Variants
    ["Neg_0015", "S", "mn oyaath ekk trhnm ada idan", "මං ඔයාත් එක්ක තරහනම් අද ඉදන්", "", "", "Romanization / Spelling Variants", "Uses variant spellings like 'mn' and 'trhnm'"],
    ["Neg_0016", "S", "ow api ynwa hta gdra eya", "ඔව් අපි යනවා හෙට ගෙදර එයා", "", "", "Romanization / Spelling Variants", "Uses short spellings like 'ynwa' and 'gdra'"],
    
    # 9) Isolated English Word Insertions in Singlish
    ["Neg_0017", "S", "mage phone eka kadila thiyenne", "මගේ phone එක කැඩිලා තියෙන්නේ", "", "", "Isolated English Word Insertions in Singlish", "The English word 'phone' is inserted"],
    ["Neg_0018", "S", "me cake eka godak rasai", "මේ cake එක ගොඩක් රසයි", "", "", "Isolated English Word Insertions in Singlish", "The English word 'cake' is inserted"],
    
    # 10) Multi-Word English Phrases in Singlish
    ["Neg_0019", "M", "api as a team wada karamu edata", "අපි as a team වැඩ කරමු එදාට", "", "", "Multi-Word English Phrases in Singlish", "The phrase 'as a team' is embedded"],
    ["Neg_0020", "M", "oya talk to me later kiyala kiwwe neda", "ඔයා talk to me later කියලා කිව්වේ නේද", "", "", "Multi-Word English Phrases in Singlish", "The phrase 'talk to me later' is embedded"],
    
    # 11) English Digital Terms in Singlish
    ["Neg_0021", "M", "mage email eka check karanna yaluwa", "මගේ email එක check කරන්න යාළුවා", "", "", "English Digital Terms in Singlish", "Uses digital terms 'email' and 'check'"],
    ["Neg_0022", "M", "oyage account eka log wela balanna den", "ඔයාගේ account එක log වෙලා බලන්න දැන්", "", "", "English Digital Terms in Singlish", "Uses digital terms 'account' and 'log'"],
    
    # 12) Platform/App Names in Singlish
    ["Neg_0023", "M", "mata Facebook eken set wemu heta", "මට Facebook එකෙන් සෙට් වෙමු හෙට", "", "", "Platform/App Names in Singlish", "Uses platform name 'Facebook'"],
    ["Neg_0024", "M", "mama youtube eke video ekak damma", "මම youtube එකේ video එකක් දැම්මා", "", "", "Platform/App Names in Singlish", "Uses platform name 'youtube'"],
    
    # 13) English Abbreviations/Acronyms in Singlish
    ["Neg_0025", "S", "mage CV eka send kala e mail ekata", "මගේ CV එක send කළා ඒ mail එකට", "", "", "English Abbreviations/Acronyms in Singlish", "Uses abbreviation 'CV'"],
    ["Neg_0026", "S", "SLIIT ekata ada niwadu thiyenawa", "SLIIT එකට අද නිවාඩු තියෙනවා", "", "", "English Abbreviations/Acronyms in Singlish", "Uses abbreviation 'SLIIT'"],
    
    # 14) English Clipped Forms in Singlish
    ["Neg_0027", "S", "ada uni eke wada godai mata", "අද uni එකේ වැඩ ගොඩයි මට", "", "", "English Clipped Forms in Singlish", "Uses clipped form 'uni'"],
    ["Neg_0028", "M", "mata aluth app eka download karanna one", "මට අලුත් app එක download කරන්න ඕනේ", "", "", "English Clipped Forms in Singlish", "Uses clipped form 'app'"],
    
    # 15) Place Names Embedded in Singlish
    ["Neg_0029", "S", "api Kandy yamu da me dawas wala?", "අපි Kandy යමු ද මේ දවස් වල?", "", "", "Place Names Embedded in Singlish", "Uses place name 'Kandy'"],
    ["Neg_0030", "M", "mama Colombo walata giya ada ude", "මම Colombo වලට ගියා අද උදේ", "", "", "Place Names Embedded in Singlish", "Uses place name 'Colombo'"],
    
    # 16) Person Names Embedded in Singlish
    ["Neg_0031", "S", "ada Kamalth ekka giya polata", "අද Kamalත් එක්ක ගියා පොළට", "", "", "Person Names Embedded in Singlish", "Uses person name 'Kamal'"],
    ["Neg_0032", "M", "Nimal mata kathakarala kiwwa boruwak", "Nimal මට කතාකරලා කිව්වා බොරුවක්", "", "", "Person Names Embedded in Singlish", "Uses person name 'Nimal'"],
    
    # 17) Inputs with Numbers and Numeric Suffixes
    ["Neg_0033", "S", "mata 2k denna puluwanda dakkama", "මට 2ක් දෙන්න පුලුවන්ද දැක්කම", "", "", "Inputs with Numbers and Numeric Suffixes", "Uses numeric suffix '2k'"],
    ["Neg_0034", "S", "api 1weni dawase yamu meheta", "අපි 1වෙනි දවසේ යමු මෙහෙට", "", "", "Inputs with Numbers and Numeric Suffixes", "Uses numeric suffix '1weni'"],
    
    # 18) Inputs with Currency
    ["Neg_0035", "S", "eka Rs. 500k wenawa sathiye", "ඒක Rs. 500ක් වෙනවා සතියේ", "", "", "Inputs with Currency", "Uses currency format 'Rs. 500k'"],
    ["Neg_0036", "S", "mata USD 50k ewanna puluwanda?", "මට USD 50ක් එවන්න පුලුවන්ද?", "", "", "Inputs with Currency", "Uses currency format 'USD 50k'"],
    
    # 19) Inputs with Time Formats
    ["Neg_0037", "S", "ada 5.00PM wenakota enna one", "අද 5.00PM වෙනකොට එන්න ඕනේ", "", "", "Inputs with Time Formats", "Uses time format '5.00PM'"],
    ["Neg_0038", "M", "class eka 8:00 AM patangannawa adath", "class එක 8:00 AM පටන්ගන්නවා අදත්", "", "", "Inputs with Time Formats", "Uses time format '8:00 AM'"],
    
    # 20) Inputs with Dates
    ["Neg_0039", "M", "deadline eka 2026-10-15 thiyenne meke", "deadline එක 2026-10-15 තියෙන්නේ මේකෙ", "", "", "Inputs with Dates", "Uses date format '2026-10-15'"],
    ["Neg_0040", "S", "march 12 wenida free da oya?", "march 12 වෙනිදා free ද ඔයා?", "", "", "Inputs with Dates", "Uses date format 'march 12'"],
    
    # 21) Inputs with Unit of Measurements
    ["Neg_0041", "S", "pol thel liter 2k ganna", "පොල් තෙල් liter 2ක් ගන්න", "", "", "Inputs with Unit of Measurements", "Uses measurement 'liter 2k'"],
    ["Neg_0042", "S", "bara kilo 10k wage wenawa", "බර kilo 10ක් වගේ වෙනවා", "", "", "Inputs with Unit of Measurements", "Uses measurement 'kilo 10k'"],
    
    # 22) Inputs with Slang and Casual Phrasing
    ["Neg_0043", "S", "ado eka patta ban sirawata", "අඩෝ ඒක පට්ට බන් සිරාවට", "", "", "Inputs with Slang and Casual Phrasing", "Uses slang 'ado', 'patta', 'ban'"],
    ["Neg_0044", "S", "uta mala panala inne dan", "ඌට මළ පැනලා ඉන්නේ දැන්", "", "", "Inputs with Slang and Casual Phrasing", "Uses casual slang 'mala panala'"],
    
    # 23) Online Indentifiers in Singlish
    ["Neg_0045", "M", "link eka https://google.com balanna poddak", "link එක https://google.com බලන්න පොඩ්ඩක්", "", "", "Online Indentifiers in Singlish", "Uses a URL"],
    ["Neg_0046", "M", "@Ashwin mata meka mail karanna yaluwa", "@Ashwin මට මේක mail කරන්න යාළුවා", "", "", "Online Indentifiers in Singlish", "Uses an online handle '@Ashwin'"],
    
    # 24) Inputs Containing Emojis
    ["Neg_0047", "S", "eka godak lassanai 😍 yaluwa", "ඒක ගොඩක් ලස්සනයි 😍 යාළුවා", "", "", "Inputs Containing Emojis", "Uses an emoji 😍"],
    ["Neg_0048", "S", "mata godak dukai 😢 kiyanna", "මට ගොඩක් දුකයි 😢 කියන්න", "", "", "Inputs Containing Emojis", "Uses an emoji 😢"],
    
    # Remaining two (any types)
    ["Neg_0049", "M", "mokakda wela thiyenne aiye oyata me?", "මොකක්ද වෙලා තියෙන්නේ අයියේ ඔයාට මේ?", "", "", "Question forms", "The overall message is a question"],
    ["Neg_0050", "S", "ela ela api set wemu passe", "එළ එළ අපි සෙට් වෙමු පස්සේ", "", "", "Inputs with Slang and Casual Phrasing", "Uses slang 'ela ela'"],
]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = " Test cases"

# Write headers
for col, header in enumerate(headers, start=1):
    ws.cell(row=1, column=col, value=header)

# Write data
for row_idx, row_data in enumerate(data, start=2):
    for col_idx, cell_value in enumerate(row_data, start=1):
        ws.cell(row=row_idx, column=col_idx, value=cell_value)

wb.save("Assignment 1 - Test cases.xlsx")
print("Excel file created successfully.")
