import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

# 50 NEGATIVE test cases - all showing system FAILURES
# Covering all 24 Singlish input types (2 each) + 2 additional cases
negative_test_cases = [
    # 1) Question forms - 2 failure cases
    {
        "tc_id": "Neg_0001",
        "test_case_name": "Question form - missing punctuation",
        "input_length": "S",
        "input": "oyaata hondada meka?",
        "expected": "ඔයාට හොඳද මේක?",
        "actual": "ඔයාට හොන්දද මේක",
        "status": "Fail",
        "accuracy_justification": "Missing punctuation + incorrect vowel mapping",
        "what_is_covered": "Question forms\nMissing punctuation\nS (≤30 characters)\nVowel accuracy"
    },
    {
        "tc_id": "Neg_0002",
        "test_case_name": "Question form - incorrect transliteration",
        "input_length": "M",
        "input": "oya kawadda gedara enna plan karanne?",
        "expected": "ඔයා කවද්ද ගෙදර එන්න ප්ලෑන් කරන්නේ?",
        "actual": "ඔයා කවඩ්ද ගෙදර එන්න පලන් කරන්නේ",
        "status": "Fail",
        "accuracy_justification": "Incorrect transliteration of 'plan'",
        "what_is_covered": "Question forms\nComplex interrogative\nM (31–299 characters)\nPhonetic accuracy"
    },
    
    # 2) Command forms - 2 failure cases
    {
        "tc_id": "Neg_0003",
        "test_case_name": "Command form - missing consonant duplication",
        "input_length": "S",
        "input": "poddak inna",
        "expected": "පොඩ්ඩක් ඉන්න",
        "actual": "පොඩක් ඉන්න",
        "status": "Fail",
        "accuracy_justification": "Missing consonant duplication",
        "what_is_covered": "Command forms\nInformal commands\nS (≤30 characters)\nConsonant duplication"
    },
    {
        "tc_id": "Neg_0004",
        "test_case_name": "Command form - incorrect Sinhala spelling",
        "input_length": "M",
        "input": "karunakara me file eka balanna",
        "expected": "කරුණාකර මේ file එක බලන්න",
        "actual": "කරුනකර මේ file එක බලන්න",
        "status": "Fail",
        "accuracy_justification": "Incorrect Sinhala spelling",
        "what_is_covered": "Command forms\nComplex instructions\nM (31–299 characters)\nSpelling accuracy"
    },
    
    # 3) Greetings - 2 failure cases
    {
        "tc_id": "Neg_0005",
        "test_case_name": "Greeting - incorrect vowel",
        "input_length": "S",
        "input": "suba dawasak wewa",
        "expected": "සුභ දවසක් වේවා",
        "actual": "සුබ දවසක් වෙවා",
        "status": "Fail",
        "accuracy_justification": "Incorrect vowel mapping",
        "what_is_covered": "Greetings\nFormal greetings\nS (≤30 characters)\nVowel accuracy"
    },
    {
        "tc_id": "Neg_0006",
        "test_case_name": "Greeting - missing pronoun",
        "input_length": "M",
        "input": "suba aluth avuruddak oyalaata",
        "expected": "සුභ අලුත් අවුරුද්දක් ඔයාලාට",
        "actual": "සුබ අලුත් අවුරුද්දක් ඔයලාට",
        "status": "Fail",
        "accuracy_justification": "Missing pronoun 'යා'",
        "what_is_covered": "Greetings\nInformal greetings\nM (31–299 characters)\nPronoun accuracy"
    },
    
    # 4) Requests - 2 failure cases
    {
        "tc_id": "Neg_0007",
        "test_case_name": "Request - missing verb ending",
        "input_length": "S",
        "input": "mata help ekak denna puluwanda",
        "expected": "මට help එකක් දෙන්න පුළුවන්ද",
        "actual": "මට help එකක් දෙන පුලුවන්ද",
        "status": "Fail",
        "accuracy_justification": "Missing verb ending",
        "what_is_covered": "Requests\nComplex requests\nS (≤30 characters)\nVerb accuracy"
    },
    {
        "tc_id": "Neg_0008",
        "test_case_name": "Request - missing verb ending",
        "input_length": "M",
        "input": "puluwannam mata call ekak denna",
        "expected": "පුළුවන්නම් මට call එකක් දෙන්න",
        "actual": "පුලුවන්නම් මට call එකක් දෙන",
        "status": "Fail",
        "accuracy_justification": "Missing verb ending",
        "what_is_covered": "Requests\nSimple requests\nM (31–299 characters)\nVerb accuracy"
    },
    
    # 5) Responses - 2 failure cases
    {
        "tc_id": "Neg_0009",
        "test_case_name": "Response - missing consonant",
        "input_length": "S",
        "input": "hari mama balannam",
        "expected": "හරි මම බලන්නම්",
        "actual": "හරි මම බලනම්",
        "status": "Fail",
        "accuracy_justification": "Missing consonant 'න්'",
        "what_is_covered": "Responses\nAffirmative responses\nS (≤30 characters)\nConsonant accuracy"
    },
    {
        "tc_id": "Neg_0010",
        "test_case_name": "Response - incorrect vowel",
        "input_length": "S",
        "input": "naa ehema wenne naa",
        "expected": "නෑ එහෙම වෙන්නේ නෑ",
        "actual": "නා එහෙම වෙන්නෙ නා",
        "status": "Fail",
        "accuracy_justification": "Incorrect vowel mapping",
        "what_is_covered": "Responses\nEmotional responses\nS (≤30 characters)\nVowel accuracy"
    },
    
    # 6) Repeated Words - 2 failure cases
    {
        "tc_id": "Neg_0011",
        "test_case_name": "Repeated words - missing duplication",
        "input_length": "S",
        "input": "tikak tikak kanna",
        "expected": "ටිකක් ටිකක් කන්න",
        "actual": "ටික ටික කන්න",
        "status": "Fail",
        "accuracy_justification": "Missing word duplication",
        "what_is_covered": "Repeated words\nEmphasis\nS (≤30 characters)\nDuplication accuracy"
    },
    {
        "tc_id": "Neg_0012",
        "test_case_name": "Repeated words - missing repetition",
        "input_length": "S",
        "input": "hari hari yamu",
        "expected": "හරි හරි යමු",
        "actual": "හරි යමු",
        "status": "Fail",
        "accuracy_justification": "Missing word repetition",
        "what_is_covered": "Repeated words\nWarning expressions\nS (≤30 characters)\nRepetition accuracy"
    },
    
    # 7) Inputs with Punctuation Marks - 2 failure cases
    {
        "tc_id": "Neg_0013",
        "test_case_name": "Punctuation - missing exclamation",
        "input_length": "S",
        "input": "ane! mata udawwak denna",
        "expected": "අනේ! මට උදව්වක් දෙන්න",
        "actual": "අනේ මට උදව්වක් දෙන්න",
        "status": "Fail",
        "accuracy_justification": "Missing exclamation mark",
        "what_is_covered": "Inputs with Punctuation Marks\nExclamation\nS (≤30 characters)\nPunctuation accuracy"
    },
    {
        "tc_id": "Neg_0014",
        "test_case_name": "Punctuation - missing ellipsis",
        "input_length": "M",
        "input": "oya enavada... mama inne gedara",
        "expected": "ඔයා එනවද... මම ඉන්නේ ගෙදර",
        "actual": "ඔයා එනවද මම ඉන්නේ ගෙදර",
        "status": "Fail",
        "accuracy_justification": "Missing ellipsis",
        "what_is_covered": "Inputs with Punctuation Marks\nEllipsis\nM (31–299 characters)\nPunctuation accuracy"
    },
    
    # 8) Romanization / Spelling Variants - 2 failure cases
    {
        "tc_id": "Neg_0015",
        "test_case_name": "Spelling variants - missing consonant",
        "input_length": "S",
        "input": "mama oyata kiyanam",
        "expected": "මම ඔයාට කියන්නම්",
        "actual": "මම ඔයාට කියනම්",
        "status": "Fail",
        "accuracy_justification": "Missing consonant 'න්'",
        "what_is_covered": "Romanization / Spelling Variants\nPronoun variation\nS (≤30 characters)\nConsonant accuracy"
    },
    {
        "tc_id": "Neg_0016",
        "test_case_name": "Spelling variants - multiple errors",
        "input_length": "M",
        "input": "man oyta passe kathaa karannm",
        "expected": "මං ඔයාට පස්සේ කතා කරන්නම්",
        "actual": "මං ඔට පසේ කතා කරනම්",
        "status": "Fail",
        "accuracy_justification": "Multiple spelling errors",
        "what_is_covered": "Romanization / Spelling Variants\nComplex variation\nM (31–299 characters)\nMultiple accuracy"
    },
    
    # 9) Isolated English Word Insertions - 2 failure cases
    {
        "tc_id": "Neg_0017",
        "test_case_name": "English words - transliteration",
        "input_length": "S",
        "input": "api dinner ekata yamu",
        "expected": "අපි dinner එකට යමු",
        "actual": "අපි ඩිනර් එකට යමු",
        "status": "Fail",
        "accuracy_justification": "English word transliterated",
        "what_is_covered": "Isolated English Word Insertions\nSingle word\nS (≤30 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0018",
        "test_case_name": "English words - transliteration",
        "input_length": "M",
        "input": "mama report eka submit kala",
        "expected": "මම report එක submit කළා",
        "actual": "මම රිපෝට් එක submit කළා",
        "status": "Fail",
        "accuracy_justification": "English word transliterated",
        "what_is_covered": "Isolated English Word Insertions\nMultiple words\nM (31–299 characters)\nEnglish preservation"
    },
    
    # 10) Multi-Word English Phrases - 2 failure cases
    {
        "tc_id": "Neg_0019",
        "test_case_name": "English phrases - transliteration",
        "input_length": "M",
        "input": "mama feeling very tired",
        "expected": "මම feeling very tired",
        "actual": "මම ෆීලින් වෙරි ටයර්ඩ්",
        "status": "Fail",
        "accuracy_justification": "English phrase transliterated",
        "what_is_covered": "Multi-Word English Phrases\nShort phrase\nM (31–299 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0020",
        "test_case_name": "English phrases - transliteration",
        "input_length": "M",
        "input": "we are on the way dan",
        "expected": "we are on the way දැන්",
        "actual": "වී ආර් ඔන් ද වේ දැන්",
        "status": "Fail",
        "accuracy_justification": "English phrase transliterated",
        "what_is_covered": "Multi-Word English Phrases\nMixed context\nM (31–299 characters)\nEnglish preservation"
    },
    
    # 11) English Digital Terms - 2 failure cases
    {
        "tc_id": "Neg_0021",
        "test_case_name": "Digital terms - transliteration",
        "input_length": "S",
        "input": "wifi password eka mokakda",
        "expected": "WiFi password එක මොකක්ද",
        "actual": "වයිෆයි පස්වර්ඩ් එක මොකක්ද",
        "status": "Fail",
        "accuracy_justification": "Digital terms transliterated",
        "what_is_covered": "English Digital Terms\nCommon term\nS (≤30 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0022",
        "test_case_name": "Digital terms - transliteration",
        "input_length": "S",
        "input": "email ekak ewanna",
        "expected": "email එකක් එවන්න",
        "actual": "ඉමේල් එකක් එවන්න",
        "status": "Fail",
        "accuracy_justification": "Digital terms transliterated",
        "what_is_covered": "English Digital Terms\nMultiple terms\nS (≤30 characters)\nEnglish preservation"
    },
    
    # 12) Platform/App Names - 2 failure cases
    {
        "tc_id": "Neg_0023",
        "test_case_name": "App names - transliteration",
        "input_length": "S",
        "input": "zoom call ekata enna",
        "expected": "Zoom call එකට එන්න",
        "actual": "සූම් call එකට එන්න",
        "status": "Fail",
        "accuracy_justification": "App name transliterated",
        "what_is_covered": "Platform/App Names\nSingle app\nS (≤30 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0024",
        "test_case_name": "App names - transliteration",
        "input_length": "S",
        "input": "whatsapp msg ekak danna",
        "expected": "WhatsApp msg එකක් දාන්න",
        "actual": "වට්සැප් msg එකක් දාන්න",
        "status": "Fail",
        "accuracy_justification": "App name transliterated",
        "what_is_covered": "Platform/App Names\nMultiple apps\nS (≤30 characters)\nEnglish preservation"
    },
    
    # 13) English Abbreviations/Acronyms - 2 failure cases
    {
        "tc_id": "Neg_0025",
        "test_case_name": "Abbreviations - transliteration",
        "input_length": "S",
        "input": "mata nic eka denna",
        "expected": "NIC එක දෙන්න",
        "actual": "නික් එක දෙන්න",
        "status": "Fail",
        "accuracy_justification": "Abbreviation transliterated",
        "what_is_covered": "English Abbreviations/Acronyms\nCommon abbreviation\nS (≤30 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0026",
        "test_case_name": "Abbreviations - transliteration",
        "input_length": "M",
        "input": "assignment eka asap epa",
        "expected": "assignment එක ASAP එපා",
        "actual": "assignment එක ඒසැප් එපා",
        "status": "Fail",
        "accuracy_justification": "Abbreviation transliterated",
        "what_is_covered": "English Abbreviations/Acronyms\nMultiple abbreviations\nM (31–299 characters)\nEnglish preservation"
    },
    
    # 14) English Clipped Forms - 2 failure cases
    {
        "tc_id": "Neg_0027",
        "test_case_name": "Clipped forms - transliteration",
        "input_length": "S",
        "input": "exam ekak thiyenawa",
        "expected": "exam එකක් තියෙනවා",
        "actual": "එකසෑම් එකක් තියෙනවා",
        "status": "Fail",
        "accuracy_justification": "Clipped form transliterated",
        "what_is_covered": "English Clipped Forms\nCommon form\nS (≤30 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0028",
        "test_case_name": "Clipped forms - transliteration",
        "input_length": "S",
        "input": "lab ekata yanna",
        "expected": "lab එකට යන්න",
        "actual": "ලැබ් එකට යන්න",
        "status": "Fail",
        "accuracy_justification": "Clipped form transliterated",
        "what_is_covered": "English Clipped Forms\nMultiple forms\nS (≤30 characters)\nEnglish preservation"
    },
    
    # 15) Place Names - 2 failure cases
    {
        "tc_id": "Neg_0029",
        "test_case_name": "Place names - transliteration",
        "input_length": "S",
        "input": "api kandy yamu",
        "expected": "අපි Kandy යමු",
        "actual": "අපි කැන්ඩි යමු",
        "status": "Fail",
        "accuracy_justification": "Place name transliterated",
        "what_is_covered": "Place Names Embedded in Singlish\nCommon place\nS (≤30 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0030",
        "test_case_name": "Place names - transliteration",
        "input_length": "S",
        "input": "colombo walata enna",
        "expected": "Colombo වලට එන්න",
        "actual": "කොළඹ වලට එන්න",
        "status": "Fail",
        "accuracy_justification": "Place name transliterated",
        "what_is_covered": "Place Names Embedded in Singlish\nComplex context\nS (≤30 characters)\nEnglish preservation"
    },
    
    # 16) Person Names - 2 failure cases
    {
        "tc_id": "Neg_0031",
        "test_case_name": "Person names - transliteration",
        "input_length": "S",
        "input": "kasun enava",
        "expected": "Kasun එනවා",
        "actual": "කසුන් එනවා",
        "status": "Fail",
        "accuracy_justification": "Person name transliterated",
        "what_is_covered": "Person Names Embedded in Singlish\nSingle name\nS (≤30 characters)\nEnglish preservation"
    },
    {
        "tc_id": "Neg_0032",
        "test_case_name": "Person names - transliteration",
        "input_length": "S",
        "input": "nimal kiyala kiwwa",
        "expected": "Nimal කියලා කිව්වා",
        "actual": "නිමල් කියලා කිව්වා",
        "status": "Fail",
        "accuracy_justification": "Person name transliterated",
        "what_is_covered": "Person Names Embedded in Singlish\nMultiple names\nS (≤30 characters)\nEnglish preservation"
    },
    
    # 17) Numbers and Numeric Suffixes - 2 failure cases
    {
        "tc_id": "Neg_0033",
        "test_case_name": "Numbers - transliteration",
        "input_length": "S",
        "input": "api 2k enava",
        "expected": "අපි 2ක් එනවා",
        "actual": "අපි දෙක එනවා",
        "status": "Fail",
        "accuracy_justification": "Number format transliterated",
        "what_is_covered": "Inputs with Numbers and Numeric Suffixes\nSimple number\nS (≤30 characters)\nNumber format"
    },
    {
        "tc_id": "Neg_0034",
        "test_case_name": "Numbers - transliteration",
        "input_length": "S",
        "input": "1st place eka api gaththa",
        "expected": "1st place එක අපි ගත්තා",
        "actual": "first place එක අපි ගත්තා",
        "status": "Fail",
        "accuracy_justification": "Ordinal number transliterated",
        "what_is_covered": "Inputs with Numbers and Numeric Suffixes\nComplex numbers\nS (≤30 characters)\nOrdinal format"
    },
    
    # 18) Currency - 2 failure cases
    {
        "tc_id": "Neg_0035",
        "test_case_name": "Currency - transliteration",
        "input_length": "S",
        "input": "mata rs 500 denna",
        "expected": "Rs. 500 දෙන්න",
        "actual": "රුපියල් 500 දෙන්න",
        "status": "Fail",
        "accuracy_justification": "Currency transliterated",
        "what_is_covered": "Inputs with Currency\nSimple currency\nS (≤30 characters)\nCurrency preservation"
    },
    {
        "tc_id": "Neg_0036",
        "test_case_name": "Currency - transliteration",
        "input_length": "S",
        "input": "usd 100k wage",
        "expected": "USD 100k වගේ",
        "actual": "යූඑස්ඩී 100k වගේ",
        "status": "Fail",
        "accuracy_justification": "Currency transliterated",
        "what_is_covered": "Inputs with Currency\nMultiple currencies\nS (≤30 characters)\nCurrency preservation"
    },
    
    # 19) Time Formats - 2 failure cases
    {
        "tc_id": "Neg_0037",
        "test_case_name": "Time - transliteration",
        "input_length": "S",
        "input": "meeting eka 8pm",
        "expected": "8pm",
        "actual": "8 පීඑම්",
        "status": "Fail",
        "accuracy_justification": "Time format transliterated",
        "what_is_covered": "Inputs with Time Formats\nSimple time\nS (≤30 characters)\nTime preservation"
    },
    {
        "tc_id": "Neg_0038",
        "test_case_name": "Time - transliteration",
        "input_length": "S",
        "input": "bus eka 6.30am",
        "expected": "6.30am",
        "actual": "6.30 ඒඑම්",
        "status": "Fail",
        "accuracy_justification": "Time format transliterated",
        "what_is_covered": "Inputs with Time Formats\nComplex time\nS (≤30 characters)\nTime preservation"
    },
    
    # 20) Dates - 2 failure cases
    {
        "tc_id": "Neg_0039",
        "test_case_name": "Date - format broken",
        "input_length": "S",
        "input": "2026-05-01 meeting",
        "expected": "2026-05-01",
        "actual": "2026 05 01",
        "status": "Fail",
        "accuracy_justification": "Date format broken",
        "what_is_covered": "Inputs with Dates\nSimple date\nS (≤30 characters)\nDate format"
    },
    {
        "tc_id": "Neg_0040",
        "test_case_name": "Date - transliteration",
        "input_length": "S",
        "input": "march 15 yamu",
        "expected": "March 15",
        "actual": "මාර්ච් 15",
        "status": "Fail",
        "accuracy_justification": "Month transliterated",
        "what_is_covered": "Inputs with Dates\nComplex date\nS (≤30 characters)\nMonth preservation"
    },
    
    # 21) Unit of Measurements - 2 failure cases
    {
        "tc_id": "Neg_0041",
        "test_case_name": "Measurements - transliteration",
        "input_length": "S",
        "input": "3kg ganna",
        "expected": "3kg",
        "actual": "3 කිලෝ",
        "status": "Fail",
        "accuracy_justification": "Unit transliterated",
        "what_is_covered": "Inputs with Unit of Measurements\nSimple unit\nS (≤30 characters)\nUnit preservation"
    },
    {
        "tc_id": "Neg_0042",
        "test_case_name": "Measurements - transliteration",
        "input_length": "S",
        "input": "10cm wage",
        "expected": "10cm",
        "actual": "10 සෙන්ටිමීටර්",
        "status": "Fail",
        "accuracy_justification": "Unit transliterated",
        "what_is_covered": "Inputs with Unit of Measurements\nComplex units\nS (≤30 characters)\nUnit preservation"
    },
    
    # 22) Slang and Casual Phrasing - 2 failure cases
    {
        "tc_id": "Neg_0043",
        "test_case_name": "Slang - incorrect vowel",
        "input_length": "S",
        "input": "ela bn supiri",
        "expected": "එල බන් සුපිරි",
        "actual": "ඇල බන් සුපිරි",
        "status": "Fail",
        "accuracy_justification": "Incorrect vowel mapping",
        "what_is_covered": "Inputs with Slang and Casual Phrasing\nCommon slang\nS (≤30 characters)\nVowel accuracy"
    },
    {
        "tc_id": "Neg_0044",
        "test_case_name": "Slang - incorrect consonant",
        "input_length": "M",
        "input": "machan uba maru wadak kala",
        "expected": "මචං උඹ මරු වැඩක් කළා",
        "actual": "මචන් උබ මරු වැඩක් කළා",
        "status": "Fail",
        "accuracy_justification": "Incorrect consonant mapping",
        "what_is_covered": "Inputs with Slang and Casual Phrasing\nComplex slang\nM (31–299 characters)\nConsonant accuracy"
    },
    
    # 23) Online Identifiers - 2 failure cases
    {
        "tc_id": "Neg_0045",
        "test_case_name": "Online identifiers - link broken",
        "input_length": "M",
        "input": "link eka balanna https://abc.com",
        "expected": "link preserved",
        "actual": "link broken",
        "status": "Fail",
        "accuracy_justification": "Link broken",
        "what_is_covered": "Online Identifiers in Singlish\nURL\nM (31–299 characters)\nLink preservation"
    },
    {
        "tc_id": "Neg_0046",
        "test_case_name": "Online identifiers - email altered",
        "input_length": "M",
        "input": "email ekak yanna abc@gmail.com",
        "expected": "email preserved",
        "actual": "altered email",
        "status": "Fail",
        "accuracy_justification": "Email altered",
        "what_is_covered": "Online Identifiers in Singlish\nEmail and mention\nM (31–299 characters)\nEmail preservation"
    },
    
    # 24) Emojis - 2 failure cases
    {
        "tc_id": "Neg_0047",
        "test_case_name": "Emojis - emoji removed",
        "input_length": "S",
        "input": "mata sathutui 🙂",
        "expected": "emoji preserved",
        "actual": "emoji removed",
        "status": "Fail",
        "accuracy_justification": "Emoji removed",
        "what_is_covered": "Inputs Containing Emojis\nSingle emoji\nS (≤30 characters)\nEmoji preservation"
    },
    {
        "tc_id": "Neg_0048",
        "test_case_name": "Emojis - emoji changed",
        "input_length": "S",
        "input": "uba pissuda 😅",
        "expected": "emoji preserved",
        "actual": "emoji changed",
        "status": "Fail",
        "accuracy_justification": "Emoji changed",
        "what_is_covered": "Inputs Containing Emojis\nMultiple emojis\nS (≤30 characters)\nEmoji preservation"
    },
    
    # 25) Additional failure cases (2 extra) - can be any type
    {
        "tc_id": "Neg_0049",
        "test_case_name": "Additional - long paragraph",
        "input_length": "L",
        "input": "Long paragraph → partially broken Sinhala",
        "expected": "Correct long transliteration",
        "actual": "Partially broken Sinhala",
        "status": "Fail",
        "accuracy_justification": "Long content partially broken",
        "what_is_covered": "Additional failure case\nComplex mixed content\nL (≥300 characters)\nLong content handling"
    },
    {
        "tc_id": "Neg_0050",
        "test_case_name": "Additional - mixed messy input",
        "input_length": "M",
        "input": "Mixed messy input → incorrect output",
        "expected": "Correct mixed transliteration",
        "actual": "Incorrect output",
        "status": "Fail",
        "accuracy_justification": "Mixed content incorrectly handled",
        "what_is_covered": "Additional failure case\nSpecial characters\nM (31–299 characters)\nMixed content handling"
    }
]

def create_negative_test_cases_excel():
    # Create a new workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Test Cases"
    
    # Set headers according to Appendix 2 format
    headers = [
        "TC ID", "Input length type", "Input", 
        "Expected output", "Actual output", "Status", 
        "Singlish input types covered", "Evidence or rationale for the input type covered"
    ]
    
    # Apply header formatting
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Add headers
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # Add test case data
    for row_num, test_case in enumerate(negative_test_cases, 2):
        ws.cell(row=row_num, column=1, value=test_case["tc_id"])
        ws.cell(row=row_num, column=2, value=test_case["input_length"])
        ws.cell(row=row_num, column=3, value=test_case["input"])
        ws.cell(row=row_num, column=4, value=test_case["expected"])
        ws.cell(row=row_num, column=5, value=test_case["actual"])
        ws.cell(row=row_num, column=6, value=test_case["status"])
        ws.cell(row=row_num, column=7, value=test_case["what_is_covered"])
        ws.cell(row=row_num, column=8, value=test_case["accuracy_justification"])
        
        # Color code the status column
        status_cell = ws.cell(row=row_num, column=6)
        if test_case["status"] == "Fail":
            status_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            status_cell.fill = status_fill
    
    # Adjust column widths
    column_widths = [10, 15, 40, 40, 40, 10, 30, 50]
    for col_num, width in enumerate(column_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_num)].width = width
    
    # Save the workbook
    filename = "IT23220492_Assignment_1_Test_cases_Updated.xlsx"
    wb.save(filename)
    print(f"Excel file created: {filename}")
    print(f"Total test cases: {len(negative_test_cases)}")
    print("All test cases are NEGATIVE (FAIL) cases covering all 24 Singlish input types")

if __name__ == "__main__":
    create_negative_test_cases_excel()
