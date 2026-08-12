# -*- coding: utf-8 -*-
from backend.source_extractor import (
    extract_json_array,
    salvage_json_objects,
    salvage_objects_by_keys,
    _parse_model_json,
)

sample = r'''```json
[
  {
    "original_quote": "זאת חקת התורה",
    "source_location": "במדבר י\"ט ב'",
    "vocalized_text": "זֹאת חֻקַּת הַתּוֹרָה אֲשֶׁר צִוָּה יְהוָה לֵאמֹר דַּבֵּר אֶל בְּנֵי יִשְׂרָאֵל וְיִקְחוּ אֵלֶיךָ פָרָה אֲדֻמָּה תְּמִימָה אֲשֶׁר אֵין בָּהּ מוּם אֲשֶׁר לֹא עָלָה עָלֶיהָ עֹל",
    "url_link": "https://www.sefaria.org/Numbers.19.2"
  },
  {
    "original_quote": "מעלות יתרות עשו בטהר
'''

broken = r'''[
  {
    "original_quote": "זאת חקת התורה",
    "source_location": "במדבר י"ט ב'",
    "vocalized_text": "זֹאת חֻקַּת",
    "url_link": "https://www.sefaria.org/Numbers.19.2"
  },
  {
    "original_quote": "ברכות",
    "source_location": "ברכות ה ע"א",
    "vocalized_text": "אָמַר רַב",
    "url_link": "https://www.sefaria.org/Berakhot.5a"
  },
  {
    "original_quote": "מעלות יתרות עשו בטהר
'''

# Build ~118 lines to mimic user error position
big = "[\n"
for i in range(40):
    big += f'''  {{
    "original_quote": "ציטוט מספר {i} עם י"ט",
    "source_location": "במדבר י"ט ב'",
    "vocalized_text": "טֶקְסְט",
    "url_link": "https://www.sefaria.org/Numbers.19.2"
  }},
'''
big += '''  {
    "original_quote": "מעלות יתרות עשו בטהר
'''

for name, text in [("sample", sample), ("broken", broken), ("big", big)]:
    print("===", name, "===")
    print("salvage", len(salvage_json_objects(text)))
    print("by_keys", len(salvage_objects_by_keys(text)))
    print("extract", len(extract_json_array(text)))
    print("parse", len(_parse_model_json(text)))
    print()
