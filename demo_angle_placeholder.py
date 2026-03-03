import re
import uuid

def replace_placeholders(text):
    placeholders = {}
    def angle_replacer(match):
        placeholder = f"__ANGLE_{uuid.uuid4()}__"
        placeholders[placeholder] = match.group(0)
        return placeholder
    text = re.sub(r'<[^<>]+>', angle_replacer, text)
    return text, placeholders

def restore_placeholders(text, placeholders):
    angle_keys = [k for k in placeholders if k.startswith("__ANGLE_")]
    other_keys = [k for k in placeholders if not k.startswith("__ANGLE_")]
    for k in angle_keys:
        text = text.replace(k, placeholders[k])
    for k in other_keys:
        text = text.replace(k, placeholders[k])
    return text

input_text = "Please do not translate <KEEP_THIS> or <ALSO_KEEP>."
prepped, placeholders = replace_placeholders(input_text)
translated = prepped.replace("Please do not translate", "PLEASE DO NOT TRANSLATE")
restored = restore_placeholders(translated, placeholders)
print("Original:", input_text)
print("After placeholder replacement:", prepped)
print("After translation:", translated)
print("After restoring placeholders:", restored)
