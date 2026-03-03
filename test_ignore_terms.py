# Test ignore terms logic for translation scripts
from deep_translator import GoogleTranslator

def ignore_terms_in_text(text, ignore_terms):
    import re
    markers = {}
    sorted_terms = sorted(ignore_terms, key=len, reverse=True)
    for idx, term in enumerate(sorted_terms):
        pattern = re.compile(re.escape(term), re.IGNORECASE)
        marker = f"__IGNORE_{idx}__"
        text, n = pattern.subn(marker, text)
        if n > 0:
            markers[marker] = term
    return text, markers

def restore_ignore_terms(text, markers):
    import re
    for marker, term in markers.items():
        # Use regex to match marker even if translation changes its format
        text = re.sub(re.escape(marker), term, text, flags=re.IGNORECASE)
    return text

source_text = "I dont Click To Pay want to Click. To Pay do Click to pay"
ignore_terms = ["Click To Pay", "Click. To Pay", "Click to pay"]

# Replace ignore terms with markers
text_for_translation, ignore_markers = ignore_terms_in_text(source_text, ignore_terms)

# Simulate translation (translate only non-ignored parts)
translated = GoogleTranslator(source='en', target='fr').translate(text_for_translation)

# Restore ignore terms
final = restore_ignore_terms(translated, ignore_markers)

print("Original:", source_text)
print("After ignore marker:", text_for_translation)
print("After translation:", translated)
print("Final output:", final)
