"""Αναζήτηση στα ελληνικά, ανεξάρτητη από τόνους, κεφαλαία και κατάληξη.

Κανόνες:
1. Κείμενο και ερώτηση γίνονται πεζά, χωρίς τόνους/διαλυτικά, με ς -> σ, και σπάνε σε λέξεις.
2. Ταίριασμα μόνο στην ΑΡΧΗ λέξης (το «ταξί» δεν βρίσκει το «συνταξιοδοτικές»).
3. Από κάθε λέξη κόβεται η μεγαλύτερη κοινή κατάληξη (αν μένουν >= 3 γράμματα) -> «θέμα».
   - Λέξη της ερώτησης ΜΕ κατάληξη (ολόκληρη λέξη, π.χ. «νοσοκομεία»): ταιριάζει όταν
     το θέμα της είναι ίδιο με το θέμα μιας λέξης του κειμένου (νοσοκομείο, νοσοκομείων...).
   - Λέξη ΧΩΡΙΣ κατάληξη (κομμάτι λέξης, π.χ. «νοσοκομ»): ταιριάζει με κάθε λέξη που αρχίζει από αυτήν.
4. Με πολλές λέξεις στην ερώτηση πρέπει να ταιριάζουν όλες.
"""
import re
import unicodedata

# Κοινές ελληνικές καταλήξεις (χωρίς τόνους, με σ αντί για ς). Δοκιμάζεται πρώτα η μεγαλύτερη.
SUFFIXES = sorted([
    'ειων', 'ειου', 'εια', 'ειο', 'ιων', 'ιου', 'ιοσ', 'ια', 'ιο',
    'ματων', 'ματοσ', 'ματα', 'μα',
    'εισ', 'εων', 'εωσ',
    'ουσ', 'ων', 'ου', 'οσ', 'οι', 'εσ', 'ασ', 'ησ',
    'α', 'ε', 'η', 'ι', 'ο', 'υ',
], key=len, reverse=True)
MIN_STEM = 3


def normalize(s) -> str:
    """Πεζά, χωρίς τόνους και διαλυτικά, ς -> σ."""
    s = unicodedata.normalize('NFD', str(s or '').lower())
    s = ''.join(ch for ch in s if unicodedata.category(ch) != 'Mn')
    return s.replace('ς', 'σ')


def words(s) -> list[str]:
    return re.findall(r'\w+', normalize(s))


def stem(word: str) -> str:
    """Κόβει τη μεγαλύτερη κατάληξη της λίστας, αν μένουν τουλάχιστον 3 γράμματα.

    Μικρές λέξεις (θα έμεναν ακριβώς 3 γράμματα): η κατάληξη ενός γράμματος δεν κόβεται,
    αλλιώς το «ταξί» και το «τάξη» θα έδιναν την ίδια ρίζα «ταξ». Από κατάληξη 2+ γραμμάτων
    κόβεται μόνο το τελικό σ/ν, ώστε «τάξης» -> «ταξη» = «τάξη» και «χώρας» -> «χωρα» = «χώρα».
    """
    for suf in SUFFIXES:
        rest = len(word) - len(suf)
        if not word.endswith(suf) or rest < MIN_STEM:
            continue
        if rest > MIN_STEM:
            return word[:-len(suf)]
        if len(suf) >= 2 and word[-1] in 'σν':      # μικρή λέξη
            return word[:-1]
    return word


def is_whole_word(word: str) -> bool:
    """Η λέξη τελειώνει σε κατάληξη της λίστας (π.χ. «ταξί», «νοσοκομεία»), άρα είναι ολόκληρη
    λέξη και όχι κομμάτι (π.χ. «νοσοκομ»). Ισχύει και όταν η κατάληξη δεν κόβεται."""
    return any(word.endswith(suf) and len(word) - len(suf) >= MIN_STEM for suf in SUFFIXES)


def index_text(text) -> tuple[frozenset, frozenset]:
    """Προετοιμασία ενός κειμένου μία φορά: (λέξεις, θέματα λέξεων)."""
    ws = words(text)
    return frozenset(ws), frozenset(stem(w) for w in ws)


def matches(query: str, index: tuple[frozenset, frozenset]) -> bool:
    """True αν ΟΛΕΣ οι λέξεις της ερώτησης ταιριάζουν στο κείμενο (index από index_text)."""
    text_words, text_stems = index
    for q in words(query):
        s = stem(q)
        if is_whole_word(q):            # ολόκληρη λέξη: ίδιο θέμα
            if s not in text_stems:
                return False
        elif not any(w.startswith(q) for w in text_words):   # κομμάτι: αρχή λέξης
            return False
    return True


def search(query: str, indexes) -> list[bool]:
    """Για κάθε κείμενο (index_text) λέει αν ταιριάζει. Κενή ερώτηση -> όλα."""
    return [matches(query, ix) for ix in indexes]
