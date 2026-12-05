"""레이아웃 라이브러리 (§10). deck.yaml 의 layout 이름 → 함수."""
from .cover import cover, photo_statement
from .data import big_number, chart, contrast, layers, map_slide, table, timeline
from .keyword import keyword
from .scripture import related, scripture
from .statement import big_idea, credits, prayer, question, quote, section

LAYOUTS = {
    # ID   이름
    "T1": cover, "cover": cover,
    "T2": scripture, "scripture": scripture,
    "T3": related, "related": related,
    "T4": keyword, "keyword": keyword,
    "T5": section, "section": section,
    "T6": photo_statement, "photo": photo_statement,
    "T7": big_number, "number": big_number,
    "T8": chart, "chart": chart, "table": table,
    "T9": timeline, "timeline": timeline,
    "T10": map_slide, "map": map_slide,
    "T11": contrast, "contrast": contrast,
    "T12": big_idea, "big_idea": big_idea,
    "T13": question, "question": question,
    "T14": prayer, "prayer": prayer,
    "quote": quote, "layers": layers,
    "credits": credits,
}
