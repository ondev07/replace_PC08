"""Model for replacement item"""

class ReplaceItem:
    """Represents a single replace item with keyword and replacement value"""
    
    def __init__(self, keyword: str, value: str):
        self.keyword = keyword
        self.value = value
        self.replace_count = 0
    
    def __repr__(self):
        return f"ReplaceItem(keyword='{self.keyword}', value='{self.value}', count={self.replace_count})"
