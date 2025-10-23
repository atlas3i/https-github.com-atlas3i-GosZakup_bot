class Filters:
    def __init__(self, min_sum, regions, keywords):
        self.min_sum = min_sum
        self.regions = [r.lower() for r in regions]
        self.keywords = [k.lower() for k in keywords]

    def match_meta(self, amount, region):
        if amount and amount < self.min_sum:
            return False
        if self.regions and region and region.lower() not in self.regions:
            return False
        return True

    def match_text_keywords(self, text):
        found = []
        if not text:
            return found
        t = text.lower()
        for kw in self.keywords:
            if kw in t:
                found.append(kw)
        return found
