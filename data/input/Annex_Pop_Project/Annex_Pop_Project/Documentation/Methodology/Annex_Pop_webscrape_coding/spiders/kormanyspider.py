import scrapy
from transcripts.items import TranscriptsItemHungary


class KormanySpider(scrapy.Spider):
    name = 'hungary'
    domain_url = 'http://www.kormany.hu'
    base_url = 'http://www.kormany.hu/en/the-prime-minister/the-prime-minister-s-speeches?items=30&page=1'

    def start_requests(self):
        yield scrapy.Request(url=self.base_url, callback=self.parse)

    def parse(self, response):
        transcripts = response.xpath('//div[@id="ListArticles"]/div/h2/a/@href').extract()
        if len(transcripts) == 0:
            self.logger.error('No elements found on the current page')
        self.logger.info('loading the items with scraped data...')

        for url in transcripts:
            transcript_url = self.domain_url + '/' + url
            yield scrapy.Request(url=transcript_url, callback=self.parse_item)

        # request for next page
        next_page = response.css('a.next')
        if next_page:
            next_url = self.domain_url + response.xpath('//a[@class="next"]/@href').extract_first()
            yield scrapy.Request(url=next_url, callback=self.parse)


    def parse_item(self, response):
        date        = response.css('#Content > div.article-head.clr > h4::text').extract_first()
        place       = response.css('#Content > div.article-body > div.article-content > p.lead::text').extract_first()
        title       = response.css('#Content > div.article-head.clr > h1::text').extract_first()
        summary     = ""
        transcript  = response.css('#Content > div.article-body > div.article-content > p::text').extract()[1:]

        transcript_items = TranscriptsItemHungary(date=date,
                                           place=self.process_place(place),
                                           title=title,
                                           summary=summary,
                                           transcript=transcript,
                                           url=response.url)
        yield transcript_items


    def hasNumbers(self, inputString):
        return any(char.isdigit() for char in inputString)

    def process_place(self, value):
        temp = value.split(',')
        for t in temp:
            if not self.hasNumbers(t):
                return str(t)