import scrapy
from transcripts.items import TranscriptsItem
import codecs

class KremlineSpider(scrapy.Spider):
    name = 'russia'
    domain_url = 'http://en.kremlin.ru'
    base_url = 'http://en.kremlin.ru/events/president/transcripts/page/{}'

    PAGE_NUMBER = 1

    def start_requests(self):
        url = self.base_url.format(KremlineSpider.PAGE_NUMBER)
        yield scrapy.Request(url=url, callback=self.parse)

    def parse(self, response):
        KremlineSpider.PAGE_NUMBER += 1
        transcripts = response.xpath('//div[@class="entry-content lister-page"]')
        if len(transcripts) == 0:
            self.logger.error('No elements found on the current page')
        self.logger.info('loading the items with scraped data...')

        transcript_urls = response.xpath('//div[@class="entry-content lister-page"]//h3/a/@href').extract()
        for url in transcript_urls:
            transcript_url = self.domain_url + url
            yield scrapy.Request(url=transcript_url, callback=self.parse_item)

        # request for next page
        if len(transcript_urls)==20:
            yield scrapy.Request(url=self.base_url.format(KremlineSpider.PAGE_NUMBER), callback=self.parse)


    def parse_item(self, response):
        date        = response.css('time::text').extract_first()
        place       = response.css('div.read__place::text').extract_first()
        title       = response.css('h1::text').extract_first()
        summary     = response.xpath('//div[@class="read__lead entry-summary p-summary"]/div/p/text()').extract_first()
        transcript  = response.xpath('//div[@class="entry-content e-content read__internal_content"]/p//text()').extract()
        t = ' '.join(transcript)

        _date = codecs.decode(date, 'unicode-escape').replace('Â', '') if date else date
        _place = codecs.decode(place, 'unicode-escape').replace('Â', '') if place else place
        _title = codecs.decode(title, 'unicode-escape').replace('Â', '') if title else title
        _summary = codecs.decode(summary, 'unicode-escape').replace('Â', '') if summary else summary
        _transcript = codecs.decode(t, 'unicode-escape').replace('Â', '') if transcript else  transcript
        transcript_items = TranscriptsItem(date=_date,
                                           place=_place,
                                           title=_title,
                                           summary=_summary,
                                           transcript=_transcript,
                                           url=response.url)
        yield transcript_items

