from scrapy.spiders import CSVFeedSpider
from transcripts.items import TranscriptsItem
import codecs
import re
import csv
csv.field_size_limit(100000000)

class MySpider(CSVFeedSpider):
    name = 'russiancsv'
    start_urls = ['http://ganeshpandey.com.np/russia.csv']
    delimiter = ';'
    quotechar = "'"
    headers = ['date', 'place', 'title', 'summary', 'transcript', 'url']

    def parse_row(self, response, row):
        # self.logger.info('Hi, this is a row!: %r', row)

        item = TranscriptsItem()
        item['date'] = row['date']
        item['place'] = row['place']
        item['title'] = codecs.decode(row['title'], 'unicode-escape').replace('Â', '')
        item['summary'] = codecs.decode(row['summary'], 'unicode-escape').replace('Â', '')
        item['transcript'] = codecs.decode(row['transcript'], 'unicode-escape').replace('Â', '')
        item['url'] = row['url']
        return item