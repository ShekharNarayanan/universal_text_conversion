# -*- coding: utf-8 -*-

# Define here the models for your scraped items
#
# See documentation in:
# https://doc.scrapy.org/en/latest/topics/items.html

import scrapy
from scrapy.loader.processors import MapCompose

def process_transcript(value):
    return value


def hasNumbers(inputString):
    return any(char.isdigit() for char in inputString)

def process_place(value):
    temp = value.split(',')
    for t in temp:
        if not hasNumbers(t):
            return t


class TranscriptsItem(scrapy.Item):
    date        = scrapy.Field()
    place       = scrapy.Field()
    title       = scrapy.Field()
    summary     = scrapy.Field()
    transcript  = scrapy.Field(input_processor = MapCompose(process_transcript))
    url         = scrapy.Field()


class TranscriptsItemHungary(scrapy.Item):
    date        = scrapy.Field()
    place       = scrapy.Field(input_processor = MapCompose(process_place))
    title       = scrapy.Field()
    summary     = scrapy.Field()
    transcript  = scrapy.Field(input_processor = MapCompose(process_transcript))
    url         = scrapy.Field()
