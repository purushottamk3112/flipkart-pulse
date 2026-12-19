

from __future__ import annotations

import csv
import io
import json
import re
from pathlib import Path
from typing import Any

import pandas as pd

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from config import (
    BRAND_PORTFOLIOS,
    CAMPAIGN_PORTFOLIO_RULES,
    CHANNEL_CAMPAIGN_PORTFOLIO_RULES,
    MAPPINGS_DIR,
    PLANS_DIR,
    ensure_directories,
    get_portfolios_for_channel,
    resolve_fsn_portfolio_for_channel,
)

# Pre-seeded verified FSN -> Portfolio mappings from ITC Dec'26 reports
DEFAULT_FSN_SEEDS: dict[str, list[dict[str, str]]] = {
    "Nimyle": [
        {"FSN ID": "BCRGUTZNQVXDMGXW", "Product Name": "Nimyle Anti-Bacterial Herbal Floor Cleaner - Neem", "Portfolio": "HERBAL"},
        {"FSN ID": "BCRGVHJ6YFWAKTFY", "Product Name": "Nimyle Floor Cleaner - Pleasant", "Portfolio": "HERBAL"},
        {"FSN ID": "BCRFRF2GZHZZHYDK", "Product Name": "Nimyle Floor Cleaner - Neem", "Portfolio": "HERBAL"},
        {"FSN ID": "BCRFGJAJERHVGZQV", "Product Name": "Nimyle Floor Cleaner - Herbal", "Portfolio": "HERBAL"},
        {"FSN ID": "BCRGE9DTMVHKJCBQ", "Product Name": "Nimyle Herbal Floor Cleaner Plain", "Portfolio": "HERBAL"},
        {"FSN ID": "BCRGBTKKYYK5C7KN", "Product Name": "Nimyle Anti-Bacterial Floor Cleaner - Neem, Lemongrass", "Portfolio": "LEMONGRASS"},
        {"FSN ID": "BCRGVHJ6PHYKED6Q", "Product Name": "Nimyle Floor Cleaner - Pleasant", "Portfolio": "LEMONGRASS"},
        {"FSN ID": "BCRGMXH3SWKRHWRZ", "Product Name": "Nimyle Floor Cleaner - Pine", "Portfolio": "WHITE"},
        {"FSN ID": "BCRGUTZNNRHGYVJJ", "Product Name": "Nimyle Floor Cleaner - Neem", "Portfolio": "WHITE"},
        {"FSN ID": "BCRGMXH3KWYWWRWX", "Product Name": "Nimyle Citronella & Neem Anti-Bacterial Floor Cleaner", "Portfolio": "WHITE"},
        {"FSN ID": "BCRGMXH3JRSXDDVM", "Product Name": "Nimyle Floor Cleaner - Pine", "Portfolio": "WHITE"},
    ],
    "Fiama": [
        {"FSN ID": "BWSGX8KRS9HZYY5T", "Product Name": "FIAMA Blackcurrant & Bearberry Body Wash (1.4L Refill)", "Portfolio": "1.4L Refill"},
        {"FSN ID": "BWSH4N6HT3TEWAST", "Product Name": "FIAMA Blackcurrant & Bearberry Body Wash (1.4L Refill)", "Portfolio": "1.4L Refill"},
        {"FSN ID": "BWSGX8KRAEVXWRRF", "Product Name": "FIAMA Refreshing Pulse Men Body Wash (1.4L Refill)", "Portfolio": "1.4L Refill"},
        {"FSN ID": "BWSGX8KRAKC5NFGR", "Product Name": "FIAMA Body Wash Shower Gel Patchouli & Macadamia Value Pouch", "Portfolio": "1.4L Refill"},
        {"FSN ID": "BWSG4WQSJHPEJTSG", "Product Name": "FIAMA Blackcurrant & Bearberry Body Wash (895ml)", "Portfolio": "895Ml SG"},
        {"FSN ID": "BWSHFDJGJ69JM367", "Product Name": "FIAMA Refreshing Pulse Men Body Wash (895ml)", "Portfolio": "895Ml SG"},
        {"FSN ID": "BWSGYFM7PXBVJHKR", "Product Name": "FIAMA Cooling Menthol & Magnolia Body Wash (895ml)", "Portfolio": "895Ml SG"},
        {"FSN ID": "BWSHMKVVYTVJFNXW", "Product Name": "FIAMA Even Tone Body Wash 3% Brightening Serum 250ml", "Portfolio": "JHM BW"},
        {"FSN ID": "SOPH76J9U6YWGWGH", "Product Name": "FIAMA Barrier Strengthening Moisturizing Soap Bar JHM Combo", "Portfolio": "JHM soap"},
        {"FSN ID": "SOPH76J9C8BENYHS", "Product Name": "FIAMA Barrier Strengthening Moisturizing Soap Bar JHM", "Portfolio": "JHM soap"},
        {"FSN ID": "SOPH878QTDDQNJGG", "Product Name": "FIAMA Moisturising Soap Bars Japanese Hokkaido Milk", "Portfolio": "JHM soap"},
        {"FSN ID": "SOPHHFW3JETWANG7", "Product Name": "FIAMA Japanese Hokkaido Milk & Acai Berry Soap Bar Po5", "Portfolio": "JHM soap"},
        {"FSN ID": "BWSEUD6BNX7BPBCU", "Product Name": "FIAMA Patchouli & Macadamia Body Wash", "Portfolio": "SG"},
        {"FSN ID": "BWSEUD6BHSUWK5VS", "Product Name": "FIAMA Blackcurrant & Bearberry Shower Gel", "Portfolio": "SG"},
        {"FSN ID": "BWSGVHGYAXU6N8ZW", "Product Name": "FIAMA Golden Sandalwood & Patchouli Shower Gel", "Portfolio": "SG"},
        {"FSN ID": "BWSEUD6B3YFSSZVA", "Product Name": "Fiama Men Refreshing Pulse Shower Gel", "Portfolio": "SG"},
        {"FSN ID": "BWSEUD6B4FPE3WYV", "Product Name": "FIAMA Peach & Avocado Body Wash", "Portfolio": "SG"},
        {"FSN ID": "BWSGHJDDHHQZG2Z6", "Product Name": "FIAMA Men Deep Clean Body Wash Shower Gel", "Portfolio": "SG"},
        {"FSN ID": "BWSFXQTDNMXBZCAG", "Product Name": "FIAMA Shower Gel Lemongrass, Blackcurrant, Peach Pack of 3", "Portfolio": "SG"},
        {"FSN ID": "SOPFZC384NZRPDWP", "Product Name": "FIAMA Blackcurrant & Bearberry Soap Gel Bathing Bar", "Portfolio": "Soap"},
        {"FSN ID": "SOPH2YWNJHTJTGCZ", "Product Name": "FIAMA Gel Bathing Bar Grand Celebration Pack 12 Bars", "Portfolio": "Soap"},
        {"FSN ID": "SOPG6U2YGUVT6HHB", "Product Name": "FIAMA Mega Celebration Pack With 8 Unique Soaps", "Portfolio": "Soap"},
        {"FSN ID": "SOPFZC38HP5UZDBD", "Product Name": "FIAMA Celebration Pack With 5 Unique Soap Gel Bars", "Portfolio": "Soap"},
        {"FSN ID": "SOPG6U2YE93SVA6P", "Product Name": "FIAMA Fresh Celebration Pack with 3 Unique Gel Bars", "Portfolio": "Soap"},
        {"FSN ID": "SOPH2YWNK2FF5YHZ", "Product Name": "FIAMA Gel Bar Blackcurrant & Bearberry", "Portfolio": "Soap"},
        {"FSN ID": "BWSEUD6BHP2BPR2R", "Product Name": "FIAMA Refreshing Pulse Gel Bar for Men", "Portfolio": "Soap"},
        {"FSN ID": "SOPGGJNFDV4BCBGS", "Product Name": "FIAMA Men Active Celebration Pack with 3 Bars", "Portfolio": "Soap"},
        {"FSN ID": "BWSEUD6BTSGTDUK8", "Product Name": "FIAMA Bearberry & Blackcurrant Gel Bar", "Portfolio": "Soap"},
        {"FSN ID": "SOPHC5DYXKKWFHKM", "Product Name": "FIAMA Gel Bar Soap Combo Golden Sandalwood & Patchouli", "Portfolio": "Soap"},
    ],
    "Savlon": [
        {"FSN ID": "ANSGHEYYZ9YUKKQQ", "Product Name": "Savlon Disinfectant, For Personal, Home Hygiene & First Aid Antiseptic Liquid", "Portfolio": "ASL"},
        {"FSN ID": "ANSGKC6WPQCGYHXG", "Product Name": "Savlon Antiseptic Disinfectant Liquid, First Aid & Home Hygiene", "Portfolio": "ASL"},
        {"FSN ID": "HWSFB243Z9UZZNHS", "Product Name": "Savlon Antiseptic Liquid Value Pack 1000ml", "Portfolio": "ASL"},
        {"FSN ID": "BWSHM2C54AGYE4PX", "Product Name": "Savlon Acne Science Face & Body Wash 250ml", "Portfolio": "Acne BW"},
        {"FSN ID": "BWSHMKYKHHAKQ5TA", "Product Name": "Savlon Melanin Science Face & Body Wash 250ml", "Portfolio": "Melanin BW"},
        {"FSN ID": "HWSF9Z35JGBYJZK3", "Product Name": "Savlon Moisture Shield Handwash Refill Pack 650ml", "Portfolio": "HW 650"},
        {"FSN ID": "HWSFB243E8CDKN8A", "Product Name": "Savlon Herbal Sensitive Germ Protection Refill Pouch", "Portfolio": "HW 650"},
        {"FSN ID": "HWSFB5UBNVH8GBDX", "Product Name": "Savlon Herbal Sensitive Hand Wash Refill Pouch", "Portfolio": "HW 650"},
        {"FSN ID": "HWSFK76KHNFPQ3S6", "Product Name": "Savlon Moisture Shield Hand Wash Pouch", "Portfolio": "HW 650"},
        {"FSN ID": "HWSFK76N3HUQTTPA", "Product Name": "Savlon Herbal Sensitive Handwash Bottle", "Portfolio": "HW 650"},
        {"FSN ID": "HWSFK76Z4NQSADK5", "Product Name": "Savlon Deep Clean Handwash Bottle", "Portfolio": "HW 650"},
        {"FSN ID": "HWSFS2CAZZH9NGHH", "Product Name": "Savlon Deep Clean Germ Protection Hand Wash Refill Pouch", "Portfolio": "HW 650"},
        {"FSN ID": "HWSGRMBGFDWUV43S", "Product Name": "Savlon Deep Clean 200ml-POP", "Portfolio": "HW 650"},
        {"FSN ID": "HWSHA547ZUS8ZJGF", "Product Name": "Savlon Soft Protect Hand Wash with Lavender Oil Refill", "Portfolio": "HW 650"},
        {"FSN ID": "HWSGRMBHTETKPKGS", "Product Name": "Savlon Herbal Sensitive Germ Protection Pump Dispenser", "Portfolio": "HW 650"},
        {"FSN ID": "HWSFQY6FNQZRQTJ9", "Product Name": "Savlon Moisture Shield Handwash Refill Value Pack 1.3L", "Portfolio": "HW 1300"},
        {"FSN ID": "HWSGF8J47XDF62VU", "Product Name": "Savlon Herbal Shield Handwash Refill Value Pack 1.3L", "Portfolio": "HW 1300"},
        {"FSN ID": "HWSHFJ64DDKTHNHT", "Product Name": "Savlon Soft Protect Handwash with Lavender Oil Refill Pouch", "Portfolio": "HW 1300"},
        {"FSN ID": "SOPFBMFXS4VNQCHZ", "Product Name": "Savlon Glycerine Soap", "Portfolio": "Soap"},
        {"FSN ID": "SOPFVCG9QCQZJTM3", "Product Name": "Savlon Glycerin Bathing Soap Bar Family Pack 600g (5x120g)", "Portfolio": "Soap"},
        {"FSN ID": "SOPGZ8FABEEZVYS8", "Product Name": "Savlon Cool Menthol Bathing Soap Bar Family Pack 600g (5x120g)", "Portfolio": "Soap"},
        {"FSN ID": "SOPH2KMSMSTCZ363", "Product Name": "Savlon Glycerin Soap Bar 120g Combo Pack", "Portfolio": "Soap"},
        {"FSN ID": "SOPHCFEBMATFVRHH", "Product Name": "Savlon Aloe Vera with Glycerin Soap Bar Combo Pack 125gx8", "Portfolio": "Soap"},
        {"FSN ID": "SOPHN5UWF9SZCZMR", "Product Name": "Savlon Cool Mint Soap 120gx8", "Portfolio": "Soap"},
        {"FSN ID": "ANSFQTAMVHNGGXHH", "Product Name": "Savlon Surface Disinfectant Spray 170g", "Portfolio": "Spray"},
        {"FSN ID": "FLTFSCMEDNF482QM", "Product Name": "Savlon Wet Wipes Travel Pack of 10s", "Portfolio": "Wipes"},
        {"FSN ID": "FLTFSCMEZSQHU2AV", "Product Name": "Savlon Wet Wipes Fliptop Lid Pack of 72s", "Portfolio": "Wipes"},
        {"FSN ID": "WIPFVFQPEYXPH8W6", "Product Name": "Savlon Germ Protection Wipes", "Portfolio": "Wipes"},
        {"FSN ID": "WIPGYY4DSW9XZ8V8", "Product Name": "Savlon Germ Protection Wipes - 72s Pack", "Portfolio": "Wipes"},
        {"FSN ID": "WIPHHY4QVJTZRKF5", "Product Name": "Savlon Germ Protection Wet Wipes - 30 wipes", "Portfolio": "Wipes"},
    ],
    "Vivel": [
        {"FSN ID": "BWSF8ZV2HASWSSBH", "Product Name": "Vivel Lavender Almond Oil Body Wash", "Portfolio": "400ml Refill BW"},
        {"FSN ID": "BWSGUTZ8YGXPCKZQ", "Product Name": "Vivel Cooling Body Wash Mint & Cucumber Refill Pouch", "Portfolio": "400ml Refill BW"},
        {"FSN ID": "BWSGVJD2AWYBDRU6", "Product Name": "Vivel Glycerin+Honey Moisturizing Body Wash", "Portfolio": "400ml Refill BW"},
        {"FSN ID": "BWSGRNGXQTHNGHJM", "Product Name": "Vivel Mint & Cucumber Cooling Body Wash (1500ml Refill)", "Portfolio": "1500ml Refill BW"},
        {"FSN ID": "BWSGRNGXS2JU8PY3", "Product Name": "Vivel Glycerin & Honey Body Wash (1500ml Refill)", "Portfolio": "1500ml Refill BW"},
        {"FSN ID": "BWSGRNGXXQVKMMCQ", "Product Name": "Vivel Lavender & Almond Oil Fragrant Body Wash (1500ml)", "Portfolio": "1500ml Refill BW"},
        {"FSN ID": "BWSGUTZYSN5ERWND", "Product Name": "Vivel Lavender & Almond Oil Fragrant Body Wash", "Portfolio": "Vivel New Body Wash"},
        {"FSN ID": "BWSHM4F9R8MPHSBN", "Product Name": "Vivel Hya Serum Body Wash", "Portfolio": "Vivel New Body Wash"},
        {"FSN ID": "BWSHM4F9Y3YSMU3Z", "Product Name": "Vivel Kojic Bright Body Wash", "Portfolio": "Vivel New Body Wash"},
        {"FSN ID": "BWSHQFNEHXRP4ZJX", "Product Name": "Vivel Kojic Bright Body Wash 200ml x2", "Portfolio": "Vivel New Body Wash"},
        {"FSN ID": "BWSHQFNEZNMQCF7Y", "Product Name": "Vivel Hya Serum Hydrating Body Wash 200ml x2", "Portfolio": "Vivel New Body Wash"},
        {"FSN ID": "SOPF9MYMAUCGR9R6", "Product Name": "Vivel Aloe Vera Grade 1 Bathing Soap", "Portfolio": "Soap"},
        {"FSN ID": "SOPF9MYMHGQPDCXH", "Product Name": "Vivel Oil Bathing Bar", "Portfolio": "Soap"},
        {"FSN ID": "SOPFQCGMVJWJYPD7", "Product Name": "Vivel Cool Mint, Soft Fresh Skin Soap", "Portfolio": "Soap"},
        {"FSN ID": "SOPGVHJTZBUFSFFQ", "Product Name": "Vivel Lotus Oil Grade 1 Bathing Soap", "Portfolio": "Soap"},
        {"FSN ID": "SOPGYTYFSAQK8MPG", "Product Name": "Vivel Cool Mint Soap Bathing Bar", "Portfolio": "Soap"},
        {"FSN ID": "SOPH77ZZMCHKRZNG", "Product Name": "Vivel Sandal 150gx4 Grade 1 Soap", "Portfolio": "Soap"},
        {"FSN ID": "SOPHPDWFQMNUXF6Q", "Product Name": "Vivel Sandal Oil Soap 150gx8", "Portfolio": "Soap"},
        {"FSN ID": "SOPHPDWFSDBKWPDW", "Product Name": "Vivel Lime & Aloe Vera Soap 150gx8", "Portfolio": "Soap"},
        {"FSN ID": "SOPHYR84EYBMMQAG", "Product Name": "Vivel Aloe Vera Grade 1 Bathing Soap", "Portfolio": "Soap"},
    ],
    "Engage": [
        {"FSN ID": "DEOHEHQAQPHEDTGB", "Product Name": "Engage Mini Deo Combo Man 50mlx4", "Portfolio": "Deo"},
        {"FSN ID": "DEOGYZR8GRB3EP5U", "Product Name": "Eng 2FrenchGarden+1BerryBloom450ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOHEHQADSXGCZ9N", "Product Name": "Engage Tease+Spell Deo 200ml x2", "Portfolio": "Deo"},
        {"FSN ID": "DEOH3CQF8DRFAPHM", "Product Name": "EngDeo Intrigue+Spirit Her 150mlx4", "Portfolio": "Deo"},
        {"FSN ID": "DEOGYZR8AFCHFZAR", "Product Name": "Eng 2BerryBloom+1FrenchGarden450ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOHECHZGPYJFMWW", "Product Name": "Engage Deo Urge220ml+Mate220ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOH3CPWSHU8WHGW", "Product Name": "Engage Deo Nudge+Tickle 220mlx4", "Portfolio": "Deo"},
        {"FSN ID": "PERHENGWG2F93YA7", "Product Name": "Engage L'amante EDP GiftSet 25mlx4", "Portfolio": "Lamante"},
        {"FSN ID": "PERHET2RTYDGPY2A", "Product Name": "Engage L'amante Aqua EDT 100ml", "Portfolio": "Lamante"},
        {"FSN ID": "PERHBCNQ2N6A37QA", "Product Name": "Engage EDP Yin+Homme 50mlX2", "Portfolio": "Old EDP"},
        {"FSN ID": "PERHBCNQQESUVGUE", "Product Name": "Engage EDP Yang+Femme 50mlX2", "Portfolio": "Old EDP"},
        {"FSN ID": "PERH3CPW4UWSFHUC", "Product Name": "EngCelebrationsGiftPack M 25mlx4", "Portfolio": "Vibes"},
        {"FSN ID": "PERH3CPWWSFRGRZS", "Product Name": "EngCelebrationsGiftPack W 25mlx4", "Portfolio": "Vibes"},
        {"FSN ID": "PERGX8NFTGYG8NKX", "Product Name": "Engage EDP Men Travel Pack 25mlX4", "Portfolio": "Travel EDP"},
        {"FSN ID": "PERGX8NFNSHSBTNV", "Product Name": "Engage EDP Combo TravelPack 25mlX4", "Portfolio": "Travel EDP"},
        {"FSN ID": "PERGX8NFKGZQZ33Q", "Product Name": "Engage EDP Women TravelPack 25mlX4", "Portfolio": "Travel EDP"},
        {"FSN ID": "DEOHEHQA6P6HSGBK", "Product Name": "Engage W1+W2 Perfume Spray 160mlx2", "Portfolio": "Perfume Spray"},
        {"FSN ID": "DEOHEHQAVAH69MHU", "Product Name": "Engage M1+M2 Perfume Spray 160mlx2", "Portfolio": "Perfume Spray"},
        {"FSN ID": "PERHET2RXEQYZK6Q", "Product Name": "Engage L'amante Sunkissed EDT 100ml", "Portfolio": "Lamante"},
        {"FSN ID": "DEOGSQHBXDYPXG3P", "Product Name": "Eng Intrigue&Spirit Her 450ml Cmbo", "Portfolio": "Deo"},
        {"FSN ID": "DEOGSQHBDXTSYYFR", "Product Name": "Engage Nudge and Tickle 660ml Cmbo", "Portfolio": "Deo"},
        {"FSN ID": "PERHZ3545JBGNHGT", "Product Name": "Engage EDP Men Window Travel Pack 25mlX4", "Portfolio": "Travel EDP"},
        {"FSN ID": "PERHZ356XGDGGKME", "Product Name": "Engage EDP Women Window Travel Pack 25mlX5", "Portfolio": "Travel EDP"},
        {"FSN ID": "PERHEHTKA9YHYRXS", "Product Name": "EngCelebrationsGiftPack U 25mlx4", "Portfolio": "Vibes"},
        {"FSN ID": "DEOHKKGBHCYHFABA", "Product Name": "Engage Aqua Blast Roll On 50ml", "Portfolio": "Roll On"},
        {"FSN ID": "DEOHKKGBRYHX86YB", "Product Name": "Engage Hydra Soft Roll On 50ml", "Portfolio": "Roll On"},
        {"FSN ID": "PERGHU7FG84ZRS9P", "Product Name": "EngageEDP AmberHues 100ml+3ml Vial", "Portfolio": "New EDP"},
        {"FSN ID": "DEOH3CPWSGEBPHCV", "Product Name": "Engage BlackSkies220+GreenTurf 440ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOH3CQFKH3Z8UNW", "Product Name": "EngDeo Intrigue+Spirit Him 165mlx4", "Portfolio": "Deo"},
        {"FSN ID": "DEOGSQHBYPMGEFE3", "Product Name": "Eng Intrigue&Spirit Him 495ml Cmbo", "Portfolio": "Deo"},
        {"FSN ID": "PERGHU7FGSTAF6PB", "Product Name": "Engage EDP Fantasia 100ml+3ml Vial", "Portfolio": "New EDP"},
        {"FSN ID": "PERH3CPVTHZTVZM8", "Product Name": "Engage Yang-  50 ml", "Portfolio": "Old EDP"},
        {"FSN ID": "PERF6N9ASFZNWFAK", "Product Name": "Engage Femme  -  100 ml", "Portfolio": "Old EDP"},
        {"FSN ID": "DEOHECHZH6VG6A2G", "Product Name": "Engage Rush & Urge 220ml x2", "Portfolio": "Deo"},
        {"FSN ID": "PERHJ5KS9BPGZHR8", "Product Name": "EngCelebrationsGiftPack W 20mlx4", "Portfolio": "Vibes"},
        {"FSN ID": "PERHET2RNWHN6JKY", "Product Name": "Engage L'amante Intensity  -  100 ml", "Portfolio": "Lamante"},
        {"FSN ID": "DEOGKB7YQFM2TRTR", "Product Name": "Engage Intrigue For Him Deo 165ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGKB7FRCQQQH7P", "Product Name": "Engage Spirit For Him Deo 165ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGKB7YFMNHYJRQ", "Product Name": "Engage Intrigue For Her Deo 150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGYFGSGAQKFEAT", "Product Name": "Engage Floral Zest Her Deo 150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGKB7YTKQYJCPZ", "Product Name": "Engage Spirit For Her Deo 150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGYFGSD9WRD7GY", "Product Name": "Engage Ocean Zest Him Deo 150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGYFGSW6ED3YZG", "Product Name": "Engage GardenMystique Her Deo150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOFEYFJB2CRPJY7", "Product Name": "Engage Nudge Deo 220ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGYFGSZWER3ZFR", "Product Name": "Engage Spice Mystique Him Deo150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOFEYFJG5WGXYHP", "Product Name": "Engage Tickle Deo 220ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOFZBWHA9J2MEJA", "Product Name": "Engage Blush Deo 150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOGYFGSEJ5VHRAD", "Product Name": "Engage Floral Zest Her Deo 150ml", "Portfolio": "Deo"},
        {"FSN ID": "DEOEHUT3EXNYGJVN", "Product Name": "Engage M1 Perfume Spray 120ml", "Portfolio": "Perfume Spray"},
        {"FSN ID": "DEOGKRZURBUAGAZS", "Product Name": "EngDeo Intrigue+Spirit Him 165mlx2", "Portfolio": "Deo"},
        {"FSN ID": "PERGHRYEGCMNYHKZ", "Product Name": "Engage EDP One Soul 100ml+3ml Vial", "Portfolio": "New EDP"},
        {"FSN ID": "PERGHU7F7NDTEYCC", "Product Name": "Engage EDP Verona 100ml+3ml Vial", "Portfolio": "New EDP"},
        {"FSN ID": "PERH3CPW4XMZWVWN", "Product Name": "Engage EDP Homme 50ml", "Portfolio": "Old EDP"},
        {"FSN ID": "PERH3CPWDXHMAEZB", "Product Name": "Engage EDP Femme 50ml", "Portfolio": "Old EDP"},
        {"FSN ID": "PERH3CPWAKB9V4QF", "Product Name": "Engage EDP Yin 50ml", "Portfolio": "Old EDP"},
        {"FSN ID": "PERF8ZRW5ZB2YCMX", "Product Name": "Engage Eau De Parfum Yang 90ml", "Portfolio": "Old EDP"},
        {"FSN ID": "PERF8ZRW8YZPBHHJ", "Product Name": "Engage Eau De Parfum Homme 90ml", "Portfolio": "Old EDP"},
        {"FSN ID": "PERF8ZRWJT6RFKMH", "Product Name": "Engage Eau De Parfum Femme 90ml", "Portfolio": "Old EDP"},
        {"FSN ID": "PEREUDFZDKT2GY6F", "Product Name": "Engage W2 Perfume Spray 120ml", "Portfolio": "Perfume Spray"},
        {"FSN ID": "PEREUDFZ9XEQF2EY", "Product Name": "Engage W1 Perfume Spray 120ml", "Portfolio": "Perfume Spray"},
        {"FSN ID": "PEREUDFZCBVRFACT", "Product Name": "Engage M1 Perfume Spray 120ml", "Portfolio": "Perfume Spray"},
        {"FSN ID": "PEREUDFZWEMVD8RS", "Product Name": "Engage M2 Perfume Spray 120ml", "Portfolio": "Perfume Spray"},
    ],
}

PLACEMENT_MAP: dict[str, str] = {
    "home page": "Home Page",
    "product page": "Product Page",
    "product_page": "Product Page",
    "top of search listings page": "Top of Search",
    "top of search": "Top of Search",
    "search_page_top_slot": "Top of Search",
    "rest of search listings page": "Rest of Search",
    "rest of search": "Rest of Search",
    "search_page": "Rest of Search",
    "top of browse listings page": "Top of Browse",
    "top of browse": "Top of Browse",
    "rest of browse listings page": "Rest of Browse",
    "rest of browse": "Rest of Browse",
    "browse_page": "Rest of Browse",
    "cart page": "Cart page",
    "cart": "Cart page",
}


def map_intent(campaign_name: str | None) -> str:
    """Extract Intent from Campaign Name: _c_ -> Comp, _b_ -> Brand, _g_ -> Generic."""
    if not campaign_name:
        return "Other"
    name_low = str(campaign_name).strip().lower()
    # Explicit token check as specified by user
    if "_c_" in name_low or name_low.endswith("_c"):
        return "Comp"
    if "_b_" in name_low or name_low.endswith("_b"):
        return "Brand"
    if "_g_" in name_low or name_low.endswith("_g"):
        return "Generic"
    if re.search(r"(?:^|[_\-\s])comp(?:[_\-\s]|$)", name_low):
        return "Comp"
    if re.search(r"(?:^|[_\-\s])brand(?:[_\-\s]|$)", name_low):
        return "Brand"
    if re.search(r"(?:^|[_\-\s])generic(?:[_\-\s]|$)", name_low):
        return "Generic"
    return "Other"


def map_gender_from_campaign(campaign_name: str | None) -> str:
    """Extract Gender from Campaign Name: _wn-ux_/_wn_ -> Women, _mn_ -> Men, _ux_ -> Unisex."""
    if not campaign_name:
        return "Other"
    name_low = str(campaign_name).strip().lower()
    # Check _wn-ux_ and _wn_ before _ux_ because _wn-ux_ contains _ux_
    if "_wn-ux_" in name_low or name_low.endswith("_wn-ux") or "_wn_" in name_low or name_low.endswith("_wn"):
        return "Women"
    if "_mn_" in name_low or name_low.endswith("_mn"):
        return "Men"
    if "_ux_" in name_low or name_low.endswith("_ux"):
        return "Unisex"
    if re.search(r"(?:^|[_\-\s])women(?:[_\-\s]|$)", name_low):
        return "Women"
    if re.search(r"(?:^|[_\-\s])men(?:[_\-\s]|$)", name_low):
        return "Men"
    if re.search(r"(?:^|[_\-\s])unisex(?:[_\-\s]|$)", name_low):
        return "Unisex"
    return "Other"


def map_portfolio_from_campaign(brand: str, campaign_name: str | None, channel_code: str = "") -> str:
    """Infer Portfolio from Campaign Name using channel/brand rules (for Placement/Daily/fallback)."""
    if not campaign_name:
        return "Other"
    text = str(campaign_name).strip()
    low = text.lower()
    if channel_code:
        for tokens, portfolio in CHANNEL_CAMPAIGN_PORTFOLIO_RULES.get((brand, channel_code.upper()), []):
            if any(tok in low for tok in tokens):
                return portfolio
    for tokens, portfolio in CAMPAIGN_PORTFOLIO_RULES.get(brand, []):
        if any(tok in low for tok in tokens):
            return portfolio
    # Fallback for unconfigured brands following <CH>_SOK_<Brand>_<SubBrand>_<Portfolio>_...
    parts = text.split("_")
    if len(parts) >= 5 and parts[1].upper() == "SOK":
        return parts[4].strip()
    return "Other"


def normalize_placement(raw_placement: str | None) -> str:
    """Normalize Flipkart placement strings to WOW Auto standard labels."""
    if not raw_placement:
        return "Other"
    key = str(raw_placement).strip().lower()
    return PLACEMENT_MAP.get(key, str(raw_placement).strip())


def fsn_mapping_path(brand: str) -> Path:
    ensure_directories()
    return MAPPINGS_DIR / f"{brand.lower()}_fsn_mapping.csv"


def resolve_fsn_df_for_channel(fsn_df: pd.DataFrame, brand: str, channel_code: str) -> pd.DataFrame:
    """Return a copy of fsn_df with channel-specific Portfolio labels resolved (e.g. Savlon FKN HW)."""
    if fsn_df.empty or not channel_code:
        return fsn_df
    out = fsn_df.copy()
    out["Portfolio"] = [
        resolve_fsn_portfolio_for_channel(brand, channel_code, str(p).strip())
        for p in out["Portfolio"].tolist()
    ]
    return out


def load_fsn_mapping(brand: str) -> pd.DataFrame:
    """Load persisted FSN -> Portfolio mapping DataFrame (seeding/migrating defaults cleanly)."""
    path = fsn_mapping_path(brand)
    if not path.exists():
        seed = DEFAULT_FSN_SEEDS.get(brand, [])
        df = pd.DataFrame(seed, columns=["FSN ID", "Product Name", "Portfolio"])
        df.to_csv(path, index=False)
        return df
    df = pd.read_csv(path, dtype=str).fillna("")
    for col in ("FSN ID", "Product Name", "Portfolio"):
        if col not in df.columns:
            df[col] = ""
    df["FSN ID"] = df["FSN ID"].str.strip().str.upper()
    df["Portfolio"] = df["Portfolio"].str.strip()
    df = df[["FSN ID", "Product Name", "Portfolio"]].drop_duplicates(subset=["FSN ID"], keep="first")
    # Migrate legacy Savlon portfolios ("Hand Wash", "New Body Wash") & add newly provided Savlon FSNs
    if brand == "Savlon":
        seed_map = {s["FSN ID"].upper(): s for s in DEFAULT_FSN_SEEDS.get("Savlon", [])}
        legacy_ports = {"Hand Wash", "New Body Wash"}
        changed = False
        rows = df.to_dict("records")
        existing_ids = {r["FSN ID"] for r in rows}
        for r in rows:
            fid = r["FSN ID"]
            if r["Portfolio"] in legacy_ports or (fid == "ANSFQTAMVHNGGXHH" and r["Portfolio"] == "Wipes"):
                if fid in seed_map:
                    r["Portfolio"] = seed_map[fid]["Portfolio"]
                    changed = True
        for fid, s in seed_map.items():
            if fid not in existing_ids:
                rows.append(dict(s))
                changed = True
        if changed:
            df = pd.DataFrame(rows, columns=["FSN ID", "Product Name", "Portfolio"])
            df.to_csv(path, index=False)
    return df


def save_fsn_mapping(brand: str, df: pd.DataFrame) -> Path:
    """Persist FSN -> Portfolio mapping CSV."""
    path = fsn_mapping_path(brand)
    clean = df.copy()
    for col in ("FSN ID", "Product Name", "Portfolio"):
        if col not in clean.columns:
            clean[col] = ""
    clean["FSN ID"] = clean["FSN ID"].astype(str).str.strip().str.upper()
    clean["Product Name"] = clean["Product Name"].astype(str).str.strip()
    clean["Portfolio"] = clean["Portfolio"].astype(str).str.strip()
    clean = clean[clean["FSN ID"] != ""].drop_duplicates(subset=["FSN ID"], keep="last")
    clean[["FSN ID", "Product Name", "Portfolio"]].to_csv(path, index=False)
    return path


_MAX_UPLOAD_BYTES = 10 * 1024 * 1024  # 10 MB upload cap
_MAX_UPLOAD_ROWS = 50_000


def parse_uploaded_fsn_mapping(filename: str, raw_bytes: bytes) -> pd.DataFrame:
    """Parse an uploaded Excel or CSV FSN->Portfolio lookup file."""
    if not raw_bytes:
        raise ValueError("Uploaded file is empty.")
    if len(raw_bytes) > _MAX_UPLOAD_BYTES:
        raise ValueError("Uploaded file exceeds the 10 MB safety limit.")
    if filename.lower().endswith((".xlsx", ".xls")):
        xl = pd.ExcelFile(io.BytesIO(raw_bytes))
        sheet = "FSN Master" if "FSN Master" in xl.sheet_names else xl.sheet_names[0]
        df = pd.read_excel(xl, sheet_name=sheet, dtype=str).fillna("")
    else:
        df = pd.read_csv(io.BytesIO(raw_bytes), dtype=str).fillna("")
    if len(df) > _MAX_UPLOAD_ROWS:
        raise ValueError(f"Uploaded file exceeds maximum allowed rows ({_MAX_UPLOAD_ROWS}).")

    col_lookup = {c.strip().lower(): c for c in df.columns}
    fsn_col = next(
        (col_lookup[k] for k in ("fsn id", "fsn_id", "advertised fsn id", "fsn", "sku") if k in col_lookup),
        None,
    )
    port_col = next(
        (col_lookup[k] for k in ("portfolio", "port", "category", "sub brand", "bucket") if k in col_lookup),
        None,
    )
    prod_col = next(
        (col_lookup[k] for k in ("product name", "advertised product name", "product_title", "sku name", "title") if k in col_lookup),
        None,
    )
    if not fsn_col or not port_col:
        raise ValueError(
            f"Could not find FSN and Portfolio columns in {filename}. Found columns: {list(df.columns)}"
        )
    out = pd.DataFrame(
        {
            "FSN ID": df[fsn_col].astype(str).str.strip().str.upper(),
            "Product Name": df[prod_col].astype(str).str.strip() if prod_col else "",
            "Portfolio": df[port_col].astype(str).str.strip(),
        }
    )
    return out[out["FSN ID"] != ""].drop_duplicates(subset=["FSN ID"], keep="last")


def build_fsn_template_excel(brand: str) -> bytes:
    """Build a ready-made formatted Excel template pre-populated with current FSN mappings."""
    df = load_fsn_mapping(brand)
    portfolios = BRAND_PORTFOLIOS.get(brand, []) or ["Other"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "FSN Master"

    navy = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
    hdr_font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Aptos Narrow", size=11, color="000000")
    thin = Side(border_style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers = ["FSN ID", "Product Name", "Portfolio"]
    for c_idx, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=c_idx, value=h)
        c.fill = navy
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    for r_idx, row in enumerate(df.to_dict("records"), start=2):
        for c_idx, key in enumerate(headers, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=row.get(key, ""))
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r_idx].height = 19

    # Add sheet listing allowed Portfolio names for dropdown validation
    ws_ports = wb.create_sheet(title="Allowed Portfolios")
    ws_ports.cell(row=1, column=1, value="Portfolio").font = Font(name="Aptos Narrow", size=11, bold=True)
    for idx, p in enumerate(portfolios, start=2):
        ws_ports.cell(row=idx, column=1, value=p).font = body_font

    max_port_row = max(2, len(portfolios) + 1)
    dv = DataValidation(
        type="list",
        formula1=f"='Allowed Portfolios'!$A$2:$A${max_port_row}",
        allow_blank=True,
    )
    ws.add_data_validation(dv)
    dv.add("C2:C1000")

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 56
    ws.column_dimensions["C"].width = 22
    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def plan_targets_path(brand: str, channel_code: str, month_tag: str) -> Path:
    ensure_directories()
    safe_month = re.sub(r"[^A-Za-z0-9_-]", "_", month_tag)
    return PLANS_DIR / f"{brand.lower()}_{channel_code.lower()}_{safe_month}.json"


def load_plan_targets(brand: str, channel_code: str, month_tag: str) -> dict[str, Any]:
    path = plan_targets_path(brand, channel_code, month_tag)
    portfolios = get_portfolios_for_channel(brand, channel_code)
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    return {
        "monthly_spend_target": 0.0,
        "monthly_revenue_target": 0.0,
        "portfolios": {
            p: {
                "Spends": 0.0,
                "Impressions": 0.0,
                "Clicks": 0.0,
                "Orders": 0.0,
                "Revenue": 0.0,
            }
            for p in portfolios
        },
        "daily_planned_spend": {},  # "YYYY-MM-DD": float
    }


def save_plan_targets(brand: str, channel_code: str, month_tag: str, data: dict[str, Any]) -> Path:
    path = plan_targets_path(brand, channel_code, month_tag)
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")
    return path


def _num(val: Any, as_int: bool = False) -> float | int:
    if val is None or val == "":
        return 0 if as_int else 0.0
    try:
        f = float(str(val).replace(",", "").strip())
        return int(round(f)) if as_int else f
    except (ValueError, TypeError):
        return 0 if as_int else 0.0


def read_flipkart_report_csv(path: Path) -> tuple[dict[str, str], pd.DataFrame]:
    """Read a Flipkart 'Other Reports' CSV, skipping header metadata lines."""
    lines = path.read_text(encoding="utf-8", errors="ignore").splitlines()
    meta: dict[str, str] = {}
    header_idx = None
    for idx, line in enumerate(lines[:10]):
        low = line.lower()
        if line.startswith("Start Time,"):
            meta["start_time"] = line.split(",", 1)[1].strip()
        elif line.startswith("End Time,"):
            meta["end_time"] = line.split(",", 1)[1].strip()
        elif ("campaign id" in low or "campaign_id" in low or "campaign_name" in low) and "," in line:
            header_idx = idx
            break
    if header_idx is None:
        return meta, pd.DataFrame()
    csv_text = "\n".join(lines[header_idx:])
    reader = csv.DictReader(io.StringIO(csv_text))
    rows = list(reader)
    return meta, pd.DataFrame(rows)


def normalize_pla_fsn_df(
    raw_df: pd.DataFrame,
    brand: str,
    fsn_lookup: dict[str, str],
    channel_code: str = "",
) -> tuple[pd.DataFrame, list[dict[str, str]]]:
    """Normalize PLA Consolidated FSN Report rows and map Portfolio (via FSN) & Intent."""
    if raw_df.empty:
        return pd.DataFrame(
            columns=[
                "Campaign ID", "Campaign Name", "Ad Group ID", "AdGroup Name",
                "FSN ID", "Product Name", "Portfolio", "Intent", "Gender", "Fallback Used",
                "Spends", "Impressions", "Clicks", "Orders", "Revenue",
                "Direct Units", "Indirect Units", "Direct Revenue", "Indirect Revenue",
            ]
        ), []

    records: list[dict[str, Any]] = []
    unmapped: dict[str, dict[str, str]] = {}

    for _, row in raw_df.iterrows():
        camp_id = str(row.get("Campaign ID") or row.get("campaign_id") or "").strip()
        camp_name = str(row.get("Campaign Name") or row.get("campaign_name") or "").strip()
        ag_id = str(row.get("Ad Group ID") or row.get("ad_group_id") or "").strip()
        ag_name = str(row.get("AdGroup Name") or row.get("ad_group_name") or "").strip()
        fsn_id = str(row.get("FSN ID") or row.get("Advertised FSN ID") or row.get("fsn_id") or "").strip().upper()
        prod_name = str(row.get("Product Name") or row.get("Advertised Product Name") or row.get("product_title") or "").strip()

        mapped_port = fsn_lookup.get(fsn_id, "")
        fallback_used = "No"
        if not mapped_port:
            mapped_port = map_portfolio_from_campaign(brand, camp_name, channel_code=channel_code)
            fallback_used = "Yes"
            if fsn_id:
                unmapped[fsn_id] = {
                    "FSN ID": fsn_id,
                    "Product Name": prod_name,
                    "Portfolio": mapped_port,
                    "Campaign Name": camp_name,
                }

        du = _num(row.get("Units Sold (Direct)") or row.get("DIRECT UNITS"), as_int=True)
        iu = _num(row.get("Units Sold (Indirect)") or row.get("INDIRECT UNITS"), as_int=True)
        dr = _num(row.get("Direct Revenue") or row.get("DIRECT REVENUE"))
        ir = _num(row.get("Indirect Revenue") or row.get("INDIRECT REVENUE"))

        records.append({
            "Campaign ID": camp_id,
            "Campaign Name": camp_name,
            "Ad Group ID": ag_id,
            "AdGroup Name": ag_name,
            "FSN ID": fsn_id,
            "Product Name": prod_name,
            "Portfolio": mapped_port,
            "Intent": map_intent(camp_name),
            "Gender": map_gender_from_campaign(camp_name),
            "Fallback Used": fallback_used,
            "Spends": round(_num(row.get("Ad Spend")), 4),
            "Impressions": _num(row.get("Views"), as_int=True),
            "Clicks": _num(row.get("Actions") if row.get("Actions") is not None else row.get("Clicks"), as_int=True),
            "Orders": int(du + iu),
            "Revenue": round(float(dr + ir), 2),
            "Direct Units": int(du),
            "Indirect Units": int(iu),
            "Direct Revenue": round(float(dr), 2),
            "Indirect Revenue": round(float(ir), 2),
        })

    return pd.DataFrame(records), list(unmapped.values())


def normalize_pla_daily_df(raw_df: pd.DataFrame, brand: str, channel_code: str = "") -> pd.DataFrame:
    """Normalize PLA Consolidated Daily Report rows with Portfolio & Intent from Campaign Name."""
    if raw_df.empty:
        return pd.DataFrame(
            columns=[
                "Date", "Campaign ID", "Campaign Name", "Portfolio", "Intent", "Gender",
                "Spends", "Impressions", "Clicks", "Orders", "Revenue",
            ]
        )
    records = []
    for _, row in raw_df.iterrows():
        camp_name = str(row.get("Campaign Name") or "").strip()
        du = _num(row.get("Units Sold (Direct)"), as_int=True)
        iu = _num(row.get("Units Sold (Indirect)"), as_int=True)
        dr = _num(row.get("Direct Revenue"))
        ir = _num(row.get("Indirect Revenue"))
        records.append({
            "Date": str(row.get("Date") or "").strip()[:10],
            "Campaign ID": str(row.get("Campaign ID") or "").strip(),
            "Campaign Name": camp_name,
            "Portfolio": map_portfolio_from_campaign(brand, camp_name, channel_code=channel_code),
            "Intent": map_intent(camp_name),
            "Gender": map_gender_from_campaign(camp_name),
            "Spends": round(_num(row.get("Ad Spend")), 4),
            "Impressions": _num(row.get("Views"), as_int=True),
            "Clicks": _num(row.get("Actions") if row.get("Actions") is not None else row.get("Clicks"), as_int=True),
            "Orders": int(du + iu),
            "Revenue": round(float(dr + ir), 2),
        })
    return pd.DataFrame(records)


def normalize_pla_placement_df(raw_df: pd.DataFrame, brand: str, channel_code: str = "") -> pd.DataFrame:
    """Normalize PLA Placement Performance Report rows with Portfolio & Intent from Campaign Name."""
    if raw_df.empty:
        return pd.DataFrame(
            columns=[
                "Campaign ID", "Campaign Name", "Raw Placement", "Placement",
                "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue",
            ]
        )
    records = []
    for _, row in raw_df.iterrows():
        camp_name = str(row.get("Campaign Name") or "").strip()
        raw_pt = str(row.get("placement_type") or row.get("Placement Type") or "").strip()
        du = _num(row.get("Units Sold (Direct)"), as_int=True)
        iu = _num(row.get("Units Sold (Indirect)"), as_int=True)
        dr = _num(row.get("Direct Revenue"))
        ir = _num(row.get("Indirect Revenue"))
        records.append({
            "Campaign ID": str(row.get("Campaign ID") or "").strip(),
            "Campaign Name": camp_name,
            "Raw Placement": raw_pt,
            "Placement": normalize_placement(raw_pt),
            "Portfolio": map_portfolio_from_campaign(brand, camp_name, channel_code=channel_code),
            "Intent": map_intent(camp_name),
            "Gender": map_gender_from_campaign(camp_name),
            "Spends": round(_num(row.get("Ad Spend")), 4),
            "Impressions": _num(row.get("Views"), as_int=True),
            "Clicks": _num(row.get("Actions") if row.get("Actions") is not None else row.get("Clicks"), as_int=True),
            "Orders": int(du + iu),
            "Revenue": round(float(dr + ir), 2),
        })
    return pd.DataFrame(records)


def normalize_pca_daily_df(raw_df: pd.DataFrame, brand: str, channel_code: str = "") -> pd.DataFrame:
    """Normalize PCA Consolidated Daily Report rows (preserves exact decimal Spend)."""
    if raw_df.empty:
        return pd.DataFrame(
            columns=[
                "Date", "Campaign ID", "Campaign Name", "Portfolio", "Intent", "Gender",
                "Spends", "Impressions", "Clicks", "Orders", "Revenue",
            ]
        )
    records = []
    for _, row in raw_df.iterrows():
        camp_name = str(row.get("campaign_name") or "").strip()
        du = _num(row.get("DIRECT UNITS"), as_int=True)
        iu = _num(row.get("INDIRECT UNITS"), as_int=True)
        dr = _num(row.get("DIRECT REVENUE"))
        ir = _num(row.get("INDIRECT REVENUE"))
        records.append({
            "Date": str(row.get("Date") or "").strip()[:10],
            "Campaign ID": str(row.get("campaign_id") or "").strip(),
            "Campaign Name": camp_name,
            "Portfolio": map_portfolio_from_campaign(brand, camp_name, channel_code=channel_code),
            "Intent": map_intent(camp_name),
            "Spends": round(_num(row.get("banner_group_spend") or row.get("banner_spend")), 4),
            "Impressions": _num(row.get("views"), as_int=True),
            "Clicks": _num(row.get("clicks"), as_int=True),
            "Orders": int(du + iu),
            "Revenue": round(float(dr + ir), 2),
        })
    return pd.DataFrame(records)


def normalize_pca_placement_df(raw_df: pd.DataFrame, brand: str, channel_code: str = "") -> pd.DataFrame:
    """Normalize PCA Placement Performance Report rows."""
    if raw_df.empty:
        return pd.DataFrame(
            columns=[
                "Campaign Name", "Raw Placement", "Placement",
                "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue",
            ]
        )
    records = []
    for _, row in raw_df.iterrows():
        camp_name = str(row.get("campaign_name") or "").strip()
        raw_pt = str(row.get("placement") or "").strip()
        du = _num(row.get("DIRECT UNITS"), as_int=True)
        iu = _num(row.get("INDIRECT UNITS"), as_int=True)
        dr = _num(row.get("DIRECT REVENUE"))
        ir = _num(row.get("INDIRECT REVENUE"))
        records.append({
            "Campaign Name": camp_name,
            "Raw Placement": raw_pt,
            "Placement": normalize_placement(raw_pt),
            "Portfolio": map_portfolio_from_campaign(brand, camp_name, channel_code=channel_code),
            "Intent": map_intent(camp_name),
            "Spends": round(_num(row.get("banner_group_spend")), 4),
            "Impressions": _num(row.get("views"), as_int=True),
            "Clicks": _num(row.get("clicks"), as_int=True),
            "Orders": int(du + iu),
            "Revenue": round(float(dr + ir), 2),
        })
    return pd.DataFrame(records)


def normalize_pla_keyword_df(raw_df: pd.DataFrame, brand: str, channel_code: str = "") -> pd.DataFrame:
    """
    Normalize PLA Keyword Report rows, map Portfolio and Intent from Campaign Name,
    and sort by Spends descending within (Portfolio, Intent).
    """
    if raw_df.empty:
        return pd.DataFrame(
            columns=[
                "Campaign ID", "Campaign Name", "AdGroup ID", "KW", "Match Type",
                "Portfolio", "Intent", "Spends", "Impressions", "Clicks", "Orders", "Revenue",
            ]
        )
    records = []
    for _, row in raw_df.iterrows():
        camp_name = str(row.get("Campaign Name") or "").strip()
        kw = str(row.get("attributed_keyword") or row.get("Keyword") or "").strip()
        if not kw:
            continue
        du = _num(row.get("Direct Units Sold") or row.get("Units Sold (Direct)"), as_int=True)
        iu = _num(row.get("Indirect Units Sold") or row.get("Units Sold (Indirect)"), as_int=True)
        dr = _num(row.get("Direct Revenue"))
        ir = _num(row.get("Indirect Revenue"))
        records.append({
            "Campaign ID": str(row.get("Campaign ID") or "").strip(),
            "Campaign Name": camp_name,
            "AdGroup ID": str(row.get("AdGroup ID") or "").strip(),
            "KW": kw,
            "Match Type": str(row.get("keyword_match_type") or "").strip(),
            "Portfolio": map_portfolio_from_campaign(brand, camp_name, channel_code=channel_code),
            "Intent": map_intent(camp_name),
            "Spends": round(_num(row.get("Ad spend") if row.get("Ad spend") is not None else row.get("Ad Spend")), 4),
            "Impressions": _num(row.get("Views"), as_int=True),
            "Clicks": _num(row.get("Clicks") if row.get("Clicks") is not None else row.get("Actions"), as_int=True),
            "Orders": int(du + iu),
            "Revenue": round(float(dr + ir), 2),
        })
    df = pd.DataFrame(records)
    if df.empty:
        return df
    return df.sort_values(["Portfolio", "Intent", "Spends"], ascending=[True, True, False]).reset_index(drop=True)
