#!/usr/bin/env python3
"""
CauseWay Events - Aden Vendor Database Excel Generator
Creates two professionally branded Excel files:
1. Full version with all sources and research notes
2. Clean branded version for professional use
"""

import json
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Fill, PatternFill, Border, Side, Alignment, NamedStyle
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image
from openpyxl.worksheet.datavalidation import DataValidation
from datetime import datetime
import os

# Brand Colors for CauseWay Events
BRAND_PRIMARY = "1E3A5F"  # Deep Navy Blue
BRAND_SECONDARY = "2E8B57"  # Sea Green (Aden coastal theme)
BRAND_ACCENT = "D4AF37"  # Gold accent
BRAND_LIGHT = "F0F8FF"  # Alice Blue background
BRAND_WHITE = "FFFFFF"

# Load research data
def load_research_data():
    with open('/home/ubuntu/comprehensive_aden_vendors_research.json', 'r', encoding='utf-8') as f:
        return json.load(f)

# Parse vendor data from the research results
def parse_vendors(research_data):
    all_vendors = []
    
    for result in research_data['results']:
        category = result['output']['category']
        vendor_count = result['output']['vendor_count']
        vendors_data = result['output']['vendors_data']
        source_urls = result['output']['source_urls']
        data_status = result['output']['data_status']
        research_notes = result['output']['research_notes']
        
        # Parse individual vendors
        if vendors_data and vendors_data != "NOT FOUND":
            vendors_list = vendors_data.split('|||')
            for vendor_str in vendors_list:
                if vendor_str.strip():
                    fields = vendor_str.split('|')
                    vendor = {
                        'Category': category,
                        'Category_AR': get_arabic_category(category),
                        'Vendor_Name': fields[0] if len(fields) > 0 else '',
                        'Contact': fields[1] if len(fields) > 1 else '',
                        'Location': fields[2] if len(fields) > 2 else '',
                        'Services': fields[3] if len(fields) > 3 else '',
                        'Prices': fields[4] if len(fields) > 4 else '',
                        'Capacity': fields[5] if len(fields) > 5 else '',
                        'Strengths': fields[6] if len(fields) > 6 else '',
                        'Payment_Terms': fields[7] if len(fields) > 7 else '',
                        'Notes': fields[8] if len(fields) > 8 else '',
                        'Source_URLs': source_urls,
                        'Data_Status': data_status,
                        'Research_Notes': research_notes,
                        'Last_Updated': datetime.now().strftime('%Y-%m-%d')
                    }
                    all_vendors.append(vendor)
    
    return all_vendors

# Arabic category names
def get_arabic_category(english_category):
    translations = {
        'Hotels with Event Halls': 'الفنادق مع قاعات الفعاليات',
        'Wedding halls and standalone banquet venues': 'قاعات الأعراس والمناسبات',
        'Professional catering companies': 'شركات التموين المحترفة',
        'Traditional Yemeni food caterers': 'مقدمي الطعام اليمني التقليدي',
        'Professional Photographers': 'المصورون المحترفون',
        'Professional videographers and drone operators': 'مصورو الفيديو ومشغلو الطائرات المسيرة',
        'Florists and flower shops': 'محلات الزهور والورود',
        'Event decoration companies': 'شركات تزيين الفعاليات',
        'Bridal makeup artists': 'خبيرات مكياج العرائس',
        'Beauty salons': 'صالونات التجميل',
        'Henna artists': 'فنانات الحناء',
        'Car rental companies': 'شركات تأجير السيارات',
        'Bus and van rental': 'تأجير الباصات والفانات',
        'Limousine and luxury car services': 'خدمات الليموزين والسيارات الفاخرة',
        'Generator rental companies': 'شركات تأجير المولدات',
        'Sound system rental': 'تأجير أنظمة الصوت',
        'Lighting equipment rental': 'تأجير معدات الإضاءة',
        'Furniture rental': 'تأجير الأثاث',
        'Tent and canopy rental': 'تأجير الخيام والمظلات',
        'Stage and platform rental': 'تأجير المسارح والمنصات',
        'Printing services': 'خدمات الطباعة',
        'Wedding cake makers': 'صانعي كيك الأعراس',
        'Sweet shops and dessert caterers': 'محلات الحلويات',
        'DJs and music entertainment': 'دي جي والترفيه الموسيقي',
        'Traditional Yemeni bands': 'الفرق اليمنية التقليدية',
        'Singers and performers': 'المغنون والفنانون',
        'MC and event hosts': 'مقدمو الحفلات',
        'Security companies': 'شركات الأمن',
        'Bottled water suppliers': 'موردو المياه المعبأة',
        'Soft drink and juice distributors': 'موزعو المشروبات الغازية والعصائر',
        'Villas for rent': 'فلل للإيجار',
        'Beach and seaside venues': 'أماكن شاطئية وبحرية',
        'Government and public halls': 'القاعات الحكومية والعامة',
        'Unique and unconventional venues': 'أماكن فريدة وغير تقليدية',
        'Wedding planning companies': 'شركات تنظيم الأعراس',
        'Children entertainment services': 'خدمات ترفيه الأطفال',
        'Fireworks and special effects': 'الألعاب النارية والمؤثرات الخاصة',
        'Gift and favor services': 'خدمات الهدايا والتذكارات',
        'Bridal shops and wedding dress rental': 'محلات فساتين الزفاف',
        'Jewelry rental and accessories': 'تأجير المجوهرات والإكسسوارات'
    }
    return translations.get(english_category, english_category)

# Add PDF extracted data
def add_pdf_vendors():
    """Add vendors from the original PDF document"""
    pdf_vendors = [
        # Water & Juice Services
        {'Category': 'Water & Juice Services', 'Category_AR': 'خدمات المياه والعصائر', 
         'Vendor_Name': 'شركة أروى للمياه المعدنية (Arwa Water)', 'Contact': 'Phone: 234539 (Aden)', 
         'Location': 'Aden', 'Services': 'Bottled water manufacturing, wholesale supply', 
         'Prices': '3,800 YER/carton (0.7×24)', 'Capacity': 'Large scale', 
         'Strengths': 'Established brand, reliable supply', 'Payment_Terms': 'Wholesale pricing available',
         'Notes': 'Shamlan brand', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF', 
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Water & Juice Services', 'Category_AR': 'خدمات المياه والعصائر',
         'Vendor_Name': 'مصنع صفاء عدن للمياه (Safa Aden Water)', 'Contact': 'Phone: 354540, Email: safa.a@den.water',
         'Location': 'Aden - Al-Mansoura', 'Services': 'Bottled water, local manufacturing',
         'Prices': 'Starting from 500 YER/carton', 'Capacity': 'Medium-Large scale',
         'Strengths': 'Local manufacturing, competitive pricing', 'Payment_Terms': 'Cash/Credit',
         'Notes': 'Local Aden manufacturer', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Water & Juice Services', 'Category_AR': 'خدمات المياه والعصائر',
         'Vendor_Name': 'مياه السمو (Al-Sumo Water)', 'Contact': 'WhatsApp: 737888, 877',
         'Location': 'Aden', 'Services': 'Water supply, new brand',
         'Prices': 'Competitive wholesale', 'Capacity': 'Growing',
         'Strengths': 'New brand, flexible service', 'Payment_Terms': 'Negotiable',
         'Notes': 'شركة طيبات عدن', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Water & Juice Services', 'Category_AR': 'خدمات المياه والعصائر',
         'Vendor_Name': 'مياه معين (Ma\'in Water - Bin Jareeba)', 'Contact': 'Phone: +967 770838882',
         'Location': 'Aden (from Hadramout)', 'Services': 'Natural mineral water',
         'Prices': 'Premium pricing', 'Capacity': 'Large scale',
         'Strengths': 'Natural source, quality reputation', 'Payment_Terms': 'Standard terms',
         'Notes': 'شركة بن جريبة', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Water & Juice Services', 'Category_AR': 'خدمات المياه والعصائر',
         'Vendor_Name': 'شركة العيساني للمشروبات (Al-Aisani Beverages)', 'Contact': 'Phone: 345967',
         'Location': 'Aden - Al-Mansoura', 'Services': 'Juices and carbonated drinks distribution',
         'Prices': 'Wholesale rates', 'Capacity': 'Large distribution network',
         'Strengths': 'Wide product range, established distributor', 'Payment_Terms': 'Credit available',
         'Notes': 'Major beverage distributor', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Photography & Video
        {'Category': 'Photography & Video Services', 'Category_AR': 'خدمات التصوير والفيديو',
         'Vendor_Name': 'مجموعة عصام رمزي للتصوير (Essam Ramzy Photography)', 'Contact': 'Phone: 231423, Instagram: @RamzyPho',
         'Location': 'Aden - Crater', 'Services': 'Professional photography, video, montage',
         'Prices': '15 photos package starting 600-1200 YER', 'Capacity': 'Full team available',
         'Strengths': 'Professional equipment, experienced team', 'Payment_Terms': 'Deposit required',
         'Notes': 'Top rated in Aden', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Photography & Video Services', 'Category_AR': 'خدمات التصوير والفيديو',
         'Vendor_Name': 'ستوديو المنصورة للتصوير (Al-Mansoura Studio)', 'Contact': 'Phone: 345082',
         'Location': 'Aden - Al-Mansoura', 'Services': 'Photography, women\'s sessions',
         'Prices': 'Starting 15,000 YER for events', 'Capacity': 'Studio + On-location',
         'Strengths': 'Women-only sessions available', 'Payment_Terms': 'Flexible',
         'Notes': 'Specializes in women events', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Photography & Video Services', 'Category_AR': 'خدمات التصوير والفيديو',
         'Vendor_Name': 'Red Rec Production', 'Contact': 'Instagram: @RedRecProduction, WhatsApp: +967 77103831',
         'Location': 'Aden', 'Services': 'Professional video production, events coverage',
         'Prices': 'Starting $300+', 'Capacity': 'Full production team',
         'Strengths': 'High-end production quality', 'Payment_Terms': '50% advance',
         'Notes': 'Premium video services', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Photography & Video Services', 'Category_AR': 'خدمات التصوير والفيديو',
         'Vendor_Name': 'مصورة منيرة محمد (Munira Mohammed)', 'Contact': 'Instagram: @munira_moh20',
         'Location': 'Aden', 'Services': 'Women\'s photography, weddings',
         'Prices': 'Starting 50,000 YER', 'Capacity': 'Individual freelancer',
         'Strengths': 'Female photographer, home service', 'Payment_Terms': 'Negotiable',
         'Notes': 'Freelance female photographer', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Hotels & Conference Halls
        {'Category': 'Hotels & Conference Halls', 'Category_AR': 'الفنادق وقاعات المؤتمرات',
         'Vendor_Name': 'فندق ومنتجع اللوتس (Lotus Hotel & Resort)', 'Contact': 'Phone: 231188, WhatsApp: 73434444',
         'Location': 'Khormaksar', 'Services': 'Full event hall, accommodation, catering',
         'Prices': 'Starting 500,000 YER for events', 'Capacity': 'Up to 300 persons',
         'Strengths': 'Full-service venue, near airport', 'Payment_Terms': '30% deposit',
         'Notes': 'قاعة اللوتس', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Hotels & Conference Halls', 'Category_AR': 'الفنادق وقاعات المؤتمرات',
         'Vendor_Name': 'فندق ماريوت عدن السياحي (Marriott Aden)', 'Contact': 'Website: marriottaden.com',
         'Location': 'Near Airport', 'Services': 'Conference hall, meetings',
         'Prices': '100,000 YER/day for meetings', 'Capacity': '50 persons',
         'Strengths': 'Professional setup, corporate focus', 'Payment_Terms': 'Standard hotel terms',
         'Notes': 'Small conference hall', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Hotels & Conference Halls', 'Category_AR': 'الفنادق وقاعات المؤتمرات',
         'Vendor_Name': 'فندق القصر الملكي (Royal Palace Hotel)', 'Contact': 'Phone: 78163333, 78222977',
         'Location': 'Al-Mansoura, Al-Humaini Street', 'Services': 'Wedding hall, events, accommodation',
         'Prices': 'Starting 700,000 YER for weddings', 'Capacity': 'Up to 400 persons',
         'Strengths': 'Largest hall in Aden, premium service', 'Payment_Terms': 'Advance booking required',
         'Notes': 'قاعة القصر - أفخم قاعة في عدن', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Hotels & Conference Halls', 'Category_AR': 'الفنادق وقاعات المؤتمرات',
         'Vendor_Name': 'مجمع الأمل السياحي (Al-Amal Tourist Complex)', 'Contact': 'Phone: 330007, Facebook: @AlAmalComplex',
         'Location': 'Sheikh Othman, Al-Madara Street', 'Services': 'Events, conferences, accommodation',
         'Prices': '600,000 YER for events', 'Capacity': '360 persons',
         'Strengths': 'Multiple facilities, good location', 'Payment_Terms': 'Flexible',
         'Notes': 'قاعة الأمل', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Transport & Vehicle Rental
        {'Category': 'Transport & Vehicle Rental', 'Category_AR': 'النقل وتأجير السيارات',
         'Vendor_Name': 'شركة راحتك للسفريات (Rahtak Travel)', 'Contact': 'WhatsApp: 773300778, Instagram: @rahtak.ye',
         'Location': 'Sanaa & Aden (Airport Gate)', 'Services': 'H1, Hiace buses, SUVs (Prado, Fortuner)',
         'Prices': 'Aden-Sanaa ~$200, Daily SUV ~50-70,000 YER', 'Capacity': 'Fleet available',
         'Strengths': 'Modern fleet, reliable service', 'Payment_Terms': 'Cash/Transfer',
         'Notes': 'VIP transport available', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Transport & Vehicle Rental', 'Category_AR': 'النقل وتأجير السيارات',
         'Vendor_Name': 'الطيّار Pilot لتأجير السيارات', 'Contact': 'Phone: 780600133, Facebook: @pilot.tour.ye',
         'Location': 'Crater', 'Services': 'VIP buses, sedan cars',
         'Prices': 'VIP bus Sanaa-Aden 14,000 YER, Daily SUV ~$60-150', 'Capacity': 'Multiple vehicles',
         'Strengths': 'VIP service, professional drivers', 'Payment_Terms': 'Advance booking',
         'Notes': 'Inter-city transport specialist', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Transport & Vehicle Rental', 'Category_AR': 'النقل وتأجير السيارات',
         'Vendor_Name': 'مكتب كنان لتأجير السيارات (Kinan Car Rental)', 'Contact': 'Phone: 775000321',
         'Location': 'Khormaksar', 'Services': 'Sedan cars (Hyundai Elantra, Toyota Corolla)',
         'Prices': 'Without driver ~20,000 YER/day, With driver ~30,000 YER/day', 'Capacity': 'Multiple cars',
         'Strengths': 'Affordable rates, clean vehicles', 'Payment_Terms': 'Daily/Weekly rates',
         'Notes': 'Budget-friendly option', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Transport & Vehicle Rental', 'Category_AR': 'النقل وتأجير السيارات',
         'Vendor_Name': 'أبو خالد لتأجير الباصات (Abu Khaled Bus Rental)', 'Contact': 'Phone: 771234567',
         'Location': 'Sheikh Othman', 'Services': 'Coaster bus 26 passengers, small buses 15 passengers',
         'Prices': 'Coaster with driver ~12,000 YER/day', 'Capacity': '15-26 passengers',
         'Strengths': 'Group transport specialist, local drivers', 'Payment_Terms': 'Negotiable',
         'Notes': 'Best for guest transportation', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Decoration & Flowers
        {'Category': 'Decoration & Flowers', 'Category_AR': 'خدمات الديكور والورود',
         'Vendor_Name': 'رونق الإبداع (Rawnaq Al-Ibda\'a)', 'Contact': 'WhatsApp: 773456789',
         'Location': 'Aden', 'Services': 'Flower arrangements, wedding kosha',
         'Prices': 'Complete wedding bouquet ~250,000 YER', 'Capacity': 'Full event decoration',
         'Strengths': 'Creative designs, natural flowers', 'Payment_Terms': '50% advance',
         'Notes': 'rawnaq_flowers on social media', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Decoration & Flowers', 'Category_AR': 'خدمات الديكور والورود',
         'Vendor_Name': 'مجموعة روز لتنظيم المناسبات (Rose Group Events)', 'Contact': 'Instagram: @t_re_nd_y, WhatsApp: 781271172',
         'Location': 'Aden', 'Services': 'Full wedding coordination (decor & flowers)',
         'Prices': 'Wedding packages 3,000-5,000 SAR', 'Capacity': 'Full event management',
         'Strengths': 'International themes, premium quality', 'Payment_Terms': 'Package pricing',
         'Notes': 'Premium decoration service', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Decoration & Flowers', 'Category_AR': 'خدمات الديكور والورود',
         'Vendor_Name': 'الهيزم الراقي للخيام (Al-Haizam Al-Raqi Tents)', 'Contact': 'Phone: 776060681',
         'Location': 'Khormaksar', 'Services': 'Tent rental and sales',
         'Prices': 'Large tent (20×50m) ~400,000 YER, Small tent (5×15m) ~20,000 YER', 'Capacity': 'Various sizes',
         'Strengths': 'Quality tents, setup included', 'Payment_Terms': 'Rental deposit required',
         'Notes': 'Tent specialist', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Decoration & Flowers', 'Category_AR': 'خدمات الديكور والورود',
         'Vendor_Name': 'أم علي لتنظيم الحفلات (Um Ali Events)', 'Contact': 'Instagram: @bush.gam',
         'Location': 'Aden', 'Services': 'Women\'s events organization',
         'Prices': 'Full wedding organization 350,000 YER+', 'Capacity': 'Full event planning',
         'Strengths': 'Women-focused, local expertise', 'Payment_Terms': '30% deposit',
         'Notes': 'Women\'s event specialist', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Makeup & Beauty
        {'Category': 'Makeup & Beauty', 'Category_AR': 'المكياج والتجميل',
         'Vendor_Name': 'مركز صبّا للتجميل (Seba Beauty Center)', 'Contact': 'Facebook: @SebaBeautyCenter, WhatsApp: 770000111',
         'Location': 'Crater, Arwa Street', 'Services': 'Full bridal makeup and hair',
         'Prices': 'Complete bridal package 120,000 YER', 'Capacity': 'Salon + Home service',
         'Strengths': 'Modern techniques, photography room', 'Payment_Terms': 'Booking required',
         'Notes': 'Full service beauty center', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Makeup & Beauty', 'Category_AR': 'المكياج والتجميل',
         'Vendor_Name': 'حنان عبد الرزاق (Hanan Abdulrazaq)', 'Contact': 'WhatsApp: 737000222',
         'Location': 'Aden (Home service)', 'Services': 'Home bridal makeup',
         'Prices': 'Bridal makeup at home 80,000 YER', 'Capacity': 'Individual artist',
         'Strengths': 'Home service, flexible timing', 'Payment_Terms': 'Cash on service',
         'Notes': 'ميكب أرتيست مستقلة', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Makeup & Beauty', 'Category_AR': 'المكياج والتجميل',
         'Vendor_Name': 'صالون إيفين للسيدات (Even Salon)', 'Contact': 'Facebook: Even Salon',
         'Location': 'Al-Mansoura, Block 5', 'Services': 'Women\'s salon - hair and makeup',
         'Prices': 'Bridal makeup + hair 100,000 YER', 'Capacity': 'Full salon',
         'Strengths': 'Team of stylists, hijab-friendly', 'Payment_Terms': 'Appointment required',
         'Notes': 'Popular ladies salon', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Makeup & Beauty', 'Category_AR': 'المكياج والتجميل',
         'Vendor_Name': 'هاجر وضّاح (Hajar Makeup)', 'Contact': 'Instagram: @hajar_makeup1',
         'Location': 'Aden', 'Services': 'Bridal makeup specialist',
         'Prices': 'Bridal makeup 150,000 YER (includes personal attendance)', 'Capacity': 'Premium individual service',
         'Strengths': 'Top makeup artist in Aden, premium products', 'Payment_Terms': 'Advance booking',
         'Notes': 'Celebrity makeup artist', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Generators & Fuel
        {'Category': 'Generators & Fuel', 'Category_AR': 'المولدات والوقود',
         'Vendor_Name': 'شركة إسناد للتجارة (BQI Best Quality)', 'Contact': 'Phone/WhatsApp: 774544400, Instagram: @BQI_Generators',
         'Location': 'Dar Sa\'ad', 'Services': '5 KVA to 1000 KVA generators (Perkins, Volvo, Iveco)',
         'Prices': '50 KVA ~70,000 YER/day, 125-150 KVA ~150,000 YER/day', 'Capacity': 'Full range available',
         'Strengths': 'All brands, on-site technician', 'Payment_Terms': 'Rental + fuel separate',
         'Notes': 'Largest generator supplier', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Generators & Fuel', 'Category_AR': 'المولدات والوقود',
         'Vendor_Name': 'شركة وايزل لتأجير المولدات (Waizel Generator Rental)', 'Contact': 'WhatsApp: 775886823',
         'Location': 'Al-Mansoura', 'Services': '20-250 KVA generators',
         'Prices': '40 KVA ~20,000 YER/day, 100 KVA ~100,000 YER/day', 'Capacity': 'Medium to large events',
         'Strengths': 'Reliable service, fuel delivery option', 'Payment_Terms': 'Daily rental',
         'Notes': 'Popular for events', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Generators & Fuel', 'Category_AR': 'المولدات والوقود',
         'Vendor_Name': 'مركز الخير لتأجير المواطير (Al-Khair Generator Center)', 'Contact': 'Phone: 775500444',
         'Location': 'Sheikh Othman', 'Services': 'Home generators 3-10 KW',
         'Prices': 'Home generator 5KW ~8,000 YER/day', 'Capacity': 'Small events',
         'Strengths': 'Affordable, quick delivery', 'Payment_Terms': 'Cash',
         'Notes': 'Budget option for small events', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Rental of Consumables
        {'Category': 'Rental of Consumables', 'Category_AR': 'المواد الاستهلاكية للفعاليات',
         'Vendor_Name': 'خدمات مروان للأفراح (Marwan Events Services)', 'Contact': 'Phone: 776543210',
         'Location': 'Sheikh Othman', 'Services': 'Chairs, tables, party supplies rental',
         'Prices': 'Plastic chair 150 YER/day, Victorian chair 500 YER/day', 'Capacity': 'Large inventory',
         'Strengths': 'Wide selection, delivery included', 'Payment_Terms': 'Per item rental',
         'Notes': 'Complete party supplies', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Rental of Consumables', 'Category_AR': 'المواد الاستهلاكية للفعاليات',
         'Vendor_Name': 'عدن فييستا (Aden Fiesta)', 'Contact': 'Instagram: @aden_fiesta, WhatsApp: 771234985',
         'Location': 'Crater', 'Services': 'Sound systems, lighting, effects rental',
         'Prices': 'Small sound package 30,000 YER, Full DJ package 80,000 YER', 'Capacity': 'All event sizes',
         'Strengths': 'Modern equipment, professional setup', 'Payment_Terms': 'Package pricing',
         'Notes': 'Sound & lighting specialist', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Rental of Consumables', 'Category_AR': 'المواد الاستهلاكية للفعاليات',
         'Vendor_Name': 'فرقة الإخوة الموسيقية (Al-Ikhwa Music Band)', 'Contact': 'Phone: 263736',
         'Location': 'Crater', 'Services': 'Speakers rental, traditional band',
         'Prices': 'Large speaker with mic 15,000 YER, Full band 100,000 YER/night', 'Capacity': 'Various packages',
         'Strengths': 'Traditional Yemeni music, experienced', 'Payment_Terms': 'Booking deposit',
         'Notes': 'Traditional entertainment', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        # Security Services
        {'Category': 'Security Services', 'Category_AR': 'خدمات الأمن',
         'Vendor_Name': 'شركة وايز للخدمات الأمنية (Wise Security)', 'Contact': 'Phone: 276266-02, Email: info@wisessc.com',
         'Location': 'Khormaksar', 'Services': 'Private event security',
         'Prices': 'Small event ~50,000 YER, Large event 200,000 YER', 'Capacity': 'Scalable teams',
         'Strengths': 'Licensed, trained personnel', 'Payment_Terms': 'Contract based',
         'Notes': 'Professional security company', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
        
        {'Category': 'Security Services', 'Category_AR': 'خدمات الأمن',
         'Vendor_Name': 'شركة الأسد للأمن والسلامة (Lion Security)', 'Contact': 'Phone: 733311100, Facebook: @Lionsafety&security',
         'Location': 'Al-Mansoura', 'Services': 'Security, protection, crowd control',
         'Prices': 'VIP protection 100,000 YER/day, Private event ~80,000 YER', 'Capacity': 'Large teams available',
         'Strengths': 'VIP experience, international standards', 'Payment_Terms': 'Advance payment',
         'Notes': 'Premium security services', 'Source_URLs': 'PDF Document', 'Data_Status': 'Verified-PDF',
         'Research_Notes': 'From original CauseWay Events database', 'Last_Updated': '2024-12-23'},
    ]
    return pdf_vendors

def create_branded_excel_with_sources(vendors, filename):
    """Create the full Excel file with all sources and research notes"""
    wb = Workbook()
    
    # Define styles
    header_font = Font(name='Arial', size=12, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color=BRAND_PRIMARY, end_color=BRAND_PRIMARY, fill_type='solid')
    subheader_fill = PatternFill(start_color=BRAND_SECONDARY, end_color=BRAND_SECONDARY, fill_type='solid')
    alt_row_fill = PatternFill(start_color=BRAND_LIGHT, end_color=BRAND_LIGHT, fill_type='solid')
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    # Create Cover Sheet
    ws_cover = wb.active
    ws_cover.title = "Cover"
    ws_cover.merge_cells('A1:H3')
    ws_cover['A1'] = "CauseWay Events - قاعدة بيانات موردي خدمات الفعاليات"
    ws_cover['A1'].font = Font(name='Arial', size=24, bold=True, color=BRAND_PRIMARY)
    ws_cover['A1'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws_cover['A5'] = "Aden, Yemen - عدن، اليمن"
    ws_cover['A5'].font = Font(name='Arial', size=16, bold=True)
    
    ws_cover['A7'] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws_cover['A8'] = "Version: 1.0 - Full Database with Sources"
    ws_cover['A9'] = f"Total Vendors: {len(vendors)}"
    
    ws_cover['A11'] = "COMPREHENSIVE EVENT SERVICES VENDOR DATABASE"
    ws_cover['A11'].font = Font(name='Arial', size=14, bold=True, color=BRAND_SECONDARY)
    
    ws_cover['A13'] = "This database includes verified vendor information across all event service categories"
    ws_cover['A14'] = "covering all districts of Aden: Khormaksar, Crater, Al-Mansoura, Sheikh Othman,"
    ws_cover['A15'] = "Tawahi, Dar Sa'ad, Little Aden, Al-Buraiqa, and Ma'alla."
    
    ws_cover['A17'] = "Categories Covered:"
    categories = list(set([v['Category'] for v in vendors]))
    for i, cat in enumerate(categories[:20], start=18):
        ws_cover[f'A{i}'] = f"• {cat}"
    
    # Create Master List sheet
    ws_master = wb.create_sheet("Master List - القائمة الرئيسية")
    
    # Headers
    headers = ['#', 'Category', 'الفئة', 'Vendor Name', 'Contact', 'Location', 'Services', 
               'Prices', 'Capacity', 'Strengths', 'Payment Terms', 'Notes', 'Sources', 
               'Data Status', 'Last Updated']
    
    for col, header in enumerate(headers, 1):
        cell = ws_master.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    # Data rows
    for row_num, vendor in enumerate(vendors, 2):
        ws_master.cell(row=row_num, column=1, value=row_num-1)
        ws_master.cell(row=row_num, column=2, value=vendor.get('Category', ''))
        ws_master.cell(row=row_num, column=3, value=vendor.get('Category_AR', ''))
        ws_master.cell(row=row_num, column=4, value=vendor.get('Vendor_Name', ''))
        ws_master.cell(row=row_num, column=5, value=vendor.get('Contact', ''))
        ws_master.cell(row=row_num, column=6, value=vendor.get('Location', ''))
        ws_master.cell(row=row_num, column=7, value=vendor.get('Services', ''))
        ws_master.cell(row=row_num, column=8, value=vendor.get('Prices', ''))
        ws_master.cell(row=row_num, column=9, value=vendor.get('Capacity', ''))
        ws_master.cell(row=row_num, column=10, value=vendor.get('Strengths', ''))
        ws_master.cell(row=row_num, column=11, value=vendor.get('Payment_Terms', ''))
        ws_master.cell(row=row_num, column=12, value=vendor.get('Notes', ''))
        ws_master.cell(row=row_num, column=13, value=vendor.get('Source_URLs', ''))
        ws_master.cell(row=row_num, column=14, value=vendor.get('Data_Status', ''))
        ws_master.cell(row=row_num, column=15, value=vendor.get('Last_Updated', ''))
        
        # Apply alternating row colors
        if row_num % 2 == 0:
            for col in range(1, 16):
                ws_master.cell(row=row_num, column=col).fill = alt_row_fill
        
        # Apply borders
        for col in range(1, 16):
            ws_master.cell(row=row_num, column=col).border = border
            ws_master.cell(row=row_num, column=col).alignment = Alignment(wrap_text=True, vertical='top')
    
    # Set column widths
    column_widths = [5, 25, 25, 35, 40, 25, 40, 25, 20, 35, 20, 30, 50, 15, 12]
    for i, width in enumerate(column_widths, 1):
        ws_master.column_dimensions[get_column_letter(i)].width = width
    
    # Freeze header row
    ws_master.freeze_panes = 'A2'
    
    # Create category-specific sheets
    for category in categories:
        cat_vendors = [v for v in vendors if v['Category'] == category]
        if cat_vendors:
            # Truncate sheet name to 31 characters (Excel limit)
            sheet_name = category[:31].replace('/', '-').replace('\\', '-').replace('*', '-').replace('?', '-').replace('[', '-').replace(']', '-')
            ws_cat = wb.create_sheet(sheet_name)
            
            # Headers for category sheet
            cat_headers = ['#', 'Vendor Name', 'Contact', 'Location', 'Services', 'Prices', 'Strengths', 'Notes']
            for col, header in enumerate(cat_headers, 1):
                cell = ws_cat.cell(row=1, column=col, value=header)
                cell.font = header_font
                cell.fill = subheader_fill
                cell.border = border
            
            for row_num, vendor in enumerate(cat_vendors, 2):
                ws_cat.cell(row=row_num, column=1, value=row_num-1)
                ws_cat.cell(row=row_num, column=2, value=vendor.get('Vendor_Name', ''))
                ws_cat.cell(row=row_num, column=3, value=vendor.get('Contact', ''))
                ws_cat.cell(row=row_num, column=4, value=vendor.get('Location', ''))
                ws_cat.cell(row=row_num, column=5, value=vendor.get('Services', ''))
                ws_cat.cell(row=row_num, column=6, value=vendor.get('Prices', ''))
                ws_cat.cell(row=row_num, column=7, value=vendor.get('Strengths', ''))
                ws_cat.cell(row=row_num, column=8, value=vendor.get('Notes', ''))
                
                for col in range(1, 9):
                    ws_cat.cell(row=row_num, column=col).border = border
                    ws_cat.cell(row=row_num, column=col).alignment = Alignment(wrap_text=True, vertical='top')
            
            # Set column widths for category sheets
            cat_widths = [5, 35, 40, 25, 40, 25, 35, 30]
            for i, width in enumerate(cat_widths, 1):
                ws_cat.column_dimensions[get_column_letter(i)].width = width
    
    # Create Summary Statistics sheet
    ws_stats = wb.create_sheet("Statistics - الإحصائيات")
    ws_stats['A1'] = "Category Summary"
    ws_stats['A1'].font = Font(name='Arial', size=14, bold=True)
    
    ws_stats['A3'] = "Category"
    ws_stats['B3'] = "الفئة"
    ws_stats['C3'] = "Vendor Count"
    for col in range(1, 4):
        ws_stats.cell(row=3, column=col).font = header_font
        ws_stats.cell(row=3, column=col).fill = header_fill
    
    category_counts = {}
    for v in vendors:
        cat = v['Category']
        category_counts[cat] = category_counts.get(cat, 0) + 1
    
    for row, (cat, count) in enumerate(sorted(category_counts.items()), 4):
        ws_stats.cell(row=row, column=1, value=cat)
        ws_stats.cell(row=row, column=2, value=get_arabic_category(cat))
        ws_stats.cell(row=row, column=3, value=count)
    
    ws_stats.column_dimensions['A'].width = 40
    ws_stats.column_dimensions['B'].width = 35
    ws_stats.column_dimensions['C'].width = 15
    
    wb.save(filename)
    print(f"Created: {filename}")

def create_clean_branded_excel(vendors, filename):
    """Create the clean branded Excel file without sources"""
    wb = Workbook()
    
    # Define styles
    header_font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color=BRAND_PRIMARY, end_color=BRAND_PRIMARY, fill_type='solid')
    accent_fill = PatternFill(start_color=BRAND_ACCENT, end_color=BRAND_ACCENT, fill_type='solid')
    alt_row_fill = PatternFill(start_color=BRAND_LIGHT, end_color=BRAND_LIGHT, fill_type='solid')
    border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    # Cover Sheet
    ws_cover = wb.active
    ws_cover.title = "الغلاف - Cover"
    ws_cover.merge_cells('A1:F3')
    ws_cover['A1'] = "CauseWay Events"
    ws_cover['A1'].font = Font(name='Arial', size=28, bold=True, color=BRAND_PRIMARY)
    ws_cover['A1'].alignment = Alignment(horizontal='center', vertical='center')
    
    ws_cover.merge_cells('A4:F4')
    ws_cover['A4'] = "قاعدة بيانات موردي خدمات الفعاليات - عدن، اليمن"
    ws_cover['A4'].font = Font(name='Arial', size=18, bold=True, color=BRAND_SECONDARY)
    ws_cover['A4'].alignment = Alignment(horizontal='center')
    
    ws_cover['A6'] = "Event Services Vendor Database - Aden, Yemen"
    ws_cover['A6'].font = Font(name='Arial', size=14)
    
    ws_cover['A8'] = f"إجمالي الموردين | Total Vendors: {len(vendors)}"
    ws_cover['A8'].font = Font(name='Arial', size=12, bold=True)
    
    ws_cover['A10'] = "الفئات المشمولة | Categories Included:"
    categories = list(set([v['Category'] for v in vendors]))
    ws_cover['A11'] = f"{len(categories)} categories covering all event service needs"
    
    ws_cover['A13'] = "المناطق المغطاة | Districts Covered:"
    ws_cover['A14'] = "Khormaksar, Crater, Al-Mansoura, Sheikh Othman, Tawahi, Dar Sa'ad, Little Aden, Al-Buraiqa, Ma'alla"
    
    ws_cover['A16'] = f"تاريخ الإصدار | Issue Date: {datetime.now().strftime('%Y-%m-%d')}"
    
    # Main Database Sheet
    ws_main = wb.create_sheet("Vendors - الموردين")
    
    headers = ['#', 'الفئة\nCategory', 'اسم المورد\nVendor Name', 'التواصل\nContact', 
               'الموقع\nLocation', 'الخدمات\nServices', 'الأسعار\nPrices', 'ملاحظات\nNotes']
    
    for col, header in enumerate(headers, 1):
        cell = ws_main.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    ws_main.row_dimensions[1].height = 35
    
    for row_num, vendor in enumerate(vendors, 2):
        ws_main.cell(row=row_num, column=1, value=row_num-1)
        ws_main.cell(row=row_num, column=2, value=f"{vendor.get('Category_AR', '')}\n{vendor.get('Category', '')}")
        ws_main.cell(row=row_num, column=3, value=vendor.get('Vendor_Name', ''))
        ws_main.cell(row=row_num, column=4, value=vendor.get('Contact', ''))
        ws_main.cell(row=row_num, column=5, value=vendor.get('Location', ''))
        ws_main.cell(row=row_num, column=6, value=vendor.get('Services', ''))
        ws_main.cell(row=row_num, column=7, value=vendor.get('Prices', ''))
        ws_main.cell(row=row_num, column=8, value=vendor.get('Notes', ''))
        
        if row_num % 2 == 0:
            for col in range(1, 9):
                ws_main.cell(row=row_num, column=col).fill = alt_row_fill
        
        for col in range(1, 9):
            ws_main.cell(row=row_num, column=col).border = border
            ws_main.cell(row=row_num, column=col).alignment = Alignment(wrap_text=True, vertical='top')
    
    # Column widths
    widths = [5, 30, 35, 40, 25, 45, 25, 30]
    for i, width in enumerate(widths, 1):
        ws_main.column_dimensions[get_column_letter(i)].width = width
    
    ws_main.freeze_panes = 'A2'
    
    # Quick Reference Sheet by Category
    ws_quick = wb.create_sheet("Quick Ref - مرجع سريع")
    
    ws_quick['A1'] = "Quick Reference by Category - مرجع سريع حسب الفئة"
    ws_quick['A1'].font = Font(name='Arial', size=14, bold=True)
    ws_quick.merge_cells('A1:D1')
    
    current_row = 3
    for category in sorted(categories):
        cat_vendors = [v for v in vendors if v['Category'] == category]
        
        # Category header
        ws_quick.cell(row=current_row, column=1, value=f"{category} | {get_arabic_category(category)}")
        ws_quick.cell(row=current_row, column=1).font = Font(bold=True, color='FFFFFF')
        ws_quick.cell(row=current_row, column=1).fill = header_fill
        ws_quick.merge_cells(f'A{current_row}:D{current_row}')
        current_row += 1
        
        # Vendor list
        for vendor in cat_vendors:
            ws_quick.cell(row=current_row, column=1, value=vendor.get('Vendor_Name', ''))
            ws_quick.cell(row=current_row, column=2, value=vendor.get('Contact', ''))
            ws_quick.cell(row=current_row, column=3, value=vendor.get('Location', ''))
            ws_quick.cell(row=current_row, column=4, value=vendor.get('Prices', ''))
            current_row += 1
        
        current_row += 1  # Space between categories
    
    ws_quick.column_dimensions['A'].width = 35
    ws_quick.column_dimensions['B'].width = 40
    ws_quick.column_dimensions['C'].width = 25
    ws_quick.column_dimensions['D'].width = 25
    
    wb.save(filename)
    print(f"Created: {filename}")

def main():
    print("Loading research data...")
    research_data = load_research_data()
    
    print("Parsing vendor data from research...")
    research_vendors = parse_vendors(research_data)
    
    print("Adding PDF extracted vendors...")
    pdf_vendors = add_pdf_vendors()
    
    # Combine all vendors
    all_vendors = research_vendors + pdf_vendors
    
    # Remove duplicates based on vendor name (keep first occurrence)
    seen_names = set()
    unique_vendors = []
    for v in all_vendors:
        name = v.get('Vendor_Name', '').lower().strip()
        if name and name not in seen_names:
            seen_names.add(name)
            unique_vendors.append(v)
    
    print(f"Total unique vendors: {len(unique_vendors)}")
    
    # Create output directory
    os.makedirs('/home/ubuntu/causeway_events/output', exist_ok=True)
    
    # Create both Excel files
    print("\nCreating Excel files...")
    create_branded_excel_with_sources(
        unique_vendors, 
        '/home/ubuntu/causeway_events/output/CauseWay_Events_Vendor_Database_FULL_with_Sources.xlsx'
    )
    
    create_clean_branded_excel(
        unique_vendors,
        '/home/ubuntu/causeway_events/output/CauseWay_Events_Vendor_Database_CLEAN_Branded.xlsx'
    )
    
    print("\n✅ Excel files created successfully!")
    print(f"📁 Location: /home/ubuntu/causeway_events/output/")

if __name__ == "__main__":
    main()
