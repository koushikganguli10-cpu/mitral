# -*- coding: utf-8 -*-
"""Generates Life_Science_MCQ_Practice_44_Slides.pptx — 44 Bengali MCQs, one per slide.

Usage: python3 build_deck.py
Requires: pip install python-pptx
"""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

FONT = "Nirmala UI"
BG = RGBColor(0x0B, 0x12, 0x20)
BAND = RGBColor(0x15, 0x22, 0x38)
CARD = RGBColor(0x1B, 0x2A, 0x44)
PANEL = RGBColor(0x13, 0x22, 0x38)
WHITE = RGBColor(0xF8, 0xFA, 0xFC)
MUTED = RGBColor(0xCB, 0xD5, 0xE1)
DIM = RGBColor(0x94, 0xA3, 0xB8)

SECTIONS = {
    1: ("Section 1 — Cell Biology, Chemistry and Cell Organelles", RGBColor(0x22, 0xD3, 0xEE)),
    2: ("Section 2 — Biomolecules and Human Physiology", RGBColor(0x4A, 0xDE, 0x80)),
    3: ("Section 3 — Cell Structure and Cell Division", RGBColor(0xFB, 0xBF, 0x24)),
}

# num, section, topic, question, options, answer, visual, extra, note
S = [
(1,1,"Essential Elements","নিচের কোনটি মাইক্রোনিউট্রিয়েন্ট মৌল?",
 ["N","P","K","Mo"],"D",
 "Plant mineral nutrition infographic showing macro- and micronutrients.",
 "মলিবডেনাম (Mo) নাইট্রোজেন বিপাকে গুরুত্বপূর্ণ ভূমিকা পালন করে। এটি নাইট্রোজেনেজ এনজাইমের একটি উপাদান।",
 "N, P, K হল ম্যাক্রোনিউট্রিয়েন্ট; Mo হল মাইক্রোনিউট্রিয়েন্ট।"),
(2,1,"Acids","নিচের কোনটি তীব্র অ্যাসিড নয়?",
 ["H₂CO₃","HCl","H₂SO₄","HNO₃"],"A",
 "Four chemical formula cards with an acid-strength comparison chart.",
 "H₂CO₃ বা কার্বনিক অ্যাসিড একটি দুর্বল অ্যাসিড। এটি রক্তের bicarbonate buffer system-এর অংশ।", None),
(3,1,"Carbohydrates","C₆H₁₂O₆ কার সংকেত?",
 ["কার্বোহাইড্রেট","প্রোটিন","ফ্যাট","গ্লুকোজ"],"D",
 "Glucose molecular structure and a simple carbohydrate classification chart.",
 "গ্লুকোজ একটি ছয়-কার্বনবিশিষ্ট মনোস্যাকারাইড বা হেক্সোজ শর্করা।", None),
(4,1,"Energy Value of Food","9.3 kcal তাপ উৎপন্ন হয় কোন বস্তু থেকে?",
 ["1 গ্রাম প্রোটিন থেকে","1 গ্রাম ফ্যাট থেকে","1 গ্রাম কার্বোহাইড্রেট থেকে","1 গ্রাম গ্লুকোজ থেকে"],"B",
 "Comparison chart showing energy obtained from protein, carbohydrate and fat.",
 "প্রতি গ্রাম ফ্যাট থেকে প্রায় 9 kcal, প্রোটিন ও কার্বোহাইড্রেট থেকে প্রায় 4 kcal শক্তি পাওয়া যায়।", None),
(5,1,"Discovery of Cell","রবার্ট হুক কত খ্রিস্টাব্দে কোষ আবিষ্কার করেন?",
 ["1610 খ্রিস্টাব্দে","1660 খ্রিস্টাব্দে","1665 খ্রিস্টাব্দে","1640 খ্রিস্টাব্দে"],"C",
 "Robert Hooke's portrait and a reproduction of the cork-cell drawing from Micrographia.",
 "1665 সালে Robert Hooke তাঁর Micrographia গ্রন্থে কর্কের কোষ পর্যবেক্ষণ করে Cell শব্দটি ব্যবহার করেন।", None),
(6,1,"Plasma Membrane Model","কোষপর্দাকে P-L-P দ্বিস্তরীয় পর্দারূপে কোন বিজ্ঞানী অভিহিত করেন?",
 ["স্নেইডেন","রবার্টসন","ড্যানিয়েল","সিম"],"B",
 "Plasma membrane cross-section showing protein-lipid-protein arrangement.",
 "Robertson-এর Unit Membrane Model অনুযায়ী কোষপর্দা তিন-স্তরবিশিষ্ট বলে বর্ণিত হয়।",
 "সম্পাদকীয়: P-L-P sandwich model ড্যানিয়েলি–ড্যাভসনের; এখানে Robertson-এর Unit Membrane Model-এর পরিভাষা ধরে রাখা হয়েছে (মূল প্রশ্নপত্রের উত্তর-সূচি অনুযায়ী)।"),
(7,1,"Protein Factory","কোষের প্রোটিন ফ্যাক্টরি কোনটি?",
 ["লাইসোজোম","রাইবোজোম","সেন্ট্রোজোম","মেসোজোম"],"B",
 "Ribosome attached to rough endoplasmic reticulum, showing protein synthesis.",
 "রাইবোজোম 80S (ইউক্যারিওটিক সাইটোপ্লাজমে) এবং 70S (প্রোক্যারিওট ও মাইটোকন্ড্রিয়া/প্লাস্টিডে) হতে পারে।", None),
(8,1,"Trace Elements","কোনটি সাইটোপ্লাজমের ট্রেস এলিমেন্ট?",
 ["Na","Mo","N","H"],"B",
 "Cell illustration with a highlighted cytoplasm and mineral-element symbols.",
 "Trace elements অতি অল্প পরিমাণে প্রয়োজন হলেও কোষের বিপাকীয় কাজে গুরুত্বপূর্ণ।", None),
(9,1,"Brain of the Cell","কোষের মস্তিষ্ক কোনটি?",
 ["নিউক্লিয়াস","মাইটোকন্ড্রিয়া","লাইসোজোম","রাইবোজোম"],"A",
 "Labelled animal cell highlighting the nucleus.",
 "নিউক্লিয়াসে DNA থাকে এবং এটি কোষের অধিকাংশ কার্যকলাপ নিয়ন্ত্রণ করে।", None),
(10,1,"Powerhouse of the Cell","কোন অঙ্গাণুকে কোষের শক্তি ঘর বলা হয়?",
 ["রাইবোজোম","লাইসোজোম","মাইটোকন্ড্রিয়া","সেন্ট্রিওল"],"C",
 "Mitochondrion diagram showing cristae and ATP production.",
 "মাইটোকন্ড্রিয়াকে Powerhouse of the Cell বলা হয়। লাইসোজোমকে Suicidal Bag বলা হয়।",
 "শিক্ষক নোট: মুদ্রিত উৎসে এই প্রশ্নের শিরোনাম 'Suicidal Bag' ছিল, কিন্তু প্রশ্নটি শক্তি ঘর সম্পর্কিত — মূল পৃষ্ঠার সঙ্গে মিলিয়ে নিন। এখানে প্রশ্নানুযায়ী উত্তর: মাইটোকন্ড্রিয়া।"),
(11,1,"Cell Secretion","কোষের ক্ষরণ নিয়ন্ত্রণ করে কোন অঙ্গাণু?",
 ["মাইটোকন্ড্রিয়া","রাইবোজোম","লাইসোজোম","গলজি বডি"],"D",
 "Golgi apparatus showing modification, packaging and secretion of proteins.",
 "গলজি বডি প্রোটিন ও লিপিডকে পরিবর্তন, প্যাকেজিং এবং পরিবহনে সাহায্য করে।", None),
(12,1,"Suicidal Bag","নিচের কোনটিকে সুইসাইড ব্যাগ বলে?",
 ["রাইবোজোম","লাইসোজোম","নিউক্লিয়াস","সেন্ট্রোজোম"],"B",
 "Lysosome releasing digestive enzymes inside a cell.",
 "লাইসোজোমে বিভিন্ন ধরনের hydrolytic enzyme থাকে, যা কোষের অপ্রয়োজনীয় উপাদান ভেঙে দেয়।", None),
(13,1,"Meristematic Tissue","একই আকৃতি সম্পন্ন, পাতলা কোষপ্রাচীরবিশিষ্ট, সর্বদা বিভাজনক্ষম তরুণ কোষ সমষ্টি হল—",
 ["স্থায়ী কলা","ভাজক কলা","প্যারেনকাইমা","কোলেনকাইমা"],"B",
 "Root and shoot apical meristem with a labelled diagram.",
 "ভাজক কলা উদ্ভিদের বৃদ্ধি ঘটায়। Apical meristem দৈর্ঘ্য বৃদ্ধিতে সাহায্য করে।", None),
(14,1,"Plant Tissues","নিম্নলিখিত কোন কলার কোষপ্রাচীরে কূপ থাকে?",
 ["স্ক্লেরেনকাইমা","কোলেনকাইমা","ফ্লোয়েম","জাইলেম"],"D",
 "Microscopic comparison of sclerenchyma and xylem cells showing pits.",
 "জাইলেমের ট্রাকিড ও ভেসেল উপাদানে কূপ বা pits দেখা যায়।", None),
(15,1,"Transport in Plants","কোন কলার মাধ্যমে জল ও জলে দ্রবীভূত খনিজ লবণ ঊর্ধ্বমুখে বাহিত হয়?",
 ["ফ্লোয়েম","প্যারেনকাইমা","জাইলেম","কোলেনকাইমা"],"C",
 "Plant vascular bundle showing upward water transport through xylem.",
 "জাইলেম জল ও খনিজ লবণ পরিবহন করে; ফ্লোয়েম প্রধানত প্রস্তুত খাদ্য পরিবহন করে।", None),
(16,1,"Nervous Tissue","কোন প্রকার প্রাণীকলা মস্তিষ্ক, সুষুম্নাকাণ্ড এবং স্নায়ুতে থাকে?",
 ["পেশিকলা","আবরণী কলা","স্নায়ুকলা","যোজক কলা"],"C",
 "Neuron structure with dendrite, cell body and axon.",
 "নিউরন স্নায়ুকলার গঠনগত ও কার্যগত একক।", None),
(17,1,"Pancreas","কোন অঙ্গের আলফা ও বিটা কোষ থেকে গ্লুকাগন এবং ইনসুলিন ক্ষরিত হয়?",
 ["অগ্ন্যাশয়","যকৃৎ","পাকস্থলী","বৃক্ক"],"A",
 "Pancreatic islets showing alpha cells and beta cells.",
 "অগ্ন্যাশয়ের আলফা কোষ গ্লুকাগন এবং বিটা কোষ ইনসুলিন ক্ষরণ করে।", None),
(18,1,"Mixed Gland","কোনটি মিশ্রগ্রন্থি?",
 ["যকৃৎ","পাকস্থলী","অগ্ন্যাশয়","বৃক্ক"],"C",
 "Pancreas with endocrine and exocrine functions illustrated separately.",
 "অগ্ন্যাশয় অন্তঃক্ষরা ও বহিঃক্ষরা—উভয় ধরনের গ্রন্থির কাজ করে।", None),
(19,1,"Reflex Action","প্রতিবর্ত ক্রিয়া নিয়ন্ত্রণ করে—",
 ["সুষুম্নাকাণ্ড","মস্তিষ্ক","ডায়াফ্রাম","ফুসফুস"],"A",
 "Reflex arc diagram showing receptor, sensory neuron, spinal cord and motor neuron.",
 "প্রতিবর্ত ক্রিয়ার প্রধান সমন্বয়ক কেন্দ্র সাধারণত সুষুম্নাকাণ্ড।",
 "শিক্ষক নোট: উৎসে শিরোনাম 'Hormones' ছিল, কিন্তু প্রশ্নটি প্রতিবর্ত ক্রিয়া সম্পর্কিত।"),
(20,1,"Human Anatomy","বক্ষগহ্বরের হৃৎপিণ্ডের দুপাশে মধ্যচ্ছদার উপরে অবস্থিত অঙ্গ—",
 ["প্লীহা","বৃক্ক","ফুসফুস","পাকস্থলী"],"C",
 "Human thoracic cavity diagram showing lungs, heart and diaphragm.",
 "মধ্যচ্ছদা বা Diaphragm বক্ষগহ্বর ও উদরগহ্বরকে পৃথক করে।", None),
(21,1,"Monosaccharides","মনোস্যাকারাইডের জৈবনিক প্রক্রিয়ায় ভূমিকা সম্পর্কিত কোন বক্তব্যটি সঠিক নয়?",
 ["মনোস্যাকারাইড থেকে প্রয়োজনমতো জটিল শর্করা তৈরি হতে পারে","মানুষের রক্তে মনোস্যাকারাইড রূপে গ্যালাকটোজ থাকে","মনোস্যাকারাইড পলিমারস্যাকারাইড হয়ে জটিল শর্করা গঠন করে","শ্বসনে গ্লুকোজ ভেঙে শক্তি উৎপন্ন হয়"],"B",
 "Glucose, fructose and galactose structures connected to polysaccharide formation.",
 "গ্লুকোজ, ফ্রুক্টোজ ও গ্যালাকটোজ হলো গুরুত্বপূর্ণ মনোস্যাকারাইড।",
 "সম্পাদকীয়: মানুষের রক্তে মনোস্যাকারাইড রূপে থাকে গ্লুকোজ (সাধারণভাবে), গ্যালাকটোজ নয় — তাই (B) সঠিক নয়। মূল উৎসের সঙ্গে মিলিয়ে নিন।"),
(22,1,"Peptide Bond","অ্যামাইনো অ্যাসিডগুলি কোন বন্ধন দ্বারা যুক্ত হয়ে প্রোটিন গঠন করে?",
 ["গ্লাইকোসাইডিক বন্ধন","হাইড্রোজেন বন্ধন","ডাই-এস্টার বন্ধন","পেপটাইড বন্ধন"],"D",
 "Two amino acids joining through a condensation reaction to form a peptide bond.",
 "পেপটাইড বন্ধন গঠনের সময় এক অণু জল নির্গত হয়।", None),
(23,1,"Nucleotide","নিউক্লিওটাইড থেকে—",
 ["পলিস্যাকারাইড গঠিত হয়","প্রোটিন গঠিত হয়","নিউক্লিক অ্যাসিড গঠিত হয়","লিপিড গঠিত হয়"],"C",
 "Nucleotide structure showing phosphate, pentose sugar and nitrogenous base.",
 "নিউক্লিওটাইড হলো DNA ও RNA-এর গঠনগত একক।", None),
(24,2,"Blood Clotting","কোন জৈব অণু রক্ত জমাট বাঁধার উপাদান রূপে কাজ করে?",
 ["পলিস্যাকারাইড","প্রোটিন","লিপিড","নিউক্লিক অ্যাসিড"],"B",
 "Blood clot formation showing fibrin meshwork and platelets.",
 "ফাইব্রিনোজেন একটি প্লাজমা প্রোটিন, যা ফাইব্রিনে পরিণত হয়ে রক্ত জমাট বাঁধতে সাহায্য করে।", None),
(25,2,"Structural Proteins","চুল ও নখে কোন প্রোটিন থাকে?",
 ["অ্যালবুমিন","মায়োগ্লোবিন","কেরাটিন","প্রোটিন"],"C",
 "Cross-section of hair and nail showing keratin.",
 "কেরাটিন একটি তন্তুময় গঠনগত প্রোটিন।", None),
(26,2,"Lipids","দেহের তাপ সংরক্ষণে কোন জৈব অণু বিশেষ ভূমিকা পালন করে?",
 ["লিপিড","প্রোটিন","পলিস্যাকারাইড","নিউক্লিক অ্যাসিড"],"A",
 "Human body adipose tissue illustration showing thermal insulation.",
 "ত্বকের নিচে সঞ্চিত চর্বি দেহের তাপক্ষয় কমাতে সাহায্য করে।", None),
(27,2,"Amino Acids","মেলানিন রঞ্জক ও থাইরক্সিন হরমোনের উৎস হল—",
 ["ট্রিপটোফ্যান নামক অ্যামাইনো অ্যাসিড","টাইরোসিন নামক অ্যামাইনো অ্যাসিড","ভ্যালিন নামক অ্যামাইনো অ্যাসিড","মিথিওনিন নামক অ্যামাইনো অ্যাসিড"],"B",
 "Tyrosine metabolic pathway showing melanin and thyroid hormone synthesis.",
 "টাইরোসিন থেকে T3 ও T4 থাইরয়েড হরমোন তৈরি হয়।", None),
(28,2,"Essential Fatty Acids","লিনোলেইক অ্যাসিড ও অ্যারাকিডোনিক অ্যাসিড হল—",
 ["অপরিহার্য অ্যামাইনো অ্যাসিড","অপরিহার্য অ্যামাইনো অ্যাসিড নয়","অপরিহার্য ফ্যাটি অ্যাসিড","নিউক্লিক অ্যাসিড"],"C",
 "Chemical structures of linoleic acid and arachidonic acid.",
 "লিনোলেইক অ্যাসিড একটি অপরিহার্য ওমেগা-6 ফ্যাটি অ্যাসিড।",
 "সম্পাদকীয়: অ্যারাকিডোনিক অ্যাসিড শর্তসাপেক্ষে অপরিহার্য — লিনোলেইক অ্যাসিড থেকে দেহে তৈরি করতে পারে।"),
(29,2,"Nitrogenous Bases","নিচের কোনটি পিরিমিডিন ক্ষারক নয়?",
 ["থাইমিন","অ্যাডেনিন","সাইটোসিন","ইউরাসিল"],"B",
 "Purine versus pyrimidine comparison chart.",
 "অ্যাডেনিন ও গুয়ানিন হলো পিউরিন; সাইটোসিন, থাইমিন ও ইউরাসিল হলো পিরিমিডিন।",
 "সম্পাদকীয় (সংশোধিত প্রশ্ন): মূল প্রশ্নে থাইমিন, সাইটোসিন ও ইউরাসিল—তিনটিই পিরিমিডিন ছিল, ফলে একাধিক সঠিক উত্তর হত। প্রশ্নটি 'পিরিমিডিন ক্ষারক নয়' রূপে পুনর্লিখিত।"),
(30,2,"Calorific Value","1 gm ফ্যাট থেকে—",
 ["4.6 kcal তাপশক্তি উৎপন্ন হয়","4.5 kcal তাপশক্তি উৎপন্ন হয়","9.3 kcal তাপশক্তি উৎপন্ন হয়","4.2 kcal তাপশক্তি উৎপন্ন হয়"],"C",
 "Energy comparison bar chart for fat, protein and carbohydrate.",
 "ফ্যাটের শক্তিমূল্য প্রোটিন ও কার্বোহাইড্রেটের তুলনায় দ্বিগুণেরও বেশি।", None),
(31,2,"Lipids","লিপিড সম্পর্কিত নিচের কোন তথ্যটি সঠিক নয়?",
 ["লিপিড হল ফ্যাটি অ্যাসিডের এস্টার","সঞ্চিত খাদ্য হিসেবে লিপিড দেহে শক্তি সঞ্চিত করে","দেহের নিয়ন্ত্রণে তাপরোধকতার ভূমিকা পালন করে","অ্যাসিড ও ক্ষারের ভারসাম্য রক্ষা করে"],"D",
 "Lipid functions infographic: energy storage, insulation and membrane formation.",
 "ফসফোলিপিড কোষপর্দার প্রধান গঠনগত উপাদান।", None),
(32,2,"Vitamin D","কোন ভিটামিন অস্থি ও রক্তে ক্যালসিয়ামের সাম্য বজায় রাখে?",
 ["ভিটামিন C","ভিটামিন K","ভিটামিন E","ভিটামিন D"],"D",
 "Vitamin D–calcium absorption–bone health infographic.",
 "ভিটামিন D অন্ত্রে ক্যালসিয়াম শোষণ বাড়াতে সাহায্য করে।", None),
(33,2,"Vitamin Deficiency","বেরিবেরি প্রতিরোধী ভিটামিন হল—",
 ["থায়ামিন ও রাইবোফ্লাভিন","নিয়াসিন ও প্যানটোথেনিক অ্যাসিড","সায়ানোকোবালামিন, ফলিক অ্যাসিড ও ভিটামিন C","রাইবোফ্লাভিন ও প্যানটোথেনিক অ্যাসিড"],"A",
 "Vitamin B1 food sources and beriberi symptoms.",
 "ভিটামিন B1 বা থায়ামিনের অভাবে বেরিবেরি রোগ হয়।",
 "শিক্ষক নোট: বেরিবেরি প্রতিরোধ করে থায়ামিন (B1) — সঠিক বিকল্পটিতে (A) থায়ামিন রয়েছে।"),
(34,2,"Vitamin K","নিচের কোন ভিটামিনের অভাবে রক্ত জমাট বাঁধা হয় না?",
 ["ভিটামিন C","ভিটামিন K","ভিটামিন D","ভিটামিন E"],"B",
 "Blood clotting cascade with vitamin K highlighted.",
 "ভিটামিন K রক্ত জমাট বাঁধার জন্য প্রয়োজনীয় কয়েকটি প্রোটিনের সংশ্লেষে সাহায্য করে।", None),
(35,2,"Vitamin E","নিচের কোন ভিটামিন মানবদেহে রক্তক্ষরণ হ্রাস করে, লোহিত কণিকা ও অণুচক্রিকা গঠন করে?",
 ["ভিটামিন C","ভিটামিন E","ভিটামিন D","ভিটামিন A"],"B",
 "RBC and platelet formation infographic with vitamin-related functions.",
 "ভিটামিন E একটি গুরুত্বপূর্ণ fat-soluble antioxidant।",
 "শিক্ষক নোট: মূল উৎসের উত্তর-সূচি অনুযায়ী ভিটামিন E; আরও যাচাই করে নিন (ভিটামিন E-এর প্রধান ভূমিকা antioxidant)।"),
(36,2,"Antioxidant Vitamins","মানবদেহে অ্যান্টি-অক্সিডেন্ট ভিটামিন হল—",
 ["ভিটামিন D, K এবং C","ভিটামিন B এবং D, K","ভিটামিন A, E এবং C","ভিটামিন B কমপ্লেক্স এবং C"],"C",
 "Free radical versus antioxidant illustration.",
 "ভিটামিন A, C ও E অ্যান্টিঅক্সিডেন্ট হিসেবে গুরুত্বপূর্ণ ভূমিকা পালন করে।", None),
(37,2,"Mineral Nutrition","মৌলটি হৃৎপিণ্ডের কার্যকলাপ নিয়ন্ত্রণ ও রক্তের অম্লত্ব ও ক্ষারত্ব নিয়ন্ত্রণ করে। মৌলটি হল—",
 ["ক্যালসিয়াম","ফসফরাস","সালফার","সোডিয়াম"],"D",
 "Electrolyte balance infographic showing sodium and potassium functions.",
 "সোডিয়াম ও পটাশিয়াম স্নায়ু উদ্দীপনা এবং হৃদ্‌যন্ত্রের স্বাভাবিক কার্যকলাপে গুরুত্বপূর্ণ।", None),
(38,3,"Non-membranous Organelles","নিচের কোন অঙ্গাণুটি পর্দাবৃত নয়?",
 ["নিউক্লিয়াস","মাইটোকন্ড্রিয়া","সেন্ট্রিওল","ক্লোরোপ্লাস্ট"],"C",
 "Four cell organelle illustrations comparing membrane-bound and non-membrane-bound structures.",
 "রাইবোজোম ও সেন্ট্রিওল পর্দাবিহীন কোষীয় গঠন।", None),
(39,3,"Chloroplast","ক্লোরোপ্লাস্টের কোথায় ক্লোরোফিল থাকে?",
 ["স্ট্রোমা","গ্রানা","পাইরিনয়েড","বহিঃপর্দা"],"B",
 "Labelled chloroplast diagram showing grana, thylakoid and stroma.",
 "ক্লোরোফিল প্রধানত থাইলাকয়েডের ঝিল্লিতে অবস্থান করে। গ্রানা হলো থাইলাকয়েডের স্তূপ।", None),
(40,3,"Cell Plate Formation","সেল প্লেট গঠনে অংশ নেয়—",
 ["মাইক্রোটিউবিউল","মাইক্রোফিলামেন্ট","ER","গলজি বডি"],"D",
 "Plant cell cytokinesis diagram showing vesicle fusion and cell plate formation.",
 "উদ্ভিদকোষের সাইটোকাইনেসিসে গলজি-উৎপন্ন ভেসিকল মিলিত হয়ে সেল প্লেট তৈরি করে।",
 "শিক্ষক নোট: গলজি-উৎপন্ন ভেসিকল ফ্র্যাগমোপ্লাস্ট অঞ্চলে মিলিত হয়ে সেল প্লেট গঠন করে; মাইক্রোটিউবিউল সাহায্য করে।"),
(41,3,"Cell Division","প্রাণিকোষ বিভাজিত হতে পারে না যে অঙ্গাণুটির অনুপস্থিতির জন্য—",
 ["ER","মাইক্রোটিউবিউল","মাইটোকন্ড্রিয়া","সেন্ট্রিওল"],"D",
 "Animal cell mitosis showing centrosome, centrioles and spindle fibres.",
 "সেন্ট্রিওল প্রাণিকোষে স্পিন্ডল যন্ত্র গঠনে সাহায্য করে। তবে সব ইউক্যারিওটিক কোষে সেন্ট্রিওল থাকা বাধ্যতামূলক নয়।", None),
(42,3,"Cytoskeleton","সাইটোস্কেলিটন গঠনে অংশ নেয়—",
 ["সেন্ট্রিওল","মাইক্রোটিউবিউল","মাইক্রোফিলামেন্ট","এন্ডোপ্লাজমিক রেটিকুলাম"],"B",
 "Cytoskeleton diagram showing microtubules, microfilaments and intermediate filaments.",
 "সাইটোস্কেলিটন কোষকে আকৃতি প্রদান করে এবং কোষের অভ্যন্তরীণ চলাচলে সাহায্য করে।",
 "শিক্ষক নোট: মাইক্রোটিউবিউল ও মাইক্রোফিলামেন্ট উভয়ই সাইটোস্কেলিটনের অংশ — উৎসের উত্তর-সূচিতে মাইক্রোটিউবিউল (B) ধরা হয়েছে; ছাত্রদের উভয় সম্ভাবনা বোঝান।"),
(43,3,"Prokaryotic Cell","নিম্নলিখিত কোন কোষে পর্দাবেষ্টিত কোষ-অঙ্গাণু থাকে না?",
 ["ব্যাকটেরিয়া","প্রোটোজোয়া","ইস্ট","অ্যাগারিকাস"],"A",
 "Comparative diagram of prokaryotic and eukaryotic cells.",
 "ব্যাকটেরিয়া প্রোক্যারিওটিক জীব। এদের সুগঠিত নিউক্লিয়াস ও মেমব্রেন-বাউন্ড অঙ্গাণু থাকে না।", None),
(44,3,"Mitochondria and Plastids","ক্রিস্টি এবং গ্রানা কোন অঙ্গাণুর গঠনগত বৈশিষ্ট্য?",
 ["এন্ডোপ্লাজমিক রেটিকুলাম","গলজি বডি","প্লাস্টিড","মাইটোকন্ড্রিয়া"],"D",
 "Side-by-side comparison of mitochondrion (cristae) and chloroplast (grana).",
 "ক্রিস্টি মাইটোকন্ড্রিয়ার অন্তঃপর্দার ভাঁজ এবং গ্রানা ক্লোরোপ্লাস্টের থাইলাকয়েডের স্তূপ।",
 "শিক্ষক নোট: ক্রিস্টি → মাইটোকন্ড্রিয়া, গ্রানা → প্লাস্টিড (ক্লোরোপ্লাস্ট)। প্রশ্নটিতে একক উত্তর অস্পষ্ট; উৎসের উত্তর-সূচি অনুযায়ী মাইটোকন্ড্রিয়া (D) ধরা হয়েছে — ক্লাসে দুটি অঙ্গাণুই ব্যাখ্যা করুন।"),
]

FLAGGED = [
    ("Slide 6", "P-L-P terminology", "Robertson-এর Unit Membrane Model-এর পরিভাষা ধরে রাখা হয়েছে"),
    ("Slide 10", "Question wording", "মুদ্রিত উৎসের সঙ্গে মিলিয়ে নিন — উত্তর: মাইটোকন্ড্রিয়া"),
    ("Slide 21", "Monosaccharide statements", "রক্তে মনোস্যাকারাইড রূপে গ্লুকোজ থাকে, গ্যালাকটোজ নয়"),
    ("Slide 28", "Arachidonic acid", "শর্তসাপেক্ষে অপরিহার্য ফ্যাটি অ্যাসিড — ব্যাখ্যা করুন"),
    ("Slide 29", "Multiple correct options", "প্রশ্নটি 'পিরিমিডিন ক্ষারক নয়' রূপে পুনর্লিখিত"),
    ("Slide 35", "Vitamin function", "উৎসের উত্তর ভিটামিন E — RBC/অণুচক্রিকা গঠনের দাবি যাচাই করুন"),
    ("Slide 40", "Cell plate formation", "গলজি-উৎপন্ন ভেসিকলের ভূমিকা স্পষ্ট করে বলা হয়েছে"),
]

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def add_slide():
    s = prs.slides.add_slide(BLANK)
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    r.fill.solid(); r.fill.fore_color.rgb = BG; r.line.fill.background()
    r.shadow.inherit = False
    return s


def txt(slide, x, y, w, h, text, size, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP, italic=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05); tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.alignment = align
    run = p.add_run(); run.text = text
    f = run.font; f.name = FONT; f.size = Pt(size); f.bold = bold; f.italic = italic; f.color.rgb = color
    return tb


def box(slide, x, y, w, h, fill, line=None, radius=True):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line:
        shp.line.color.rgb = line; shp.line.width = Pt(0.75)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp

# ---------------- Title slide ----------------
s = add_slide()
box(s, 0, 0, 13.333, 0.12, SECTIONS[1][1], radius=False)
txt(s, 0.8, 1.5, 11.7, 1.2, "জীবনবিজ্ঞান MCQ প্র্যাকটিস", 48, WHITE, bold=True)
txt(s, 0.8, 2.7, 11.7, 0.6, "Life Science — 44 Questions • Exam Practice • One MCQ per Slide", 20, SECTIONS[1][1], bold=True)
for yy, sec in [(3.8, 1), (4.35, 2), (4.9, 3)]:
    name, col = SECTIONS[sec]
    box(s, 0.8, yy + 0.05, 0.16, 0.34, col, radius=False)
    txt(s, 1.15, yy, 11.5, 0.45, name, 16, MUTED)
box(s, 0.8, 5.9, 11.7, 1.0, PANEL)
txt(s, 1.05, 6.1, 11.2, 0.7, "নির্দেশনা: প্রতিটি প্রশ্নের জন্য ২০–৩০ সেকেন্ড সময় নিন। সঠিক উত্তর ও শিক্ষক নোট প্রতিটি স্লাইডের Speaker Notes-এ দেওয়া আছে। শেষে উত্তরমালা ও সম্পাদকীয় পর্যালোচনা স্লাইড রয়েছে।", 14, MUTED)
prs.slides[0].notes_slide.notes_text_frame.text = (
    "Title slide. Timing: 20–30 seconds per question, then reveal the explanation using the speaker notes. "
    "Answers: see per-slide notes and the answer-key slide at the end.")

# ---------------- Question slides ----------------
for num, sec, topic, q, opts, ans, visual, extra, note in S:
    name, col = SECTIONS[sec]
    s = add_slide()
    box(s, 0, 0, 13.333, 0.78, BAND, radius=False)
    box(s, 0, 0.78, 13.333, 0.045, col, radius=False)
    txt(s, 0.45, 0.12, 6.0, 0.3, name, 12, col, bold=True)
    txt(s, 0.45, 0.42, 6.0, 0.3, "প্রশ্ন " + str(num) + " / 44 • একটি MCQ • ⏱ 20–30 সেকেন্ড", 12, DIM)
    txt(s, 7.0, 0.12, 5.9, 0.55, topic, 15, col, bold=True, align=PP_ALIGN.RIGHT)
    txt(s, 0.5, 1.05, 12.35, 1.6, q, 24, WHITE, bold=True)
    y = 2.8
    for i, o in enumerate(opts):
        box(s, 0.5, y, 12.35, 0.6, CARD)
        chip = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.72), Inches(y + 0.11), Inches(0.38), Inches(0.38))
        chip.fill.solid(); chip.fill.fore_color.rgb = col; chip.line.fill.background(); chip.shadow.inherit = False
        ctf = chip.text_frame
        ctf.margin_left = ctf.margin_right = ctf.margin_top = ctf.margin_bottom = 0
        cp = ctf.paragraphs[0]; cp.alignment = PP_ALIGN.CENTER
        cr = cp.add_run(); cr.text = "ABCD"[i]
        cr.font.name = FONT; cr.font.size = Pt(14); cr.font.bold = True; cr.font.color.rgb = BG
        txt(s, 1.35, y + 0.13, 11.3, 0.4, o, 16, MUTED)
        y += 0.74
    box(s, 0.5, 5.9, 6.05, 1.35, PANEL, line=RGBColor(0x25, 0x3A, 0x5C))
    txt(s, 0.7, 6.0, 5.7, 0.3, "চিত্রের পরামর্শ (Visual)", 12, col, bold=True)
    txt(s, 0.7, 6.3, 5.7, 0.9, visual, 12, DIM, italic=True)
    box(s, 6.8, 5.9, 6.05, 1.35, PANEL, line=RGBColor(0x25, 0x3A, 0x5C))
    txt(s, 7.0, 6.0, 5.7, 0.3, "অতিরিক্ত তথ্য", 12, col, bold=True)
    txt(s, 7.0, 6.3, 5.7, 0.9, extra, 12, DIM)
    ntext = "সঠিক উত্তর: (" + ans + ") " + opts["ABCD".index(ans)]
    if note:
        ntext += "\n\n" + note
    ntext += "\n\nExplanation hook — " + extra
    s.notes_slide.notes_text_frame.text = ntext

# ---------------- Answer key slide ----------------
s = add_slide()
txt(s, 0.5, 0.35, 12.3, 0.6, "উত্তরমালা (Answer Key)", 30, WHITE, bold=True)
txt(s, 0.5, 1.0, 12.3, 0.4, "শিক্ষকের জন্য — ক্লাসের আগে এই স্লাইডটি লুকিয়ে রাখতে পারেন (Hide Slide)", 14, DIM)
for idx, (num, sec, topic, q, opts, ans, visual, extra, note) in enumerate(S):
    r_i, c_i = idx % 11, idx // 11
    x, y = 0.5 + c_i * 3.15, 1.6 + r_i * 0.48
    _, col = SECTIONS[sec]
    box(s, x, y, 3.0, 0.4, CARD, radius=False)
    txt(s, x + 0.1, y + 0.05, 0.9, 0.3, str(num) + ".", 12, col, bold=True)
    txt(s, x + 0.75, y + 0.05, 2.1, 0.3, "(" + ans + ")", 12, WHITE, bold=True)
s.notes_slide.notes_text_frame.text = "Answer key for all 44 questions. Hide this slide before presenting to students."

# ---------------- Editorial review slide ----------------
s = add_slide()
txt(s, 0.5, 0.35, 12.3, 0.6, "সম্পাদকীয় পর্যালোচনা (Editorial Notes)", 30, WHITE, bold=True)
txt(s, 0.5, 1.0, 12.3, 0.4, "উৎস-প্রশ্নপত্রে চিহ্নিত অস্পষ্টতাগুলি এবং এই ডেকে নেওয়া ব্যবস্থা", 14, DIM)
y = 1.7
for slide_no, issue, action in FLAGGED:
    box(s, 0.5, y, 12.35, 0.62, PANEL, radius=False)
    txt(s, 0.7, y + 0.16, 1.3, 0.3, slide_no, 13, SECTIONS[1][1], bold=True)
    txt(s, 2.1, y + 0.16, 3.3, 0.3, issue, 13, WHITE, bold=True)
    txt(s, 5.6, y + 0.06, 7.1, 0.55, action, 12, MUTED)
    y += 0.72
s.notes_slide.notes_text_frame.text = (
    "Editorial review of source questions: slides 6, 10, 21, 28, 35, 40 flagged with handling notes; "
    "slide 29 rewritten ('পিরিমিডিন ক্ষারক নয়') because the original had three correct pyrimidine options.")

prs.save("Life_Science_MCQ_Practice_44_Slides.pptx")
print("saved slides:", len(prs.slides._sldIdLst))
