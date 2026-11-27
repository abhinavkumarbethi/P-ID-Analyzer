"""P&ID Analyzer DL-3.5.

Install dependencies in the existing Python environment and keep the trained
pid_symbols.onnx file beside this file. Start with Streamlit.
"""
from __future__ import annotations

from base64 import b64encode
from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, replace
from fractions import Fraction
from html import escape
from io import BytesIO
from pathlib import Path
import hashlib
import math
import os
import re
import shutil
import subprocess
import unicodedata
import zlib

import cv2
import fitz
import numpy as np
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
import streamlit as st
from rapidocr_onnxruntime import RapidOCR


MODEL_SHA256 = '8e78867cbba98129086cc880bee0f04d217f019822e04ee065ad61c0ccd28a57'
MODEL_CLASSES = (
    ('005', 'Gate / Ball / Globe Valve'),
    ('006', 'Check Valve'),
    ('007', 'Diaphragm Valve'),
    ('008', 'Butterfly Valve'),
    ('009', 'Damper'),
    ('010', 'Three-way Valve'),
    ('011', 'Needle Valve'),
    ('012', 'Flush Valve'),
    ('013', 'Vortex Breaker'),
    ('014', 'Safety Valve / Relief Valve'),
    ('015', 'Rupture Disk'),
    ('016', 'Breather Valve (with Flame Arrester)'),
    ('017', 'Pressure Control Valve - internal pressure induced'),
    ('018', 'Pressure Control Valve - external pressure induced'),
    ('019', 'Flange Connection'),
    ('020', 'Blind Flange'),
    ('021', 'Clamp (Ferrule) Connection'),
    ('022', 'Restriction Orifice'),
    ('023', 'Reducer'),
    ('024', 'Spectacle Pass Partition Plate'),
    ('025', 'Insert Plate'),
    ('026', 'Earth Reel'),
    ('027', 'Flexible Hose'),
    ('028', 'Expansion Joint'),
    ('029', 'Strainer (Bucket Type)'),
    ('030', 'Strainer (Y Type)'),
    ('031', 'Line Mixer'),
    ('032', 'Lantern Ring'),
    ('033', 'Sight Glass'),
    ('034', 'Hot Water Generator'),
    ('035', 'Steam Trap / Air Trap'),
    ('036', 'Quick Coupling'),
    ('037', 'Screwed Cap'),
    ('038', 'Flame Arrester'),
    ('039', 'Angle Valve'),
    ('040', 'Connection Box'),
    ('042', 'Ball Tap'),
    ('043', 'Car Seal (Open)'),
    ('044', 'Thermal Insulated Tank'),
    ('049', 'Control Valve'),
    ('050', 'On-Off Valve (Butterfly type)'),
    ('051', 'On-Off Valve (Ball type)'),
    ('052', 'On-Off Valve (Diaphragm type)'),
    ('053', 'On-Off Valve (Three-Way Ball type)'),
    ('054', 'Antiretentive Valve'),
    ('055', 'Pressure Gauge (Bourdon type)'),
    ('056', 'Pressure Gauge (Diaphragm type)'),
    ('057', 'Area Flow Meter'),
    ('058', 'Electro-Magnetic Flow Meter'),
    ('059', 'Mass Flow Meter'),
    ('060', 'Vortex Flow Meter'),
    ('061', 'Orifice Flow Meter'),
    ('062', 'Flow Switch'),
    ('063', 'Local Instrument'),
    ('064', 'Controlled by Control Panel in Operation room'),
    ('065', 'Controlled by Local Control Panel'),
    ('066', 'Controlled by DCS'),
    ('067', 'RTD Input'),
    ('068', 'Digital Input'),
    ('069', 'Digital Output'),
    ('070', 'Analog Input'),
    ('071', 'Analog output'),
    ('072', 'Pulse Input'),
    ('073', 'Inter Lock'),
    ('074', 'THERMISTOR ON CANNED PUMP'),
)

EXTRA_CLASSES = (
    ("BREATHER", "Breather Valve"),
    ("PRESSURE_CONTROL", "Pressure Control Valve (PCV)"),
    ("FILTER_REGULATOR", "Filter Regulator"),
    ("PUMP", "Pump"),
    ("VESSEL", "Tank / Vessel"),
    ("PRESSURE_GAUGE", "Pressure Gauge"),
    ("TEMPERATURE_GAUGE", "Temperature Gauge"),
    ("LEVEL_TRANSMITTER", "Level Transmitter"),
    ("LEVEL_SWITCH", "Level Switch"),
    ("FLOW_ELEMENT", "Flow Element"),
    ("FLOW_METER", "Flow Instrument (FT)"),
    ("PRESSURE_TRANSMITTER", "Pressure Transmitter"),
    ("TEMPERATURE_TRANSMITTER", "Temperature Transmitter"),
)
ITEM_NAMES = dict(MODEL_CLASSES + EXTRA_CLASSES)

def load_reference_letters():
    masks = {
        'RTD Input': ('78daedd33f0ac3201406702543466fd05c243457cae850488ee6513c82a343d0a2b645fdbe215b08f40d09fe7888bc3f42dc30b69822948334f9174bd87c186c9517639da7f3778aa6b2b5dc141d9a3ad04420b61053cc76b49199411b985934c9cca109669ed87aa17d7a595beeab69df0ce6d0720dbafb58ad584d59ed598f582f59cfd5c9190ae766b2995d36e36c179a9d69f2daddd2f5f2f53dfadbb5d6efc76fa87b7368829927a689bd88cdc49ec41ec4a61d4d59b4d1a1c9034d6cc49634dabe3595accb1bbe2b70b37803ef3aba3b', '78dae5954d6ac33010854768e15d7481505fa1cb2c4c7da52ebd0858a1170bf422815ec0d08da125cabc27875a6192d2522f428dc7421ff32346f293c83d3e3ee2eb1287fa4856edf10d69c0d0a73ca3439b3ee99dc62f967609316360700de68ed2eb180e2e318a6ca0bf5acbb460fec05a0f53aa0fb23d5eb00ad3f79817a4aed2e4a5b937b2284ed99611e2c9348b96918e9925bc92a90d7ce1debe80d56a63666a3d7ba00535103ee05bb2274101e482fb235943434dd49145d8466d9dd9e616ebb86eb2e682c5dfb3aa60cf6aabccd6b7d8c05e57e756fe1593197364319cb7907ed89c2afbadfe01337bb050ef0b66edb9755e7e78fe8ab36b9df165fe3757b0f23f17430faeb3525fbe65dd9c4d1ad6650d2b58336793263693267a4327af324d8649c82b9858a9c5ded06c6f68bb37ee00ebaeb0ee94fb7b4e484bd854'),
        'Digital Input': ('78daedd5310e83300c05504719d8c80dc845507b25c60c95cad1380a47f0c880e4564585b6feaafe848484c7172b4bec1f9103d6dd5eb5412db290cdabe5b5cff4a3af2c875be3d3baf7b5de820dce24a9b7387b130376edbda5d15b546f61f226376017601958eabd5583b7485a18391325ad0356486b496b48cbc0ead376b14cbe11fbe6685e266e26d91947fb8176ab023b9884b386dcfd1658e12c28974d28c350d619979d206351167f6536ca76f407fcf92b7ea7f068f500d8d07e85', None),
        'Digital Output': ('78daed95b10d833010450f51d0c106b008525672498104a3310a2350a688e2d8e7fb8e847e0a8b0a2914609ecfdff8f07d8bdcf05abcf76877deaff119903f8ca119e32cb009ad576c4cb1bd291bde5269b78bb1bbb24718b8acc61a63711a3049930419a937b0a7e05eef609320baca6c14bc6a87b25e20a543940dfac9ca66b04ed90a19975fb543655c1e3608645c96ef05322e7fc6289049ecb019938ccb4b488ba9339b7222a24c62b38d4f8fc4462c57c3cb588fb4e87465ac43aa54ba8c05d0d946ea8bd966a9d7e42756afd21a6bffeccb58aeaee4feca3fbfb2d7aeec715633acb6480db25a6535cd6a9f7904f312e639cc9b988731af639ec8bc93782cf3e2b367336f6767c0afb3e27ca6dcf0fa0012e1bf01', None),
        'Analog Input': ('78dad594416ec320104589bcf0eeb3edca5ca107b0da6bb1b0548ee6a3f8082cb3a8d4da6666f89824fba028721e64e63f1becdcdb8e21d925f4625c8d8507ccd6f9ad6721f76c7ac0e6d8b365e9599c7b96a78edd72e8d9e63b36ac63bab271ad72c6d2d031bf57bcb2b077beb23d5dc7768b7865cbf969593c97b62c9f251b76340d57b61d115b76489830ea93346165a9ac65e6a526b320bd994d9291d92c2ecc16fbaa2cdae2cab21535565a86966d1ab2b2a2a0c270f597ca3d679eaa2a9b28d12b36938db2e878ea39cb8ecb8243786283b2446c75a45398cacb1ce83f5a037ce36ec4827374bb0bfbfe93717fcd7e94fd5676d7ddf855999d8cc9583d55ded850593266277234564f739905e96a1590ae7603ed314d054bea2c3d687fea0304ed6d9d06eb4a19b0aeb403eb4a2cb0aec407eb8a265857e6c1ba5207ac2bfdd0e8965c68744b7e34bac5138d6e598046b714dab7cf27b30f7e67bfd5f807b99372c1', None),
        'Analog output': ('78dad595bb6dc330108619a870176e20ad90d20591ac921152b230126f90953449a01158aa30c2f08eff892789028d74162c90faf8b8f7d998077d3e30daf8bbb019e310e38e7dc5386ed9cd9c264c9f6e1803fdd68c36616a3a48b3e9b24f613f108b57b39ef65e71cf771e1dcdc73deb20d89ef2014f3acc7b662e6bc6c75e21af1b6146514618db6a212f7fe515dc0396558382c2ae6577d221949bf2bab0c114e98978718168792f4bb73a718b585d6349a3fe88f9e2d92a4b36d923164af408b0f97732499f010bec34a4d9f3117370648b9df1ad99871e2d16c05b6c5272c0580fd7666c57df66ec3bfb3f66251f2b4cfb7e902c56314a8d21721fa83195076fcca6157392ed2ad7bc646c8da97caeb1202754cd2cacd416eacbe91a546ca9d5c24a4da35e7b5dfb8a2d158bfab7ba976c995b332fe6a29fd09297deaad8594c83e5249e7bdd5461e39af52212de252338b25b96dea82a9914b6335ab5625d8ae9acfb3f8d39cec6bc80bd6ffe3f1eecf90329e1bfce', None),
        'Pulse Input': ('78daedd33d0e83300c8661a30cdd921b908ba09ea9630624381a47e10819335472077eaae25788b191f0841e3903b63f910a6bd0a5f2065e44b79a568bdf3ed571ef4bcb57a33aeff65a9f382dc624bcadc90016476b61b2e6c09a192c5b13b204d68375602d5804f3151afdc7f3e2acd2b5d9d38e1cecf2013b0f702f11eeaa05ebc07ab8dd02379e4fb3409931d9f29cc1740ceaeffc6ebbed2fac1c2d725f85f50154977822', None),
        'THERMISTOR ON CANNED PUMP': ('78dad5d5b10dc3201404d08f5cd0c10204d648813c534a17293c48866190148c4099228a8371142b0229277ee55fa0d3e3fa233ae05dc8e4d7e865595e147354440f1a73188b8994a35b7bb6ea7dacfcefe636537f6d6658002dd67602cd24d0268679d02cc3346872eeb721602662bf51026d02eddc300f9a054d354c832667cc86d06f226246896113689e611634cd3079c36cb883f6ac4d80461cbb82e6374b0dcb4390f6ad281b205673df4df9e91df0de0e14c40d', '78da63601882a0fe3f18fc6160b08008f0218bd540c4e4b1ab0302c60f600a458ce1c1a8d8a8185dc56c201c3964317b488afd872c064dc5ff09a9c366de68388f8a8d8a611183d60188ba0297de210600238587f4'),
    }
    return {
        name: tuple(None if data is None else np.unpackbits(np.frombuffer(
            zlib.decompress(bytes.fromhex(data)), np.uint8)).reshape(100,160)*255
            for data in pair)
        for name,pair in masks.items()
    }


BUILTIN_HEX_PROFILE = load_reference_letters()

LEGEND_PAGE_DATA = (
    '78daed5d2d83a34ab3469428d102814020108808040211113162c488152b46ac5871c48a152356ac38e2882baeb83ffbf2d5dd55'
    '4d43a0e9265ff4fb9ed90cc9908487aaaecfa7108ef5c40b01a2fd17bcc6c9a6df65af8b0e3781f78116dc19beb0f239e39d46c2'
    '3d2bf9d3cf21ce3e39f9f4b53f9cf920f39f67e9598d17a240b7b3cebfa59839edfc2558f78726e898668b573ef39bf92b7fae59'
    '4bcfb3fcacf39f35773c6bbee12fe79e2c829cd57c328df9f60be9f952577af58f6bffeb3cf178e91a3e97fc78e4c3ca4f5ed7fc'
    'b77aee49fecae997568bcf73f52d979e67f8968ed7f914737cb3b72a4bcd95dddfe29f2fb52cebc1056bd1c937af6ceeb499fd63'
    '3968adb24c90e37bcef1f0299e6589fc34c237eb7fef4d80c37c7ee885d924becd53a73cc5e31a3d29bef1a9be9c4fe2b8464f8a'
    '6fa3bacbaa38f07d567c41c471121f1bf0b3e21bc9f0c7b19e09df9ce27b5ca027c43797f81eded133e09b0a0a23169701df5b25'
    '0e8fe515df32b3e3abd30f64373ed6bdad05f8c65c3ff7f80e7f2d4f80497aac3b5c898075fab9c7b74f5de290516c5f56d5e578'
    '556157196e55ea1bf04395cf93875fd5b50085c5bebae4d8879e5b6831c95bfd8d455d5c4d88904469f76843ca26f8cae673325e'
    '4ebec7d728ab643dbe447e45f1764e211245995c2de312711c8b6ec5eda35559a8bd5356483e73ac3f73ffcfcacf7ec32f23f22a'
    '0527ffa8dd781b9ce3faf33dc70edfabb65a27f5edeaaed7bac4c4de863ae88f3c7c68ec1ff49f1d7c9c7c0ff3782bbee9db6715'
    '0ff27bfd7badb1ecee025f6246ba7ff687c4b7fbcacdbefbf1d1feea80efba2bb2732845bf9ffea8dd032ff0eef6659cf433f57f'
    '45f9fdd22ae606df34e4ae325b30f868efb7e39711c5367c93f3f74a444be577db2d6f3aee1e15e6be22f618f2dbdad0227fff56'
    'c00ef8765bd65cbd70a8fd37e8e67e9ffbafc417e3ac387fbe6712df6b3b6f44b100377c5b135660e77a774e786fd1f631965d20'
    'd035e11b6eabc7c017b2cbf71f3f2f7164c1d790abb6a69e2c19f55a77495a7807ff790055a8e51d60189b8483ce92dfa0fb46f0'
    'd4f8be7dfef876c2e8bafc765743b69d48f173c1972ef69b6f8061ea8bc8ce99e1ab3c31be6d01d629efc39b8bf4337527d7aab6'
    'ce35c19915487e275cbc71faec61f12d27f1255a7609be145ab28b511d184d220ffa3423c774a69264730fdef091d53b7831ebc0'
    'd8cb6f8b6f3a852f5957f7df3ec027134e43a452fec237669cc197082aad2ea01e07bd05e4cbf5ceb01a5f1cf22828f75fa13faa'
    'd8b4ff0e17e17ee57706df897d0b655724b5b308c07df07de69288585d537275813d5630f606f6a0d9c5baa0f784fc727c37da57'
    'fdb7bfdffd7705be6cdf92d14da3f663c92d2fe258c01853218f46bd61ab5e32dc0e1dbef19abc005c0db146dbfda3f0e54d7be1'
    '0b26be8e97a4414c8a2093d9784296d57168ee8135c232e11f45d6d08a63b284ab2ad8a81476c5d7baffba79befc9208a185562b'
    '5b9c7c0cd6c72efb2fca8d9cb9f2d2ef03a79b15990b297d7a7c38f905b2ff6ec23762f69535a2bbe4b17b7c038819c14c8aadf2'
    '0bc3bde2774bde7bff75f6082c5b164ce0687fc94a250ab38ebc5140baf64b8165fb55c6e043efbfced9011bbe13704c3e96aef6'
    '125f09e803307cd655b5c0abf07d14fbcafc76720f53d1491543ee7eee84af847681af44bdece13ff93d84e9b20f5691115013d3'
    'b7910d5f66183e9efc123f57d11fe96bb10bbefabec3eb5a8384c62252e7ad92f374f71db9f1c85e308d6f64caefe3e2cb726aa3'
    '2c7d387c61c24fbb120e3505df6f187b523f3f10bedc1034fc453422ced73762677c2dbc6983ee1073e909c333f57bd5a7f4b3c0'
    'c9f8dd6ef167dd5f36bffff6e6208d3ac8cd16549dac117d9eb3797ce12bb389439dab509b314ce3eb7d639c90dfb6aeda3367cd'
    '757cf3a9feb2ebf2cb9c4fbd2b2962be3e6adf4710007410df23be967d6282aa705a7e49f433028ff923fe75657c03854f077801'
    'be15ef2f5b8e6f2cc6499dcd29d3edf82e736308a07d141b8c44d496acf314bec406dd517e6dfd65d7f1c524231bf7e6bb7e0dbe'
    'd318b6db84d2d07d2c503e9ed6cfd492e0828f9ee577c0d7a38a0ee7ff629cc4c8fcdf4d77bd177cd5fe4bf7e07e179edb7fbd2f'
    '3063ad6a071b8a90ee1e5fb3bb9f77570590df85e79ceeee0ae31f5d915f1cc9af97fea65dfc5f18057f611d162bf08535f8aef2'
    'c782049626e4b7d7cf5e8b3a82e10bc0ee4219c8d3b6ab6ff95dd81ac27a017119be2216618a33612a06f400f167e6ff8ef73d04'
    'aff82e3d0ba2ee505d8c2f955f15f46265eec43d708f6a8558bbedbf666c166e82eff2f247eaf0b681435d7f45b309400af76554'
    'fd45f035b2d78cee9fe595c0195fd884ef620878d126d20ac117c617624adda233462adb326c6dc3de060ef14997d6cc5e2d5f07'
    '82857410266e159de4a745dd2f806f7325932c465bff9146b27592d361be035c216db0961caea68262f2b6587e83d957f789ef79'
    '99fc321b6ac2e16c008e65053aac955fb74beba09f43e18bf49e1732998c94de05371ad3e1f01df9bfa431947596acb5afc00fbc'
    'b0427e2df6b3a5d57c757c4351f2081471120b21ed7a12eddb98130eb8ff9afe2fc91c6db29fb752239042a165efc7f20b6856e3'
    '683cd616570fdc3c405a99c916a64760dd6bfc39163cfedc7d1721d6189a1679dae6fec35a7c0dff97a84dd2a4b2015f1ea05705'
    '693bc6279dfacb4cf98db6a8337549b491baa137731909ce847f6441c9a140d6367fa6433b768cfedc7cfff5629240d896df9bd8'
    '57baf1457543f0c3d2f0bf3b7cfd5f6fcd7f371822f0d0f8022b0d02be990ba37a693f7cf5fc8535f20bca56762e7950bd3f6260'
    '59b901be230249eb3c4e277c8df27062496fc82805c317baab0266fc19d0b1e7d5c2bf115480e7ed6755bb8e8aee45266f11d6e3'
    '0b605e22d68ec787e5aedaee43e1db5f151267965f0551b8d66f101707868b3cb2a8bdedf953f167a01deab29a467213a058561c'
    '07f49a0855b8a1fc25ca698aeabe4175372c670e08a79f8d7b6c83e96c5cefe16a771753c53ebd03bcf434ac03785dfc99940903'
    '6da11de30bb42966b8c76fbeff86da0f0738957701ac83696f7cb7d857d61d0c4105b184deccc0b13cec01f195ea52f62d1971eb'
    '00f84218f2256e97935d5d6e651e4c8c40f88eac49e5c36da7f4a3fa4ce9678470f8425b097a353c8a46e9de12fd3cea00a09655'
    '041e9a55c2e1dbab1ad276ef12c89b905f00ca7d14145fe8329dc928fe8c527b92c0eb10a0b86e456b7e5661eae7ab856177e41f'
    '51822ab740ed14be83f589da4c092cbf96f486765974ce6430edaf59d196f8b3b4b6ae1686ed10bf5ab6ff1a36fcc6ea400bbeb1'
    'c65704c5776dfceaea3724f1499b7ef618d975e81f5c8a2f780d3fd0520169360fe70f6d5f858b3f0bbeff4eb4ca84c5d7ec3f5a'
    '8cafdf04c3c87e56f886b79f5184e9ff9db2af6e8aef62fd1cd83f0279d50119814700f9e572e6175f1d73e415c49ea8e977cb2f'
    '78d7cffaeee7777c00fbb9ef9453ca827269bac5d3957e96cd6d5d7c52b01a0ed49cacf7e91f75c96aa3413472be2be7f4b310e1'
    'f4b3055fbd51ba3a0404dfc1d502dddfad084c7592f00ef1c5eeaaa0d91faaeb533de03b28e8a0f89af695857a72fdf5e7f1e7de'
    'fc374ab0cc5206479003fabfa675b82d5fcd4f1519f16772a33f94fd4cbab180aa67daa0bca9622764fc79921bc8e566b4f9bffd'
    '651ff095d72004be2278fdb3199fd4794189af1bc08f995f90f12b822fa16af7ee1f85ca2fc8293043ce8faae7fe982e1e70e52e'
    '7c44fb59efbf02a37119a20cf56fa3a1d9075f5d8763e02b039d145fb8337c2dfd29d1f480b92b8880e98eeab0245a2ae9373b16'
    'fbf4efeb3c4504389a4561182d2e965c407cd1cc6e8a113127bb63e76f517bfe1786f092a5d3c99ffcbacf395ae2ffaafa1ce6fe'
    'b26e0615ba5cafa377c477c4bba97b68e7b838a7ece748162191990c61f65fff536c4cff57c92f279f2517cdd1ab0caa9f31ccfe'
    '2b6f635485587160ff3714be2075aec1f4302e9404d7da88fdfd232ff615d5d346555b087c3110be96164b47fa198ff8e637afaf'
    'ebfda2097d15b6feea6afff81ab2e3297c77ceffde29be30cb8dee155f6dd758c6a7e81fbd21b4605bba2f7c53477c83e9e7593b'
    '3b6cfe970f82e15cfdcbb349608b10049957ed20bf4bebdb71a23dd46d7761f23b63464258f9b5c770d63627df15be8ef9056451'
    '795d18e8187880891b2794d2e0f655287eef2b6431f78d2f9533ddd50acefd65bb2e5630899e5da427c077ec55802f79da15df31'
    '0e9e4f1e763da0ffbb3fbededffc39f00d75498c09de6146602fe0df38e43794ff3b144eb2829690f88a30f985c7c63758fc99e2'
    'ab27dd8495df035fdb7c1cee0da3c15531aef49d890e58fc2360518590fb41a0fcc283e36b923b497a01149cf94df014302c96df'
    '905c49af8befc2f8e4885f545620c0740dc74c8902efb303a59fd57d1376ff05af68dd15be66ff51e120bf7ef75fa69f71730df8'
    '557c27e69721e3b45c1397b8277c2df3e96e6a5f816a8a262cabfe2fd814be927d4b701a05a1ba4b9654c2dd35be37ce1f01b79f'
    '7b031a43e2cbfa0749a0959517d119c00f25bfa67e5ee1ff86f38f74e3111bb30cfe821d7bf4873ebaffbb7274c6c217a97602d5'
    'b880a495c397abba2c3ff8caf832eaf12b84db6b4c12d63838e0ab76436f43b0f7c80f3eb6ff3bceff0a5ed642856e15be6899da'
    'a19cea9e2b127c4110323ff8c8f80e5db3349a25b83d42847725be406c59d4d35efb7e8f6ea2018257088efc917d3e1d707e7eb3'
    '451456704e30554f4eaa6bfc554594177f788ff9b00f6e5f81311db3676d1ed85085ae375ce932026b1a67d1056e4c3bb6ec1cf8'
    '3ae47f67daca56ea6720f12b35869b74edc866d156556fd0d466e5cc81ef8efcb10c5f208415c8f015ee7dd1d178b2b6eda67d65'
    'fb391cbec2c0d7c657811bb9fed87ea0893ee9541cf440b6f8b0f6157af629887e967e17e8f64a3259580f8dc2c196c68df79381'
    'afa0aa42bc28befdac71c071de85fc125d4f0bceeb67d30e07357b04b672b18e4333e4b728da56c3faf8f9df9ed20994ec682b88'
    'a3214807fb7279228125632205d0de113ff8ae88b43e24be2efd6560c6a5a427c4fd5fdaa7be025f8c68fc8a8e7da72c0143a843'
    '1cf85ec13775c137166c520a893c58181a56fabf24802509b6052ff151532af4f8994df1ab67ae6f2fddec2bbe3b490b48d0b033'
    '10eaaa35f6ce085f83388a10ab0b571bfa886fac8e6f902216fe685d7e41cf3dd2a51484a904b98e964f1cf2fb28f10d433fab99'
    '32680ccdddd6aa65e607e1c077b7f89518d7d7a1ef79758c8f58272cc64eded021b3ea2e7ac2fcc24cf3e3883d660dbe7ad05728'
    '7c597c439b862647f09a7dfe19f28340eb328065f5a943345cbbabbd4416fb0a4664d81e8967c06e2a02c5973bf42f856f34ce0f'
    '76c9415bc741a7de882808bc26bfccbe422332e97d8b64fb2f0f640157db2fa59f2d1634c839c0964b61e594b1cbafce2f108359'
    'f86d54e1f593e2c80fee695f8dfa8f0677da634283d74f1ef85af9192cf6153ad24c4ce04bf34781fa519f3d3ee9945f9053dacc'
    'f90b2aa3408d5f58754988ff2b272d83ff1642b3bffb65fcdfa5fd2986fc1253138cda3a5889efc8c409c11cc5ece791ff0bcf93'
    '1f749f5f162c7e358a6fc881c888de446dcaffa525234f91dfbf477cc9603a86afc76d7822bf4ffd38788efa1cc7f97413f61529'
    'db70c757a0693fd36ca3f7fe14b687989484af693f9bf6156d4f01174f95f697c5b1c2b7cf320b3a47c64f83195359717cf0ab5c'
    'e1171d55cfac1460d63f68ea67735e81f7f8467cf8bf0be257dee31bc63c373531dd831d7dc4376e1fbfd2e42aea475f1abba1ae'
    'ddeeff0a3cf2bf49d0af64eddf479a5d50514acff876fe2fa0ddffc5adc5030fbdff1a53a7b6c4f968ff91b2af8489af7293d01f'
    'be38ea5f2036a2db9df414fda1cc869293d6d087fcc6d23f92c5795a7e25a18d477c8d442032226b3717f839f20bd6fa0daff615'
    '8ea9a79c67f2ced957073f8335bf1fe492b0fe230cc27d75e0bb045f0cce6f76155ff004c1d1ff7b2dbee1155f64f51bacb09a56'
    '560f6c01e00102cf143a4fc12f8a96f9b0d62efe45b5a513fdfb942190d65112aa15f4812f6298e2cc47c5b70ff613fbd98c35d1'
    'fcef9270f44cfd2480adbd5b6c6a1f1cc9ef302d040c6de1160e7df8feb2681c7fd6e905632c2c2c626d9cea5f98ecdd6f84774b'
    '327884ef50d54e6f2067eaf8e7ab8f8d9422264f8136b2c1a17f50cd02947c3cd2f1953c675be62698fa997c7458c638ffecf80a'
    'af493586af5d7c5548851a5abeece783bfced4cf691107c197db57ac82c3631ec0f47fef1b5fd0c32d78e2351cbe98e6f1d88974'
    '9604ab7d255427a84c20a16f0840552adc01be53e58430707d8d03e201e3cf7122ccfa5870e7149ab6af80048303d5b7df7bff2f'
    'bdd3f9e50dc72fdadff591812f6cc757778bd0acbeef312a0fd6bf3fa55f76b39f23da8ab571ff65f51b34a9ef71ced8c1cfb012'
    '5f8ff63321c0522a4916eb0481e0e007b6cf2f0b341f27ee01e6f2eb23e96b87e031e64bda13b001f9bdcd1edf0dc3d9236b7e3f'
    'a20167c080f88a3bc717062aa271757f387c79ec5735966de71b03fb803a9eebf78aaf9567d15bf0c4837fa423eee606152c7f34'
    '925f1d6986adf22ba87e46c1c6d4f932b326e60ff69c8a5b958577f99d6c0a599f5fc0c5f87acd99c2783b1c319ba92633f42cbf'
    'ac3d8554e83f857de5d65fd6139785c157cce11b60ff0584a7e69f74995f86085110fee70e5f25c84a2bfbeee1bff3f938b64f63'
    'b30b82d9571dbe61f5f3888003d15f226064f9c31dc9af39511c38e538796e21beb05e3f43e4b584928fca1af587ea0a1de17dff'
    'bdbff895590f81dcd25c995f48052b49c9a7e6c3ee7449742d946e47340ab09e1d5f33c83bcd19d1d2ff2ed87f17c96fc84b32f2'
    '40f9b71a31c383b7f70bfa65b63844a6b69cc0f734df17d6c9ef22ff374508b7c66d0a6157d0f7dbf1cb609ce2357c97da57ac1a'
    '56ba2b702fb7fc53c9ef0a41bff25e4ef836a7157192d001938fe3323ec2feebd141769d7f24e2980c88e5b5ec07be778c6f6ab3'
    'b8edfd83dc69c5210fbfb17ee3c03728be519c5bea222dfe2f0398f71a1cf8de31be2213d7f11d582101c6f2bc413f5bfa7b0d9a'
    'fc03dfedf8a662bdfc7ab924963e2318f3e7f88580f58c43e487e6f2bef5f312f90d72cb03cff5d2d1928aa3c133be30793f3dad'
    '7d75337c494fd7b823d4f3f8854897e092c201593fbeb582e0aef035f2fb8be5d73b3fc344bb20a21799b2420048c90fb7ce247d'
    '22fb6a48f09bdbb1bb0b6cced009c7fc6ce26b6d413dec2bb3bc4e4f06bc734a21beff06b9939e005f537e6985a34b58fa96fe2f'
    '3ceefcc170f84ef5a73cc82599a89f3ce21b81bec54df18dc05effbcbd58ff91edab60944230b73572921ee7922ce0a63b632724'
    'b5fa08af89ef30ba19d86eac3b75d70bc0085f3079bd15553099f6a8a893b6cd87a5ec931ba9279f03dfbe1d8800acb8b8874615'
    'c551b5f40ac168270793b71d39be820cf14615be3ef65f8ffe11eb4fe99aa0588dd49a2600d6ef054a578ad174763ad06c18f439'
    'e263ba3504cfe11f61a07c8ec29704a18d4624ec092986c6c25eccf5eb0f7c67f05d1a7f061461f89164f91270fe3b9bbae64595'
    'abc66fbc90ff9bde19befd8947fc86243accf20ee0943f7c9dfdd7ec2f4b16fabf2802b5748000e6acd06962a6bd4586c9ad8b1c'
    '1bf3bbb581064839dc8dfa6b69539067ef1fdf4c38e50731dcbc56265910316e2d3d5ec946eeee603f934e5769d2999a6118e901'
    '74939f4b45dcb3fc2e8e5fddae254bd352bae7f2ecfa79668a314e14af3fabfd7c3b931308be1ef8200effd71ebf32eb27cdc015'
    '385f6f84f9f824b7b9d029c177f8bfd7e35744370ec12a218d90d5549113f18d917f2428693051d26bcdac03df2bf2cbe8db8de6'
    '368714b0253e69d8cfa0d113a6afc40786afc5f7c8ffdaf3fbc12f09a9a956bf478aca0e8556cfc66db6565f18dfe5a8dfb8b17d'
    '253479fee6140f89a4b35d1db5d9bc6690c481af07ff4890798491777ccd3dddc8711cf88656691e4ae10cfd8ce3135beb09562b'
    'ffc7dd7fc75f1560277cfdde4f87ff6be59f8c6361f013e20652bf9bf60f3e2e3f7030ffa8efef66feefa6b1cb87fcee856f9c39'
    'f4ff461ef7c39df105f43ea5f4befbf74f89c37cf647bb2404dfced722bf47cc9f7e787ccdf974599dbd18becae9e1fe2fba7211'
    'dcb7fce6e7fcd5f005035feafe3e1fbe97fc46f3352607cc86975f1cf59b0d9c71cfb7ff2ec5d7b8b509cf8133beb27882d4bb0a'
    '81a1f1f5dd5afc2cf80a6306096ea9fa0752112b782b7d607cddefc957c477033f127022603fadf40bf18d0e7ce7f5336de27134'
    '4920442bfd92f8c643cc3fdadd7e8627e90f259d72afd0bfff7afe5137eb7df08f8417ad71e07baff8e281efb3e1db0f4c039fe6'
    'f4e3e30b0351ac41f3f7389406e67cf697b1aff0bafddcd3b7c7cd4232216fdb703118d96dc3203177976b39044f9dff35fbcb8a'
    '25fe510fb091ffdd02c5085f30f82043baa84fedff9659bc527e0d87977abd1ef4b3ee05e223530effd78bfc2e9c1f1ad09ea5d4'
    'ae3bc82fe820e8e629038f605f65f783af0817c7b2e2cb785b36bce381efecf586d1963ed0a640207c69fdb3c0ed26dd81efcc25'
    '4139ddd91e8e06dfefc795b18ea23fabffbb703e3b9897c5da16ed822fa232d16921857c1cc0ff7da9fcd1b2f947036b05f58f00'
    'e5e6a5bb389df8124c6e66c281a10518283064b607507643d992b633044f21bf4c596a4a3fd6a8b9417e81cefca5f36f11154d42'
    'd76f3c1a9e00842b69f2731cf27bcdff0dc5af229b8180e22bf8a067c28208840a0b39f589bc216cbde63cfefc4af5394bed2b08'
    '86afd2cf9acd8492d9500650ce5e646a735822bf347fe489c7fd39ece740f97d8aefd0d234ecee4a7a61d4bc3938ad038b112962'
    '9eaaf161f5ed424d0c17d484c0d7c637bcff3b28668d2f4a7cd9b007adc50d7c6111bea3fe5f2dfe2fad9f03f15f290b1881e967'
    '4dd1a3881a984a257468917108d6f8bfcfbeff2e8b3f0326893048fe28c30a6ee09333e84561e3e8cafd21787c7c014496c5a411'
    '4bf9be5df8497b2eb0015f6168cb035f177ccdfeb285f92360452d5293f68eb0228cdc862f65f2546a3a000487ffbbaf7d853c7c'
    '659851de218097aacfb983fca08a30e2c8910d80af25ff0b47fe77cf2d0b4656ae677c997fa4864d1ef9c107566976fe67ea8b1d'
    'f2fb1cf8be18bfca8af824e3070612f9dd364f6c6f7c5fccff5d91dfd77fa893798ea481c08247819af6a72080035f9b7eb6ce77'
    '46709e07a8f33fba6e0376c017f0d0cf7becbfc058bbc5a614ce9afd17c5e1ffee802ff01965629b8fb2c27ed6fdbfc852c970e0'
    'eb195f71137c91e0ab06e3880d451d4f903f0aa29fc1570185a3ff1b797af703dfc3ffdd0d5fb7fc9159ff4c3301009e2e09b06a'
    '7392cf97a0dc6989d47df34f2ecc0f8ef0d5c58b9bf0555e355826a3c81a9c61a77467c73afcdf75fa99b5de45bef0151a54c91f'
    'ee1fdf233f7893fa3a93146f62e2059d72026eefa76f137881faab3be82f33f674d4d22b45590dc8c19e2ca2afaddc8a2f900de1'
    'c81f85c777e863224d09a0c056595ab23fbbe24bf2bf3eda7f8ffad82bd7db34ca118d2605d2fb6df42d40649fec7acd3f02e62b'
    '6df4989ea6bf6c7c8d5c2d2c2abfc26c20d42396872a76a2a7e9442a52d183bc17e92abe877d35e2bfa29b1418e60f78c1572224'
    'b4621e5a124043ab07b5f314169f1d7b6ffe2fecb444be095ff3770ff86afd6cada05475b3a415c561caf36df105916659f3ff85'
    '2b5db5b22ccfe5df64795539f7871a04c10349376cd4cf7a581c122668321256ff04dd008aee10d0ed77277c31afebaa5f355995'
    '9f55bfbd9fd5e34b9dde67ff604767a3daba912a6ac5dc0fceb40d53f9857df015455534d2959f8a535995650b6c5956a73cf5b2'
    'f2ea7292329f97d55dc73746edf9a07b058768651fc7da82af769df7c2372fdae69eb497dfea72aecf75559f625f7b6e996edc7f'
    '83e28bccbe12829675f00887c217b7e02be25be0db5eeaf76fdfdecfe7ea5cd79706e993f065336bb0ee2f3fc8f01d9b58c0dc61'
    '9db37287809a677be3fbe3e7b7f3b9d1ccd5b93c9d2b4f9718732ff88ec70f6ef0252df84638a79f35f9c6dad0e4c8be22b7878a'
    '8f4441f9197a7ca3a47e6fe4b72e8abcac4f455da710005fc7fe41de40b8753c0ee74b00225828504cdacfa0ece76bef69661f26'
    '7ed11d4f5b9a9d96e22b1a0beb74ca9324c9ca222b8a780ff95dbaff622c46415c2ff82223283442588c4c87912331ad321a8466'
    'ceb082a9b043a479da9c730ccbecab21de1d77776b128b964edbcbee20bce00ba3f9659eb62c80c8a29fc19e22143c53c8795584'
    '36c84c6d3b119fdc6dff6daf3a0b92a3cf98950f7c83f9bf9a40569bc83427a8cb2c1187bb5fa854e110a5d6e169006b78cbeeff'
    'eeea1f0533551f06dfd1304f4378811bd3a43e8b9381c015feab1bd9cfc1720a7ef0dd27be31e61fa4c86a2a2c707fbf3851a6c4'
    '73e0db607acff892fcaf90dcb1dc8046c380de826fd429f968dff8e4dde36b14819b09753ff2cbf2b94a45c3587ed7fbaaf6faba'
    'bdf20b778f2f31f8f45ea95b44b7e40757bf18824070c82f975fb63502dcd5f53ef0bda3fdf7c0372cbef981ef81ef81efe3e07b'
    '67f3ad76c7f706f3cbf6c4d7717ed9029704e011f0ed8b40466e5e34aaa57e2dfb198df91ae365a66cee155f112771acf9db6341'
    '2aa749ec5bc00be16bccff2555702ae804abfce09be21bc79a9f3f8e852efad1f8c6f14be16b566a000d25a1ce793d8a7e46ab7e'
    '769d3779f8bfaf6e5f15a72464cf425b9373aff5932fe11f9dcea73cf3bc72b98afa52aac75575e0bb3fbee5fbdbb93e4fafbaae'
    'fb9ff5f9f236ac8b3cdcfff3f6deafe67877f4d21c786bffbb5cde3f9a1ffd7a7b3fa7cef842b45fcae5e5e437cfbb57e4658774'
    '55d565410e67a77a00f05cf6af2baaf3a5aeea737dea05b728da9fa7da417ea5ed04fea698bd18be0bf65f99af491a488bbced47'
    '13b4e22cce4fa706c353590cc7e3b468ee99e6a571cf69d03902cdc17235bead81dc973b75dc8d9d9936d01ac081af2ffb596660'
    '5ba492581698e9895071b792241e8e8ba491ec34cbb3b8e7f26c9e6a575166b103bed2fbedbb7541559bc381efeafa3a7b8c8c94'
    '542aa125e50c600e64ecf06dd5778faf48fa16b3e25c662bf1a5151303a6aa7be190dfa5fa59a3d7aad2b8fb4f20d3cffa71571f'
    'dd4ab1f11aaacf45d2b7fec6529e9356be8bcbf9e4802fbdf98efd77bdfc9e625d4598e459bbc936e824ac631ef84bd2e6254996'
    '095acacf22c4186745b329f72791fe6ff176a9d6e61702f07ebe32be719ac469d7713f852fc4691a37e2992429c90619956ed0b2'
    '02b4f24b6730b6f8966efd4781f8735e4e3f77c64b9fd6c009fd0ca8cbfaa75ed2bf8aebef16df4b5d38e507fd46f55e4e7eafc7'
    '271774ac5c7f8968ecabdc293f38eefa800d72fd92f8cad27c34e4164d1a201c79c6767cc7af1dcbefd2fc60af2aa831cf5a470e'
    '7cafe08b8d0bd36cbcdd7f498cb2c7ac3998267af471fb6bb335c7fa48a3cad376171eeb676c4f363c45f13d39e28b9c1f184863'
    'c181ef02f98df3224bbad8549e287ce3fc547493777be16c5ed3dac41d68d8b7d0c52d2f4b8263f96dacecbc792a36f03d9f1cf5'
    '33f2264bd76a9697b5af3af94db33451f28b83fc0a26bfcd1a628e4a7e13abfc362eef587edfcea50bbe82b0921cf69513be1d37'
    '41ebf968623e5014a7124dc2bd289fd0bcaadc5656e169aab2ddf09593360f7cddf03dd50343555694652ec9e63853dde8972c37'
    '99ecb2490a3bc58555bf3bd95708842952ab67165959a3a65f31ff5bf70473174d6537494977be9c679f3708ec3a2ebceee5e7f7'
    '8f2a77b1afda70f350761811aac851bbdf81af557edf1a54bb846e4ed7642eb87aabda2ce1d2128e42fd2cce6f06bef9395f8f2f'
    '98f82af64f38f0b5edbf7599e7a9309ccac9700536a00c4c2cb34bb649f7ac15edcff874295df0ed9246629ce422d9ae5534d92f'
    'e71fa5abaa87b33a47c39a9aa809006268636f3f73ff28bf2cc317bcce1d79e5fcef227c33bcde373f241cfa7f7aef78943fc245'
    'f83af3001ff84a7ca3bdf07dab19bec5227c8ffcd1cef83aebe70bf77f17caef435defa793df89282165de0329bf97aa58bfff1e'
    'f8ee2ebfb4dd8b648a6cf84a8a6cb4dacf07be7bd8cf2bf13d97591fa41e12457d585a1f5285786d4c5bc4890c6fe5f57bb504df'
    'fc74e07b4bf9bdd4a72c56c4ab499f552a0ad967140dc32fda12ac3c8dfb42aca2f97f79f9a817e8e7b60d2de4250939ca79f7f7'
    '8300f8b6f22b1419559b75ca645e89c445da744596b6f2db16627531acf3c712ff17923486632d5d01f6df2266f5b28a6cb51bb5'
    '93f4a3bd30e96b015a98f30ee0342ddf97e0ebad0fe558eef6b3117e18ec29919da49a6e7b597aac455b37d0e09bc4a3fa2b3bbe'
    'c7ba35be60df6630eeea6a8766b0b823091f4cb0b6667ea17f742ccff8aeebefc6bcced11ecf688b393a339a7427f5b986246955'
    'f8e9ad3e1df8ee8defd5fe509e33cceb8f3ab7bfea54968da99c0f7da3c3cfb637b428abe670717e3fe4777f7ccb8fb7f3ec7afb'
    '78d7fddbe7cbb79fdf8787b2dffbd2bdecf2f6fef1f1f1de1d3ff73ddf97f3e5fdfbb7e6b5dd6b2e1f23ffe87ce0bb83fc56ad7f'
    'da0a5f51b6125856ad189eba236d1b60f57ee981bcd4cd2b4ff5db7bfbb0ebf86dfbf7cfedc38e7ea185b12efa6cfea9bebc9dab'
    'e274f9fe712e8b4e945bf9cd0f7cf7c6b703b5f9dff9529597f74b59bdbd9fdb498465793e978d278a59a3c01bb85b7ddbda4969'
    '5155d529eb5ab6f3f6cec8e32e7d2fd2e6555d87b7e89f2a8b344e4e9772e822ece2cf0bea738ee519dfeaedc7e7f7b7b7cf5f3f'
    '3fbffe7efdf8f1fbcfafcf9f9f9fed91efcdf587b4ca09cd5ae3f99caa326f816f1e3637c729c5bec442f591f4ae5207b6c82be5'
    '4de128bf7fe0bb07bef5f7bffffeba54dffefcfdfaefdfffbe7efff9f3e7f7bffffe6e8e7cfd5374f8668c1c30a9cee761fe64d2'
    '4a7ddb266ace276a84b56ed473dcce4f5133860e7c6f84effffcdfd7a5fef1ef7f7ffe36e07eb5fffbdfeec8df5fa7165fed1075'
    'e5ce69836f9974e5cd69836fdda028349bdc3035b745be3e257151c9b834c68d7f541cf8de00dffffee7cff7cfaf7ffffdf3e79f'
    'afaf3ffffdfdf5cf7fffdb1df9a7c5376b4454bb418d9d5455755574fe4f51d59773392ab7ec5ed4d85e65d1fc7392478bf3c781'
    'ef4df0fdf3f5f5cfafaf462ff7f8fefa688efcf9f5ebebeb67ab9fb3b7736350f7ab35bbca5a116375945817c584d5916175a659'
    '5956dda0e8b2aeabe18f1bc3eddbf9c077fff855fdedd7cf5fbf7efff9dbc0fcf3f7efafbf3fdf9b23bf7f37babac7f75ca60959'
    '695156ad5bd4d7af37ffb660b615ec2daa8d0b95f157ab475935ee5f38fca3c0ab3584debe7f7cfffcd948ec8f1fdf3e3f7ffcfe'
    'e7fbc767f3a039f299435f70c57b038bd69f9222dd39bc7d0a38effca864a2364b8cf6dffc5226f1b142ae46aa5adddac6a5bebd'
    '5f2eada67d6f035afd914b9ec449f9764af89f9caaaa57c055a77e076ddc2ae2e651994f609656efa67ebe68cddf6a70b5036c5c'
    '27bed811fea4f1d2d927d9d172eea5734ff28f677cd872c95faebb16f5dbfb65d84ae516aa1f74baf7f2ed52f13f39379b6e1fd2'
    '6a7926e583366679697e9e2bfb3b5597379e1f8ce262f45d273f6735f39bf9ab71567a60c5e51d3d498fcebdb4bcf2a4f1e1e893'
    '5539799fcc9fb5aaccd3aa6b336c9d9317b69551e35055f79d63e7a133adea6f0825d1e3b7ecdeb54862c6b283224e16ae36f368'
    'ddd5fb27e7ff72fae974f63dd7ffc9a2cf337db2344b7d9cd57c6af6acee4f9acfc5c246df415b96a6e629ab7626eb73e693e673'
    'ac5b4a2cfd43b43759b1f19313678de73f0fff70fc2fa71bbbc4ecb79cfbc378e64914b1db59ad4f02fe3fece64555'
)
BUILTIN_LEGEND_PAGE = np.frombuffer(zlib.decompress(bytes.fromhex(LEGEND_PAGE_DATA)), np.uint8).reshape(336,480)


TILE = 288
MARGIN = 56
STRIDE = 4
RENDER_BLOCK = 1408
FULL_PAGE_SCALES = (4.0, 3.0, 5.5)


@dataclass(frozen=True)
class Detection:
    cls: int
    box: tuple[float, float, float, float]
    objectness: float
    probability: float
    alternative: float
    score: float
    page: int
    scale: float = 4.0

    @property
    def center(self):
        x0,y0,x1,y1=self.box
        return ((x0+x1)/2,(y0+y1)/2)


def open_detector(payload):
    net=cv2.dnn.readNetFromONNX(np.frombuffer(payload,np.uint8))
    net.setPreferableBackend(cv2.dnn.DNN_BACKEND_OPENCV)
    net.setPreferableTarget(cv2.dnn.DNN_TARGET_CPU)
    return net


def sigmoid(values):
    return 1/(1+np.exp(-np.clip(values,-35,35)))


def pdf_ink(pixmap, vector_page):
    """Normalize pale PDF hairlines while preserving the white page."""
    image=np.frombuffer(pixmap.samples,np.uint8).reshape(pixmap.height,pixmap.width)
    ink=255-image
    if vector_page:
        return np.minimum(255,ink.astype(np.uint16)*3).astype(np.uint8)
    return ink


def page_windows(bounds):
    """Give each tile a disjoint core and overlapping surroundings."""
    step=TILE-2*MARGIN
    xstart,ystart,xend,yend=bounds
    for y in range(ystart,yend,step):
        for x in range(xstart,xend,step):
            yield x,y,min(x+step,xend),min(y+step,yend)


def render_blocks(renderer, bounds, scale, vector_page):
    """Render overlapping blocks so large sheets need bounded raster memory."""
    x0,y0,x1,y1=bounds
    matrix=fitz.Matrix(scale,scale)
    for y in range(y0,y1,RENDER_BLOCK):
        for x in range(x0,x1,RENDER_BLOCK):
            right,bottom=min(x+RENDER_BLOCK,x1),min(y+RENDER_BLOCK,y1)
            clip=fitz.Rect(max(x0,x-MARGIN)/scale,max(y0,y-MARGIN)/scale,
                           min(x1,right+MARGIN)/scale,min(y1,bottom+MARGIN)/scale)
            pix=renderer.get_pixmap(matrix=matrix,clip=clip,colorspace=fitz.csGRAY,alpha=False)
            yield (x,y,right,bottom),pix,pdf_ink(pix,vector_page)


def scan_page(page,net,page_number,objectness=.23,score=.13,scale=4.0,region=None,*,
              renderer=None,vector_page=None):
    clip=page.rect if region is None else page.rect & region
    if clip.is_empty:
        return []
    bounds=(clip*fitz.Matrix(scale,scale)).irect
    if renderer is None:
        renderer=page.get_displaylist(annots=False)
    if vector_page is None:
        vector_page=not bool(page.get_images())
    rows=[]
    for core,pix,ink in render_blocks(renderer,bounds,scale,vector_page):
        rows.extend(scan_block(core,pix,ink,net,page_number,scale,objectness,score))
    return deduplicate(rows)


def scan_block(bounds,pix,ink,net,page_number,scale,objectness,score):
    rows=[]
    kernel=np.ones((3,3),np.uint8)
    for x0,y0,x1,y1 in page_windows(bounds):
        left,top=x0-MARGIN,y0-MARGIN
        ax,ay=max(left,pix.x),max(top,pix.y)
        bx,by=min(left+TILE,pix.x+pix.width),min(top+TILE,pix.y+pix.height)
        part=ink[ay-pix.y:by-pix.y,ax-pix.x:bx-pix.x]
        if not part.size or cv2.countNonZero(part) < 12:
            continue
        tile=np.zeros((TILE,TILE),np.float32)
        tile[ay-top:by-top,ax-left:bx-left]=part/255.0
        net.setInput(tile[None,None])
        output=net.forward()[0]
        prob=sigmoid(output[0])
        peaks=cv2.dilate(prob,kernel)
        rr,cc=np.where((prob>=objectness)&(prob>=peaks-1e-7))
        if not len(rr):
            continue
        a=output[:,rr,cc].T
        boxes=a[:,1:5]
        cx=(cc+sigmoid(boxes[:,0]))*STRIDE+left
        cy=(rr+sigmoid(boxes[:,1]))*STRIDE+top
        cls_logits=a[:,5:].copy()
        cls_logits-=cls_logits.max(axis=1,keepdims=True)
        likelihood=np.exp(cls_logits)
        likelihood/=likelihood.sum(axis=1,keepdims=True)
        idx=likelihood.argmax(axis=1)
        rank=likelihood[np.arange(len(idx)),idx]
        second=np.partition(likelihood,-2,axis=1)[:,-2]
        widths=32*np.exp(np.clip(boxes[:,2],-2.6,2.3))
        heights=32*np.exp(np.clip(boxes[:,3],-2.6,2.3))
        scores=rank*prob[rr,cc]
        for j in np.where((cx>=x0)&(cy>=y0)&(cx<x1)&(cy<y1)&(scores>=score))[0]:
            bounds=((cx[j]-widths[j]/2)/scale,(cy[j]-heights[j]/2)/scale,
                    (cx[j]+widths[j]/2)/scale,(cy[j]+heights[j]/2)/scale)
            rows.append(Detection(int(idx[j]),tuple(map(float,bounds)),float(prob[rr[j],cc[j]]),
                                  float(rank[j]),float(second[j]),float(scores[j]),page_number,scale))
    return rows


def scan_scales(page, net, vector_page, on_zoom=None, *, renderer=None):
    if renderer is None:
        renderer=page.get_displaylist(annots=False)
    scans=[]
    for index,scale in enumerate(FULL_PAGE_SCALES,1):
        if on_zoom:
            on_zoom(index,len(FULL_PAGE_SCALES),scale)
        scans.append(scan_page(page,net,page.number+1,objectness=.16,score=.10,scale=scale,
                               renderer=renderer,vector_page=vector_page))
    return scans


def same_symbol(first, second):
    """Match proposals in page coordinates while preserving adjacent symbols."""
    x0,y0,x1,y1=first.box
    a0,b0,a1,b1=second.box
    w,h=x1-x0,y1-y0
    v,k=a1-a0,b1-b0
    overlap=max(0,min(x1,a1)-max(x0,a0))*max(0,min(y1,b1)-max(y0,b0))
    if overlap<.27*(w*h+v*k-overlap):
        return False
    span=min(max(w,h),max(v,k))
    return math.dist(first.center,second.center)<=max(1.25,min(4.5,.32*span))


def deduplicate(rows):
    accepted=[]
    by_page={}
    for candidate in sorted(rows,key=lambda r:r.score,reverse=True):
        x0,y0,x1,y1=candidate.box
        area=(x1-x0)*(y1-y0)
        buckets=by_page.setdefault(candidate.page,{})
        cell=16
        keys=[(x,y) for x in range(math.floor(x0/cell),math.floor(x1/cell)+1)
              for y in range(math.floor(y0/cell),math.floor(y1/cell)+1)]
        neighbors={index for key in keys for index in buckets.get(key,())}
        duplicate=False
        for index in neighbors:
            existing=accepted[index]
            a0,b0,a1,b1=existing.box
            intersection=max(0,min(x1,a1)-max(x0,a0))*max(0,min(y1,b1)-max(y0,b0))
            if intersection/(area+(a1-a0)*(b1-b0)-intersection)>.31:
                duplicate=True
                break
            dx,dy=abs((x0+x1-a0-a1)/2),abs((y0+y1-b0-b1)/2)
            if dx<min(x1-x0,a1-a0)*.29 and dy<min(y1-y0,b1-b0)*.29:
                duplicate=True
                break
        if not duplicate:
            for key in keys:
                buckets.setdefault(key,[]).append(len(accepted))
            accepted.append(candidate)
    return accepted


KNOWN_LEGEND_SHA256 = "bbfe5c607025abc2f732c72f4e491bc08cd2d3992705cebbb58a9c346f20ab44"
KNOWN_LEGENDS = {
    KNOWN_LEGEND_SHA256,
    "464d5582072e8d33a38223ce878f45a459244182879f584295e99a4a569d75cf",
    "d89fc081b17af3072ed4d1ad9ea341a4865d38a3a20ff3480d0754f0bb1cf4a4",
}
HEX_REFERENCE_ROWS = (
    ("RTD Input", 545.8),
    ("Digital Input", 565.5),
    ("Digital Output", 585.1),
    ("Analog Input", 604.7),
    ("Analog output", 624.3),
    ("Pulse Input", 643.9),
    ("THERMISTOR ON CANNED PUMP", 712.0),
)


def vector_segments(page, paths=None):
    """Extract straight strokes in displayed-page coordinates, including quads."""
    rotation = page.rotation_matrix
    segments = []
    for path in page.get_drawings() if paths is None else paths:
        for item in path["items"]:
            if item[0] == "l":
                pairs = [(item[1], item[2])]
            elif item[0] == "qu":
                quad = item[1]
                corners = (quad.ul, quad.ur, quad.lr, quad.ll)
                pairs = list(zip(corners, corners[1:] + corners[:1]))
            else:
                continue
            for first, second in pairs:
                a, b = first * rotation, second * rotation
                if b.x < a.x:
                    a, b = b, a
                segments.append((a.x, a.y, b.x, b.y))
    return segments


def spatial_buckets(points):
    buckets = defaultdict(list)
    for index, (x, y) in enumerate(points):
        buckets[(math.floor(x), math.floor(y))].append(index)
    return buckets


def nearby_indices(buckets, points, x, y, radius):
    px, py = math.floor(x), math.floor(y)
    extent = math.ceil(radius)
    found = []
    for dx in range(-extent, extent + 1):
        for dy in range(-extent, extent + 1):
            for index in buckets.get((px + dx, py + dy), ()):
                if math.hypot(points[index][0] - x, points[index][1] - y) <= radius:
                    found.append(index)
    return found


def vector_hexagons(lines):
    """Propose closed hexagon outlines; these are not necessarily equipment."""
    diagonals, horizontal = [], []
    for x0, y0, x1, y1 in lines:
        dx, dy = x1 - x0, y1 - y0
        if 1.5 < dx < 10 and 2.5 < abs(dy) < 18 and 1.2 < abs(dy) / dx < 2.4:
            diagonals.append((x0, y0, x1, y1))
        elif dx > 1 and abs(dy) < .15:
            horizontal.append((x0, y0, x1, y1))
    if not diagonals or not horizontal:
        return []
    starts = [(d[0], d[1]) for d in diagonals]
    ends = [(d[2], d[3]) for d in diagonals]
    hstarts = [(d[0], d[1]) for d in horizontal]
    start_buckets, end_buckets, horizontal_buckets = (
        spatial_buckets(starts), spatial_buckets(ends), spatial_buckets(hstarts))

    def horizontal_exists(x, y, end_x):
        nearby = nearby_indices(horizontal_buckets, hstarts, x, y, .6)
        return any(abs(horizontal[i][2] - end_x) < .8
                   and abs(horizontal[i][3] - y) < .4 for i in nearby)

    results = []
    for a in diagonals:
        if a[3] >= a[1]:
            continue
        for j in nearby_indices(start_buckets, starts, a[0], a[1], .36):
            b = diagonals[j]
            if b[3] <= b[1]:
                continue
            dx = ((a[2] - a[0]) + (b[2] - b[0])) / 2
            dy = ((a[1] - a[3]) + (b[3] - b[1])) / 2
            if abs(a[2] - b[2]) > .4 or abs((a[1]-a[3]) - (b[3]-b[1])) > .4:
                continue
            left, middle = (a[0] + b[0]) / 2, (a[1] + b[1]) / 2
            right = left + 4 * dx
            candidates = nearby_indices(end_buckets, ends, right, middle, .8)
            matched = False
            for k in candidates:
                c = diagonals[k]
                if c[3] <= c[1] or abs(c[0]-(left+3*dx)) > .6 or abs(c[1]-(middle-dy)) > .6:
                    continue
                for m in candidates:
                    d = diagonals[m]
                    if d[3] >= d[1] or abs(d[0]-(left+3*dx)) > .6 or abs(d[1]-(middle+dy)) > .6:
                        continue
                    if (horizontal_exists(left+dx, middle-dy, left+3*dx)
                            and horizontal_exists(left+dx, middle+dy, left+3*dx)):
                        results.append((left, middle-dy, right, middle+dy))
                        matched = True
                        break
                if matched:
                    break
    unique = []
    for box in sorted(results):
        cx, cy = (box[0]+box[2])/2, (box[1]+box[3])/2
        if not any(math.hypot(cx-(r[0]+r[2])/2, cy-(r[1]+r[3])/2) < 1 for r in unique):
            unique.append(box)
    return unique


def vector_word_mask(lines, box, lower=False):
    """Draw lettering inside an outline, excluding the surrounding edges."""
    x0, y0, x1, y1 = box
    width, height = x1-x0, y1-y0
    left, right = x0 + width*.17, x1 - width*.17
    top, bottom = ((y0+height*.515, y0+height*.965) if lower
                   else (y0+height*.035, y0+height*.485))
    selected = [(ax, ay, bx, by) for ax, ay, bx, by in lines
                if left < ax < right and left < bx < right and top < ay < bottom and top < by < bottom]
    if not selected:
        return None
    array = np.asarray(selected)
    min_x, max_x = min(array[:,0].min(), array[:,2].min()), max(array[:,0].max(), array[:,2].max())
    min_y, max_y = min(array[:,1].min(), array[:,3].min()), max(array[:,1].max(), array[:,3].max())
    if max_x-min_x < .3 or max_y-min_y < .3:
        return None
    mask = np.zeros((100,160), np.uint8)
    for ax, ay, bx, by in selected:
        start = (round((ax-min_x)/(max_x-min_x)*139)+10, round((ay-min_y)/(max_y-min_y)*79)+10)
        end = (round((bx-min_x)/(max_x-min_x)*139)+10, round((by-min_y)/(max_y-min_y)*79)+10)
        cv2.line(mask, start, end, 255, 2, cv2.LINE_AA)
    return mask


def word_distance(first, second):
    a, b = (first > 80).astype("uint8"), (second > 80).astype("uint8")
    if not a.any() or not b.any():
        return float("inf")
    da = cv2.distanceTransform(1-a, cv2.DIST_L2, 3)
    db = cv2.distanceTransform(1-b, cv2.DIST_L2, 3)
    return float((da[b > 0].mean() + db[a > 0].mean()) / 2)


def legend_hex_profile(legend_bytes):
    """Read the seven draft reference words from the known supplied legend."""
    if fitz is None:
        return None, "PyMuPDF is not installed; vector-based instrument matching is unavailable."
    if hashlib.sha256(legend_bytes).hexdigest() != KNOWN_LEGEND_SHA256:
        return None, ("This legend has no tested instrument profile. Shapes can be suggested, "
                      "but names cannot be counted automatically for this legend.")
    try:
        with fitz.open(stream=legend_bytes, filetype="pdf") as document:
            if len(document) < 2:
                return None, "The selected legend does not contain the expected second page."
            page = document[1]
            lines = vector_segments(page)
            outlines = vector_hexagons(lines)
            profile = {}
            for name, y in HEX_REFERENCE_ROWS:
                nearby = [b for b in outlines if abs((b[0]+b[2])/2 - 636.7) < 2]
                if not nearby:
                    raise ValueError("legend reference outlines could not be found")
                box = min(nearby, key=lambda b: abs((b[1]+b[3])/2-y))
                if abs((box[1]+box[3])/2-y) > 2:
                    raise ValueError(f"reference outline missing for {name}")
                upper = vector_word_mask(lines, box)
                lower = vector_word_mask(lines, box, lower=True)
                if upper is None or (name in ("RTD Input", "THERMISTOR ON CANNED PUMP") and lower is None):
                    raise ValueError(f"reference lettering missing for {name}")
                profile[name] = (upper, lower)
            return profile, ""
    except Exception as error:
        return None, f"Could not read the instrument references from the legend: {error}"


def classify_hexagon(lines, box, profile):
    """Suggest one legend name only when lettering passes conservative checks."""
    if not profile:
        return None, None
    word = vector_word_mask(lines, box)
    if word is None:
        return None, None
    scores = sorted((word_distance(word, upper), name) for name, (upper, _) in profile.items())
    distance, name = scores[0]
    separation = scores[1][0] - distance if len(scores) > 1 else 0
    if name == "RTD Input":
        max_distance, min_separation = 3.8, 2.0
    elif name == "THERMISTOR ON CANNED PUMP":
        max_distance, min_separation = 5.2, 1.0
    else:
        max_distance, min_separation = 1.5, 2.0
    if distance > max_distance or separation < min_separation:
        return None, None
    if name in ("RTD Input", "THERMISTOR ON CANNED PUMP"):
        lower = vector_word_mask(lines, box, lower=True)
        if lower is None or word_distance(lower, profile[name][1]) > 2.0:
            return None, None
    # This is a relative shape measure, not an accuracy probability.
    return name, 1.0 / (1.0 + distance)


def legend_page_signature(page, rotation=0):
    """Compare the visible page at a consistent size across PDF re-exports."""
    scale=2000/max(page.rect.width,page.rect.height)
    matrix=fitz.Matrix(scale,scale).prerotate(rotation)
    pix=page.get_pixmap(matrix=matrix,colorspace=fitz.csGRAY,annots=False)
    gray=np.frombuffer(pix.samples,np.uint8).reshape(pix.height,pix.width)
    thumbnail=cv2.resize(255-gray,(480,336),interpolation=cv2.INTER_AREA)
    return cv2.GaussianBlur(thumbnail,(5,5),.9)


def profile_for_legend(legend_bytes, fallback, reference_page):
    digest=hashlib.sha256(legend_bytes).hexdigest()
    if digest in KNOWN_LEGENDS:
        return fallback
    with fitz.open(stream=legend_bytes,filetype="pdf") as doc:
        if doc.needs_pass:
            raise ValueError("The legend PDF is password protected. Upload an unlocked copy.")
        for page in doc:
            if page.rect.is_empty:
                continue
            orientation=(0,180) if page.rect.width>=page.rect.height else (90,270)
            for angle in orientation:
                candidate=legend_page_signature(page,angle)
                similarity=cv2.matchTemplate(candidate,reference_page,cv2.TM_CCOEFF_NORMED)[0,0]
                if similarity>=.975:
                    # A similar title block alone is insufficient. Check the
                    # bands containing the actual component symbols and labels.
                    sections=((32,16,117,290),(123,16,214,274),(220,16,311,290),(320,16,431,158))
                    scores=[cv2.matchTemplate(candidate[y0:y1,x0:x1],reference_page[y0:y1,x0:x1],
                                              cv2.TM_CCOEFF_NORMED)[0,0]
                            for x0,y0,x1,y1 in sections]
                    if min(scores)>=.95:
                        return fallback
    raise ValueError("This detector is trained for the supplied P&ID legend. "
                     "Upload that legend or a re-export with the same symbol page.")


@dataclass(frozen=True)
class SymbolCrop:
    pixels: np.ndarray
    origin: tuple[int,int]
    scale: float

    def page_box(self, x0, y0, x1, y1):
        x,y=self.origin
        return tuple(float(v)/self.scale for v in (x+x0,y+y0,x+x1,y+y1))


def raster_symbol_crop(renderer, box, padding=2.6):
    clip=fitz.Rect(box[0]-padding,box[1]-padding,box[2]+padding,box[3]+padding)
    scale=min(8.0,410/max(clip.width,clip.height))
    pix=renderer.get_pixmap(matrix=fitz.Matrix(scale,scale),clip=clip,
                            colorspace=fitz.csGRAY,alpha=False)
    gray=np.frombuffer(pix.samples,np.uint8).reshape(pix.height,pix.width)
    return SymbolCrop(gray,(pix.x,pix.y),scale)


def has_raster_body(crop, box, code):
    """A reducer needs taper walls, and a diaphragm valve needs an enclosed body."""
    if not crop.pixels.size:
        return False
    mask=(crop.pixels<229).astype(np.uint8)*255
    x=(box[0]+box[2])/2*crop.scale-crop.origin[0]
    y=(box[1]+box[3])/2*crop.scale-crop.origin[1]
    width=(box[2]-box[0])*crop.scale
    height=(box[3]-box[1])*crop.scale
    if code=="023":
        # Ignore thin gray antialiasing only after preserving continuous
        # horizontal and vertical pipe strokes.
        mask=(crop.pixels<241).astype(np.uint8)
        extent=max(6,round(1.25*crop.scale))
        horizontal=cv2.morphologyEx(mask,cv2.MORPH_OPEN,np.ones((1,extent),np.uint8))
        vertical_ink=cv2.morphologyEx(mask,cv2.MORPH_OPEN,np.ones((extent,1),np.uint8))
        for vertical in (False,True):
            line=vertical_ink.T if vertical else horizontal
            axis,cross,span=(y,x,height) if vertical else (x,y,width)
            lo,hi=round(axis-.60*span),round(axis+.60*span)
            buffer=round(2.1*crop.scale)
            if lo<3 or hi>=line.shape[1]-3:
                continue
            rows=line[max(0,round(cross-.95*crop.scale)):round(cross+.95*crop.scale)+1]
            before=rows[:,max(0,lo-buffer):lo]
            after=rows[:,hi:min(line.shape[1],hi+buffer)]
            if before.size and after.size and np.any((before.mean(axis=1)>=.47)&(after.mean(axis=1)>=.47)):
                break
        else:
            return False
        edges=cv2.Canny(mask*255,25,100)
        lines=cv2.HoughLinesP(edges,1,np.pi/180,max(4,round(crop.scale*.58)),
                             minLineLength=max(6,round(crop.scale*1.2)),maxLineGap=4)
        if lines is None:
            return False
        sides=set()
        for row in lines[:,0,:]:
            a,b,c,d=map(int,row)
            if vertical:
                a,b,c,d=b,a,d,c
            if c<a:
                a,b,c,d=c,d,a,b
            length,rise=c-a,d-b
            if length<max(crop.scale*1.1,.20*span) or not .09*length<=abs(rise)<=.75*length:
                continue
            if abs((a+c)/2-axis)>.61*span or abs((b+d)/2-cross)<.5*crop.scale:
                continue
            sides.add((b+d>=2*cross,rise>0))
        if any((True,direction) in sides and (False,not direction) in sides
               for direction in (False,True)):
            return True
        # Faint scans can blur the taper edges but still enclose its interior.
        closed=cv2.morphologyEx(mask,cv2.MORPH_CLOSE,np.ones((3,3),np.uint8))
        _,_,regions,centroids=cv2.connectedComponentsWithStats(1-closed,connectivity=4)
        for (left,top,w,h,area),(cx,cy) in zip(regions[1:],centroids[1:]):
            enclosed=left>0 and top>0 and left+w<closed.shape[1] and top+h<closed.shape[0]
            if enclosed and .30*width*height<=area<=.84*width*height and abs(cx-x)<.36*width and abs(cy-y)<.36*height:
                return True
        return False

    joined=cv2.morphologyEx(mask,cv2.MORPH_CLOSE,np.ones((3,3),np.uint8))
    inverse=cv2.bitwise_not(joined)
    _,_,regions,centroids=cv2.connectedComponentsWithStats(inverse,connectivity=4)
    holes=0
    for bounds,(cx,cy) in zip(regions[1:],centroids[1:]):
        left,top,w,h,area=map(int,bounds)
        if (left<=0 or top<=0 or left+w>=joined.shape[1] or top+h>=joined.shape[0]
                or area<.45*crop.scale**2 or area>.47*width*height):
            continue
        if abs(cx-x)<.58*width and abs(cy-y)<.58*height:
            holes+=1
    return holes>=2


def raster_instrument_bubble(crop, box):
    """Read one or two center dividers when the circle can be located."""
    if not crop.pixels.size:
        return None
    x=(box[0]+box[2])/2*crop.scale-crop.origin[0]
    y=(box[1]+box[3])/2*crop.scale-crop.origin[1]
    base=min(box[2]-box[0],box[3]-box[1])*crop.scale/2
    if base<10:
        return None
    circles=cv2.HoughCircles(cv2.GaussianBlur(crop.pixels,(5,5),1.0),cv2.HOUGH_GRADIENT,1,base,
                             param1=65,param2=25,minRadius=round(base*.68),maxRadius=round(base*1.28))
    if circles is None:
        return None
    matches=[(cx,cy,r) for cx,cy,r in circles[0]
             if abs(cx-x)<base*.34 and abs(cy-y)<base*.34]
    if not matches:
        return None
    cx,cy,r=min(matches,key=lambda t:(t[0]-x)**2+(t[1]-y)**2)
    left,right=round(cx-.65*r),round(cx+.65*r)
    top,bottom=max(0,round(cy-r*.28)),min(crop.pixels.shape[0],round(cy+r*.28)+1)
    stripe=crop.pixels[top:bottom,max(0,left):right]
    if stripe.ndim!=2 or not stripe.size:
        return None
    runs=np.flatnonzero(np.mean(stripe<223,axis=1)>=.72)
    if not len(runs):
        return "063",crop.page_box(cx-r,cy-r,cx+r,cy+r)
    sections=np.split(runs,np.flatnonzero(np.diff(runs)>1)+1)
    if len(sections)>=2 and sections[-1].mean()-sections[0].mean()>=.42*crop.scale:
        return "065",crop.page_box(cx-r,cy-r,cx+r,cy+r)
    return "064",crop.page_box(cx-r,cy-r,cx+r,cy+r)


def vector_valves(segments):
    lines=[((ax,ay),(bx,by)) for ax,ay,bx,by in segments
           if abs(bx-ax)+abs(by-ay)>=.7]

    def horizontal(points):
        # Connect the corners of two intersecting diagonals with end strokes.
        bucket=defaultdict(list)
        vertical=defaultdict(list)
        for start,end in points:
            (ax,ay),(bx,by)=sorted((start,end))
            dx,dy=bx-ax,by-ay
            if dx<.21 and abs(dy)>1.6:
                vertical[round((ax+bx)/2*4)].append((min(ay,by),max(ay,by)))
            if not (1.35<=dx<=23 and .75<=abs(dy)<=15 and .25<abs(dy)/dx<1.25):
                continue
            cx,cy=(ax+bx)/2,(ay+by)/2
            bucket[(round(cx*3),round(cy*3))].append((ax,ay,bx,by))
        valves=[]
        for members in bucket.values():
            for a in members:
                ax,ay,bx,by=a
                if by<=ay:
                    continue
                center=(round((ax+bx)*1.5),round((ay+by)*1.5))
                for ix in range(-1,2):
                    for iy in range(-1,2):
                        for cx,cy,dx,dy in bucket.get((center[0]+ix,center[1]+iy),()):
                            if cy<=dy or max(abs(ax-cx),abs(bx-dx),abs(ay-dy),abs(by-cy))>.40:
                                continue
                            l,r=(ax+cx)/2,(bx+dx)/2
                            t,b=(ay+dy)/2,(by+cy)/2
                            def closed(x):
                                return any(abs(u-t)<.55 and abs(v-b)<.55
                                           for k in range(round(x*4)-2,round(x*4)+3)
                                           for u,v in vertical.get(k,()))
                            if closed(l) and closed(r):
                                valves.append((l,t,r,b))
        return valves

    # Horizontal and vertical body axes use the same geometric rules.
    out=horizontal(lines)
    out.extend((y0,x0,y1,x1) for x0,y0,x1,y1 in horizontal(
        [((a[1],a[0]),(b[1],b[0])) for a,b in lines]))
    unique=[]
    for box in out:
        x0,y0,x1,y1=box
        if not any(math.hypot((x0+x1-a-c)/2,(y0+y1-b-d)/2)<.8 for a,b,c,d in unique):
            unique.append(box)
    return sorted(unique,key=lambda a:(a[1]+a[3],a[0]+a[2]))


def complete_cubic_ring(items):
    curves=[item for item in items if item[0]=="c"]
    if len(curves)<4:
        return False
    remaining=curves[:]
    while remaining:
        first=remaining.pop()
        start=first[1]
        end=first[-1]
        count=1
        while remaining:
            next_index=next((i for i,c in enumerate(remaining) if abs(c[1]-end)<.35),None)
            if next_index is None:
                break
            end=remaining.pop(next_index)[-1]
            count+=1
        if count>=4 and abs(end-start)<.35:
            return True
    return False


def vector_instruments(page, paths):
    rings=[]
    flat=defaultdict(list)
    upright=defaultdict(list)
    rotation=page.rotation_matrix
    for item in paths:
        rect=item["rect"]*rotation
        w,h=rect.width,rect.height
        if 4.5<=w<=23 and abs(h/w-1)<.075 and complete_cubic_ring(item["items"]):
            rings.append(tuple(rect))
        for el in item["items"]:
            if el[0]=="l":
                pairs=[(el[1],el[2])]
            elif el[0]=="qu":
                q=el[1]
                points=(q.ul,q.ur,q.lr,q.ll)
                pairs=zip(points,points[1:]+points[:1])
            elif el[0]=="re":
                r=el[1]
                points=(r.tl,r.tr,r.br,r.bl)
                pairs=zip(points,points[1:]+points[:1])
            else:
                continue
            for a,b in pairs:
                a,b=a*rotation,b*rotation
                if 2.5<abs(b.x-a.x)<28 and abs(b.y-a.y)<.18:
                    flat[round((b.y+a.y)/2*4)].append((min(a.x,b.x),max(a.x,b.x),(a.y+b.y)/2))
                if 2.5<abs(b.y-a.y)<28 and abs(b.x-a.x)<.18:
                    upright[round((b.x+a.x)/2*4)].append((min(a.y,b.y),max(a.y,b.y),(a.x+b.x)/2))

    def segments(dictionary, axis, low, high, tol=.85):
        return [t for k in range(round((axis-tol)*4),round((axis+tol)*4)+1)
                for a,b,t in dictionary.get(k,()) if abs(t-axis)<=tol
                and abs(a-low)<tol and abs(b-high)<tol]

    out=[]
    for x0,y0,x1,y1 in rings:
        cx,cy=(x0+x1)/2,(y0+y1)/2
        if any(math.hypot(cx-(a+c)/2,cy-(b+d)/2)<.8 for _,(a,b,c,d) in out):
            continue
        if x1-x0<9.8:
            def flanges(dictionary, low, high, cross, radius):
                return sorted({round(t,1)
                    for k in range(round(low*4),round(high*4)+1)
                    for a,b,t in dictionary.get(k,())
                    if abs((a+b)/2-cross)<.85 and abs((b-a)/2-radius)<1.15})
            r=(x1-x0)/2
            left=flanges(upright,x0-4.8,x0-.7,cy,r)
            right=flanges(upright,x1+.7,x1+4.8,cy,r)
            top=flanges(flat,y0-4.8,y0-.7,cx,r)
            bottom=flanges(flat,y1+.7,y1+4.8,cx,r)
            if left and right and len(left)+len(right)>=3:
                out.append(("033",(min(left),y0,max(right),y1)))
            elif top and bottom and len(top)+len(bottom)>=3:
                out.append(("033",(x0,min(top),x1,max(bottom))))
            continue
        if (segments(flat,y0,x0,x1) and segments(flat,y1,x0,x1)
                and segments(upright,x0,y0,y1) and segments(upright,x1,y0,y1)):
            cls="066"
        else:
            middle=sorted(set(round(t,1) for t in segments(flat,cy,x0,x1,tol=1.3)))
            if len(middle)>1 and middle[-1]-middle[0]>.55:
                cls="065"
            elif middle:
                cls="064"
            else:
                cls="063"
        out.append((cls,(x0,y0,x1,y1)))
    return out


@dataclass(frozen=True)
class AxisLines:
    pipes: dict
    bars: dict


def axis_lines(segments, vertical=False):
    pipes, bars = defaultdict(list), defaultdict(list)
    for ax, ay, bx, by in segments:
        if vertical:
            ax, ay, bx, by = ay, ax, by, bx
        if abs(by-ay) < .20 and abs(bx-ax) >= 1.1:
            level = (ay+by)/2
            pipes[round(level*4)].append((min(ax,bx),max(ax,bx),level))
        if abs(bx-ax) < .20 and abs(by-ay) >= 1.1:
            level = (ax+bx)/2
            bars[round(level*4)].append((min(ay,by),max(ay,by),level))
    return AxisLines(pipes,bars)


def near_axis(lines, level, tolerance=.34):
    return [row for key in range(round((level-tolerance)*4),round((level+tolerance)*4)+1)
            for row in lines.get(key,()) if abs(row[2]-level)<=tolerance]


def exact_segment(lines, level, start, stop, tolerance=.42):
    return any(abs(a-start)<=tolerance and abs(b-stop)<=tolerance
               for a,b,_ in near_axis(lines,level,tolerance))


def pipe_reaches(axes, edge, level, direction, tolerance=.43):
    """The pipe is centered on the edge and approaches it from outside."""
    for low,high,_ in near_axis(axes.pipes,level,tolerance):
        inner,outer=(low,high) if direction>0 else (high,low)
        if abs(inner-edge)<=tolerance and (outer-edge)*direction>=1.5:
            return True
    return False


def joined_pipe(axes, edge, level, direction, body_half_width):
    if pipe_reaches(axes,edge,level,direction):
        return True
    # A flanged valve can have a small gap between its body and pipe.
    for space in (.85,1.25,1.65):
        bar = edge+direction*space
        if (exact_segment(axes.bars,bar,level-body_half_width,level+body_half_width,.48)
                and pipe_reaches(axes,bar,level,direction)):
            return True
    return False


def has_valve_piping(box, axes):
    x0,y0,x1,y1=box
    if y1-y0>x1-x0:
        x0,y0,x1,y1=y0,x0,y1,x1
    cross=(y0+y1)/2
    return any(joined_pipe(axes,edge,cross,direction,(y1-y0)/2)
               for edge,direction in ((x0,-1),(x1,1)))


def has_additional_valve_stem(box, segments):
    """Separate a plain body from one with an unexplained stem or branch."""
    x0,y0,x1,y1=box
    vertical=y1-y0>x1-x0
    x,y=(x0+x1)/2,(y0+y1)/2
    half_width=min(x1-x0,y1-y0)/2
    for ax,ay,bx,by in segments:
        if math.hypot(bx-x,by-y)<math.hypot(ax-x,ay-y):
            ax,ay,bx,by=bx,by,ax,ay
        if math.hypot(ax-x,ay-y)>.42:
            continue
        along,cross=(by-y,bx-x) if vertical else (bx-x,by-y)
        if half_width+.75<abs(cross) and abs(along)<=.66*abs(cross):
            return True
    return False


def actuator_arcs(page, paths):
    """Find open two-part domes and retain their straight baseline endpoints."""
    arcs=[]
    rotation=page.rotation_matrix
    for path in paths:
        elements=path["items"]
        if len(elements)!=2 or any(el[0]!="c" for el in elements):
            continue
        points=[tuple(p*rotation) for el in elements for p in el[1:]]
        if math.dist(points[3],points[4])>.25:
            continue
        if not 2.8<=math.dist(points[0],points[-1])<=23:
            continue
        arcs.append((points[0],points[3],points[-1]))
    return arcs


def classify_valve_outline(box, axes, arcs):
    """Classify a complete body with a connected actuator when its geometry agrees."""
    x0,y0,x1,y1=box
    vertical=y1-y0>x1-x0
    start,end,low,high=(y0,y1,x0,x1) if vertical else (x0,x1,y0,y1)
    length,half_width=end-start,(high-low)/2
    u,v=(start+end)/2,(low+high)/2
    stems=near_axis(axes.bars,u,.36)
    for first,apex,last in arcs:
        if vertical:
            first,apex,last=(first[::-1],apex[::-1],last[::-1])
        (a,b),(tip_x,tip_y),(c,d)=first,apex,last
        if abs(b-d)>.33 or abs((a+c)/2-u)>.50 or abs(tip_x-u)>.50:
            continue
        width=abs(c-a)
        base=(b+d)/2
        offset,depth=abs(base-v),abs(tip_y-base)
        if (base-v)*(tip_y-base)<=0 or not .18*width<=depth<=.66*width:
            continue
        if abs(base-(v-half_width))<.52 or abs(base-(v+half_width))<.52:
            if abs(width-length)<.8 and abs(depth-half_width)<half_width:
                return "007", box
        if not .57*length<=width<=1.48*length or not half_width+.8<=offset<=18:
            continue
        if not exact_segment(axes.pipes,base,min(a,c),max(a,c),.58):
            continue
        if any(abs(lo-min(v,base))<.40 and abs(hi-max(v,base))<.58 for lo,hi,_ in stems):
            points=[(start,low),(end,high),first,apex,last]
            return "049", points_box([p[::-1] for p in points] if vertical else points)

    # The on-off ball valve has a divided actuator box joined by a stem.
    for low_stem,high_stem,_ in stems:
        if abs(high_stem-v)<.38:
            base=low_stem
        elif abs(low_stem-v)<.38:
            base=high_stem
        else:
            continue
        if not half_width+.55<=abs(base-v)<=16:
            continue
        direction=1 if base>v else -1
        for a,b,base_level in near_axis(axes.pipes,base,.42):
            if abs((a+b)/2-u)>.50 or not .53*length<=b-a<=1.25*length:
                continue
            for lo,hi,_ in near_axis(axes.bars,a,.38):
                top=hi if direction>0 else lo
                inner=lo if direction>0 else hi
                if abs(inner-base_level)>.42 or not 1.5<=abs(top-base_level)<=7:
                    continue
                if (exact_segment(axes.bars,b,min(top,base_level),max(top,base_level))
                        and exact_segment(axes.pipes,top,a,b)
                        and exact_segment(axes.pipes,(base_level+top)/2,a,b,.50)):
                    points=[(start,low),(end,high),(a,base),(b,top)]
                    return "051", points_box([p[::-1] for p in points] if vertical else points)

    return None


def inline_marks(segments, axes, vertical):
    """Locate connected check-valve and flange outlines on one pipe axis."""
    def display(a,b,c,d):
        return (b,a,d,c) if vertical else (a,b,c,d)

    checks=[]
    for ax,ay,bx,by in segments:
        if vertical:
            ax,ay,bx,by=ay,ax,by,bx
        if bx<ax:
            ax,ay,bx,by=bx,by,ax,ay
        width,height=bx-ax,abs(by-ay)
        if not (3.0<=width<=16 and 2.2<=height<=10.5 and .26<=height/width<=.98):
            continue
        low,high=sorted((ay,by))
        if not (exact_segment(axes.bars,ax,low,high,.29)
                and exact_segment(axes.bars,bx,low,high,.29)):
            continue
        level=(low+high)/2
        if pipe_reaches(axes,ax,level,-1) and pipe_reaches(axes,bx,level,1):
            checks.append(display(ax,low,bx,high))

    flanges=[]
    for bars in axes.bars.values():
        for low,high,edge in bars:
            level=(low+high)/2
            if not 2.4<=high-low<=15 or not pipe_reaches(axes,edge,level,-1):
                continue
            for neighbor in near_axis(axes.bars,edge+1.40,.79):
                other_low,other_high,other_edge=neighbor
                if (abs(other_low-low)<.34 and abs(other_high-high)<.34
                        and pipe_reaches(axes,other_edge,level,1)):
                    flanges.append(display(edge,low,other_edge,high))
    return checks,flanges


def vector_breathers(axes):
    """Find the square housing and the flanged lower chamber from the legend."""
    found=[]
    for pipes in axes.pipes.values():
        for left,right,bottom in pipes:
            width=right-left
            if not 4.8<=width<=17:
                continue
            mid=(left+right)/2
            top=bottom-width
            if not (exact_segment(axes.pipes,top,left,right,.52)
                    and exact_segment(axes.bars,left,top,bottom,.52)
                    and exact_segment(axes.bars,right,top,bottom,.52)):
                continue
            for a,b,ledge in near_axis(axes.pipes,bottom+.16*width,.42):
                if abs(a-left)>.43 or abs(b-right)>.43 or ledge<=bottom+.38:
                    continue
                for low,high,edge in near_axis(axes.bars,mid-width*.28,.43):
                    if abs(low-ledge)>.32 or abs(high-ledge-width*.9)>.76:
                        continue
                    if not exact_segment(axes.bars,2*mid-edge,low,high,.43):
                        continue
                    if not exact_segment(axes.pipes,high,left,right,.45):
                        continue
                    if not any(abs(lo-high)<2.2 and hi-lo>=2.1
                               for lo,hi,_ in near_axis(axes.bars,mid,.46)):
                        continue
                    found.append((left,top,right,high))
    return found


def has_pump_outline(box, axes, lines, paths, page):
    """Identify a round equipment body with an inlet, outlet and pedestal."""
    x0,y0,x1,y1=box
    x,y=(x0+x1)/2,(y0+y1)/2
    radius=(x1-x0)/2
    if not 4.6<=radius<=11:
        return False
    center_inlet=any(abs(line_end-x)<.31 and line_start<x0-1.4
                     for line_start,line_end,_ in near_axis(axes.pipes,y))
    side_ports=pipe_reaches(axes,x0,y,-1,.72) and pipe_reaches(axes,x1,y,1,.72)
    if not (center_inlet or side_ports):
        return False
    pedestal=y+1.2*radius
    if not exact_segment(axes.pipes,pedestal,x0,x1,.60):
        return False
    supports=set()
    for a,b,c,d in lines:
        if abs(c-a)<.65 or abs(d-b)<1.4:
            continue
        for edge in (x0,x1):
            if ((abs(a-edge)<.46 and abs(b-pedestal)<.49 and abs(d-y-.66*radius)<.85
                 and abs(c-x)<.87*radius)
                or (abs(c-edge)<.46 and abs(d-pedestal)<.49 and abs(b-y-.66*radius)<.85
                    and abs(a-x)<.87*radius)):
                supports.add(edge)
    if len(supports)!=2:
        return False
    if side_ports:
        return True
    if not any(
            abs(hi-y)<.45 and lo<y0-.5 for lo,hi,_ in near_axis(axes.bars,x1)):
        return False
    rotation=page.rotation_matrix
    for path in paths:
        r=path["rect"]*rotation
        if (r.width<radius and .46*radius<=r.height<=radius
                and math.dist(((r.x0+r.x1)/2,(r.y0+r.y1)/2),(x,y))<.55
                and sum(item[0]=="c" for item in path["items"])>=3):
            return True
    return False


def points_box(points):
    xs, ys = zip(*points)
    return min(xs), min(ys), max(xs), max(ys)


def angled_manual_valves(lines):
    """Match an angled bow tie in pipe coordinates before returning its page box."""
    factor = math.sqrt(.5)
    rotated = [((a+b)*factor, (b-a)*factor, (c+d)*factor, (d-c)*factor)
               for a, b, c, d in lines]
    axes = {vertical: axis_lines(rotated, vertical) for vertical in (False, True)}
    for box in vector_valves(rotated):
        x0, y0, x1, y1 = box
        vertical = y1-y0 > x1-x0
        if not has_valve_piping(box, axes[vertical]) or has_additional_valve_stem(box, rotated):
            continue
        yield points_box([((x-y)*factor, (x+y)*factor) for x in (x0, x1) for y in (y0, y1)]), (
            -45 if vertical else 45
        )


def y_strainer_outlines(lines, axes):
    """Find the capped diagonal branch between two pipe connections."""
    for vertical, axis in axes.items():
        _, flanges = inline_marks(lines, axis, vertical)
        flange_points = [center(box)[::-1] if vertical else center(box) for box in flanges]
        for first, second in ((line[:2], line[2:]) for line in lines):
            for start, end in ((first, second), (second, first)):
                a, b = start[::-1] if vertical else start
                c, d = end[::-1] if vertical else end
                dx, dy = c-a, d-b
                if not (3.6 <= abs(dx) <= 15 and .82 < abs(dy/dx) < 1.21):
                    continue
                if not any(lo+2 < a < hi-2 for lo, hi, _ in near_axis(axis.pipes, b, .39)):
                    continue
                left = any(2.4 < a-u < 17 and abs(v-b) < .5 for u, v in flange_points)
                right = any(2.4 < u-a < 17 and abs(v-b) < .5 for u, v in flange_points)
                if not (left and right):
                    continue
                for cx, cy, ex, ey in lines:
                    u0, v0, u1, v1 = (cy, cx, ey, ex) if vertical else (cx, cy, ex, ey)
                    ux, uy = u1-u0, v1-v0
                    span = math.hypot(ux, uy)
                    if not 2.7 <= span <= 12 or math.hypot((u0+u1)/2-c, (v0+v1)/2-d) > .5:
                        continue
                    if abs(ux*dx+uy*dy) > .16*span*math.hypot(dx,dy):
                        continue
                    # Exclude the two separate flanges and the drain valve below the cap.
                    body = points_box([start, end, (cx, cy), (ex, ey)])
                    yield body
                    break


def spring_relief_outlines(lines):
    """Find the two perpendicular valve seats and the connected zigzag spring."""
    # Points in half-seat-width units, with the common triangle vertex at (0, 0).
    bottom = (-1, 1.7), (1, 1.7)
    left = ((-1.7,-1), (0,0), (-1.7,1), (-1.7,-1))
    lower = (bottom[0], (0,0), bottom[1])
    spring = ((0,0), (0,-1), (1,-1.4), (-1,-2.2), (1,-2.9), (0,-3.3))
    edges = [edge for chain in (left, lower, spring) for edge in zip(chain, chain[1:])]
    endpoints = [point for line in lines for point in (line[:2], line[2:])]
    buckets = spatial_buckets(endpoints)

    def has_edge(start, end, tolerance):
        return any(math.dist(endpoints[i ^ 1], end) <= tolerance
                   for i in nearby_indices(buckets, endpoints, *start, tolerance))

    found = []
    for a,b,c,d in lines:
        length = math.hypot(c-a,d-b)
        if not 3.1 <= length <= 13 or min(abs(c-a),abs(d-b)) > .22:
            continue
        scale = length/2
        ux, uy = (c-a)/2, (d-b)/2
        for direction in (-1,1):
            for reflection in (-1,1):
                dx,dy=direction*ux,direction*uy
                vx,vy=-reflection*dy,reflection*dx
                x,y=(a+c)/2-1.7*vx,(b+d)/2-1.7*vy

                def at(point):
                    u,v=point
                    return x+u*dx+v*vx,y+u*dy+v*vy

                tolerance=max(.34,.15*scale)
                if all(has_edge(at(p),at(q),tolerance) for p,q in edges):
                    box=points_box([at(p) for chain in (left,lower,spring) for p in chain])
                    if all(math.dist(center(box),center(other))>.85 for other in found):
                        found.append(box)
    return found



def partial_vessel_outlines(lines, axis, page, paths):
    """Locate a domed roof with two descending walls and a horizontal seam."""
    edges = defaultdict(list)

    def add_edge(a, b, top):
        if b[0] < a[0]:
            a, b = b, a
        if b[0] - a[0] > .05:
            key = tuple(round(value, 1) for value in a)
            edges[key].append((b, top))

    for x, y, xx, yy in lines:
        add_edge((x, y), (xx, yy), min(y, yy))

    for path in paths:
        for segment in path["items"]:
            if segment[0] == "c":
                a, b, c, d = [p * page.rotation_matrix for p in segment[1:]]
                if min(a.x, d.x)-.5 <= min(b.x, c.x) and max(b.x, c.x) <= max(a.x, d.x)+.5:
                    add_edge(a, d, min(a.y, b.y, c.y, d.y))

    for group in axis.pipes.values():
        for left, right, seam in group:
            width = right - left
            if not 30 <= width <= 380:
                continue

            ends = []
            for x in (left, right):
                bottoms = (
                    bottom for top, bottom, _ in near_axis(axis.bars, x, .4)
                    if abs(top-seam) < .5 and bottom-top >= .15*width
                )
                ends.append(max(bottoms, default=seam))
            if min(ends) == seam:
                continue

            pending = [(left, seam, seam)]
            visited = set()
            while pending:
                x, y, top = pending.pop()
                key = (round(x, 1), round(y, 1))
                state = (key, round(top, 1))
                if state in visited:
                    continue
                visited.add(state)

                if abs(x-right) < .4 and abs(y-seam) < .4 and seam-top >= .08*width:
                    yield left, top, right, max(ends)
                    break

                for (xx, yy), edge_top in edges.get(key, ()):
                    if xx > right+.4 or yy > seam+.4 or edge_top < seam-.6*width:
                        continue
                    if edge_top >= seam-.05 and y >= seam-.05:
                        continue
                    if xx < left+.4*width and yy > y+.4:
                        continue
                    if x > right-.4*width and yy < y-.4:
                        continue
                    pending.append((xx, yy, min(top, edge_top)))


def vessel_outlines(page, paths, axis, ocr):
    """Find parallel tank walls and connected caps at both ends."""
    rotation=page.rotation_matrix
    curves=[]
    for path in paths:
        for elem in path['items']:
            if elem[0]=='c':
                a,b,c,d=(tuple(p*rotation) for p in elem[1:])
                if math.dist(a,d)>=3 and abs(a[0]-d[0])>=2.5:
                    curves.append((a,b,c,d) if a[0]<d[0] else (d,c,b,a))

    def head(x0,x1,left_y,right_y,direction):
        width=x1-x0
        limit=min(13.0,.13*width)
        y0,y1=sorted((left_y,right_y))
        cap=[curve for curve in curves
             if all(x0-.6<=x<=x1+.6 and y0-width*.52<=y<=y1+width*.52 for x,y in curve)]
        pending=[(((x0,left_y),),(x0,left_y))]
        for count in range(4):
            next_curves=[]
            for points,tail in pending:
                for curve in cap:
                    a,_,_,d=curve
                    connected=(abs(a[0]-x0)<.58 and abs(a[1]-left_y)<limit
                               if count==0 else math.dist(a,tail)<.62)
                    if not connected:
                        continue
                    joined=points+curve
                    if abs(d[0]-x1)<.58 and abs(d[1]-right_y)<limit:
                        ys=[y for _,y in joined]
                        extreme=max(ys) if direction>0 else min(ys)
                        if direction*(extreme-(left_y+right_y)/2)>1.8:
                            return extreme
                    else:
                        next_curves.append((joined,d))
            pending=next_curves
        return None
    walls=sorted((x,top,bottom) for group in axis.bars.values() for top,bottom,x in group
                 if 26<=bottom-top<=350)
    for i,(x0,top,bottom) in enumerate(walls):
        for x1,second_top,second_bottom in walls[i+1:]:
            width=x1-x0
            if width>380:
                break
            if (width<30 or min(bottom-top,second_bottom-second_top)<.49*width
                    or abs(second_top-top)>min(11,.10*width)
                    or abs(second_bottom-bottom)>min(11,.10*width)):
                continue
            flat_top=exact_segment(axis.pipes,top,x0,x1,.65)
            cap_bottom=head(x0,x1,bottom,second_bottom,1)
            if cap_bottom is None:
                flat_bottom=exact_segment(axis.pipes,bottom,x0,x1,.65)
                if flat_top and flat_bottom and ocr is not None and tank_tag_in_box(
                        page, (x0,top,x1,bottom), ocr):
                    yield x0,top,x1,bottom
                continue
            cap_top=top if flat_top else head(x0,x1,top,second_top,-1)
            if cap_top is not None:
                yield x0,cap_top,x1,cap_bottom


def tank_tag_in_box(page, box, ocr):
    x0,y0,x1,y1=box
    h=y1-y0
    region=fitz.Rect(x0+1.5,y0+.14*h,x1-1.5,y1-.14*h)&page.rect
    pix=page.get_pixmap(matrix=fitz.Matrix(5,5),clip=region,colorspace=fitz.csGRAY,alpha=False)
    result,_=ocr(255-pdf_ink(pix,True))
    return any(confidence>=.87 and re.fullmatch(r"T\s*[-–]\s*\d{3,6}[A-Z]?",text.strip().upper())
               for _,text,confidence in result or ())


def flexible_hose_outlines(page, paths):
    """Recognize a continuous wavy hose stroke across its full length."""
    rotation=page.rotation_matrix
    for path in paths:
        elements=path['items']
        if len(elements)<18 or any(e[0]!='l' for e in elements):
            continue
        points=np.array([tuple(e[1]*rotation) for e in elements]+[tuple(elements[-1][2]*rotation)])
        shift=points[-1]-points[0]
        length=np.linalg.norm(shift)
        if not 12<=length<=120:
            continue
        if any(abs(a[2]-b[1])>.35 for a,b in zip(elements,elements[1:])):
            continue
        along=(points-points[0]) @ (shift/length)
        if (np.diff(along)<-.65).sum()>len(elements)*.04:
            continue
        cross=(points-points[0]) @ (np.array([-shift[1],shift[0]])/length)
        peak=np.ptp(cross)
        if not 1.25<=peak<=min(17,length*.50):
            continue
        # Count comparable alternating waves rather than irregular zigzags or letters.
        bands=np.sign(cross-(cross.max()+cross.min())/2)[np.abs(cross-cross.mean())>peak*.22]
        if (np.diff(bands)!=0).sum()>=6:
            yield tuple(path['rect']*rotation)


def filter_regulator_box(item, horizontal):
    """Require the enclosing square, filter box, dome and connected valve body."""
    x,y=item.center
    x0,y0,x1,y1=item.box
    w=x1-x0
    if item.code!='049' or item.vertical or not 4<=w<=17:
        return None
    for bars in horizontal.pipes.values():
        for left,right,base in bars:
            if not (x1+.05<left<x1+.60*w and 0.65*w<right-left<1.35*w
                    and y+.20*w<base<y+.50*w):
                continue
            top=2*y-base
            if not (exact_segment(horizontal.pipes,top,left,right,.45)
                    and exact_segment(horizontal.bars,left,top,base,.45)
                    and exact_segment(horizontal.bars,right,top,base,.45)):
                continue
            for bottom in near_axis(horizontal.pipes,base+.27*w,.60):
                start,stop,level=bottom
                if not (x0-.43*w<=start<=x0+.18*w and right-.15*w<=stop<=right+.42*w):
                    continue
                for cap in near_axis(horizontal.pipes,level-2.4*w,.95):
                    if (abs(cap[0]-start)<.5 and abs(cap[1]-stop)<.5
                            and exact_segment(horizontal.bars,start,cap[2],level,.5)
                            and exact_segment(horizontal.bars,stop,cap[2],level,.5)):
                        return start,cap[2],stop,level
    return None


def tagged_breather_outlines(page, paths, axis, letters, ocr):
    """Locate a vent housing with a separately labeled flame arrester below it."""
    rotation=page.rotation_matrix
    chambers=[]
    for path in paths:
        if len(path['items'])!=1 or path['items'][0][0] not in ('re','qu'):
            continue
        left,top,right,bottom=tuple(path['rect']*rotation)
        width=right-left
        if 4.8<=width<=18 and .49*width<=bottom-top<=.86*width:
            chambers.append((left,top,right,bottom))
    for left,top,right,end in chambers:
        w=right-left
        x=(left+right)/2
        for a,b,base in near_axis(axis.pipes,top-.09*w,.42):
            if abs(a-left)>.5 or abs(b-right)>.5:
                continue
            neck_top=base-.70*w
            lid=neck_top-.09*w
            roof=lid-.98*w
            if not all((exact_segment(axis.pipes,lid,left,right,.48),
                        exact_segment(axis.pipes,roof,left,right,.48),
                        exact_segment(axis.bars,left,roof,lid,.48),
                        exact_segment(axis.bars,right,roof,lid,.48),
                        exact_segment(axis.bars,x-.26*w,neck_top,base,.48),
                        exact_segment(axis.bars,x+.26*w,neck_top,base,.48))):
                continue
            label_area=fitz.Rect(right+.05*w,top-.20*w,right+1.12*w,top+.48*w)
            if not read_short_tag(letters,label_area,ocr,{'FA'},minimum=.89):
                continue
            yield 'BREATHER',(left,roof,right,base)
            yield '038',(left,top,right,end)
            break


def read_short_tag(letters, area, ocr, allowed, *, minimum=.84):
    if not letters or ocr is None:
        return ''
    image=render_cad_letters(letters,fitz.Rect(area))
    if np.count_nonzero(image<200)<15:
        return ''
    rows,_=ocr(image,use_det=False,use_cls=False)
    if rows and rows[0][1]>=minimum:
        tag=rows[0][0].strip().upper()
        if tag in allowed:
            return tag
    return ''


LOCAL_INSTRUMENT_TAGS={
    'PG':'PRESSURE_GAUGE','TG':'TEMPERATURE_GAUGE','LT':'LEVEL_TRANSMITTER',
    'LS':'LEVEL_SWITCH','FS':'062','FE':'FLOW_ELEMENT','FT':'FLOW_METER',
    'PT':'PRESSURE_TRANSMITTER','TT':'TEMPERATURE_TRANSMITTER',
}


def local_instrument_tag(box, letters, ocr, allowed):
    x0,y0,x1,y1=box
    w,h=x1-x0,y1-y0
    return read_short_tag(letters,(x0+.15*w,y0+.06*h,x1-.15*w,y0+.475*h),ocr,allowed)


def crossed_level_switch(box, lines, letters, ocr):
    """Find the crossed circle with its LS tag printed above the symbol."""
    x,y=center(box)
    r=(box[2]-box[0])/2
    slopes=set()
    for a,b,c,d in lines:
        if (abs(a-c)>2 and abs(b-d)>2 and math.dist(((a+c)/2,(b+d)/2),(x,y))<.54
                and abs(math.hypot(a-x,b-y)-r)<.5 and abs(math.hypot(c-x,d-y)-r)<.5):
            slopes.add((a-c)*(b-d)>0)
    if len(slopes)!=2:
        return False
    return bool(read_short_tag(letters,(x+.10*r,y-3*r,x+2*r,y-1.92*r),ocr,{"LS"}))


def linked_pcv_tag(box, lines, tagged):
    """Require a leader from the valve center to a bubble bearing the PCV tag."""
    x,y=center(box)
    for tag_box in tagged:
        tx,ty=center(tag_box)
        radius=(tag_box[2]-tag_box[0])/2
        if not 7<=math.hypot(x-tx,y-ty)<=39:
            continue
        for a,b,c,d in lines:
            if math.hypot(x-c,y-d)<math.hypot(x-a,y-b):
                a,b,c,d=c,d,a,b
            if math.hypot(x-a,y-b)<.55 and abs(math.hypot(c-tx,d-ty)-radius)<1.2:
                return tag_box
    return None


def flow_meter_connections(box, axes):
    """Check for the two process-line connections shown in the meter legend."""
    x0,y0,x1,y1=box
    level=(y0+y1)/2
    return pipe_reaches(axes,x0,level,-1,.68) and pipe_reaches(axes,x1,level,1,.68)


def vector_reducers(lines, with_orientation=False):
    def horizontal(segments):
        uprights=defaultdict(list)
        pipes=defaultdict(list)
        tapers=[]
        for ax,ay,bx,by in segments:
            if bx<ax:
                ax,ay,bx,by=bx,by,ax,ay
            dx,dy=bx-ax,by-ay
            if dx<.20 and 1.1<abs(dy)<14:
                uprights[round((ax+bx)*2)].append(((ax+bx)/2,min(ay,by),max(ay,by)))
            if abs(dy)<.17 and dx>1.25:
                pipes[round((ay+by)*2)].append((ax,bx,(ay+by)/2))
            if 1.8<dx<12 and .5<abs(dy)<5.8 and .14<abs(dy)/dx<.60:
                tapers.append((ax,ay,bx,by))
        by_ends=defaultdict(list)
        for a in tapers:
            by_ends[(round(a[0]*3),round(a[2]*3))].append(a)
        results=[]
        for ax,ay,bx,by in tapers:
            dy=by-ay
            ka,kb=round(ax*3),round(bx*3)
            for u in range(ka-1,ka+2):
                for v in range(kb-1,kb+2):
                    for cx,cy,dx2,dy2 in by_ends.get((u,v),()):
                        if cy<=ay or dy2<=by or max(abs(ax-cx),abs(bx-dx2))>.35:
                            continue
                        if (dy2-cy)*dy>=0:
                            continue
                        left,right=(ax+cx)/2,(bx+dx2)/2
                        yl,yr=(ay+cy)/2,(by+dy2)/2
                        wide,narrow=max(cy-ay,dy2-by),min(cy-ay,dy2-by)
                        if abs(yl-yr)>1.1 or not (1.25*narrow<wide<3.7*narrow) or not 3.2<wide<14:
                            continue
                        def edge(x,y0,y1):
                            return any(abs(a-x)<.45 and abs(b-y0)<.50 and abs(c-y1)<.50
                                       for k in range(round(x*4)-2,round(x*4)+3)
                                       for a,b,c in uprights.get(k,()))
                        if not edge(left,ay,cy) or not edge(right,by,dy2):
                            continue
                        def pipe(x,y,left_side):
                            for k in range(round(y*4)-4,round(y*4)+5):
                                for a,b,line_y in pipes.get(k,()):
                                    if abs(line_y-y)>1.15:
                                        continue
                                    if left_side and a<x-1.2 and abs(b-x)<1.0:
                                        return True
                                    if not left_side and b>x+1.2 and abs(a-x)<1.0:
                                        return True
                            return False
                        if pipe(left,yl,True) and pipe(right,yr,False):
                            results.append((left,min(ay,by),right,max(cy,dy2)))
        return results

    out=[((x0,y0,x1,y1),False) for x0,y0,x1,y1 in horizontal(lines)]
    transposed=[(ay,ax,by,bx) for ax,ay,bx,by in lines]
    out.extend(((y0,x0,y1,x1),True) for x0,y0,x1,y1 in horizontal(transposed))
    unique=[]
    for box,vertical in sorted(out):
        x0,y0,x1,y1=box
        if not any(math.hypot((x0+x1-a-c)/2,(y0+y1-b-d)/2)<.9 for (a,b,c,d),_ in unique):
            unique.append((box,vertical))
    return unique if with_orientation else [box for box,_ in unique]


BOWTIE_FAMILIES={"005","007","010","011","014","017","018","043","049","051","052","053","054"}
ROUND_FAMILIES={"055","056","057","058","059","060","061","062","063","064","065","066"}
HEX_FAMILIES={"067","068","069","070","071","072","073","074"}
IMAGE_FAMILIES={"005","006","007","016","019","023","033","049","051"} | ROUND_FAMILIES | HEX_FAMILIES
IMAGE_SHAPE_LOOKALIKES={"006","007","016","019","023"}
ROUND_SPECIFIC={"055","056","057","058","059","060","061","062"}
OTHER_CODE="OTHER"


@dataclass(frozen=True)
class Item:
    code: str
    box: tuple[float,float,float,float]
    page: int
    method: str
    size: str | None = None
    vertical: bool | None = None
    inline: bool = False
    angle: float | None = None
    outline: tuple[float,float,float,float] | None = None

    @property
    def center(self):
        a,b,c,d=self.box
        return ((a+c)/2,(b+d)/2)


def center(box):
    x0,y0,x1,y1=box
    return ((x0+x1)/2,(y0+y1)/2)


def intersection(first,second):
    x0,y0,x1,y1=first
    a0,b0,a1,b1=second
    return max(0,min(x1,a1)-max(x0,a0))*max(0,min(y1,b1)-max(y0,b0))


def known_drawing_zone(page):
    """Find the diagram border and boxed notes area on the supplied sheet layout."""
    words=page.get_text("words")
    if not any(w[4].upper().startswith("KANEKA") for w in words):
        return None
    rotation=page.rotation_matrix
    notes=next((fitz.Rect(w[:4])*rotation for w in words if w[4].upper()=="NOTES"),None)
    if notes is None or notes.x0<page.rect.width*.67 or notes.y0<page.rect.height*.62:
        return None
    return fitz.Rect(notes.x0-17,notes.y0-4,page.rect.x1,page.rect.y1)


def around(box,rows,radius,number):
    x,y=center(box)
    return [r for r in rows if math.hypot(r.center[0]-x,r.center[1]-y)<=radius
            and (number is None or r.code in number)]


@dataclass(frozen=True)
class Proposal:
    code: str
    box: tuple[float,float,float,float]
    page: int
    score: float
    probability: float
    objectness: float

    @property
    def center(self):
        return center(self.box)


def plausible_valve_center(box,proposal):
    x,y=center(box)
    qx,qy=proposal.center
    width,height=box[2]-box[0],box[3]-box[1]
    if proposal.code in {"014","017","018","049","051","052","053","054"}:
        return (proposal.box[0]-1<x<proposal.box[2]+1
                and proposal.box[1]-1<y<proposal.box[3]+1 and math.hypot(qx-x,qy-y)<10)
    return abs(qx-x)<max(1.8,width*.31) and abs(qy-y)<max(1.8,height*.31)


def has_vector_detail(paths):
    strokes=0
    for path in paths:
        if path["type"] not in ("s","fs"):
            continue
        strokes+=sum(item[0] in ("l","c","qu") for item in path["items"])
        if strokes>=8:
            return True
    return False


def inside_drawing(page_rect, title_block, point):
    x,y=point
    return (page_rect.x0+.5<x<page_rect.x1-.5 and page_rect.y0+.5<y<page_rect.y1-.5
            and (title_block is None or not title_block.contains(fitz.Point(point))))


def find_page_items(page, net, classes, hex_profile, on_zoom=None, *, renderer=None, ocr=None):
    title_block=known_drawing_zone(page)
    paths=page.get_drawings()
    vector_page=has_vector_detail(paths)
    if renderer is None:
        renderer=page.get_displaylist(annots=False)
    placed_images=page.get_image_info()
    rotation=page.rotation_matrix
    image_areas=[]
    for info in placed_images:
        rect=fitz.Rect(info["bbox"])*rotation
        if min(rect.width,rect.height)>=32 and (title_block is None or not title_block.contains(rect)):
            image_areas.append(rect)
    scans=scan_scales(page,net,vector_page and not image_areas,on_zoom,renderer=renderer)
    if not vector_page:
        return image_page_items(page,scans,classes,title_block,renderer),True

    items=checked_page_items(page,scans[0],classes,hex_profile,title_block,
                             paths=paths,alternate_rows=scans[1:],ocr=ocr)
    if not image_areas:
        return items,False
    image_items=image_page_items(page,scans,classes,title_block,renderer,image_areas)
    for candidate in image_items:
        if not any(covered_by_vector(candidate,item) for item in items):
            items.append(candidate)
    return items,True


def covered_by_vector(candidate, item):
    if same_symbol(candidate,item):
        return True
    if candidate.code!=item.code or candidate.code not in {"049","051"}:
        return False
    x0,y0,x1,y1=candidate.box
    x,y=item.center
    return (x0-1<=x<=x1+1 and y0-1<=y<=y1+1
            and math.dist(candidate.center,item.center)<=7)


def image_page_items(page, scans, classes, title_block, renderer, regions=()):
    """On scanned pages, require a strong result or agreement across zooms."""
    retained=[]
    items=[]
    page_rect=page.rect
    all_rows=[r for rows in scans for r in rows if inside_drawing(page_rect,title_block,r.center)
              and (not regions or any(rect.contains(fitz.Point(r.center)) for rect in regions))]
    by_class={}
    for row in all_rows:
        by_class.setdefault(row.cls,[]).append(row)
    for row in sorted(all_rows,key=lambda r:r.score,reverse=True):
        code=classes[row.cls][0]
        if code not in IMAGE_FAMILIES or any(same_symbol(row,other) for other in retained):
            continue
        corroborated=any(other.scale!=row.scale and other.probability>=.50
                         and other.score>=.25 and same_symbol(row,other) for other in by_class[row.cls])
        if code in IMAGE_SHAPE_LOOKALIKES:
            verified=corroborated and row.objectness>=.58 and row.probability>=.69 and row.score>=.44
        else:
            strong=row.scale==4.0 and row.objectness>=.62 and row.probability>=.76
            consensus=corroborated and row.objectness>=.49 and row.probability>=.59 and row.score>=.34
            verified=strong or consensus
        if not verified:
            continue
        box=row.box
        method="Neural network"
        if code in {"007","023","064","065"}:
            crop=raster_symbol_crop(renderer,box)
            if code in {"007","023"}:
                if not has_raster_body(crop,box,code):
                    continue
            else:
                result=raster_instrument_bubble(crop,box)
                if result:
                    code,box=result
            method="Neural network and raster shape"
        retained.append(row)
        items.append(Item(code,box,page.number+1,method))
    return items


def checked_page_items(page, rows, classes, hex_profile, title_block=None, *, paths=None, alternate_rows=(), ocr=None):
    page_no=page.number+1
    page_rect=page.rect
    def inside(point):
        return inside_drawing(page_rect,title_block,point)

    def to_proposals(rows):
        return [Proposal(classes[r.cls][0],r.box,r.page,r.score,r.probability,r.objectness)
                for r in rows if inside(r.center)]

    proposals=to_proposals(rows)
    alternate=[to_proposals(rows) for rows in alternate_rows]
    if paths is None:
        paths=page.get_drawings()

    items=[]
    lines=vector_segments(page,paths)
    letters=cad_letter_strokes(page, paths=paths) if ocr is not None else []
    bowties=[box for box in vector_valves(lines) if inside(center(box))]
    axes={vertical:axis_lines(lines,vertical) for vertical in (False,True)}
    arcs=actuator_arcs(page,paths)
    for box in bowties:
        x0,y0,x1,y1=box
        vertical=y1-y0>x1-x0
        connected=has_valve_piping(box,axes[vertical])
        assembly=classify_valve_outline(box,axes[vertical],arcs)
        if assembly and connected:
            code,outline=assembly
            items.append(Item(code,box,page_no,"Connected body and actuator",vertical=vertical,outline=outline))
            continue
        nearby=around(box,proposals,10.0,BOWTIE_FAMILIES)
        manual_vote=any(r.code=="005" and r.score>=.16 and plausible_valve_center(box,r)
                        for r in nearby)
        if not manual_vote and not connected:
            manual_vote=all(any(r.score>=.25 and plausible_valve_center(box,r)
                                for r in around(box,scanned,3.0,{"005"})) for scanned in alternate)
            manual_vote=bool(alternate) and manual_vote
        if not connected and not manual_vote:
            continue
        if has_additional_valve_stem(box,lines):
            items.append(Item(OTHER_CODE,box,page_no,"Valve with unresolved actuator",vertical=vertical))
        else:
            items.append(Item("005",box,page_no,"Connected bow-tie body",vertical=vertical))

    for vertical,axis in axes.items():
        checks,flanges=inline_marks(lines,axis,vertical)
        for box in checks:
            point=center(box)
            if inside(point) and all(math.dist(point,center(body))>.85 for body in bowties):
                items.append(Item("006",box,page_no,"Inline check-valve outline",vertical=vertical))
        for box in flanges:
            if inside(center(box)):
                items.append(Item("019",box,page_no,"Two flange strokes and pipe ends",vertical=vertical))

    for box in vector_breathers(axes[False]):
        if inside(center(box)):
            items.append(Item("016",box,page_no,"Breather housing and lower chamber"))

    for box in vector_hexagons(lines):
        if not inside(center(box)):
            continue
        name,_=classify_hexagon(lines,box,hex_profile)
        if name is None:
            if local_instrument_tag(box,letters,ocr,{"INTLK"}):
                items.append(Item("073",box,page_no,"Hexagon and INTLK tag"))
            continue
        code=next((code for code,full_name in classes if name==full_name),None)
        if code is not None:
            items.append(Item(code,box,page_no,"Legend lettering + outline"))

    pcv_tags=[]
    for code,box in vector_instruments(page,paths):
        if not inside(center(box)):
            continue
        if code=="033":
            items.append(Item(code,box,page_no,"Closed ring + flange marks"))
            continue
        if has_pump_outline(box,axes[False],lines,paths,page):
            items.append(Item("PUMP",box,page_no,"Pump body, pedestal and connected ports"))
            continue
        tag=local_instrument_tag(box,letters,ocr,LOCAL_INSTRUMENT_TAGS.keys() | {"PCV"}) if code=="063" else ""
        if tag=="PCV":
            pcv_tags.append(box)
        elif tag and tag!="FT":
            items.append(Item(LOCAL_INSTRUMENT_TAGS[tag],box,page_no,f"Instrument outline and {tag} tag"))
            continue
        elif code=="063" and crossed_level_switch(box,lines,letters,ocr):
            items.append(Item("LEVEL_SWITCH",box,page_no,"Crossed circle and LS tag"))
            continue
        compatible=around(box,proposals,4.0,ROUND_FAMILIES)
        best=max(compatible,key=lambda r:r.score,default=None)
        if code=="063" and (best is None or best.score<.18):
            checked=[max(around(box,scanned,2.6,ROUND_FAMILIES),
                         key=lambda r:r.score,default=None) for scanned in alternate]
            if tag=="FT" and (not checked or any(r is None or r.score<.26 for r in checked)):
                items.append(Item("FLOW_METER",box,page_no,"Instrument outline and FT tag"))
                continue
            if not checked or any(r is None or r.score<.26 for r in checked):
                continue
            if len({r.code for r in checked})!=1:
                continue
            best=max(checked,key=lambda r:r.score)
        if code=="063" and best.code in ROUND_SPECIFIC and best.score>=.37 and best.probability>=.50:
            items.append(Item(best.code,box,page_no,"Meter candidate",
                              inline=flow_meter_connections(box,axes[False])))
        elif tag=="FT":
            items.append(Item("FLOW_METER",box,page_no,"Instrument outline and FT tag"))
        else:
            items.append(Item(code,box,page_no,"Round instrument outline"))

    for box,vertical in vector_reducers(lines,with_orientation=True):
        point=center(box)
        if not inside(point) or any(
                other.code in HEX_FAMILIES and math.dist(point,other.center)<1.2 for other in items):
            continue
        items.append(Item("023",box,page_no,"Tapered body and pipe ends",vertical=vertical))

    linked_tags=set()
    for i,item in enumerate(items):
        if item.code != "049":
            continue
        enclosure=filter_regulator_box(item,axes[False])
        tag=linked_pcv_tag(item.box,lines,pcv_tags)
        if enclosure:
            items[i]=replace(item,code="FILTER_REGULATOR",box=enclosure,outline=None,
                             method="Enclosed valve and filter assembly")
        elif tag:
            items[i]=replace(item,code="PRESSURE_CONTROL",method="Valve body, actuator and linked PCV tag")
        if tag:
            linked_tags.add(tag)
    items=[item for item in items if item.code!="063" or item.box not in linked_tags]

    for box,angle in angled_manual_valves(lines):
        if inside(center(box)):
            items.append(Item("005",box,page_no,"Connected angled bow-tie body",angle=angle))

    attachments=(
        ("014","Two valve seats and spring",spring_relief_outlines(lines)),
        ("030","Capped angled branch and two flange connections",y_strainer_outlines(lines,axes)),
        ("027","Continuous hose waves",flexible_hose_outlines(page,paths)),
        ("VESSEL","Closed vessel outline",vessel_outlines(page,paths,axes[False],ocr)),
    )
    for code,method,boxes in attachments:
        items.extend(Item(code,box,page_no,method) for box in boxes if inside(center(box)))
    for box in partial_vessel_outlines(lines, axes[False], page, paths):
        if not inside(center(box)):
            continue
        area = (box[2]-box[0]) * (box[3]-box[1])
        if any(item.code == "VESSEL" and intersection(box, item.box) > .65*area for item in items):
            continue
        items.append(Item("VESSEL", box, page_no, "Partial vessel - needs review"))

    for code,box in tagged_breather_outlines(page,paths,axes[False],letters,ocr):
        if inside(center(box)):
            items.append(Item(code,box,page_no,"Stacked vent assembly with separate FA tag"))

    # Prefer the more specific component when two overlapping proposals refer
    # to the same mark. Close but distinct symbols remain separate.
    priority={"005":1,"019":1,"049":3,"051":3,"033":4,"014":3,"BREATHER":3,"038":3}
    unique=[]
    for item in sorted(items,key=lambda r:priority.get(r.code,2),reverse=True):
        a,b,c,d=item.box
        area=(c-a)*(d-b)
        duplicate=False
        for existing in unique:
            # A vessel can contain other independently counted symbols.
            if (item.code=="VESSEL") != (existing.code=="VESSEL"):
                continue
            x0,y0,x1,y1=existing.box
            if math.dist(existing.center,item.center)>4.0:
                continue
            overlap=intersection(existing.box,item.box)
            if overlap>.45*min(area,(x1-x0)*(y1-y0)):
                duplicate=True
                break
        if not duplicate:
            unique.append(item)
    return unique


INCH = r"(?:\d{1,2}[ .-]\s*\d{1,2}\s*/\s*\d{1,2}|\d{1,2}\s*/\s*\d{1,2}|\d{1,3}(?:\.\d{1,2})?)"
QUOTED = rf'({INCH})\s*"'
SIZE_VALVE = re.compile(rf'^{QUOTED}\s*-\s*(V[A-Z0])(?:-[A-Z0-9-]{{1,24}})?$')
SIZE_VALVE_TRAILING_FRACTION = re.compile(rf'^({INCH})\s*-\s*(V[A-Z0])(?:-[A-Z0-9-]{{1,24}})?$')
SIZE_REDUCER = re.compile(rf'^{QUOTED}\s*X\s*{QUOTED}$')
SIZE_REDUCER_TRAILING_FRACTION = re.compile(rf'^{QUOTED}\s*X\s*({INCH})$')
SIZE_ALONE = re.compile(rf'^{QUOTED}$')
METRIC = re.compile(r"^(?:DN\s*(\d{1,4})|(\d{1,4})\s*MM)$")
SIZED_VALVES={"005","006","007","008","011","049","050","051","052"}
SIZE_PADDING=10


@dataclass(frozen=True)
class SizeReading:
    size: str
    evidence: str
    code: str | None
    position: tuple[float,float] | None = None
    distance: float = 0.0


def standard_inches(value):
    """Normalize CAD mixed fractions such as 1.1/2 and 1-1/2."""
    value=re.sub(r"\s*/\s*","/",value.strip())
    value=re.sub(r"(?<=[.-])\s+","",value)
    mixed=re.fullmatch(r"(\d{1,2})[ .-](\d{1,2})/(\d{1,2})",value)
    try:
        if mixed:
            whole,numerator,denominator=map(int,mixed.groups())
            fraction=Fraction(numerator,denominator)
            if fraction>=1:
                return None
            amount=whole+fraction
        else:
            amount=Fraction(value)
    except (ValueError,ZeroDivisionError):
        return None
    if not Fraction(1,16)<=amount<=120:
        return None
    whole,remainder=divmod(amount.numerator,amount.denominator)
    if whole and remainder:
        return f'{whole} {remainder}/{amount.denominator}"'
    return f'{amount}"'


def interpret_size(text, family, *, allow_fraction_without_quote=False):
    normalized=unicodedata.normalize("NFKC",text).upper().strip()
    normalized=normalized.translate(str.maketrans({"”":'"',"″":'"',"＂":'"',"“":'"',
                                                    "–":"-","−":"-","×":"X"})).strip("_ ")
    if family=="023":
        match=SIZE_REDUCER.fullmatch(normalized)
        if match is None and allow_fraction_without_quote:
            trailing=SIZE_REDUCER_TRAILING_FRACTION.fullmatch(normalized)
            if trailing and "/" in trailing[2]:
                match=trailing
        if match:
            a,b=map(standard_inches,match.groups())
            return SizeReading(f"{a} × {b}",text,None) if a and b else None
    if family in SIZED_VALVES:
        match=SIZE_VALVE.fullmatch(normalized)
        if match is None and allow_fraction_without_quote:
            trailing=SIZE_VALVE_TRAILING_FRACTION.fullmatch(normalized)
            if trailing and "/" in trailing[1]:
                match=trailing
        if match:
            code=match[2].replace("0","O")
            if (code=="VC")!=(family=="006"):
                return None
            size=standard_inches(match[1])
            return SizeReading(size,text,code) if size else None
    # Plain size callouts must include a unit and pass a tighter proximity check.
    match=SIZE_ALONE.fullmatch(normalized)
    if match and family!="023":
        size=standard_inches(match[1])
        return SizeReading(size,text,None) if size else None
    metric=METRIC.fullmatch(normalized)
    if metric and family!="023":
        amount=int(metric[1] or metric[2])
        if 1<=amount<=2500:
            unit=f"DN {amount}" if metric[1] else f"{amount} mm"
            return SizeReading(unit,text,None)
    return None


@dataclass(frozen=True)
class SizeImage:
    pixels: np.ndarray
    family: str
    center: tuple[float,float]
    origin: tuple[int,int]
    original_height: int
    scale: float
    vertical: bool


def prepare_size_image(page, box, family, vertical=None, *, scale=7.0, renderer=None):
    """Render the label area beside a component and orient its text."""
    x0,y0,x1,y1=box
    cx,cy=(x0+x1)/2,(y0+y1)/2
    if vertical is None:
        vertical=(y1-y0)>1.20*(x1-x0)
    if vertical:
        clip=fitz.Rect(cx-14,cy-27,cx+14,cy+27)
    else:
        clip=fitz.Rect(cx-27,cy-14,cx+27,cy+14)
    clip &= page.rect
    if clip.is_empty:
        return None
    if renderer is None:
        renderer=page.get_displaylist(annots=False)
    pix=renderer.get_pixmap(matrix=fitz.Matrix(scale,scale),clip=clip,
                            colorspace=fitz.csGRAY,alpha=False)
    ink=np.frombuffer(pix.samples,np.uint8).reshape(pix.height,pix.width)
    image=255-np.minimum(255,(255-ink).astype(np.uint16)*4).astype(np.uint8)
    image=cv2.copyMakeBorder(image,SIZE_PADDING,SIZE_PADDING,SIZE_PADDING,SIZE_PADDING,
                             cv2.BORDER_CONSTANT,value=255)
    if vertical:
        image=cv2.rotate(image,cv2.ROTATE_90_CLOCKWISE)
    return SizeImage(image,family,(cx,cy),(pix.x,pix.y),pix.height,scale,vertical)


def read_size_image(job, ocr):
    """Associate a dimension by its orientation and proximity."""
    if job is None:
        return None
    result,_=ocr(job.pixels)
    plausible=[]
    for polygon,text,confidence in result or ():
        if confidence<.87:
            continue
        reading=size_at_image_point(job,text,np.asarray(polygon).mean(axis=0))
        if reading:
            plausible.append(reading)
    return select_size(plausible)


def read_angled_size(page, item, ocr, renderer):
    """Read a size callout parallel to a sloped valve, then map it back to the page."""
    x, y = item.center
    scale = 9
    clip = fitz.Rect(x-25, y-25, x+25, y+25) & page.rect
    pix = renderer.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=clip,
                              colorspace=fitz.csGRAY, alpha=False)
    image = 255-pdf_ink(pix, True)
    origin = (x*scale-pix.x, y*scale-pix.y)
    rotate = cv2.getRotationMatrix2D(origin, item.angle, 1)
    aligned = cv2.warpAffine(image, rotate, (pix.width, pix.height), borderValue=255)
    inverse = cv2.invertAffineTransform(rotate)
    rows, _ = ocr(aligned)
    readings = []
    for polygon, text, confidence in rows or ():
        if confidence < .87:
            continue
        parsed = interpret_size(text, item.code, allow_fraction_without_quote=True)
        if parsed is None or not parsed.code:
            continue
        point = np.asarray(polygon).mean(axis=0)
        reading = associate_size(parsed, (point-origin)/scale, (0,0), False, item.code)
        if reading is not None:
            px, py = inverse @ (*point, 1)
            readings.append(replace(reading, position=((px+pix.x)/scale, (py+pix.y)/scale)))
    return select_size(readings)


def size_at_image_point(job, text, point):
    parsed=interpret_size(text,job.family,allow_fraction_without_quote=True)
    if parsed is None:
        return None
    px,py=point
    if job.vertical:
        px,py=py,job.original_height+2*SIZE_PADDING-1-px
    x=(px-SIZE_PADDING+job.origin[0])/job.scale
    y=(py-SIZE_PADDING+job.origin[1])/job.scale
    return associate_size(parsed,(x,y),job.center,job.vertical,job.family)


def native_size_labels(page):
    """Read dimension callouts already available as searchable PDF text."""
    labels=[]
    rotation=page.rotation_matrix
    for block in page.get_text("dict",flags=fitz.TEXTFLAGS_TEXT)["blocks"]:
        for line in block.get("lines",()):
            text=" ".join(s["text"].strip() for s in line["spans"]).strip()
            if not any(ch.isdigit() for ch in text):
                continue
            direction=fitz.Point(line["dir"])*rotation-fitz.Point(0,0)*rotation
            rect=fitz.Rect(line["bbox"])*rotation
            labels.append((text,((rect.x0+rect.x1)/2,(rect.y0+rect.y1)/2),
                           abs(direction.y)>abs(direction.x)))
    return labels


def read_native_size(item, labels):
    readings=[]
    for text,point,vertical in labels:
        if item.vertical is not None and vertical!=item.vertical:
            continue
        if math.dist(item.center,point)>18:
            continue
        parsed=interpret_size(text,item.code)
        if parsed:
            reading=associate_size(parsed,point,item.center,vertical,item.code)
            if reading:
                readings.append(reading)
    return select_size(readings)


def associate_size(reading, position, center, vertical, family):
    dx,dy=abs(position[0]-center[0]),abs(position[1]-center[1])
    parallel,perpendicular=(dy,dx) if vertical else (dx,dy)
    if not (1.6 if family=="019" else 2.4)<=perpendicular<=12.2:
        return None
    if family=="023":
        if parallel>11 or " × " not in reading.size:
            return None
    elif reading.code:
        if parallel>12:
            return None
    elif parallel>7.5 or perpendicular>(9 if family=="019" else 7.2):
        return None
    return SizeReading(reading.size,reading.evidence,reading.code,position,
                       math.hypot(parallel*.7,perpendicular))


def select_size(readings):
    if not readings:
        return None
    first=min(readings,key=lambda item:(not bool(item.code),item.distance))
    if any(second.size!=first.size and bool(second.code)==bool(first.code)
           and second.distance<first.distance+3.0 for second in readings):
        return None
    return first


def cad_letter_strokes(page, *, paths=None):
    """Collect short CAD pen paths so labels can be read without pipe and cloud outlines."""
    rotation=page.rotation_matrix
    letters=[]
    for path in page.get_drawings() if paths is None else paths:
        r=path["rect"]*rotation
        if max(r.width,r.height)>7.6 or not all(e[0] in ("l","qu") for e in path["items"]):
            continue
        segments=[]
        for e in path["items"]:
            if e[0]=="l":
                pairs=((e[1],e[2]),)
            else:
                q=e[1]
                corners=(q.ul,q.ur,q.lr,q.ll)
                pairs=zip(corners,corners[1:]+corners[:1])
            segments.extend((tuple(a*rotation),tuple(b*rotation)) for a,b in pairs)
        letters.append((r,segments))
    return letters


def is_fraction_bar(segments, vertical):
    if len(segments)!=1:
        return False
    (ax,ay),(bx,by)=segments[0]
    dx,dy=bx-ax,by-ay
    if vertical:
        dx,dy=dy,-dx
    return dx*dy<0 and 1.15<=abs(dx)<=3.0 and 3.2<=abs(dy)<=6.35 and abs(dy)>1.7*abs(dx)


def cad_size_strips(letters, box, vertical):
    """Group compact CAD pen paths along rows of text beside the component."""
    x0,y0,x1,y1=box
    x,y=(x0+x1)/2,(y0+y1)/2
    along,cross=(y,x) if vertical else (x,y)
    marks=[]
    for rect,segments in letters:
        a,b,c,d=(rect.y0,rect.x0,rect.y1,rect.x1) if vertical else tuple(rect)
        fraction_bar=is_fraction_bar(segments,vertical)
        if a<along-34 or c>along+34 or c-a>6.8 or d-b>(6.35 if fraction_bar else 5.4):
            continue
        if min(abs(b-cross),abs(d-cross))<1.6 or max(abs(b-cross),abs(d-cross))>14.1:
            continue
        if (b-cross)*(d-cross)>0:
            marks.append((a,b,c,d,segments,fraction_bar))
    # Anchor each line on the bottoms of full-height glyphs, then add
    # punctuation and short strokes with the same baseline.
    baselines=[]
    for a,b,c,d,_,fraction_bar in marks:
        if fraction_bar or d-b<2.35 or c-a<.26:
            continue
        baseline=-b if vertical else d
        if all(abs(baseline-value)>.31 for value in baselines):
            baselines.append(baseline)
    groups=[]
    for baseline in baselines:
        band=[]
        for mark in marks:
            a,b,c,d,_,fraction_bar=mark
            low,high=(-d,-b) if vertical else (b,d)
            if fraction_bar:
                if baseline-5.9<=low<=baseline-2.6 and baseline-.15<=high<=baseline+1.26:
                    band.append(mark)
                continue
            if low<baseline-5.5 or high>baseline+.64:
                continue
            if d-b>=2.35 and c-a>=.26 and abs(high-baseline)>.56:
                continue
            band.append(mark)
        run=[]
        end=-math.inf
        for mark in sorted(band,key=lambda r:r[0]):
            if mark[0]>end+1.55 and run:
                groups.append(run)
                run=[]
            run.append(mark)
            end=max(end,mark[2])
        if run:
            groups.append(run)

    # A second grouping uses the full text height. This can recover condensed
    # CAD fractions whose slash extends past the baseline of the digits.
    bands=[]
    for mark in sorted(marks,key=lambda row:(row[1]+row[3])/2):
        a,b,c,d,_,fraction_bar=mark
        if d-b>5.4:
            continue
        match=next((band for band in bands if max(d,band[1])-min(b,band[0])<=5.65),None)
        if match is None:
            bands.append([b,d,[mark]])
        else:
            match[0],match[1]=min(b,match[0]),max(d,match[1])
            match[2].append(mark)
    for low,high,band in bands:
        run=[]
        end=-math.inf
        for mark in sorted(band,key=lambda row:row[0]):
            if mark[0]>end+1.35 and run:
                groups.append(run)
                run=[]
            run.append(mark)
            end=max(end,mark[2])
        if run:
            groups.append(run)

    strips=[]
    scale=12.0
    pad=5
    seen=set()
    for run in groups:
        a,b=min(r[0] for r in run),min(r[1] for r in run)
        c,d=max(r[2] for r in run),max(r[3] for r in run)
        if not (2.3<=c-a<=55 and 1.8<=d-b<=7.2
                and abs((a+c)/2-along)<13 and abs((b+d)/2-cross)<12.5):
            continue
        if not any(1.6<=r[3]-r[1]<=5.4 and r[2]-r[0]>=.3 for r in run):
            continue
        bounds=(a,b,c,d)
        if bounds in seen:
            continue
        seen.add(bounds)
        width=math.ceil((c-a)*scale)+2*pad
        height=math.ceil((d-b)*scale)+2*pad
        pixels=np.full((height,width),255,np.uint8)
        fraction_marks={
            tuple(round(t,2) for t in mark[:4])
            for mark in marks if mark[-1] and a-2.4<=mark[0] and mark[2]<=c+.7
            and mark[1]>=b-1.2 and mark[3]<=d+1.3
        }
        for _,_,_,_,segments,_ in run:
            for start,stop in segments:
                ax,ay=(start[1],-start[0]) if vertical else start
                bx,by=(stop[1],-stop[0]) if vertical else stop
                origin=-d if vertical else b
                first=(round((ax-a)*scale)+pad,round((ay-origin)*scale)+pad)
                last=(round((bx-a)*scale)+pad,round((by-origin)*scale)+pad)
                cv2.line(pixels,first,last,0,2,cv2.LINE_AA)
        midpoint=((b+d)/2,(a+c)/2) if vertical else ((a+c)/2,(b+d)/2)
        strips.append((pixels,midpoint,len(fraction_marks)))
    return strips


def read_cad_size(strips, center, family, vertical, ocr):
    """Read each text row without a separate text-box detection step."""
    readings=[]
    for image,position,fractions in strips:
        result,_=ocr(image,use_det=False,use_cls=vertical)
        for text,confidence in result or ():
            minimum=.75 if family=="023" else (.88 if fractions else .90)
            if confidence<minimum or text.count("/")!=fractions:
                continue
            parsed=interpret_size(text,family,allow_fraction_without_quote=bool(fractions))
            if parsed:
                reading=associate_size(parsed,position,center,vertical,family)
                if reading:
                    readings.append(reading)
    return select_size(readings)


def render_cad_letters(letters, region, *, omit_single_axis_strokes=False):
    """Render compact glyph paths contained in one label area."""
    scale=12
    image=np.full((math.ceil(region.height*scale)+12,math.ceil(region.width*scale)+12),255,np.uint8)
    for rect,segments in letters:
        if (rect.x0<region.x0 or rect.y0<region.y0 or rect.x1>region.x1 or rect.y1>region.y1
                or rect.height>5.8 or rect.width>5.1):
            continue
        if omit_single_axis_strokes and (rect.width<.13 or rect.height<.13):
            continue
        for a,b in segments:
            start=(round((a[0]-region.x0)*scale)+6,round((a[1]-region.y0)*scale)+6)
            stop=(round((b[0]-region.x0)*scale)+6,round((b[1]-region.y0)*scale)+6)
            cv2.line(image,start,stop,0,2,cv2.LINE_AA)
    return image


def confirm_instrument(item, letters, ocr, alternate_ocr=None):
    """Use the printed tag and meter suffix before assigning a specific instrument."""
    x,y=item.center
    radius=(item.box[2]-item.box[0])/2

    def read(region, allowed, suffix=False):
        image=render_cad_letters(letters,region,omit_single_axis_strokes=suffix)
        result,_=ocr(image,use_det=False,use_cls=False)
        if result and result[0][1]>=.82:
            tag=re.sub(r"[^A-Z]","",result[0][0].upper())
            if tag in allowed:
                return tag
        if alternate_ocr is not None:
            return alternate_ocr(image,allowed)
        return ""

    tag=read(fitz.Rect(x-.71*radius,y-.88*radius,x+.71*radius,y+.10*radius),{"FS","FT"})
    if tag=="FS":
        return "062"
    if tag=="FT" or item.code in {"057","058","059","060"}:
        labels=(
            fitz.Rect(x-1.14*radius,y+radius+.45,x+.83*radius,y+radius+6.5),
            fitz.Rect(x+.65*radius,y-1.53*radius,x+2.25*radius,y-.13*radius),
        )
        meter_codes={"AF":"057","MG":"058","MM":"059","VX":"060"}
        for region in labels:
            code=meter_codes.get(read(region,meter_codes,True))
            if code:
                return code
        if tag=="FT" and item.inline and item.code=="060":
            return "060"
    return "FLOW_METER" if tag=="FT" else "063"


def tesseract_path():
    executable=shutil.which("tesseract")
    if executable:
        return executable
    if os.name=="nt":
        for folder in ("ProgramFiles","ProgramFiles(x86)","LOCALAPPDATA"):
            directory=os.environ.get(folder)
            if directory:
                base=Path(directory)/"Tesseract-OCR"
                candidate=base/"tesseract.exe"
                if candidate.is_file():
                    return str(candidate)
                candidate=Path(directory)/"Programs"/"Tesseract-OCR"/"tesseract.exe"
                if candidate.is_file():
                    return str(candidate)
    return None


def tesseract_tsv(executable, image, layout):
    ok,encoded=cv2.imencode(".png",image)
    if not ok:
        return None
    args=[executable,"stdin","stdout","-l","eng","--oem","1","--psm",str(layout),
          "--dpi","300","tsv"]
    flags=subprocess.CREATE_NO_WINDOW if os.name=="nt" else 0
    try:
        result=subprocess.run(args,input=encoded.tobytes(),capture_output=True,timeout=6,
                              env={**os.environ,"OMP_THREAD_LIMIT":"1"},creationflags=flags)
    except (OSError,subprocess.TimeoutExpired):
        return None
    if result.returncode:
        return None
    return result.stdout.decode("utf-8","replace")


def working_tesseract():
    path=tesseract_path()
    if path is None:
        return None
    image=np.full((60,100),255,np.uint8)
    cv2.putText(image,"DN 50",(7,39),cv2.FONT_HERSHEY_SIMPLEX,.75,0,2)
    return path if tesseract_tsv(path,image,7) is not None else None


def tesseract_lines(executable, image, layout):
    report=tesseract_tsv(executable,image,layout)
    if report is None:
        return []
    groups={}
    for row in report.splitlines()[1:]:
        columns=row.split("\t",11)
        if len(columns)!=12 or columns[0]!="5" or not columns[11].strip():
            continue
        try:
            x,y,width,height=map(int,columns[6:10])
            confidence=float(columns[10])/100
        except ValueError:
            continue
        key=tuple(columns[1:5])
        groups.setdefault(key,[]).append((columns[11].strip(),confidence,x,y,x+width,y+height))
    lines=[]
    for words in groups.values():
        text=" ".join(w[0] for w in words)
        confidence=min(w[1] for w in words)
        center=((min(w[2] for w in words)+max(w[4] for w in words))/2,
                (min(w[3] for w in words)+max(w[5] for w in words))/2)
        lines.append((text,confidence,center))
    return lines


def tesseract_size(executable, job, strips):
    """Accept a printed valve or reducer size only near its own symbol."""
    def supported(reading):
        return reading and (reading.code or job.family=="023"
                            or reading.size.startswith("DN ") or reading.size.endswith(" mm"))

    readings=[]
    for text,confidence,point in tesseract_lines(executable,job.pixels,11):
        reading=size_at_image_point(job,text,point) if confidence>=.79 else None
        if supported(reading):
            readings.append(reading)
    for image,point,fractions in strips[:2]:
        image=cv2.copyMakeBorder(image,10,10,10,10,cv2.BORDER_CONSTANT,value=255)
        for variant in (image,cv2.rotate(image,cv2.ROTATE_180)) if job.vertical else (image,):
            for text,confidence,_ in tesseract_lines(executable,variant,7):
                if confidence<.79 or text.count("/")!=fractions:
                    continue
                parsed=interpret_size(text,job.family)
                if not supported(parsed):
                    continue
                reading=associate_size(parsed,point,job.center,job.vertical,job.family)
                if reading:
                    readings.append(reading)
    return select_size(readings)


def tesseract_code(executable, image, allowed):
    """Confirm an exact, short printed tag before it can rename a symbol."""
    image=cv2.copyMakeBorder(image,8,8,8,8,cv2.BORDER_CONSTANT,value=255)
    for text,confidence,_ in tesseract_lines(executable,image,7):
        code="".join(ch for ch in text.upper() if "A"<=ch<="Z")
        if code in allowed and confidence>=.78:
            return code
    return ""


APP_VERSION="DL-3.5.1"
MODEL_PATH=Path(__file__).with_name("pid_symbols.onnx")
SIZE_FAMILIES=SIZED_VALVES | {"019","023","033"}
MAX_FILE_MB=200
EXCEL_COLUMNS=("Item name and size","Quantity")


@dataclass
class DrawingResults:
    items: list[Item]
    pages: int
    raster_pages: int
    tesseract_labels: int


def read_sizes(page, items, ocr, executor, raster=False, tess=None, *, renderer=None):
    """Read printed labels at each detection and use each label at most once."""
    sized=[(i,r) for i,r in enumerate(items) if r.code in SIZE_FAMILIES and r.angle is None]
    angled=[(i,r) for i,r in enumerate(items) if r.code in SIZE_FAMILIES and r.angle is not None]
    native=native_size_labels(page)
    assignments={}
    for index,item in sized:
        reading=read_native_size(item,native)
        if reading:
            assignments[index]=reading
    if renderer is None:
        renderer=page.get_displaylist(annots=False)
    requests={index:prepare_size_image(page,row.box,row.code,row.vertical,renderer=renderer)
              for index,row in sized if index not in assignments}
    readings=executor.map(lambda job:read_size_image(job,ocr),requests.values())
    assignments.update((index,reading) for index,reading in zip(requests,readings) if reading)
    for index,item in angled:
        reading=read_angled_size(page,item,ocr,renderer)
        if reading:
            assignments[index]=reading
    output=items[:]
    named_instruments=[(i,r) for i,r in enumerate(items) if r.method=="Meter candidate"]
    vector_size_retries=any(row.vertical is not None and index not in assignments for index,row in sized)
    letters=cad_letter_strokes(page) if named_instruments or vector_size_retries else []
    alternate_ocr=(lambda image,allowed:tesseract_code(tess,image,allowed)) if tess else None
    instrument_codes=executor.map(lambda entry:confirm_instrument(entry[1],letters,ocr,alternate_ocr),
                                  named_instruments)
    for (index,item),code in zip(named_instruments,instrument_codes):
        output[index]=replace(item,code=code,method="Instrument outline and tag")

    strips={}
    if letters:
        retries=[(index,row) for index,row in sized if index not in assignments and row.vertical is not None]
        strips={index:cad_size_strips(letters,row.box,row.vertical) for index,row in retries}
        retry_readings=executor.map(
            lambda entry:read_cad_size(strips[entry[0]],entry[1].center,entry[1].code,entry[1].vertical,ocr),
            retries,
        )
        for (index,_),reading in zip(retries,retry_readings):
            if reading:
                assignments[index]=reading

    zoomed={}
    if raster:
        zoomed={index:prepare_size_image(page,row.box,row.code,row.vertical,scale=10.5,renderer=renderer)
                for index,row in sized if index not in assignments}
        retry_readings=executor.map(lambda job:read_size_image(job,ocr),zoomed.values())
        assignments.update((index,reading) for index,reading in zip(zoomed,retry_readings) if reading)
    tesseract_indices=set()
    if tess:
        unresolved=[index for index,row in sized if index not in assignments
                    and (row.code in SIZED_VALVES or row.code=="023") and requests.get(index) is not None]
        tess_readings=executor.map(
            lambda index:tesseract_size(tess,zoomed.get(index) or requests[index],strips.get(index,())),
            unresolved,
        )
        for index,reading in zip(unresolved,tess_readings):
            if reading:
                assignments[index]=reading
                tesseract_indices.add(index)

    occupied=[]
    tesseract_labels=0
    for index,reading in sorted(assignments.items(),key=lambda pair:(
            pair[0] in tesseract_indices,not bool(pair[1].code),pair[1].distance)):
        if any(math.dist(reading.position,p)<2.5 for p in occupied):
            continue
        occupied.append(reading.position)
        output[index]=replace(output[index],size=reading.size)
        tesseract_labels+=index in tesseract_indices
    return output,tesseract_labels


def analyze_document(legend_bytes,drawing_bytes,model_bytes,on_progress=None):
    """Analyze all pages and only return a report after all pages succeed."""
    profile=profile_for_legend(legend_bytes,BUILTIN_HEX_PROFILE,BUILTIN_LEGEND_PAGE)
    cv2.setNumThreads(4)
    net=open_detector(model_bytes)
    ocr=RapidOCR(intra_op_num_threads=1,inter_op_num_threads=1)
    tess=working_tesseract()
    out=[]
    raster_count=0
    tesseract_labels=0
    with fitz.open(stream=drawing_bytes,filetype="pdf") as doc:
        if doc.needs_pass:
            raise ValueError("The drawing PDF is password protected. Upload an unlocked copy.")
        total=len(doc)
        if total<1:
            raise ValueError("The drawing PDF contains no pages.")
        with ThreadPoolExecutor(max_workers=3) as workers:
            for i,page in enumerate(doc,1):
                def report_zoom(index,passes,scale):
                    if on_progress:
                        on_progress(i-1+(index-1)/(passes+1),total,
                                    f"Page {i} of {total} · Symbol pass {index}/{passes} ({scale:g}×)")

                renderer=page.get_displaylist(annots=False)
                items,raster=find_page_items(page,net,MODEL_CLASSES,profile,report_zoom,renderer=renderer,ocr=ocr)
                if on_progress:
                    on_progress(i-.25,total,f"Page {i} of {total} · Reading sizes")
                items,recovered=read_sizes(page,items,ocr,workers,raster,tess,renderer=renderer)
                raster_count+=int(raster)
                tesseract_labels+=recovered
                out.extend(items)
    if on_progress:
        on_progress(total,total,f"Finished scanning {total} pages")
    return DrawingResults(out,total,raster_count,tesseract_labels)


def summarize_items(items):
    quantities=Counter((ITEM_NAMES[item.code],item.size or "Size unavailable")
                       for item in items if item.code!=OTHER_CODE)
    ordered=sorted(quantities.items(),key=lambda row:(row[0][0].casefold(),row[0][1]))
    rows=[(f"{name} · {size}",int(count)) for (name,size),count in ordered]
    rows.append(("Other",sum(item.code==OTHER_CODE for item in items)))
    return rows


def excel_bytes(rows, pages):
    book=openpyxl.Workbook()
    sheet=book.active
    sheet.title="Detected quantities"
    sheet.append(EXCEL_COLUMNS)
    sheet.cell(1,1).comment=Comment(
        f"Automated detections across {pages} drawing pages. "
        "Size unavailable indicates an absent or unreadable component size. "
        "Other counts detected symbols without a confirmed legend name.",
        "P&ID Analyzer",
    )
    for item,quantity in rows:
        sheet.append((item,int(quantity)))
        sheet.cell(sheet.max_row,1).data_type="s"
    for cell in sheet[sheet.max_row]:
        cell.font=Font(bold=True)
        cell.fill=PatternFill("solid",fgColor="E6EDF4")
    for cell in sheet[1]:
        cell.font=Font(bold=True,color="FFFFFF")
        cell.fill=PatternFill("solid",fgColor="16486F")
        cell.alignment=Alignment(vertical="center")
    sheet.column_dimensions["A"].width=70
    sheet.column_dimensions["B"].width=14
    sheet.row_dimensions[1].height=23
    sheet.freeze_panes="A2"
    if len(rows)>1:
        sheet.auto_filter.ref=f"A1:B{sheet.max_row-1}"
    stream=BytesIO()
    book.save(stream)
    return stream.getvalue()


# Draw the saved detections over the selected page for visual review.

# Colors stay tied to model classes across pages and documents. Every box also
# carries an ID, so adjacent classes remain identifiable on a crowded page.
REVIEW_PALETTE = (
    "#0067CE", "#B32C12", "#007A54", "#8233BF", "#A65800", "#007F98",
    "#C31B74", "#576A00", "#4058BC", "#973A61", "#0D826C", "#974000",
    "#5A2AA0", "#526916", "#0A5589", "#B00C39", "#7E4809", "#336732",
    "#6051B6", "#11768B", "#A44130", "#7D388B", "#2D60A3", "#856600",
    "#154CBF", "#9E3C14", "#147B3E", "#6826B4", "#B46B12", "#005E75",
    "#AD1D60", "#427300", "#35409E", "#80364C", "#006C60", "#8F2B00",
    "#63399D", "#66830B", "#005B8A", "#A92048", "#9A5618", "#247451",
    "#513DA4", "#0B7285", "#9B392C", "#8A298B", "#3F5690", "#7B5B05",
    "#00489D", "#AB5425", "#0E6842", "#7B3BA8", "#956C13", "#216979",
    "#A72369", "#3B6518", "#515AAA", "#88384B", "#136D68", "#A43911",
    "#513386", "#617B2C", "#174C76", "#AB3556", "#806220",
)
REVIEW_NAMES = dict(ITEM_NAMES)
REVIEW_NAMES[OTHER_CODE] = "Other"
REVIEW_COLORS = {
    code: color for (code, _), color in zip(MODEL_CLASSES, REVIEW_PALETTE, strict=True)
}
REVIEW_COLORS.update(zip(dict(EXTRA_CLASSES), (
    "#005B6E", "#A93668", "#8A3F00", "#234583", "#335E48", "#086062", "#8C3F68",
    "#415383", "#5D4690", "#116E5F", "#00606D", "#37558B", "#833954",
), strict=True))
REVIEW_COLORS[OTHER_CODE] = "#526174"

REVIEW_STYLE = """
* { box-sizing: border-box; }
body {
    --ink: #f2f7ff;
    --muted: #c7d9f1;
    --border: #466997;
    --panel: #1b385f;
    --inset: #142d51;
    --raised: #24466f;
    --cyan: #81dcff;
    --mint: #80efce;
    margin: 0;
    color: var(--ink);
    background: var(--panel);
    border: 1px solid var(--border);
    border-radius: 14px;
    font: 16px/1.45 'Inter', 'Segoe UI', system-ui, sans-serif;
    color-scheme: dark;
}
.toolbar {
    display: flex;
    flex-wrap: wrap;
    align-items: end;
    gap: 12px 18px;
    padding: 14px 16px;
    border-radius: 13px 13px 0 0;
    background: linear-gradient(110deg, #254276, #1c4663);
}
.control { display: grid; gap: 5px; }
.control > span { color: var(--muted); font-size: 15px; font-weight: 650; }
.filter-control { flex: 1 1 230px; max-width: 380px; min-width: min(175px, 100%); }
.overlay-control { flex: 0 1 165px; }
select, button {
    min-height: 42px;
    font: inherit;
    color: var(--ink);
    background: var(--inset);
    border: 1px solid #5b7da7;
    border-radius: 8px;
}
select { width: 100%; padding: 6px 9px; }
button { padding: 5px 12px; cursor: pointer; }
button:disabled { opacity: .62; cursor: default; }
button:focus-visible, select:focus-visible, .viewport:focus-visible, summary:focus-visible {
    outline: 2px solid var(--cyan);
    outline-offset: 2px;
}
button:hover:not(:disabled) { background: var(--raised); border-color: var(--cyan); }
.zoom { display: flex; align-items: center; gap: 6px; }
.zoom button { min-width: 42px; font-weight: 700; }
#fit { min-width: 65px; }
#shown {
    margin: 0 0 5px auto;
    padding: 5px 9px;
    color: var(--mint);
    background: #174e52;
    border-radius: 6px;
    font-size: 15px;
    font-weight: 700;
    font-variant-numeric: tabular-nums;
}
.viewport {
    height: clamp(280px, 50vw, 560px);
    overflow: auto;
    overscroll-behavior: contain;
    background-color: #183257;
    background-image: radial-gradient(#5579a2 1px, transparent 1px);
    background-size: 17px 17px;
    border-block: 1px solid var(--border);
    padding: 12px;
    cursor: grab;
    scrollbar-gutter: stable;
    scrollbar-color: #6289b4 var(--inset);
}
.viewport:focus-visible { outline-offset: -3px; }
.viewport.dragging { cursor: grabbing; user-select: none; }
.sheet { position: relative; margin: 0 auto; min-width: 1px; box-shadow: 0 6px 24px #0516338a; }
.sheet img { display: block; width: 100%; height: auto; user-select: none; pointer-events: none; }
#overlay { position: absolute; inset: 0; overflow: hidden; pointer-events: none; }
#overlay .marker {
    appearance: none;
    position: absolute;
    min-height: 0;
    padding: 0;
    overflow: visible;
    background: transparent;
    border: 0;
    border-radius: 0;
    outline: 1.5px solid var(--marker);
    outline-offset: 0;
    pointer-events: auto;
}
#overlay .marker::before { content: ''; position: absolute; inset: -3px; }
#overlay .marker[data-area="true"] { pointer-events: none; }
#overlay .marker[data-area="true"]::before { content: none; }
.outline-edge { position: absolute; pointer-events: auto; }
.outline-edge.top, .outline-edge.bottom { left: 0; width: 100%; height: 7px; }
.outline-edge.top { top: -3px; }
.outline-edge.bottom { bottom: -3px; }
.outline-edge.left, .outline-edge.right { top: 0; width: 7px; height: 100%; }
.outline-edge.left { left: -3px; }
.outline-edge.right { right: -3px; }
#overlay .marker[data-other="true"] { outline-style: dashed; }
#overlay .marker:is(:hover, :focus-visible, .active) { outline-width: 2.5px; z-index: 1; }
.flag {
    position: absolute;
    display: grid;
    place-items: center;
    border: 1px solid var(--marker);
    border-radius: 4px;
    background: #193452;
    color: #fff;
    font: 700 11px/1 'IBM Plex Mono', Consolas, monospace;
    pointer-events: auto;
}
/* Keep marker positions measurable for the item list in Drawing only mode. */
#viewport[data-overlay="none"] #overlay { visibility: hidden; }
#viewport:not([data-overlay="numbers"]) .flag,
#overlay .marker[hidden], .flag[hidden], tr[hidden] { display: none; }
.details {
    min-height: 48px;
    padding: 11px 16px;
    border-bottom: 1px solid var(--border);
    background: #1a4162;
}
#selection { margin: 0; overflow-wrap: anywhere; }
#selection:not(.selected) { color: var(--muted); }
#selection.selected {
    border-inline-start: 4px solid var(--marker);
    padding-inline-start: 10px;
    font-weight: 650;
}
.legend { padding: 16px; }
h2 { margin: 0 0 10px; font-size: 19px; font-weight: 750; }
.keys {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(min(220px, 100%), 1fr));
    gap: 8px;
    max-height: 280px;
    overflow: auto;
    margin: 0;
    padding: 3px;
    list-style: none;
    scrollbar-color: #6289b4 var(--panel);
}
.key {
    width: 100%;
    min-height: 44px;
    display: grid;
    grid-template-columns: 14px minmax(0, 1fr) auto;
    gap: 9px;
    align-items: center;
    padding: 5px 8px;
    text-align: left;
    font-size: 15px;
    overflow-wrap: anywhere;
}
.key[aria-pressed="true"] { border-color: var(--cyan); background: #29547a; }
.swatch {
    display: inline-block;
    width: 13px;
    height: 13px;
    background: var(--marker);
    border: 1px solid #deefffcc;
    border-radius: 4px;
}
.count {
    min-width: 1.55em;
    padding: 1px 4px;
    border-radius: 4px;
    background: #1b4b57;
    color: var(--mint);
    font-weight: 700;
    font-variant-numeric: tabular-nums;
    text-align: center;
}
details { margin-top: 13px; }
summary { cursor: pointer; color: var(--cyan); font-size: 16px; font-weight: 700; }
.table-wrap {
    max-height: 240px;
    overflow: auto;
    margin-top: 9px;
    border: 1px solid var(--border);
    border-radius: 8px;
    background: var(--inset);
    scrollbar-color: #6289b4 var(--inset);
}
table { width: 100%; border-collapse: separate; border-spacing: 0; font-size: 15px; }
th, td {
    padding: 6px 9px;
    text-align: left;
    border-bottom: 1px solid #34547e;
    overflow-wrap: anywhere;
}
th { position: sticky; top: 0; background: var(--raised); color: var(--cyan); }
tbody tr { cursor: pointer; }
tbody tr:nth-child(even) { background: #1a355a; }
tbody tr:hover, tbody tr.active { background: #285474; }
.item-id { display: inline-flex; align-items: center; gap: 7px; white-space: nowrap; }
.locate { min-height: 34px; padding: 2px 7px; }
.empty { margin: 0; color: var(--muted); }
@media (max-width: 560px) {
    .toolbar { padding: 12px; gap: 10px; }
    .filter-control { flex-basis: 100%; max-width: none; }
    #shown { margin: auto 0 2px auto; }
    .details, .legend { padding-inline: 12px; }
    .keys { grid-template-columns: repeat(auto-fit, minmax(min(175px, 100%), 1fr)); }
}
"""

REVIEW_SCRIPT = """
(() => {
    const viewport = document.getElementById('viewport');
    const sheet = document.getElementById('sheet');
    const filter = document.getElementById('filter');
    const overlayMode = document.getElementById('overlay-mode');
    const selection = document.getElementById('selection');
    const shown = document.getElementById('shown');
    const reset = document.getElementById('fit');
    const zoomOut = document.getElementById('zoom-out');
    const zoomIn = document.getElementById('zoom-in');
    const keys = [...document.querySelectorAll('.key')];
    const markers = [...document.querySelectorAll('.marker')];
    const rows = [...document.querySelectorAll('tbody tr')];
    const rowsById = new Map(rows.map(row => [row.dataset.id, row]));
    let zoom = 1;
    let active = null;

    function resize() {
        // Streamlit hides the preview when the quantities tab is selected.
        const base = viewport.clientWidth - 24;
        if (base <= 0) return;
        sheet.style.width = (base * zoom) + 'px';
        reset.textContent = zoom === 1 ? 'Fit' : Math.round(100 * zoom) + '%';
        zoomOut.disabled = zoom <= 1;
        zoomIn.disabled = zoom >= 4;
        layoutFlags();
    }

    function layoutFlags() {
        if (overlayMode.value !== 'numbers') return;
        const page = sheet.getBoundingClientRect();
        if (!page.width || !page.height) return;
        const occupied = [];
        const boxes = markers.filter(marker => !marker.hidden).map(marker => {
            const box = marker.getBoundingClientRect();
            return { marker, x: box.left - page.left, y: box.top - page.top,
                     width: box.width, height: box.height };
        });
        const smallBoxes = boxes.filter(box => box.marker.dataset.area !== 'true');
        const overlaps = (a, b) => a.x < b.x + b.width && a.x + a.width > b.x
                                && a.y < b.y + b.height && a.y + a.height > b.y;
        for (const {marker, x, y, width, height} of boxes) {
            const flag = marker.querySelector('.flag');
            const badgeWidth = 10 + 7 * flag.textContent.length;
            const badgeHeight = 18;
            const gap = 4;
            const options = [
                [x, y - badgeHeight - gap], [x, y + height + gap],
                [x + width + gap, y], [x - badgeWidth - gap, y],
            ];
            const position = options.map(([left, top]) => ({
                x: Math.max(0, Math.min(page.width - badgeWidth, left)),
                y: Math.max(0, Math.min(page.height - badgeHeight, top)),
                width: badgeWidth,
                height: badgeHeight,
            })).find(candidate => candidate.x + badgeWidth <= page.width
                && candidate.y + badgeHeight <= page.height
                && !smallBoxes.some(box => overlaps(candidate, box))
                && !occupied.some(badge => overlaps(candidate, badge)));
            flag.hidden = !position;
            if (!position) continue;
            occupied.push(position);
            flag.style.left = (position.x - x) + 'px';
            flag.style.top = (position.y - y) + 'px';
            flag.style.width = badgeWidth + 'px';
            flag.style.height = badgeHeight + 'px';
        }
    }

    function setZoom(level, marker) {
        const before = sheet.getBoundingClientRect();
        const windowRect = viewport.getBoundingClientRect();
        const x = (windowRect.left + viewport.clientWidth / 2 - before.left) / before.width;
        const y = (windowRect.top + viewport.clientHeight / 2 - before.top) / before.height;
        zoom = Math.max(1, Math.min(4, level));
        resize();
        const after = sheet.getBoundingClientRect();
        if (marker) {
            const rect = marker.getBoundingClientRect();
            viewport.scrollLeft += rect.left + rect.width / 2 - windowRect.left - viewport.clientWidth / 2;
            viewport.scrollTop += rect.top + rect.height / 2 - windowRect.top - viewport.clientHeight / 2;
        } else if (zoom === 1) {
            viewport.scrollTo(0, 0);
        } else {
            viewport.scrollLeft += after.left + after.width * x - windowRect.left - viewport.clientWidth / 2;
            viewport.scrollTop += after.top + after.height * y - windowRect.top - viewport.clientHeight / 2;
        }
    }

    function select(marker, locate) {
        if (active) {
            active.classList.remove('active');
            rowsById.get(active.dataset.id).classList.remove('active');
        }
        active = marker;
        selection.classList.toggle('selected', Boolean(marker));
        if (!marker) {
            selection.textContent = 'Select a box to see its name and size.';
            return;
        }
        marker.classList.add('active');
        rowsById.get(marker.dataset.id).classList.add('active');
        selection.textContent = marker.getAttribute('aria-label');
        selection.style.setProperty('--marker', marker.style.getPropertyValue('--marker'));
        if (locate) setZoom(Math.max(2, zoom), marker);
    }

    function applyFilter(code) {
        filter.value = code;
        let count = 0;
        for (const marker of markers) {
            const hidden = Boolean(code && marker.dataset.code !== code);
            marker.toggleAttribute('hidden', hidden);
            rowsById.get(marker.dataset.id).hidden = hidden;
            count += Number(!hidden);
        }
        if (active && active.hasAttribute('hidden')) select(null, false);
        shown.textContent = count + ' of ' + markers.length + ' detections shown';
        for (const key of keys) key.setAttribute('aria-pressed', String(key.dataset.code === code));
        layoutFlags();
    }

    filter.addEventListener('change', () => applyFilter(filter.value));
    overlayMode.addEventListener('change', () => {
        viewport.dataset.overlay = overlayMode.value;
        layoutFlags();
    });
    for (const key of keys) key.addEventListener('click', () =>
        applyFilter(filter.value === key.dataset.code ? '' : key.dataset.code)
    );
    for (const marker of markers) {
        const row = rowsById.get(marker.dataset.id);
        marker.addEventListener('click', () => select(marker, false));
        row.addEventListener('click', () => select(marker, true));
    }
    reset.addEventListener('click', () => setZoom(1));
    zoomOut.addEventListener('click', () => setZoom(zoom - .5));
    zoomIn.addEventListener('click', () => setZoom(zoom + .5));

    let drag = null;
    viewport.addEventListener('pointerdown', event => {
        if (event.button !== 0 || event.target.closest('.marker')) return;
        if (viewport.scrollWidth <= viewport.clientWidth && viewport.scrollHeight <= viewport.clientHeight) return;
        drag = { x: event.clientX, y: event.clientY, left: viewport.scrollLeft, top: viewport.scrollTop };
        viewport.setPointerCapture(event.pointerId);
        viewport.classList.add('dragging');
    });
    viewport.addEventListener('pointermove', event => {
        if (!drag) return;
        viewport.scrollLeft = drag.left + drag.x - event.clientX;
        viewport.scrollTop = drag.top + drag.y - event.clientY;
    });
    viewport.addEventListener('lostpointercapture', () => {
        drag = null;
        viewport.classList.remove('dragging');
    });
    new ResizeObserver(resize).observe(viewport);
    resize();
})();
"""


def render_review_page(drawing_bytes, page_number):
    """Use the detector's displayed-page coordinate system, including rotation."""
    with fitz.open(stream=drawing_bytes, filetype="pdf") as document:
        page = document[page_number - 1]
        scale = min(4.0, 4300 / max(page.rect.width, page.rect.height))
        pixmap = page.get_pixmap(matrix=fitz.Matrix(scale, scale),
                                 colorspace=fitz.csGRAY, alpha=False, annots=False)
        if not pixmap.width or not pixmap.height:
            raise ValueError("The selected page has no visible area.")
        gray = np.frombuffer(pixmap.samples, np.uint8).reshape(pixmap.height, pixmap.width)
        # Improve visibility of thin, pale CAD strokes in the browser.
        gain = 5 if has_vector_detail(page.get_drawings()) else 1
        enhanced = np.clip(255 - (255 - gray.astype(np.float32)) * gain, 0, 255).astype(np.uint8)
        encoded, png = cv2.imencode(".png", enhanced)
        if not encoded:
            raise ValueError("The selected page could not be rendered.")
        image_url = "data:image/png;base64," + b64encode(png.tobytes()).decode("ascii")
        return image_url, pixmap.width, pixmap.height, pixmap.x, pixmap.y, scale


def review_html(page_render, page_number, items):
    image_url, width, height, origin_x, origin_y, scale = page_render
    counts = Counter()
    markers, rows = [], []
    for index, item in enumerate(sorted(items, key=lambda r: (r.center[1], r.center[0], r.code)), 1):
        x0, y0, x1, y1 = item.outline or item.box
        pad = scale * .6
        left = max(0, min(width, x0 * scale - origin_x - pad))
        top = max(0, min(height, y0 * scale - origin_y - pad))
        right = max(left, min(width, x1 * scale - origin_x + pad))
        bottom = max(top, min(height, y1 * scale - origin_y + pad))
        if right <= left or bottom <= top:
            continue
        code = item.code
        counts[code] += 1
        name = escape(REVIEW_NAMES[code])
        if item.method == "Partial vessel - needs review":
            name += " (partial outline - needs review)"
        size = escape(item.size or "Size unavailable")
        item_id = str(index)
        label = f"#{item_id} · {name} · {size}"
        color = REVIEW_COLORS[code]
        other = str(code == OTHER_CODE).lower()
        large_area = code == "VESSEL"
        hit_edges = "".join(f'<span class="outline-edge {edge}" aria-hidden="true"></span>'
                            for edge in ("top", "right", "bottom", "left")) if large_area else ""
        position = (
            f"left:{100*left/width:.8f}%;top:{100*top/height:.8f}%;"
            f"width:{100*(right-left)/width:.8f}%;height:{100*(bottom-top)/height:.8f}%;"
        )
        markers.append(
            f'<button type="button" class="marker" data-id="{item_id}" data-code="{code}" '
            f'data-other="{other}" data-area="{str(large_area).lower()}" style="--marker:{color};{position}" '
            f'aria-label="{label}" title="{label}">'
            f'{hit_edges}<span class="flag" aria-hidden="true" hidden>{item_id}</span></button>'
        )
        rows.append(
            f'<tr data-id="{item_id}"><td><button type="button" class="item-id locate" '
            f'aria-label="Locate {label}"><span class="swatch" style="--marker:{color}"></span>'
            f'#{item_id}</button></td><td>{name}</td><td>{size}</td></tr>'
        )

    codes = sorted(counts, key=lambda code: (code == OTHER_CODE, REVIEW_NAMES[code].casefold()))
    options = ['<option value="">All detected types</option>']
    keys = []
    for code in codes:
        name, color, count = escape(REVIEW_NAMES[code]), REVIEW_COLORS[code], counts[code]
        options.append(f'<option value="{code}">{name}</option>')
        keys.append(
            f'<li><button type="button" class="key" data-code="{code}" aria-pressed="false" '
            f'style="--marker:{color}"><span class="swatch" aria-hidden="true"></span>'
            f'<span>{name}</span><span class="count">{count}</span></button></li>'
        )
    legend = '<ul class="keys">' + "".join(keys) + '</ul>' if keys else (
        '<p class="empty">No detections on this page.</p>'
    )
    table = (
        '<details><summary>Detected items on this page</summary><div class="table-wrap">'
        '<table aria-label="Detected items"><thead><tr><th scope="col">ID</th>'
        '<th scope="col">Item</th><th scope="col">Size</th></tr></thead>'
        '<tbody>' + "".join(rows) + '</tbody></table></div></details>'
    ) if rows else ""
    total = len(markers)
    prompt = "Select a box to see its name and size." if rows else "This page has no marked detections."
    disabled = ' disabled' if not keys else ''
    return f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<style>{REVIEW_STYLE}</style></head><body>
<div class="toolbar">
    <label class="control filter-control"><span>Symbol type</span>
        <select id="filter"{disabled}>{''.join(options)}</select>
    </label>
    <label class="control overlay-control"><span>Overlay</span>
        <select id="overlay-mode"{disabled}>
            <option value="outlines">Outlines</option>
            <option value="numbers">Outlines + numbers</option>
            <option value="none">Drawing only</option>
        </select>
    </label>
    <div class="control"><span>Zoom</span><div class="zoom" role="group" aria-label="Drawing zoom">
        <button type="button" id="zoom-out" aria-label="Zoom out">−</button>
        <button type="button" id="fit" aria-label="Fit drawing to width">Fit</button>
        <button type="button" id="zoom-in" aria-label="Zoom in">+</button>
    </div></div>
    <p id="shown" aria-live="polite">{total} of {total} detections shown</p>
</div>
<div class="viewport" id="viewport" data-overlay="outlines" tabindex="0" aria-label="Scrollable drawing preview">
    <div class="sheet" id="sheet">
        <img src="{image_url}" width="{width}" height="{height}" draggable="false" alt="Drawing page {page_number}">
        <div id="overlay" role="group" aria-label="Symbol detection boxes">
            {''.join(markers)}
        </div>
    </div>
</div>
<div class="details"><p id="selection" aria-live="polite">{prompt}</p></div>
<section class="legend" aria-label="Color legend"><h2>Color legend</h2>{legend}{table}</section>
<script>{REVIEW_SCRIPT}</script></body></html>"""


def display_detection_review(result, drawing_bytes, drawing_key):
    st.subheader("Review detected symbols")
    page_number = st.selectbox("Drawing page", range(1, result.pages + 1),
                               format_func=lambda number: f"Page {number}",
                               key="pid_review_page")
    preview_key = (drawing_key, page_number)
    cached = st.session_state.get("pid_review_render")
    try:
        if cached is None or cached[0] != preview_key:
            cached = (preview_key, render_review_page(drawing_bytes, page_number))
            st.session_state["pid_review_render"] = cached
        markup = review_html(cached[1], page_number, [r for r in result.items if r.page == page_number])
    except (RuntimeError, ValueError):
        st.warning("Could not open this drawing page for review. Try selecting another page.")
        return
    if hasattr(st, "iframe"):
        st.iframe(markup, alt=f"Detected symbols on page {page_number}", tab_index=0)
    else:
        from streamlit.components.v1 import html
        html(markup, height=890, scrolling=True, tab_index=0)


APP_STYLE = """
<style>
[data-testid="stApp"] {
    --pid-font: 'Inter', 'Segoe UI', system-ui, sans-serif;
    --pid-text: #f2f7ff;
    --pid-muted: #c7d9f1;
    --pid-surface: #1b385f;
    --pid-inset: #142d51;
    --pid-raised: #24466f;
    --pid-border: #466997;
    --pid-cyan: #81dcff;
    --pid-mint: #80efce;
    --pid-violet: #d2c2ff;
    --pid-gold: #ffd38a;
    color: var(--pid-text);
    background: #142e52;
    font-family: var(--pid-font);
    color-scheme: dark;
}
[data-testid="stAppViewContainer"] {
    background: radial-gradient(ellipse at 95% 5%, #274d6a 0%, transparent 44%),
                linear-gradient(145deg, #26396c 0%, #183458 44%, #12294a 100%);
}
[data-testid="stHeader"] { background: #172d51; }
[data-testid="stHeader"] button { color: var(--pid-text); }
[data-testid="stMainBlockContainer"] {
    max-width: 94rem;
    padding: 4.5rem clamp(1rem, 3.7vw, 3.8rem) 3rem;
}
[data-testid="stMain"] { color: var(--pid-text); }
[data-testid="stMain"] :is(h1, h2, h3) {
    font-family: var(--pid-font);
    color: var(--pid-text);
    letter-spacing: -.035em;
}
[data-testid="stMain"] h2 { font-size: clamp(1.45rem, 2.6vw, 1.85rem); line-height: 1.2; }
[data-testid="stMain"] p,
[data-testid="stMain"] button,
[data-testid="stMain"] input { font-family: var(--pid-font); }
[data-testid="stMain"] [data-testid="stCaptionContainer"] p {
    color: var(--pid-muted);
    font-size: 1rem;
    line-height: 1.55;
}
[data-testid="stMain"] :is(button, input, summary):focus-visible,
.st-key-pid_results [role="tab"]:focus-visible,
.pid-quantity-table:focus-visible {
    outline: 2px solid var(--pid-cyan);
    outline-offset: 3px;
}
.pid-hero {
    position: relative;
    isolation: isolate;
    display: grid;
    grid-template-columns: minmax(0, 1.4fr) minmax(0, .85fr);
    gap: clamp(1.25rem, 4vw, 4rem);
    align-items: center;
    overflow: hidden;
    padding: clamp(1.65rem, 4.4vw, 4rem);
    margin-bottom: .65rem;
    border: 1px solid #6d91cf;
    border-radius: 1.45rem;
    background: linear-gradient(115deg, #3549a5 0%, #284ca0 48%, #12667a 100%);
    box-shadow: 0 16px 48px #081c4347;
}
.pid-hero::before {
    content: '';
    position: absolute;
    z-index: -1;
    inset: 0;
    background: radial-gradient(ellipse at 100% 10%, #5ac3e54d, transparent 65%),
                radial-gradient(ellipse at 7% 110%, #685bd04d, transparent 63%);
}
.pid-version {
    display: inline-block;
    margin-bottom: .85rem;
    padding: .3rem .65rem;
    border: 1px solid #9dc7f397;
    border-radius: .45rem;
    background: #142e695c;
    color: #e6f5ff;
    font: 750 .85rem/1.25 var(--pid-font);
    letter-spacing: .045em;
}
[data-testid="stMain"] .pid-hero h1 {
    margin: 0;
    padding: 0;
    font-size: clamp(2.3rem, 5.1vw, 4.7rem);
    line-height: 1.03;
    letter-spacing: -.065em;
    font-weight: 780;
    text-wrap: balance;
}
.pid-hero p {
    max-width: 34rem;
    margin: 1.05rem 0 0;
    color: #e4f1ff;
    font-size: clamp(1.02rem, 1.46vw, 1.24rem);
    line-height: 1.53;
    text-wrap: pretty;
}
.pid-schematic {
    position: relative;
    justify-self: end;
    width: min(100%, 25rem);
    aspect-ratio: 1.9;
    border: 1px solid #a4d4f273;
    border-radius: 1rem;
    background-color: #122f66aa;
    background-image: linear-gradient(#a7d0ff26 1px, transparent 1px),
                      linear-gradient(90deg, #a7d0ff26 1px, transparent 1px);
    background-size: 1.3rem 1.3rem;
    background-position: center;
    box-shadow: inset 0 0 2.5rem #1431668a, 0 8px 28px #1026534f;
}
.pid-schematic span { position: absolute; }
.pid-pipe-feed {
    top: 61%; left: 10%; width: 80%;
    border-top: 2px solid #9ee1f1;
}
.pid-pipe-branch {
    bottom: 39%; left: 54%; width: 21%; height: 34%;
    border: 2px solid #a7baff;
    border-width: 2px 0 0 2px;
    border-radius: .4rem 0 0 0;
}
.pid-node {
    display: grid;
    place-items: center;
    border: 1px solid currentColor;
    border-radius: .36rem;
    color: var(--pid-cyan);
    background: #153768;
    box-shadow: 0 0 0 .35rem #102a5b60;
    transform: translate(-50%, -50%);
}
.pid-node::after { content: ''; display: block; }
.pid-node-valve { left: 27%; top: 61%; width: 19%; height: 28%; color: var(--pid-mint); }
.pid-node-valve::after {
    width: 58%; height: 49%; background: currentColor;
    clip-path: polygon(0 0, 50% 43%, 100% 0, 100% 100%, 50% 57%, 0 100%);
}
.pid-node-instrument { left: 75%; top: 27%; width: 15%; height: 27%; color: var(--pid-violet); }
.pid-node-instrument::after {
    height: 58%; aspect-ratio: 1;
    border: 2px solid currentColor; border-radius: 50%;
    background: linear-gradient(transparent calc(50% - .5px), currentColor 0 calc(50% + .5px), transparent 0);
}
.pid-node-vessel { left: 75%; top: 61%; width: 20%; height: 33%; color: var(--pid-gold); }
.pid-node-vessel::after { width: 44%; height: 67%; border: 2px solid currentColor; border-radius: 38%; }
.st-key-pid_inputs [data-testid="stHorizontalBlock"] { gap: 1rem; }
.st-key-pid_inputs :is(.st-key-pid_legend_card, .st-key-pid_drawing_card) {
    --pid-accent: var(--pid-violet);
    --pid-card: #263e70;
    height: 100%;
    padding: clamp(.95rem, 2.25vw, 1.45rem);
    border: 1px solid var(--pid-border);
    border-top: 3px solid var(--pid-accent);
    border-radius: 1rem;
    background: var(--pid-card);
}
.st-key-pid_inputs .st-key-pid_drawing_card {
    --pid-accent: var(--pid-cyan);
    --pid-card: #1b4666;
}
[data-testid="stMain"] [data-testid="stWidgetLabel"] p {
    color: var(--pid-text);
    font-size: 1.08rem;
    font-weight: 720;
    line-height: 1.4;
}
.st-key-pid_inputs [data-testid="stFileUploaderDropzone"] {
    min-height: 4.7rem;
    align-items: center;
    padding: .8rem;
    color: var(--pid-text);
    background: var(--pid-inset);
    border: 1px dashed #728db5;
    border-radius: .75rem;
}
.st-key-pid_inputs [data-testid="stFileUploaderDropzone"]:hover { border-color: var(--pid-accent); }
.st-key-pid_inputs [data-testid="stFileUploaderDropzoneInstructions"] :is(span, small) {
    color: var(--pid-muted);
    font-size: .95rem;
}
.st-key-pid_inputs [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"] {
    min-height: 2.65rem;
    padding-inline: .85rem;
    color: #142c4e;
    background: var(--pid-accent);
    border-color: transparent;
    font-size: .97rem;
    font-weight: 760;
}
.st-key-pid_inputs [data-testid="stFileUploaderDropzone"] [data-testid="stBaseButton-secondary"]:hover {
    background: #d7f3ff;
}
.st-key-pid_inputs [data-testid="stFileUploader"] button[aria-label] { color: var(--pid-text); }
.st-key-pid_inputs [data-testid="stFileChip"]:not([aria-invalid="true"]) { background: var(--pid-raised); }
.st-key-pid_inputs [data-testid="stFileChip"]:not([aria-invalid="true"]) [data-testid="stFileChipName"] {
    color: var(--pid-text);
    font-size: 1rem;
}
.st-key-pid_inputs [data-testid="stFileChip"]:not([aria-invalid="true"]) [data-testid="stFileChipName"] + div {
    color: var(--pid-muted);
    font-size: .85rem;
}
.pid-upload-hint, .st-key-pid_scan_status {
    padding: 1rem 1.2rem;
    border: 1px solid var(--pid-border);
    border-radius: .85rem;
    background: var(--pid-surface);
    color: var(--pid-muted);
    font-size: 1rem;
    line-height: 1.5;
}
.pid-upload-hint { margin: .15rem 0 0; border-inline-start: .23rem solid var(--pid-cyan); }
.st-key-pid_scan_status { border-inline-start: .23rem solid var(--pid-mint); }
.pid-scan-heading {
    margin: 0;
    color: var(--pid-text);
    font-size: 1.2rem;
    font-weight: 750;
}
.st-key-pid_scan_status [data-testid="stProgress"] p {
    color: var(--pid-muted);
    font-size: 1rem;
    font-variant-numeric: tabular-nums;
}
.st-key-pid_scan_status [data-testid="stProgressBarTrack"] {
    min-height: .6rem;
    background: var(--pid-inset);
}
.st-key-pid_scan_status [data-testid="stProgressBarTrack"] > div {
    background: linear-gradient(90deg, #69d6ff, #81efc9);
}
.pid-stats {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: .8rem;
    margin: .4rem 0 0;
    padding: 0;
}
.pid-stats > div {
    display: flex;
    flex-direction: column;
    gap: .3rem;
    padding: .95rem 1.2rem 1rem;
    border: 1px solid var(--pid-border);
    border-radius: .9rem;
    background: var(--pid-surface);
    color: var(--pid-cyan);
}
.pid-stats > div:nth-child(2) { color: var(--pid-mint); }
.pid-stats > div:nth-child(3) { color: var(--pid-gold); }
.pid-stats dt { color: var(--pid-muted); font-size: 1rem; font-weight: 650; }
.pid-stats dd {
    order: -1;
    margin: 0;
    font: 760 clamp(1.65rem, 3vw, 2.35rem)/1.1 var(--pid-font);
    font-variant-numeric: tabular-nums;
}
.st-key-pid_results [role="tablist"] { gap: .4rem; padding: .22rem; }
.st-key-pid_results [role="tablist"]::after { background: var(--pid-border); }
.st-key-pid_results [role="tab"] {
    height: auto;
    min-height: 2.85rem;
    padding: .6rem .95rem;
    border: 1px solid transparent;
    border-radius: .62rem;
    color: var(--pid-muted);
}
.st-key-pid_results [role="tab"] p { font-size: 1.06rem; font-weight: 680; }
.st-key-pid_results [role="tab"]:hover { background: var(--pid-raised); color: var(--pid-text); }
.st-key-pid_results [role="tab"][aria-selected="true"] {
    border-color: #669dbe;
    color: var(--pid-cyan);
    background: var(--pid-raised);
}
.st-key-pid_results [data-testid="stSelectbox"] [role="group"]:has(input[role="combobox"]),
.st-key-pid_results [data-testid="stSelectbox"] [data-baseweb="select"] > div {
    min-height: 2.75rem;
    color: var(--pid-text);
    background: var(--pid-inset);
    border: 1px solid var(--pid-border);
    border-radius: .6rem;
}
.st-key-pid_results [data-testid="stSelectbox"] :is(input, button) {
    color: var(--pid-text);
    font-size: 1rem;
}
.st-key-pid_results [data-testid="stSelectbox"] :is([role="group"], [data-baseweb="select"] > div):focus-within {
    border-color: var(--pid-cyan);
}
.st-key-pid_results [data-testid="stSelectbox"] { max-width: 21rem; }
[data-testid="stSelectboxVirtualDropdown"] {
    background: #142d51;
    color: #f2f7ff;
    border: 1px solid #466997;
}
[data-testid="stSelectboxVirtualDropdown"] [role="option"] { color: #f2f7ff; font-size: 1rem; }
[data-testid="stSelectboxVirtualDropdown"] [role="option"]:is([data-hovered], [data-focused], [aria-selected="true"]) {
    background: #24466f;
}
.st-key-pid_quantities {
    max-width: 53rem;
    padding: clamp(1rem, 2.4vw, 1.6rem);
    border: 1px solid var(--pid-border);
    border-radius: 1rem;
    background: var(--pid-surface);
}
.st-key-pid_quantities h2 { padding-block: 0; }
.st-key-pid_quantities [data-testid="stDownloadButton"] { display: flex; justify-content: flex-end; }
.st-key-pid_quantities [data-testid="stDownloadButton"] button {
    min-height: 2.8rem;
    padding-inline: 1rem;
    color: #112d33;
    background: var(--pid-mint);
    border-color: transparent;
    font-size: 1rem;
    font-weight: 760;
}
.st-key-pid_quantities [data-testid="stDownloadButton"] button:hover:not(:disabled) { background: #affde3; }
.st-key-pid_quantities [data-testid="stDownloadButton"] button:disabled {
    color: var(--pid-muted);
    background: var(--pid-raised);
}
.pid-quantity-table {
    width: 100%;
    max-height: min(32rem, 68vh);
    overflow: auto;
    border: 1px solid var(--pid-border);
    border-radius: .75rem;
    background: var(--pid-inset);
    color: var(--pid-text);
    scrollbar-color: #6289b4 var(--pid-inset);
}
.pid-quantity-table table {
    width: 100%;
    table-layout: fixed;
    border-collapse: separate;
    border-spacing: 0;
    font: 530 1.04rem/1.5 var(--pid-font);
}
.pid-quantity-table col.pid-quantity-column { width: clamp(5.3rem, 16vw, 7.2rem); }
.pid-quantity-table :is(th, td) {
    padding: .72rem clamp(.55rem, 2vw, 1rem);
    border-bottom: 1px solid #34547e;
    text-align: left;
    overflow-wrap: anywhere;
}
.pid-quantity-table :is(th, td):last-child {
    text-align: center;
    border-inline-start: 1px solid #34547e;
}
.pid-quantity-table thead th {
    position: sticky;
    top: 0;
    background: var(--pid-raised);
    color: var(--pid-cyan);
    font-weight: 730;
}
.pid-quantity-table tbody tr:nth-child(even) { background: #1a355a; }
.pid-quantity-table tbody tr:hover { background: #244667; }
.pid-quantity-table tbody tr:last-child td { border-bottom: 0; }
.pid-quantity-table tbody tr.pid-other-row { background: #24395f; font-weight: 720; }
.pid-quantity-table .pid-quantity-value {
    display: inline-block;
    min-width: 2.45rem;
    padding: .12rem .45rem;
    border-radius: .38rem;
    color: var(--pid-mint);
    background: #225653;
    font-weight: 750;
    font-variant-numeric: tabular-nums;
}
.pid-other-row .pid-quantity-value { color: var(--pid-gold); background: #534632; }
@media (max-width: 760px) {
    [data-testid="stMainBlockContainer"] { padding-top: 4rem; }
    .pid-hero { grid-template-columns: minmax(0, 1fr); }
    .pid-schematic { display: none; }
    .st-key-pid_inputs [data-testid="stHorizontalBlock"] { flex-direction: column; gap: .75rem; }
    .st-key-pid_inputs [data-testid="stColumn"] { width: 100%; flex: 1 1 auto; min-width: 0; }
}
@media (max-width: 520px) {
    .pid-stats { gap: .45rem; }
    .pid-stats > div { padding: .75rem .6rem; }
    .pid-stats dt { font-size: .875rem; }
    .st-key-pid_results [role="tab"] { padding-inline: .65rem; }
    .st-key-pid_results [role="tab"] p { font-size: 1rem; }
    .st-key-pid_quantities [data-testid="stHorizontalBlock"] { flex-direction: column; gap: .4rem; }
    .st-key-pid_quantities [data-testid="stColumn"] { width: 100%; flex: 1 1 auto; min-width: 0; }
    .st-key-pid_quantities [data-testid="stDownloadButton"] { justify-content: flex-start; }
}
</style>
"""


def display_quantities(rows):
    headers = "".join(f'<th scope="col">{escape(title)}</th>' for title in EXCEL_COLUMNS)
    table_rows = []
    for item_name, quantity in rows:
        row_class = ' class="pid-other-row"' if item_name == "Other" else ""
        table_rows.append(
            f'<tr{row_class}><td>{escape(item_name)}</td>'
            f'<td><span class="pid-quantity-value">{quantity:d}</span></td></tr>'
        )
    st.html(
        '<div class="pid-quantity-table" tabindex="0" role="region" aria-label="Detected quantities">'
        '<table><colgroup><col><col class="pid-quantity-column"></colgroup>'
        f'<thead><tr>{headers}</tr></thead><tbody>{"".join(table_rows)}</tbody></table></div>'
    )


def display_results(result, drawing_bytes, drawing_key):
    named_types = {item.code for item in result.items if item.code != OTHER_CODE}
    st.html(
        '<dl class="pid-stats" aria-label="Scan summary">'
        f'<div><dt>Pages scanned</dt><dd>{result.pages:,}</dd></div>'
        f'<div><dt>Symbols detected</dt><dd>{len(result.items):,}</dd></div>'
        f'<div><dt>Types identified</dt><dd>{len(named_types):,}</dd></div>'
        '</dl>'
    )
    with st.container(key="pid_results"):
        review, quantities = st.tabs(["Drawing review", "Quantities & Excel"])
        with review:
            display_detection_review(result, drawing_bytes, drawing_key)
        with quantities, st.container(key="pid_quantities"):
            rows = summarize_items(result.items)
            heading, export = st.columns([3, 2], vertical_alignment="center")
            with heading:
                st.subheader("Detected quantities")
            with export:
                st.download_button(
                    "Generate Excel", lambda: excel_bytes(rows, result.pages),
                    file_name="PID_detected_quantities.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary", disabled=not result.items, on_click="ignore",
                    icon=":material/download:",
                )
            st.caption("Scanned at three zoom levels. Other counts symbols without a confirmed name.")
            if result.raster_pages:
                scanned_word = "page" if result.raster_pages == 1 else "pages"
                st.caption(f"Image-based detection ran on {result.raster_pages} {scanned_word}. "
                           "Counts from scanned areas are estimates.")
            if result.tesseract_labels:
                st.caption(f"Tesseract recovered {result.tesseract_labels} printed sizes.")
            if not result.items:
                st.info("The scan returned zero matches.")
            display_quantities(rows)


def main():
    st.set_page_config(page_title="P&ID Analyzer", layout="wide")
    st.html(APP_STYLE)
    st.html(f"""
        <section class="pid-hero" aria-labelledby="pid-title">
            <div>
                <span class="pid-version">{APP_VERSION}</span>
                <h1 id="pid-title">P&amp;ID Analyzer</h1>
                <p>Detect symbols in P&amp;ID drawings, review their locations,
                   and export the quantities to Excel.</p>
            </div>
            <div class="pid-schematic" aria-hidden="true">
                <span class="pid-pipe-feed"></span>
                <span class="pid-pipe-branch"></span>
                <span class="pid-node pid-node-valve"></span>
                <span class="pid-node pid-node-instrument"></span>
                <span class="pid-node pid-node-vessel"></span>
            </div>
        </section>
    """)
    with st.container(key="pid_inputs"):
        st.subheader("Upload PDFs")
        left, right = st.columns(2)
        with left, st.container(key="pid_legend_card"):
            legend = st.file_uploader("Legend PDF", type=["pdf"], key="pid_legend")
        with right, st.container(key="pid_drawing_card"):
            drawing = st.file_uploader("P&ID drawing PDF", type=["pdf"], key="pid_drawing")
    if legend is None or drawing is None:
        if legend is not None:
            hint = "Legend uploaded. Add the P&ID drawing to start the scan."
        elif drawing is not None:
            hint = "Drawing uploaded. Add its legend to start the scan."
        else:
            hint = "The scan starts automatically when both PDFs are uploaded."
        st.html(f'<p class="pid-upload-hint" role="status">{escape(hint)}</p>')
        return
    if not MODEL_PATH.is_file():
        st.error("Place pid_symbols.onnx in the same folder as this Python file.")
        return
    if max(legend.size,drawing.size)>MAX_FILE_MB*1024**2:
        st.error(f"Upload PDFs smaller than {MAX_FILE_MB} MB each.")
        return
    legend_bytes,drawing_bytes=legend.getvalue(),drawing.getvalue()
    try:
        model=MODEL_PATH.read_bytes()
    except OSError as error:
        st.error(f"Could not open pid_symbols.onnx. {error}")
        return
    if hashlib.sha256(model).hexdigest()!=MODEL_SHA256:
        st.error("Use the pid_symbols.onnx file supplied with this update.")
        return
    report_key = (APP_VERSION, *(hashlib.sha256(x).hexdigest() for x in (legend_bytes, drawing_bytes, model)))
    cached = st.session_state.get("pid_report")
    if cached is None or cached[0] != report_key:
        st.session_state.pop("pid_report", None)
        scan_slot = st.empty()
        with scan_slot.container():
            with st.container(key="pid_scan_status"):
                st.html('<p class="pid-scan-heading">Scanning drawing</p>')
                progress = st.progress(0, text="Preparing PDFs")
        try:
            result = analyze_document(
                legend_bytes, drawing_bytes, model,
                lambda done, total, stage: progress.progress(done / total, text=stage),
            )
        except Exception as error:
            scan_slot.empty()
            st.error(f"Could not analyze these PDFs. {error}")
            return
        st.session_state["pid_report"] = (report_key, result)
        scan_slot.empty()
    else:
        result = cached[1]
    display_results(result, drawing_bytes, report_key[2])


if __name__=="__main__":
    main()
