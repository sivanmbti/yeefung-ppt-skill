from pathlib import Path
import sys
sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'scripts'))
from fill import paragraph,paragraph_align
assert paragraph(['First sentence','Second sentence.'])=='First sentence. Second sentence.'
for text in ['LOONG RC 可横移和原地转向。','两款车型均适配 LD3 集装器。','车辆在塔内分层停放。']:
 assert paragraph_align(text)=='just'
for text in ['Check the aisle width.','Check the width of 优塔 before installation.','U2000 / U6800']:
 assert paragraph_align(text)=='l'
