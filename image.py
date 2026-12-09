import cv2
import numpy as np
import pandas as pd
from skimage.measure import label, regionprops
from skimage.segmentation import clear_border
from skimage.color import label2rgb
from pathlib import Path
import matplotlib.pyplot as plt
from template import Template

SCALE = 50 #in nm
LENGTH = 177 #in pixels

CALIBRATION = SCALE / LENGTH

file = Path('TEM DATA/TEM_2/tem_2.jpg')
image = cv2.imread(file, cv2.IMREAD_GRAYSCALE)

_, width = image.shape

cropped = image[:width, :]
cv2.imwrite(file.with_stem(f'cropped_{file.stem}'), cropped)


local_background = cv2.GaussianBlur(cropped, ksize=(0, 0), sigmaX=10)
contrast = cv2.subtract(cropped, local_background)

cv2.imwrite(file.with_stem(f'local_bg_{file.stem}'), local_background)

select = 10
_, particles = cv2.threshold(contrast, select, 255, cv2.THRESH_BINARY)

SIZE = 13
kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (SIZE, SIZE))
particles = cv2.morphologyEx(particles, cv2.MORPH_OPEN, kernel)

cv2.imwrite(file.with_stem(f'new_{file.stem}'), particles)

labeled = label(particles, connectivity=2)
labeled = clear_border(labeled)


#overlay = label2rgb(labeled, colors=['red', 'blue', 'yellow', 'green'], image=cropped, bg_label=0, bg_color=None, alpha=0.6)
overlay = label2rgb(labeled, colors=['red'], image=cropped, bg_label=0, bg_color=None, alpha=0.6)

#cv2.imwrite(file.with_stem(f'overlay_{file.stem}'), overlay)

plt.imshow(overlay)
plt.axis('off')
#plt.show()
plt.imsave(file.with_stem(f'overlay_{file.stem}'), overlay)

data = []
MIN = 1
for particle in regionprops(labeled):
    bottom, left, top, right = particle.bbox

    diameter = f'{particle.equivalent_diameter_area * CALIBRATION:.3f}'
    if float(diameter) < MIN:
        continue
    print(particle.label, diameter)
    data.append({'Particle (N)': particle.label,
                 'Particle Size (nm)': diameter})

sample_id = 200130000
df = pd.DataFrame(data)
df['Particle Size (nm)'] = pd.to_numeric(df['Particle Size (nm)'])
df.to_excel(f'TEM DATA/{sample_id}.xlsx', header=False, index=False)

path = Path('TEM DATA')
#template = Template(path)
#template.create_sheets()#'''