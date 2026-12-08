import cv2
import numpy as np
import pandas as pd
from skimage.measure import label, regionprops
from skimage.color import label2rgb
from pathlib import Path
import matplotlib.pyplot as plt
from template import Template

SCALE = 50 #in nm
LENGTH = 177 #in pixels

CALIBRATION = SCALE / LENGTH


file = Path('TEM DATA/TEM_2/tem_2.jpg')
image = cv2.imread(file, cv2.IMREAD_GRAYSCALE)

#print(image)
#np.savetxt('TEM DATA/tem_0.txt', image, fmt='%d')

#x, y, w, h = cv2.selectROI('Select Region', image)
#cv2.destroyAllWindows()
cropped = image[:-64, :]
cv2.imwrite(file.with_stem(f'cropped_{file.stem}'), cropped)

size = 3
denoised = cv2.GaussianBlur(cropped, ksize=(size, size), sigmaX=0)
cv2.imwrite(file.with_stem(f'denoised_{file.stem}'), denoised)

_, final_image = cv2.threshold(denoised, 245, 255, cv2.THRESH_BINARY)

cv2.imwrite(file.with_stem(f'new_{file.stem}'), final_image)

labeled, size = label(final_image, connectivity=2, return_num=True)
print(np.count_nonzero(labeled))
print(labeled.max())

overlay = label2rgb(labeled, colors=['red'] ,image=cropped, bg_label=0, bg_color=None, alpha=0.6 )

#cv2.imwrite(file.with_stem(f'overlay_{file.stem}'), overlay)

plt.imshow(overlay)
plt.axis('off')
#plt.show()
plt.imsave(file.with_stem(f'overlay_{file.stem}'), overlay)

data = []

for particle in regionprops(labeled):
    diameter = f'{particle.equivalent_diameter_area * CALIBRATION:.3f}'
    print(particle.label, diameter)
    data.append({'Particle (N)': particle.label,
                 'Particle Size (nm)': diameter})

sample_id = 200130000
df = pd.DataFrame(data)
df['Particle Size (nm)'] = pd.to_numeric(df['Particle Size (nm)'])
df.to_excel(f'TEM DATA/{sample_id}.xlsx', header=False, index=False)

path = Path('TEM DATA')
template = Template(path)
template.create_sheets()#'''