from PIL import Image

# 1) Load your 32×32 (or high-res) PNG using forward-slashes:
src = Image.open('C:/Users/nelav/OneDrive/Desktop/In Design Script/extract_app_py/ico_extract_app512x512.png')

# 2) Define the sizes you want embedded in the .ico
sizes = [(16,16), (32,32), (48,48), (256,256)]

# 3) Save the multi-size icon
src.save('app_icon.ico', sizes=sizes)
