from PIL import Image

img = Image.open('icon.png')
# Создаём иконку с несколькими размерами
sizes = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
img.save('icon.ico', format='ICO', sizes=sizes)
print("icon.ico создан!")