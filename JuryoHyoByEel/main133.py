
import eel
import glob


eel.init("C:\\Users\\tana9\\Documents\\Python Scripts\\133AnamorphicResizer\\view")

@eel.expose
def setDir(dirPocket):
    global imgs
    if dirPocket == "Znas":
        dirx = "Z:\\A6300_Divide_Queue\\**\\*.JPG"
    elif dirPocket == "Gsd":
        try:
            dirx = "E:\\DCIM\\**\\*.JPG"
        except:
            try:
                dirx = "E:\\DCIM\\**\\*.JPG"
            except:
                pass
    imgs = glob.glob(dirx, recursive=True)

    

web_app_options = {
    "chromeFlags": [
            "--start-fullscreen",
            "--allow-file-access-from-files",
            # "--window-size=800,480"
    ]
}

eel.start("start.html", size=(2560, 1440), suppress_error=True, options=web_app_options)
