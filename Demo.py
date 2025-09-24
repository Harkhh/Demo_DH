import pyperclip
import qrcode

def main():
	# 从剪贴板读取链接
	link = pyperclip.paste()
	print(f"剪贴板内容: {link}")

	# 生成二维码并直接展示
	img = qrcode.make(link)
	img.show()  

if __name__ == "__main__":
	main()
