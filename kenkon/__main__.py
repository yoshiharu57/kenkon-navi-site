from .cli import main

# 大きな PDF を複数のプロセスで読むとき（pdftext._parallel）、Windows ではこのファイルが子のプロセスでも読み込まれる。
# そのとき main() をもう一度動かさないよう、直接実行したときだけ動かす。
if __name__ == "__main__":
    main()
