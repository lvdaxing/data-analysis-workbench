#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把切分版（index.html + style.css + app.js + lib/xlsx.full.min.js）
打包成单文件 dist/index.html，用于发给别人"双击就能用"。

用法：python3 build.py        → 输出 ../dist/index.html
"""
import os

HERE = os.path.dirname(os.path.abspath(__file__))
OUT_DIR = os.path.join(HERE, '..', 'dist')


def read(name):
    with open(os.path.join(HERE, name), encoding='utf-8') as f:
        return f.read()


def main():
    html = read('index.html')
    css = read('style.css')
    xlsx = read('lib/xlsx.full.min.js')
    app = read('app.js')
    # 扩展功能模块（顺序固定：加工 / 重塑 / 输出 / 业务）
    feat_files = ['feat_transforms.js', 'feat_reshape.js',
                   'feat_output.js', 'feat_biz.js']
    feat_inline = '\n'.join('<script>\n' + read(f) + '\n</script>' for f in feat_files)

    # 把外部引用替换成内联
    html = html.replace('<link rel="stylesheet" href="style.css">',
                        '<style>\n' + css + '\n</style>')
    html = html.replace('<script src="lib/xlsx.full.min.js"></script>',
                        '<script>\n' + xlsx + '\n</script>')
    html = html.replace('<script src="app.js"></script>',
                        '<script>\n' + app + '\n</script>')
    # 扩展模块 script 标签也一并内联（第一个标签位置放全部，其余清空）
    for i, f in enumerate(feat_files):
        html = html.replace('<script src="' + f + '"></script>',
                            feat_inline if i == 0 else '')

    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, 'index.html')
    with open(out, 'w', encoding='utf-8') as f:
        f.write(html)
    print('built:', os.path.abspath(out), round(os.path.getsize(out) / 1024), 'KB')


if __name__ == '__main__':
    main()
