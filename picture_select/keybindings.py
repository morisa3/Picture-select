# -*- coding: utf-8 -*-
"""快捷鍵綁定。要改按鍵只需修改 build_keymap()。"""
from .utils import is_text_input


def build_keymap(app):
    """單鍵快捷鍵：游標在輸入框時不作用。"""
    b, v = app.browser, app.viewer
    return {
        ("<Left>", "<a>", "<A>"): b.prev,
        ("<Right>", "<d>", "<D>"): b.next,
        ("<Home>",): b.first,
        ("<End>",): b.last,
        ("<BackSpace>", "<Alt-Up>"): b.go_up,
        ("<space>",): app.act_defect,
        ("<g>", "<G>"): app.act_good,
        ("<f>", "<F>"): app.act_far,
        ("<n>", "<N>"): app.act_near,
        ("<l>", "<L>"): app.act_seq,
        ("<Delete>",): app.act_clear,
        ("<w>", "<W>"): app.table.prev,
        ("<s>", "<S>"): app.table.next,
        ("<u>", "<U>"): app.next_empty_row,
        ("<plus>", "<equal>", "<KP_Add>"): lambda: v.zoom_by(1.25),
        ("<minus>", "<KP_Subtract>"): lambda: v.zoom_by(1 / 1.25),
        ("<Key-0>", "<KP_0>"): v.fit,
    }


def build_global_keymap(app):
    """組合鍵：任何時候都作用。"""
    return {
        ("<Control-o>", "<Control-O>"): app.open_excel,
        ("<Control-s>", "<Control-S>"): app.save_excel,
        ("<Control-z>", "<Control-Z>"): app.undo,
        ("<Control-f>", "<Control-F>"): app.browser.focus_filter,
        ("<F5>",): lambda: app.browser.refresh(keep=True),
        ("<F1>",): app.show_help,
    }


def bind_all(app):
    root = app.root
    # 清單/表格本身的預設按鍵 (空白鍵、左右鍵…) 會先執行，所以也直接綁在元件上並中斷
    override = (app.browser.listbox, app.table.tree)

    def guard(func):
        def handler(event):
            if is_text_input(event.widget):
                return None
            func()
            return "break"
        return handler

    for seqs, func in build_keymap(app).items():
        h = guard(func)
        for seq in seqs:
            root.bind_all(seq, h)
            for w in override:
                w.bind(seq, h)

    for seqs, func in build_global_keymap(app).items():
        for seq in seqs:
            root.bind_all(seq, lambda e, f=func: (f(), "break")[1])

    root.bind_all("<Escape>", lambda e: app.browser.focus_list())
