"""
Sistema CR – Itaipu Binacional
"""
from __future__ import annotations
import io, os, re, copy, zipfile, tempfile, base64
from datetime import datetime

import streamlit as st
import pdfplumber
import openpyxl
from docx import Document
from lxml import etree

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Sistema CR – Itaipu",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Custom CSS  (paleta Itaipu Binacional) ────────────────────────────────────
# Cores institucionais: azul profundo #003DA5 · azul médio #0066B3 · verde #00A651
st.markdown("""
<style>
/* ── Fundo principal: branco institucional ── */
[data-testid="stAppViewContainer"] { background: #F4F8FC; }
[data-testid="stHeader"]           { background: #003DA5; border-bottom: 2px solid #0055BF; }

/* ── Sidebar: azul profundo Itaipu ── */
[data-testid="stSidebar"] {
    background: #003DA5;
    border-right: 2px solid #0055BF;
}
[data-testid="stSidebar"] * { color: #FFFFFF !important; }
[data-testid="stSidebar"] .stTextInput input {
    background: #0050C8; color: #fff; border: 1px solid #4d8fe0;
}
[data-testid="stSidebar"] hr { border-color: #4d8fe0; }

/* ── Tipografia ── */
.block-container { padding-top: 1.5rem; }
h1 { color: #003DA5 !important; }
h2, h3 { color: #003DA5 !important; }
p, li, label { color: #1a1a2e; }

/* ── Abas ── */
.stTabs [data-baseweb="tab-list"] { gap: 8px; border-bottom: 2px solid #003DA5; }
.stTabs [data-baseweb="tab"] {
    background: #E8F0FA; border-radius: 6px 6px 0 0;
    color: #003DA5; font-weight: 600;
}
.stTabs [aria-selected="true"] {
    background: #003DA5 !important; color: #FFFFFF !important;
}

/* ── Métricas ── */
div[data-testid="stMetricValue"] { font-size: 2rem; color: #003DA5; }
div[data-testid="stMetricLabel"] { color: #0066B3; }

/* ── Botão primário: verde Itaipu ── */
.stButton > button[kind="primary"] {
    background: #00A651; border: none; color: #fff; font-weight: 700;
}
.stButton > button[kind="primary"]:hover { background: #008A44; }

/* ── Botão secundário ── */
.stButton > button:not([kind="primary"]) {
    border: 2px solid #003DA5; color: #003DA5;
}
.stButton > button:not([kind="primary"]):hover {
    background: #003DA5; color: #fff;
}

/* ── Cards / containers ── */
[data-testid="stExpander"] { border: 1px solid #C5D9F2; border-radius: 8px; }
</style>
""", unsafe_allow_html=True)

# ── Constants ─────────────────────────────────────────────────────────────────
W_NS       = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# ── Templates CR embutidos (base64) ────────────────────────────────────────────
_TEMPLATES = {
    "04-37": (
        "CR - 04_37_TBT_{mm}_{yyyy}.docx",
        base64.b64decode(
            b"" +
            b"UEsDBBQABgAIAAAAIQBpER3UbwEAAM8FAAATAAgCW0NvbnRlbnRfVHlwZXNdLnhtbCCiBAIooAACAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC0lMtuwjAQ" +
            b"RfeV+g+Rt1Vi6KKqKgKLPpYtUukHGHsSrPol27z+vmMCUYWAqAU2keKZe+8ZJ/ZgtNIqW4AP0pqS9IseycBwK6SpS/I1ecsf" +
            b"SRYiM4Ipa6AkawhkNLy9GUzWDkKGahNKMovRPVEa+Aw0C4V1YLBSWa9ZxFdfU8f4N6uB3vd6D5RbE8HEPCYPMhy8QMXmKmav" +
            b"K1xuSJypSfbc9KWokkid9GmdHlR4UGFPwpxTkrOIdbowYo8r3zIVqNz0hJl04Q4bjiSkyvGAre4DN9NLAdmY+fjONHbRpfWC" +
            b"CsvnGpXFaZsDnLaqJIdWn9yctxxCwK+kVdFWNJNmx3+UI8S1gnB5isa3Ox5iRME1ALbOnQhLmH5ejeKXeSdIhbkTNlVweYzW" +
            b"uhMi4pmF5tk/m2NjcyoSO8feuoB3gP/H2Lsjm9Q5DuzAR3n6r2sT0frs+SDdBgLEX7P5PESrz45vbA6E0811PPwBAAD//wMA" +
            b"UEsDBBQABgAIAAAAIQCZVX4F/gAAAOECAAALAAgCX3JlbHMvLnJlbHMgogQCKKAAAgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAArJJNSwMxEIbvgv8hzL07" +
            b"2yoi0t1eROhNZP0BQzL7gZsPkqm2/94oii7UtYceM3nnyTND1pu9HdUrxzR4V8GyKEGx094MrqvguXlY3IJKQs7Q6B1XcOAE" +
            b"m/ryYv3EI0luSv0QksoUlyroRcIdYtI9W0qFD+zyTeujJcnH2GEg/UId46osbzD+ZkA9YaqtqSBuzRWo5hD4FLZv20Hzvdc7" +
            b"y06OPIG8F3aGzSLE3B9lyNOohmLHUoHx+jGXE1IIRUYDHjdanW7097RoWciQEGofed7nIzEntDzniqaJH5s3Hw2ar/KczfU5" +
            b"bfQuibf/rOcz862Ek49ZvwMAAP//AwBQSwMEFAAGAAgAAAAhAKvrHEEhFgAACNAAABEAAAB3b3JkL2RvY3VtZW50LnhtbOxd" +
            b"y2/jSHq/B8j/IOi0A4wtFp9FZ9sLPj3auCVDUncGudESbTMjiQJF2e655jDIAjkt9pJrDnPOdY/rfyxVxYf5fktmd7uBNimy" +
            b"6quvqn7fq17845+eN+vBo+nsLXv7YQjOqeHA3C7tlbW9/zD8tNDP4HCwd43tyljbW/PD8Iu5H/7p8p//6Y9PFyt7ediYW3eA" +
            b"SGz3F0+75Yfhg+vuLkaj/fLB3Bj78421dOy9feeeL+3NyL67s5bm6Ml2ViOaAhS52zn20tzvUXmKsX009kOf3PK5GrWVYzyh" +
            b"zJggO1o+GI5rPr/SALWJcCNxBNOE6AaEUA1pkCbF1CbFjzBXKUJsI0KIqxQlrhmljMrxzSjRaUpCM0pMmhJsRikFp00a4PbO" +
            b"3KKXd7azMVz007kfbQznl8PuDBHeGa51a60t9wuiSfEBGcPa/tKAI5QrpLBhVrUpCKONvTLXzCqgYn8YHpzthZ//LMyPWb/w" +
            b"8vuXMIe5rlYsKk4cmc/ueu8GeZ0qbedlV33FQlpt5Jhr1I72dv9g7ULtsGlKDb18CIg8FjXA42YdpHvagYqilqfaVK8bXglW" +
            b"Yd/vu83a47yYIqAq9CYmEeaowkK8zICTDULwa8GNmibSuKCi8gkI0CkC/NKsaCwCGtCnMVq+SjemY1UUq4CO1yuYjvXasKCi" +
            b"DkwyEyGwOtQiQTMBH/iCs0do7Vfu6qEeuaCPRjiv4RoPxj4UGo/iXUVFEFBkIxQ9gK3tZajPME2zXqNxIcEvm0gf7u7bCeqV" +
            b"Yx92r9SsdtTGryr7CTtPNWj5Ah9VQvt2zMwfjB3S5Jvlxfh+azvG7RpxhMR3gCRwQHoA/0VAxhdyaz6T5xg//s3dGt+sDgOs" +
            b"EoeXyAm8tVdf8NW9XfuXG8e/mbtf1ojmxaOBwLLA5U1wz6+HIz/Bv6GXSA0BSoRgiO7dLzvE0urZCFOMtysvDSdkJ5BRFZHz" +
            b"Sn7Zu6AwXN21iXPsf/0w5MnNzliivBS+X9prG5kjivzzSK3NO7d57lvbde1N8/yOdf/Qonhru7dW5k9tCXxuSmCU6orb9bXx" +
            b"xT7gOnl9dmc9m6uw165t+5egMApohOqd5ezdmY3xgH+ujegv8lKx14cNDlKC97EHW/snGYUpPo9b+3PwK2QwBOaVY63w7T26" +
            b"IhoDgjCe4zz+Yk8Fms94yoGstEBgM57SkIFZjxk2kwYLhOzHWUSgyLxWL6iV66CXKJ5bzXAf8TxHsyiGQ4J+sTMcY4zahBNV" +
            b"oEuK/xQ5uC5+Kvj/cPPh7AvSx7JGc4JMRN11/BZ0fjKjgAU8HXARpFh6f4NfgaBDkYApIca4SvOdsQ3okTqh+4+mcx/qD8dE" +
            b"Uajj+hBaRsAWF76VfbjtTPgAXQn7r9yQX16td7EmZymB0RhBLG7yeI95j1Tzzjis3cgbQt0vJK1jb1CJ946xe/Bqh5lHdUJJ" +
            b"bk1keE3cJl61PQqObm/dPXpt7JcWMncLa2PuBxPzaTCzN8bWJ/JrUARB4cjPPfL5wNd0lRmoSbzKsa2qDGWg01K9KlvEaGCN" +
            b"jpjAxXtd/GF4xvoC2qzudNDhscqjn3VJbu0bx7bvCsk/XfjuP7rdoSqtra05WFl7d0GQiO/k8O46vMPNOSTW+cLYLh9sB7c5" +
            b"L7EsJ1LBC3Nlka7gZKSxVKDg1t1doP7BYzl42AVQPLLIzHCw/IJ6nAW4bzCzKNHdnbl0NS8pVt7DAe6m4QDLxHBw6+tblHJl" +
            b"IzkYYH8aaeetsUHAG28MJM/AT7CcPF7hPrOWuoNe4zobF6QX/SfXyEHcBwFvg3iJRCmkRYsLa1tEhJSKfOXBwUl7jeWkdtbS" +
            b"PTgmoobuLnYhW+iuNbXt441FtBL+gZqioGOCFDg9brtU9tu1tdOt9RrXGt8PnAtzc2sicghqSNiWSE27iObOsbZEWxsXe9cx" +
            b"3eUDvr1DOWcIQZh05AUp5pUy/rUnwmVcPN85G3xFzu3gmYDsiw8yA0O2CK+j19w75D5cmchK4BtsTJYu6Tfj8XrvMxMk8bnx" +
            b"yie36D9JEenk6G8PYZ6EEvkNBRfLcqAdiWXwbJf3N2EbeUEgqqrENvoKrMAAbi3fwY7ZNf9pRWsFWIHSBUY6uep2jVvPgTRu" +
            b"g2RYj2PyO3uPvSba95ryUiBFF9iogFjaBLLEluMOw+Bhgh+zAw6JzGdj6fsZUUvCEScn1M6vehuQPik2C3mpEZOXijZZzKaE" +
            b"4QAyicwh/4TCme8JFtDEuiNwW3bIczKdR6QLBkVlFDCo/awpnxbjz9N/eWsmE2X4UCjiXXo8b1Zr49aD2aU+/fdOWeq2b9Q6" +
            b"wPGVx8mYG199kl5++1QHNo3br31HS/NPE2X88tfJRQ1+/WDtZE1aUs0Ed76rf1Qh9NVioQJBeV7+z/gxRnVUySzSDMgaGkqa" +
            b"RZ+JmFmMDumERjHTVhImKsRwiiICkcL277RWsRsDBihfuEpghjvGS1EVlMr4kyqpp5DyhlKjatc95k6bL7ST6MgaZZSbisvZ" +
            b"wTXyJRpfvIROpmBE5IoSaYpRFDzW0sVwFB+OiQUJuhuNSmuZyKhzjpLp6YgUL0BNBqzWSpulR6RSeA/tg4KHRV4fJdVNDD25" +
            b"ndYiTCrvqS5CJx4yrC7I2Gi1NhL+mxv8SILoKR1t6fdoKksrzY39ylyvrbizgf4EzXxDhCXSnOVEu1X3kKLOe8vcZ2sdV+p9" +
            b"Ym4oDXvL21lvOVsY26VjruzeMjgxH839CeSVFxiQkrxqFMMgEXI9Ft6Fub74A0WDH5BZ6RKPlwC5FieO3rKsdecRHcdQOkNr" +
            b"nUxR+W+ObqxxZTo1xceLC8db13S2iEd7a6x7KzX91dz/+vH4rDE/cnGFFpNsfPGyh0XnRXFA4HROk9RiWaocxYliAPYgwXsU" +
            b"R2qemGRnFQGieKOVBnuP4lJRHK9ChhG/KsOQn+Lri+IgB3n+TEx6HX1Szrr9a29567GzP74/GC+/H+I2p08MKtpNagKoN8x5" +
            b"ctEhe5dIxprxQkKiTliYfVIuIEUBRmCEszg3o28izEBBhi4xACvY9zCjDBG4y70UlSXW3LrOCTSetNpYW2vvOoZrPcbLi+EU" +
            b"XzxCIRN5TjPNcSwt6NidfHeaSeecZjGurKu63PVi3BSwvjOnGcg6LzG68jWpufwUPXKag2ZqYlzJmCDL/cBwNHXG0Ryd8qir" +
            b"EQpHQGMEGdSOx1e8Zr6uzZWW3g896rqqILfgaxCWo4lCA5+gtSxQPPiBE8UzKEKxYEwbX7xsYZF5RpyhaUApdFdGHMDQlr1b" +
            b"8QIJoiFUFR2WDDh+41a8zRgXw1NApb+qqOQNdNRpzbUyufnzBUWdMxR3LkI4QmExe8a9eYge8yDylWYu6o9vjSuCXhBZiZVk" +
            b"7msA/bdidquO7xCLR7KExeWZXErTdIYDJdMelU0uwwdMv5vcIulhoCqrLIH+92FyjzCzxPICgEwiSGZ4mtdRRFBPAUWasAtt" +
            b"I5QP/AU73GPaxNvfHlEWkT4NLFBo37TZYqyPFalw4wrOFS2ecHsGYhh4ajK2nmRH1frAxUxTNHn8UZssGjQK2bZZk51qctOn" +
            b"vRc8DUSZVhOaB1CiRLE6sXqNNE+TvRdZMgBjIhBrXnzx2rXUqvEsJQlQ0zuyajQfCvS7VSvAFiWqHHJOSo7D+K6Gg1v2VD3Z" +
            b"ZjUOSgAkfHKAugQFqPjpW5lEwHJB8+UZTZ4mUy75KTiGDydlcs1qcPRMVKV421gyYATIrr4kaDJtRU6eJ2yIp+p5bWOT3nmU" +
            b"pNvMGKZLSu8qTNXg4/TzedFWzdI2iIfHFdoaFyWNC4o8RXsVMZdaGdAj3qTd2loaL7+//G9qqvbUXNbH2nhjriwjsd+tct0j" +
            b"QBsd2/NqOHlRV+GTGlQIGEUaQp3BDlrUtOqyAkUZR+9vptopimzdxpzXUst0MBDZRi/XB6Cq3byBslN+GheM9uGLl9DJ7Mio" +
            b"i8VKjKxIJespK3u2LBtEPWWebc7RgklJCox4jiQdSTooStFYQUlKRwXH0xuG81uqI5FJ458nUU0CY7fKPhvmmbzlZM+RgSj2" +
            b"bmZTRVNf/jJRxlI3GGQoGQpiyfKEyhiMnL1XjEHICwQlJRD0T5KIQbDNYgyI/vFaYoSUEVhAK8Ixneo0jHxHNjZmxB3Xu9Wn" +
            b"s4mG4DOdlevMOBAF/8yMp5A450c47X2QaKNDlWbIAUtRofEfVmgYTBhARuAK6pcUMV+ae+mNps9R6UcbX2kDbaLNrsbSfDDT" +
            b"JtPP0mdtPB9cL9QspZSKbKGkyDSTiGx5FipA0N7yHC2BFSpMLfmiUCS4xaLYVHy1iarNtJffag+HerH2yaS3IoikR3NrrRoG" +
            b"D5d1jiPye+xkIq5010gPhrM294P58mG7NS1k3X4czEeTZnzlOruZoKnifyvnk/Ob8z8nfPBsqadZRuVZOXGyBq+qkAcaGbV8" +
            b"q6CHC6xbXgqGhd75nPkpOCHwVPLGxBhv3Dk/BQ+Cs48L9FN5eEYUqDfzTZNlLJGZb8O9No191tw3580WeCfC8n57lECqUI/V" +
            b"B5M2X1Sa/2oSzdVWCJfzm5MImT+SWihkGVtvjtIqFfoI5K5rzVFt9Yug2MJ1PfUJnqX38nTONOgYLCfV4h8/TcbKy3/fjKeF" +
            b"RrUqS9HGxeelcly0cUvhejktNJ+5FBP19h2ybh2cJtWZ/OPvHdQnOP++fn1qVqgBflgOEeIZXohLwSg6IvH61891rOn0grlR" +
            b"4lF0MULF06wGdankaLbaU6ONjjyMm+qaZ7dn23Ov45KVFiRNpHkqMXRC6yry4Mhy40r+26uyrVzp+KqaNuPMTRS7UCQ+EXe0" +
            b"eRHnfJHWrU9PLLbRnbDcMcdUyn52zvKIKt7S20DtHZ3nOkNFFcgxcSxnizmn8pygs4ldgAynagLkK4+QNhDziiMtjO8xn0oB" +
            b"LKRPsrR4+a8KTQdEFVACnZi4ACrD6JAcfVjDLPhvyCrqI7YmXa81vXrjlqg3ySDQAEC2s71ALFN1R2+Lia6TzATzCqfRlNDu" +
            b"uNGO5iO8D0h5S+Yhlv/owMHBtdPw4XyntJksFgjdeF6y6vNo3n5FBgtXyL41c+OPN9P5YjrvMYt9br6F9LPU57brNfYkZTqr" +
            b"9fWFUzOoTFPHx/WIuz63nDRbjK/6zODP4zqrEE8utn1uusVMKhl8f2sO5Zk0H1+f3Ugz6epTreWm7/o5whzNn1PsucD0mEXp" +
            b"Zjb93G8w3mjX04GqKTNtMR1ca1fj+bWEPwU1mPzj7wOaQa8GQBTw1UsSfiuKJBBogRJwGhqeUxB1xkAbKNPJ55e/TMbTwVj5" +
            b"OB8AapRYxDKqEHoBhmF4P/wM13cBCcUOdNM9oThSkkmEELaG19b4hXTnmpiB6POnMDXejcGREYNE9PUU5PO/1ZpOkdqJCoOF" +
            b"cCUBH/4wbZpc1W+mtljbWH80mmxTyaAZhFqkqyuc96ALGmRSOyclCBQxsgoyBo9UBBl/423d5gVFAAQLbdZK+pG132u3ETnC" +
            b"gA6uIbBzO5b3ItJ2S7876tSi71qX9WqHkEAkpLV1H1Z+aeKDpcN0WWBhVYUWIEwqA4WWGQ7iQYiGYIkojg7AEhuh8h79xzJd" +
            b"y0JUxXU5TpG2Gqkt+eOFFg8OqmGTfMs6Dc7joPDEiOFpnmMpNrFEnVUpAAEgIvldI2by8j8ftRnyBaTBZLqQBvp4rkjxr2pV" +
            b"xBD+8PnxMNQaBzQjqAKAiU24vCYpLCTf7/6ucJBalq+i8Al7dNrH8Xz+8p9x37WyFslCwJFNXGtgAE2QWF2tsk24J8DwW7AD" +
            b"YEQR8Fm6ns60onHDbCg1OqmgEUb/IM+uf8gHJr54KZ1op/l+YHyOUKcECMgBA6UxRcSP7FdMQcOKp9sUxRRpWXyrMEBWdKiQ" +
            b"OZyofhY0hqbo+OrasEdTYhh/02EYQPrDn1piSWuWHzAGUwKZH5MHIlpN03YSS9R1+7+xSIKhaSDSIhb22GogkddosnggF29l" +
            b"m/T6CMJSWxGDpp8peqKF9yzDomS2SiviWL83WohXIYp5w0AESBLL6XpizR3NU0DWeNKbxYD7urReBcCFW0a7AF6kwq0LwchL" +
            b"78CLdhArcirDdFeaCMUmgM8OueqHRpyIakMnV0xBVWb1COIaqEK/nb42ZDZEZCs6uPcpWAS6zLaHEmDEDCTWLXpUoeTWhRRt" +
            b"MmhGsXCl6HEbDLmlBRMcRVaqRpRcf7iLlSEl8AlZZmUZ8lJiuKumlemZLGM+vM1eeJNYQrLJmwzBbmlyOqGHEVO48raoXzrj" +
            b"gD4vlcXGxuzNK5dSo90125vXreg7D+0oJ5aXx9QZvnjJsmsc9SYUReVoruT89vexlVOOrdA8CmypxNhK5hDn+9jK+9hKHFVP" +
            b"DWZpRV3gRCmBN05WVcEXv6YBxfc1ttKKTtpcVROAng+jMIDhWZVOTNfQqo4gJxSOE78Po2RhLLN1OikEI69w82HXoyg8gHHP" +
            b"ryLgOxpGoWRGkjU9qfVUTuchG1+b8s2B8K0UXOG2yzx8tQZxa4qjk/CdClba893TQQ9BllVJT6ztYERZk3klvrP767YJmI9T" +
            b"D3pkNlUnhWAYMeentBCJjxwdvXYw9zvnx6hdRwE8PmJS1Qja3gN4nPLtA3hGUVheVrAT8R7Al9ia9wA+gaoGBpXjUStyshTH" +
            b"Gws5BlIkrH93ZTt3ZeM7mqphveexOsWxrKpoyWV2nCRIMhff2vEeq39vsbrYCPAdxeqMqkqinPzILKNoiqCLVRXc++qGWl1e" +
            b"fBJVHprbh9atSVaZ9GvPdz9Da4qHGsPKiYNvKMBQKqu0Gm59X0+QRmbjKLpwPKmoYzpjofAQuHakwdvXrlez7lm7pHmN5yRQ" +
            b"9s2RDnZJ+ycm1QzaRZ7K+lhGMmoHfLCZ5FuI2ll8aJgIE1FUZtReurOIUK+qE/22q3uWZmxzYKCmqgAynK+NrjlgAaVQXMkR" +
            b"o5VPTAOvn9srRkatE9Nyu07QNaiB5IeoWYEHgiTGl9HlT1bH33S4KayJhWtz0pmn4fLyYO11M5Nefot/OiOTRFgVQueYHx4s" +
            b"YLbB14HfhtEb6Upq9vngU38FULd/Lcr5xtyt3vzThAXMje8Pxsvvhx5zWOcU1/LPAbT/sGN5/ZE+itEbNTViEiewEqw0FVLB" +
            b"iDHeV3YIA36K4xoxwHOClJgWzfQ/So0Yoe4X0uTs1vA7Hh+CT3XUNVkpdZnprsSRU5wHA0SZTtTxy28vf2uw85mgrpB8B0Yh" +
            b"xXED63VERhMl+cMMRfxnGzVPQpMIpnUVKkJy4SoQaE3VvJHv07lhUWiK/o5kb8DgDOSd6R42x2sEGNvVno3aIsWm2FskURtz" +
            b"YO5d49Zcm0trZQ/MzWCJfH3HcO3zUsWHL7frdGMLQKV1RU5uHRFFQIvk4/Wvjd3p6c+K7ezslYkL9Ke+0vrDb0i/GWoGNsEn" +
            b"h2JNHgBuby7dm5ghiH7X4H6OqWCNDEQvgn3AvQJZf4hod//RwJlde4fK4UkKHxUsTYJibxIQj9N5KpDgx3/3YBoohMTRLHl3" +
            b"Z9tu5Of9wSU//aJQDIqr7AspTuPVyqsAub21V1/IzcpeHjbm1r38fwAAAP//AwBQSwMEFAAGAAgAAAAhAAEzi2wIAQAAtQMA" +
            b"ABwACAF3b3JkL19yZWxzL2RvY3VtZW50LnhtbC5yZWxzIKIEASigAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAArJPLTsMwEEX3SPyDNXvipECFUJ1uUKVuIXyAm0wci/ghewrk7zGtoKmoIhZZzrXm3OPFrNafpmfvGKJ2VkCR" +
            b"5cDQ1q7RVgl4rTY3D8AiSdvI3lkUMGCEdXl9tXrGXlJaip32kSWKjQI6Iv/Ieaw7NDJmzqNNL60LRlIag+Je1m9SIV/k+ZKH" +
            b"MQPKMybbNgLCtrkFVg0e/8N2batrfHL13qClCxX8A3cvSJQ+FxNWBoUkYBRmiQj8sshiTpH4x+InmVIoZlWgocexwGGeql/O" +
            b"WU9pF0/th/EYFlMO93M6tM5SJXf9yOM3mpK4m1NCm3QPJwGDjZbHsMi8Vd8O/OzYyi8AAAD//wMAUEsDBAoAAAAAAAAAIQAx" +
            b"SjS0JA4AACQOAAAVAAAAd29yZC9tZWRpYS9pbWFnZTEucG5niVBORw0KGgoAAAANSUhEUgAAAOoAAAC4CAMAAADaDICAAAAB" +
            b"SlBMVEXw8PDwgHDgQDDwUDDgQCDw0NDw4LDwwBDwwCDw4KDwcGDgMBDgIADw0MDwsADwwADw4JDgMADwcFDgEADwwMDw4IDw" +
            b"4ODw4NDw8NCw0PCQwOCAwODQ4PDA4NCQ0LCg0OAAcMDQ8OAAkDAAoECw4NAAgMDA4PCA0KCw4MCQ0OAwkNAAoFBwsOBAwHCg" +
            b"4MBAoNAQsGDQ8NBQwIAQgMDg8OCg0MBQoNAgsGCg0LBgwJAgkNBwwODg8PBQsNAwsHBw0KAwoNAQoFBgsODQ0NDg4ODAwMDg" +
            b"0NAAAAAwMDBgUGCQgIAgICAQEBBgYGBAQEBwcHCwsLBQUFCgoKAQAAAgEBAgECCQkJCwoKCAgIBgUFAQABBAMDAwICCgkJBQ" +
            b"QEAwIDCAcHBwYGDAsLCgkKDQwNBQQFDw8OCQgJBAMEDQ0MDQwMBwYHBQUECAcIAfufNsAAAAAWJLR0QAiAUdSAAAAAlwSFlz" +
            b"AAAOxAAADsQBlSsOGwAADHNJREFUeJztnPmb3DYZxwcolB6EcqX0SDtNurRAucsdzvFEJtaMx5bGmfXObg4SSAv8/78i25L9" +
            b"vvIxku0dT0Df58mTXev86JVeHZZ3NnNy6tAXvvilg3rpy1X8r7z81YN6+ZXpeDr06muH9frXqviv3Pj6Qd14YzqeDr362ksH" +
            b"9Q2H6lAd6uRyqA7VoTrUE5NDdagO1aGemByqQ3WoDvXE5FAdqkN1qCcmh+pQHapDPTE51P9F1G++fljf+nYV/40bBvrOdDwd" +
            b"uvnmzYN6Eyb4roGmgnFycnJycppSb71tpHferZLces9Mt6ajatL7c0OBNB/cvmOk2x9ORdWkt+dnRpp/D6b6yAz1zu2Pp+Kq" +
            b"6/umpD/A6X5oynoydjW16dlcS3jLsAufjF3NST/Rk/7IEPVE7PqOMelZPbEp6p3bPz4+mS5jm2o+qdBHpl34BPqwsU3P5j9p" +
            b"Sv/TF8au5jat+aRCPzM268R2Nbfp2fyd5ix+bow6qV1tbPqLtkzMUSe0q4VNz+bvtuXynnkXnsyuFjZt8UmFzD3TVHa1sWmL" +
            b"Tyr0qYVZJ7GrjU1bfVIhC880hV3tbNrqkwrZoB7drlY27fBJhX5p04WPbFcrm57Nf3Uov1/b2fU3x2AsZEfa6ZMKWXmmY/Zh" +
            b"W9L3D2f5WyvUo7Hakv7OJFM71Du3j3K29ns70rP5XZNcP7brwkfxTZY2PZv/wSxfO890DLt+Ykl61nD00Ki7lqjXbldbmxr5" +
            b"pEKWnum67WptUzOfVMgW9Vrtam1TQ59U6ENLz3Sd54j247R+HNqlP56MXe1tauyTpKxRr8mu9jY9m79lV8SferBew7qph031" +
            b"VzSHZfoSB7KO3od72NTKJxUyfolzjXa1XQ3mpFY+qZC9Zxrbrn1sauuTCvVAHdWuvUhtfVIh09fL12TXfqR/7lfYX6a0a7/e" +
            b"O+9ZWh/PNJZde5J2Hod2yeqodFS79iPt55MK9UIdwa5/7Ud66Di0SzYvcUa0a0+bdr2iOaxenmkoa9/eO6D7Cn3QD3UYq/XK" +
            b"blq9YNV1cnJycnJyemG0QPIanrXLq2W2VFqYlniv+XF7GVIejtZeQBm0JEh+/pAY6m+o8PsBCqSr5lpqJVL1vKOcYB1u9Gwi" +
            b"HCUGQQwHlQUzvq1E1/lDCp+1i65gU3JGUSinJGlGRXkEJWprOZxSSug6RtmsUGnsAQgKYPX56KgeobVwTnajoEpeQqFpp0P1" +
            b"66RZMQ19uCdqFpecnwBqTBqTyPxGQt3y1J8e9aLJqM1mHYAK224qVK/ZqCJKfbQOQt2Ww38q1LDZqJBkJNSy5lOhwgQc/cKW" +
            b"/VCzCSaXXhUajoqKZmCtJBgUNWTC6QUFtUBzrzkq3yeZdiufaLAqwUioUB6umV+LIBSBYlmMjMypHtkIlV6U8UPMysliSlSI" +
            b"luW81tB7oPowAWKVGU6DmjAth0vWkcIaVXN6ckhMg7qHY/N+lgaZWZta7VHv4TpeTYe6AB2MpznYQwj/aCjqbMvrQZOgwv4l" +
            b"a76rPxqCGtB60CSoW8hVzHrQ0FuCp9Y+qCdi1Q3Cknt+aAcaofg9UOmJoMKZhXP58DF8SFB8e9SYoaBoMlRo1HJt9ASun/DU" +
            b"ao8a4Mnm8VSoCZxYWHlOAPscTmSL6mm7fnY5FSqsCFgFXqEeDKdWK1QvXlFMypk3ESrytSA5Gl9qN2KOWm4rmL61mW65jxZt" +
            b"6d+rANgEaM0/bL+6TXdToaLNKXS1yDHDXevArTmbTYS6gcl5kOyUkiu0wgFT6yBUXp4tHx11jQosjw4y4YCRUFl5PHp01NTs" +
            b"aAbuWoccjpKqfo+PjLpLzUjhmn/IkTc4fwyPjIrXMR0CU2s/VDE2yBq+b0swKnzHgVG3o6Au2o5/66qmVsMTw0rZwGdpEOIt" +
            b"vrYwhm/CmnYHQ1EfmxoVIpmdGPJAabtfn+829Ve5uOLAxT9tCRmEanhenIuoLma2MKwfletCFYcuHvvm6v3CENSNtpbThRqi" +
            b"bN2xUJGf4NV5szaqyiYehIonVRpc+Fi00ROOhYqNx5lsyhgBQXMPQUXNx1nt+gNu9zQZF1XrU6JTrcPdKsCkkGgA6k4zai2p" +
            b"dn7rj4s645pT5A3veOCxwABUv2X4tyRVZh8NtfX1H8Kv4vdHfYr7b9NdAK0xwnFRDValHN486Y+6auyeSAlaN8oWHg+15VZC" +
            b"W636o2pOSX8LlQv74GL1Nh7qbMW6WSl6DdgbNW6dwoG06ejZyKizqMuunOJJoTeqRhHVEmbCEwKn3sios13t7KkqjWljakk4" +
            b"XFk3oaIIKrnH4GNOahfjCqUUxmJJvcQKtfnxAXlrUr9EIJbQYoNwqUVdEriUS5tQ0WJPVSHEj5v7bzaaatGWzRnOWh4fhg0D" +
            b"xqoJNZ9dCb1q8B1e6y9Nz26WT5sfd6cufsMpvcaY/2i7MNpcSBxe7bm8nhlcrP5Zu2vi5OTk5OTk5ORkqbgSemsQF8v5Rayv" +
            b"oS9jtNj04ri++PR264AQ/vxRlWUSP9DDqb96Ap5dxk9xLhstZ1GS1xV+SISVIry6yktIcWl1pz46AiFoYR4SRvQSn5ULefas" +
            b"KVlEUhlOgurQlrAUZxMQtKfYiJLQznFNms582kW5ekdKxG6hvEdG5O5uRznDx2UMn7TAfV4hL0eIHoerh6zaAZFqN5g1QR7u" +
            b"ZzEfycefkS19jjLy8W4nElVl+AG1Qy3zW8SiaNWwFWp59VgKo+Z7Udy4gdheyRbzLqi60lyhinD1qZAXEa76hEDVWlVDFZs2" +
            b"fMrTHzVPrO5YAFRhA5gAo15RnlB0n+U+g9v9K9VRStQwhRlcMvUSILMqblWMmjAaU1T2INRFmVeFStcUHa5g1KzeeFsdUDjk" +
            b"PMJWMkNfFYiG5Eq17meEPktRTr72G53taQrgBqHOuBpbFSpbPESf9SHUhKXJbE3BfZYFw98prP1IZlgk2xDtOwaVn0BNQtSq" +
            b"CHVBRFCSwnP20VHJwiNwNCLUC0q02ou2aZwCFOqKaldofUo+zf4XqDvRJYA7R6ghJZvZXYaH2wBUr6EDi5pdEhAJonoktwI8" +
            b"aYpo8wygUH39VEq0Te6kctQFbFWEGuTpxND/HBQ1ADWkrOaWMiOsaVraDaI+Kqq5ApasocxUhkWyVD8vi9PiXX+OKuZxuq+y" +
            b"gldH6L+yyHB4DEENK+th1NmWloehEFVMK9l/n7PqK5m2U06FyrTJM4PIa1+gwlaFqJE8zcYdyBKV8+fqRbDAVmk1VDF9qiIA" +
            b"6lK1cVB5xrZTTonqMf3keZEWrkiiivxVq0JUZYRzWl1t6YFavt7n2zIbDTU7VPdrqGJcLmSs0jMSbe1UR9VeC4gJ7gqiCiuz" +
            b"Gmoie/nsKamaqgeqNOpeLMCZMquOKsqVwxiglhb0KsDBqLNQGR6g5p4+V1D+NGisLta0YbKRc4PwjflPFarwEcob/VvZdwbc" +
            b"ClJXB86vEZao2fSzK/5XVZOePlNSdaBh8+qKyovyddSYFM1QoYrB/SzKde6rdIPd0ix/O5Q3XIX6H7FmOy+KuqJlWw5DLX+t" +
            b"o2bNsIao2YfJ1a1R5baCA5MNa5hsdhg1W5NwhEpBSby8bjIQdS2HQgOqMFj2Yq1EFfs78GWr+mDh6sASYt+5hJiVEBFAFf4f" +
            b"lqR2FwNRow7UrGN5FSqy30IlCA8sDCOqfba8lm0DUYsFYolaenpZY6oeD0K9kPk0oc6SrL4KdYnX7VxOEUt9OS+lUIUvw1t9" +
            b"VQGEKhaIaYWK6xipKg1EVSCNqMICNFSHDufYPDsqb2Rp29vQ92SG5bzMYXiiliEINXvsR7JqonXugxRPlBMfhhqqbXYzatZ5" +
            b"AllnrY3E5q3wjNJ7SXmk9HMSVaz8HoHwcjuOUbNW3fIiqY92qVUPHoLqnbP2ebUAIuooqdYRfXXngoKzgk2qlnklqsiClV18" +
            b"IyLLy/kaara+5ng2UApz95ijmnNmOfJglU9Yaz8A52gtqGIpIy+CrHVPK7qcupEl6h/Fny+WyXNCyUplqPgT4UO3q83CW+58" +
            b"VrW0jrohErW2A74n88r8dKWmP5SDBa8usPRKPS5RmbaTvigq5+lNnV9tKH7I/joRZdl3ULS6fE/oQxXxAU2r8OqeMtGOJkOZ" +
            b"IVgKSvmFR47gVQrSfOMGal/ecI1CcKIc+EW/SvYBvh96N/Dz7+iDQJ9TVn6gWiXZZ198iX/nZeIimdQuEMFZeAROaoK99tea" +
            b"1r6fP/dD/Fxkv9/lBQI91CMdT4tlvOxyGovlpjPcyen/Wv8FGn2Be5WEK+gAAAAASUVORK5CYIJQSwMEFAAGAAgAAAAhAJa1" +
            b"reLxBQAAUBsAABUAAAB3b3JkL3RoZW1lL3RoZW1lMS54bWzsWUtvE0ccv1fqdxjtHfyIHZIIB8WODS0EosRQcRzvjncHz+6s" +
            b"ZsYJvlVwrFSpKq16KFJvPVRtkUDqhX6atFQtlfgK/c/ser1jj8GQVKUCH7zz+P3fj52xL166GzN0RISkPGl5tfNVD5HE5wFN" +
            b"wpZ3s987t+EhqXASYMYT0vImRHqXtj/84CLeUhGJCQL6RG7hlhcplW5VKtKHZSzP85QksDfkIsYKpiKsBAIfA9+YVerV6nol" +
            b"xjTxUIJjYHtjOKQ+QX3N0tueMu8y+EqU1As+E4eaNbEoDDYY1fRDTmSHCXSEWcsDOQE/7pO7ykMMSwUbLa9qPl5l+2KlIGJq" +
            b"CW2Jrmc+OV1OEIzqhk6Eg4Kw1mtsXtgt+BsAU4u4brfb6dYKfgaAfR8szXQpYxu9jVp7yrMEyoaLvDvVZrVh40v81xbwm+12" +
            b"u7lp4Q0oGzYW8BvV9cZO3cIbUDZsLurf3ul01i28AWXD9QV878LmesPGG1DEaDJaQOt4FpEpIEPOrjjhGwDfmCbADFUpZVdG" +
            b"n6hluRbjO1z0AGCCixVNkJqkZIh9wHVwPBAUawF4i+DSTrbky4UlLQtJX9BUtbyPUwwVMYO8ePrji6eP0cm9Jyf3fjm5f//k" +
            b"3s8Oqis4CctUz7//4u+Hn6K/Hn/3/MFXbrws43//6bPffv3SDVRl4LOvH/3x5NGzbz7/84cHDviOwIMyvE9jItF1cowOeAyG" +
            b"OQSQgXg9in6EaZliJwklTrCmcaC7KrLQ1yeY5dGxcG1ie/CWgBbgAl4e37EUPozEWFEH8GoUW8A9zlmbC6dNV7WsshfGSegW" +
            b"LsZl3AHGRy7Znbn4dscp5PI0LW1oRCw19xmEHIckIQrpPT4ixEF2m1LLr3vUF1zyoUK3KWpj6nRJnw6sbJoRXaExxGXiUhDi" +
            b"bflm7xZqc+Ziv0uObCRUBWYuloRZbryMxwrHTo1xzMrIa1hFLiUPJ8K3HC4VRDokjKNuQKR00dwQE0vdqxh6kTPse2wS20ih" +
            b"6MiFvIY5LyN3+agT4Th16kyTqIz9SI4gRTHa58qpBLcrRM8hDjhZGu5blFjhfnVt36ShpdIsQfTOWOR92+rAMU1e1o4ZhX58" +
            b"1u0YGuCzbx/+jxrxDryTXJUw336X4eabboeLgL79PXcXj5N9Amn+vuW+b7nvYstdVs+rNtpZbzXH5emh2PCLl56Qh5SxQzVh" +
            b"5Jo0XVmC0kEPFs3EEBUH8jSCYS7OwoUCmzESXH1CVXQY4RTE1IyEUOasQ4lSLuEaYJadvPUGvBVUttacXgABjdUeD7LltfLF" +
            b"sGBjZqG5fE4FrWkGqwpbu3A6YbUMuKK0mlFtUVphslOaeeTehGpAWF/7a+v1TDRkDGYk0H7PGEzDcuYhkhEOSB4jbfeiITXj" +
            b"txXcpi95q0vb1GxPIW2VIJXFNZaIm0bvNFGaMphFSdftXDmyxJ6hY9CqWW96yMdpyxvCIQqGcQr8pG5AmIVJy/NVbsori3ne" +
            b"YHda1qpLDbZEpEKqXSyjjMps5UQsmelfbza0H87GAEc3Wk2LtY3af6iFeZRDS4ZD4qslK7NpvsfHiojDKDhGAzYWBxj01qkK" +
            b"9gRUwjvD5JqeCKhQswMzu/LzKpj/fSavDszSCOc9SZfo1MIMbsaFDmZWUq+Yzen+hqaYkj8jU8pp/I6ZojMXjq1rgR76cAwQ" +
            b"GOkcbXlcqIhDF0oj6vcEHByMLNALQVlolRDTvzZrXcnRrG9lPExBwTlEHdAQCQqdTkWCkH2V2/kKZrW8K+aVkTPK+0yhrkyz" +
            b"54AcEdbX1buu7fdQNO0muSMMbj5o9jx3xiDUhfq2nnyytHnd48FMUEa/qrBS0y+9CjZPp8JrvmqzjrUgrt5c+VWbwuUD6S9o" +
            b"3FT4bHa+7fMDiD5i0xMlgkQ8lx08kC7FbDQAnbPFTJpmlUn4t45RsxAUcuecXS6OM3R2cVyac/bLxb25s/OR5etyHjlcXVks" +
            b"0UrpImNmC/868cEdkL0LF6UxU9LYR+7CVbMz/b8A+GQSDen2PwAAAP//AwBQSwMEFAAGAAgAAAAhAH9ET72MBQAAehEAABEA" +
            b"AAB3b3JkL3NldHRpbmdzLnhtbLRYbW/bNhD+PmD/wfDnudYbJdtrWsh6aVok61BnGLBvtETbRChRoKg47rD/viMlWk7DFU2H" +
            b"BkFE3XP38Hg8Hk95/faxYpMHIlrK66up+8qZTkhd8JLW+6vpH3f5bDGdtBLXJWa8JlfTE2mnb9/8/NPr46olUoJaOwGKul1V" +
            b"xdX0IGWzms/b4kAq3L7iDakB3HFRYQmvYj+vsLjvmlnBqwZLuqWMytPcc5xwOtDwq2kn6tVAMatoIXjLd1KZrPhuRwsyPIyF" +
            b"+JZ5e5OUF11FaqlnnAvCwAdetwfatIat+l42AA+G5OFri3iomNE7us43LPfIRXm2+Bb3lEEjeEHaFjaoYsZBWo8TB8+IznO/" +
            b"grmHJWoqMHcdPbr0HL2MwHtGEBbk8WUci4FjDpaXPLR8GU945qFjYN3w+5y5ICi7F1F4vvFDPZT5BVdbyvLwMjqzR3NliyU+" +
            b"4PackT3jjr2MMbhg7BOM8eL+kpO8LGjoTHiqxj1sn7tlyeoeuqFbgUVfM4aUrorV+33NBd4ycAdSewLZOdHeqb+wyeqhh+RR" +
            b"y1Vsh8GOqQGE/g2UtM+cV5PjqiGigHMN9dB3pnMFwGniu43EEhhXbUMY0wWyYASDA8fVXuAKSpuRaJuS7HDH5B3ebiRvQOkB" +
            b"wzojb6A8nJoDqXUB+gtKq8EDDw3mAh9hkneCltdc0M+8lphtGlyA0Ci77kBW0rZh+DQqpqN1BuX9ZCy8Xr84YIELScRAmICR" +
            b"4Mxolfw3LhOo0QJKyGChK7YadexOYKpdIRrqWpJnN/jEO3mhuumvB6CscQX78qTk3/KSqLh1gn57AimDftlDiOwTcVgvLJvc" +
            b"qXzYyBMjOaxuQz+TuC4/dK2kwKjj/j88+JoDsKsw80fI4LtTQ3KCZQdx/EGT6a3KGW1uqRBcvK9LyNwfNhnd7YiACSichFtI" +
            b"bir4Ucf5muASuogfNC9k2J+gDAXEh9wr7tdcSl5djyfo++fVB2h+md/QC5WtGXziXJ5VnTBEXrDoPVXoiDhBtI4zK5JHPhoS" +
            b"9ini+t4iT+yI74e+FVm6wdpukwSuqS1fIKkThLkN8ZIQZVYbP0B5MOzJUyRYojizxgCQ1Ld6HSRRlq2tSIa8NLUiuRcmSxuC" +
            b"4Dez+oYc31lb50GLIFlakdBFeRRZkf/c7TD1ncxqEyEUuqEVCb0steZBlHsos8ZtEbv+0o6s3dyL7UiYRdaILlLP9602Sxct" +
            b"XKvNMvTXyXBpPEViB3m+NQZx4Lq+NdYx8kPXuqcxCpepHQmjJLLudryAxdp9WziZbz0lcQIn1RrRGE5Jaj0LazeA7bYimYci" +
            b"60rTOMwcK5K57nJhnSeLIyewrid3IDpWtnwZOak1R/M1SpDe03kPQU2rVuor5XdhRupinFS9RYKrraB4cqu+Y+ZKYyvu17Q2" +
            b"+JZAM0YukU23NeBs1gNthRnLoUQbQC+00v1JSnZ6zG6x2I+8g4awSqGH+nDmUj0ZEe8E75oePQrc9BeeUXGDYLCktbyhlZG3" +
            b"3XZjrGpoHy+gri4/PggdpzE8x5WEC0Q3Djd47LcaOVt/6oNdMLFRlwy5xU3T31XbvXs1ZXR/kK66XiS8lfC5q1+2e2/API15" +
            b"PaZfcKFWBtrDYJR5Rnah5xuZP8oCIwtGGTIyNMpCIwuVDDpQIqCRvYdr0wyVfMcZ40dSXo/4M1EfhPaAG5L2fS6kF+8FQ+Pb" +
            b"Th5W5BG6aFJSOZ20DS0rDF98ruPpAjloM904PtFVmFJunjKob5qhUZg/MdYp/oUvqv8uKKTj5lRtx872l95xRltoMhpogiUX" +
            b"BvtVY26wKnnxHk4SjLQ8RFGcL8L+ZLroDKMe/jsLkxR+klkCdWcGDbw/g/LszOIgSp1w7Yep6/0zHETzT5M3/wIAAP//AwBQ" +
            b"SwMEFAAGAAgAAAAhAOdlEsTHDAAAMHsAAA8AAAB3b3JkL3N0eWxlcy54bWy8nU1z2zgShu9btf+BpdPuwZG/nUmNZ8pxkrVr" +
            b"bcczcjZniIQsTEBCC5KWvb9+AZCUQDdBsUHEF1si1Q9BvN0NND9//f055dETlTkT2fnk4N3+JKJZLBKWPZ5Pvj182Xs/ifKC" +
            b"ZAnhIqPnkxeaT37/7e9/+3X9IS9eOM0jBcjyD2l8PlkWxerDdJrHS5qS/J1Y0UytXAiZkkJ9lY/TlMgf5WovFumKFGzOOCte" +
            b"pof7+6eTGiOHUMRiwWL6ScRlSrPC2E8l5YoosnzJVnlDWw+hrYVMVlLENM/VTqe84qWEZRvMwTEApSyWIheL4p3ambpFBqXM" +
            b"D/bNp5RvASc4wCEAnMb0Gcd4XzOmytLmsATHOd1wWGJx/BpjAZIShTg8atqh/2lzi5UnRbLE4RqNptqWFGRJ8mWbuOA44rFF" +
            b"rByMi/iHzaS4TjvZAF9SrWEaf7h+zIQkc65Iyisj5ViRAeu/Sh/9z3ykz2a57pb6w4LrD6rXflOhm4j4E12Qkhe5/irvZf21" +
            b"/mb+fRFZkUfrDySPGXtQ7VUbTZna/tVFlrOJWkNJXlzkjHSuXOoPnWvivLAWf2QJm0z1FvP/qZVPRHX74WGz5FK3oLWMk+yx" +
            b"WUazvW8zuyXWornink+I3JtdaMNpvWPVf2t3V6+/6X9rloj1peoAKXizsf1q+6QsxGxFVAL67Fxz11ozrbHV/83GpkAHlcJU" +
            b"QptVeVWtpYsb5UE0mRVqhYZVC79d30smpMqd55NffqkXzmjKrliS0Mz6YbZkCf2+pNm3nCbb5X98Me5ZL4hFmanPR2enxjd4" +
            b"nnx+julKZ1O1NiNaqTttwPWvS7bduDH/bwM7qPXpsl9SooeU6OA1wjQfhTjUFrm1t93M8tW+m1+hNnT0Vhs6fqsNnbzVhk7f" +
            b"akNnb7Wh92+1IYP5mRtiWaJGB/N7uBlA3cVxRCOa4wg2NMcRS2iOI1TQHEckoDkOR0dzHH6M5jjcFMEpROzyQsvZjxze3s/d" +
            b"PUb4cXcPCX7c3SOAH3d3wvfj7s7vftzd6dyPuzt7+3F3J2s8t5pqRdcqzLJidJQthCgyUdCooM/jaSRTLFNnh+HpQY/KIDsZ" +
            b"AFNltnogHk2Lifm+20NMkPqP54UuByOxiBbssZQ0H91wmj1RLlY0IkmieAGBkhaldPSIj09LuqCSZjEN6djhoJxlNMrKdB7A" +
            b"N1fkMRiLZkng7muIQZLCxqFVPb3UQcICOHVKYinGN02QYPnhhuXj+0pDoo8l5zQQ6y6MixnW+NrAYMaXBgYzvjIwmPGFgaVZ" +
            b"qC6qaYF6qqYF6rCaFqjfKv8M1W81LVC/1bRA/VbTxvfbAyu4SfH2rONg+LG7Sy70mZHR7Zixx4yoCcD44aY+ZhrdE0keJVkt" +
            b"I32suhtr7zN2Ox9F8hI9hBjTNqRQ83rjIvoANcvK8R3aooUKrg0vUHhteIECbMMbH2K3apqsJ2hXYeqZWTkvOoPWkAYF7Yzw" +
            b"sprQjo82Uoz3sG0AfGEyDxYG3dgAHnynp7NazhCZb9vK8Q3bssaH1eusFLR5NTJAK/Vp1DBp+OplRaUqy36MJn0RnIs1TcIR" +
            b"Z4UUla/ZIX9oJBkU8p/T1ZLkzNRKLcTwob65piK6JavRO3TPCcvC6PZ5LyWMR+FmEFcPtzfRg1jpMlN3TBjgR1EUIg3GrI8E" +
            b"/uM7nf8zTAMvVBGcvQTa24tAh4cM7JIFGGQqkkgCkdQ0k2UsyBhqeP+mL3NBZBKGdi9pdZVJQQMRZyRdVZOOALGl8uJa5Z8A" +
            b"syHD+w+RTB8XChVUD0Fg1mHDvJz/RePxqe5OREGODH0tC3P80Ux1jXU43PhpQgs3fopg1FTDg/bfADvbwo3f2RYu1M5ecpLn" +
            b"zHkK1ZsXancbXuj9HV/81TzBhVyUPFwHNsBgPdgAg3Wh4GWa5SH32PAC7rDhhd7fgC5jeAEOyRnevyRLgolhYKGUMLBQMhhY" +
            b"KA0MLKgA46/QsWDjL9OxYOOv1alggaYAFiyUnwUd/gOd5bFgofzMwEL5mYGF8jMDC+VnR58iulioSXC4IcZChvI5CxluoMkK" +
            b"mq6EJPIlEPIzp48kwAHSinYvxULf3yKy6iLuAEh9jJoHnGxXuFAif6fzYE3TrJDtCnBElHAuRKBja9sBx1i2r13bZWbu7xjd" +
            b"hHtOYroUPKHSsU9uW1Uv63su6sP04HTfoMOeN+xxWUSz5eZov405re/u6LFsCvaW2e4NdvX5aXOXS5fZLU1YmTYNhTdTnB4N" +
            b"NzYe3TI+3m28nUm0LE8GWsJtnu623M6SW5ZnAy3hNt8PtDRx2rLsi4dPRP7odISzPv/Z1HgO5zvr86KNcedm+xxpY9nlgmd9" +
            b"XtQKlegijvXZAqjOsJhx2w8LHrc9JorcFEw4uSmD48qN6AuwP+kT0yM7Jmma7W2ungB530yiB2XOP0pRHbdvnXAaflPXtZo4" +
            b"ZTmNOjlHw09ctbKMux8Hpxs3YnDecSMGJyA3YlAmcpqjUpKbMjg3uRGDk5Qbgc5WcETAZStoj8tW0N4nW0GKT7YaMQtwIwZP" +
            b"B9wIdKBCBDpQR8wU3AhUoAJzr0CFFHSgQgQ6UCECHahwAoYLVGiPC1Ro7xOokOITqJCCDlSIQAcqRKADFSLQgQoR6ED1nNs7" +
            b"zb0CFVLQgQoR6ECFCHSgmvniiECF9rhAhfY+gQopPoEKKehAhQh0oEIEOlAhAh2oEIEOVIhABSow9wpUSEEHKkSgAxUi0IFa" +
            b"3WroH6jQHheo0N4nUCHFJ1AhBR2oEIEOVIhABypEoAMVItCBChGoQAXmXoEKKehAhQh0oEIEOlDNycIRgQrtcYEK7X0CFVJ8" +
            b"AhVS0IEKEehAhQh0oEIEOlAhAh2oEIEKVGDuFaiQgg5UiEAHKkT0+Wd9itJ1mf0B/qin84r94aeu6kb9ad/KbaOOhqOaVrlZ" +
            b"w+9F+CjEj6jzxsMjU28Mg7A5Z8IconacVre55pII1InPr5f9d/jY9JEPXarvhTDnTAH8eKglOKZy3OfytiUo8o77PN22BLPO" +
            b"477sa1uCYfC4L+mauGwuSlHDETDuSzOW8YHDvC9bW+awi/tytGUIe7gvM1uGsIP78rFleBLp5Pza+mRgP51uri8FhD53tAhn" +
            b"bkKfW0KtmnQMA2OoaG7CUPXchKEyugkoPZ0YvLBuFFphN8pPahhmWKn9A9VNwEoNCV5SA4y/1BDlLTVE+UkNEyNWakjASu2f" +
            b"nN0EL6kBxl9qiPKWGqL8pIZDGVZqSMBKDQlYqUcOyE6Mv9QQ5S01RPlJDSd3WKkhASs1JGClhgQvqQHGX2qI8pYaovykBlUy" +
            b"WmpIwEoNCVipIcFLaoDxlxqivKWGqD6pzVGUltQohS1z3CTMMsQNyJYhLjlbhh7VkmXtWS1ZBM9qCWrVaI6rlmzR3ISh6rkJ" +
            b"Q2V0E1B6OjF4Yd0otMJulJ/UuGqpS2r/QHUTsFLjqiWn1LhqqVdqXLXUKzWuWnJLjauWuqTGVUtdUvsnZzfBS2pctdQrNa5a" +
            b"6pUaVy25pcZVS11S46qlLqlx1VKX1CMHZCfGX2pctdQrNa5ackuNq5a6pMZVS11S46qlLqlx1ZJTaly11Cs1rlrqlRpXLbml" +
            b"xlVLXVLjqqUuqXHVUpfUuGrJKTWuWuqVGlct9UqNq5ZulQkL8AioWUpkEYV7XtwVyZcFGf9wwm+ZpLngTzSJwu7qDWovp+vW" +
            b"668027xgUP2+UH2mn4Bu3a6UVE+ArYHmh9fJ5jVV2li3JKrfwlUvNg2uT9eaz51vOtPXCpSSURnd0bWmb98t9mqFecMZWBrn" +
            b"7UVVN1kvLVsVe/cP9S43ryQze7Bjnzd7+VCUXByAvdy+Y8tsck5U537VooA+2Pp+s7aObrtz6jeh5dXNteqHc/28MdWoszod" +
            b"sSxRSzldKBnM9FfqPLjxjL/iBq6Djspqqage/HTz1H6tWvOKNKcmF5IRHt0+tAWxl9Zq2Iu0FJvvZvPbV8wddbxirlo2SpZD" +
            b"pyz19nxkaQeMS6m2Ho7ebmLtjXv7sL5ooPVCP7Nsd2/HS9Xdcf0kOUfg6/ZTJcvjiiRSAA0cD4x29HrtwNu81S2Cu8WFHnh6" +
            b"WqsGJqoyQl+yqgYvp1/UjrGriapBc15JrD5cGwdZ1+/tq5qaPJMKpdZfUs5vSfVrsXL/VLtYtfZg3zw75NX6efUYTKe9yRNu" +
            b"wLTdmOprv4tUL8aoL+RxdPqMplzNCkhHh5vrysb29QB3iMtcdYwZ4DpcglPH8FXNY/ozRZPNdjqEnTh+rnN0rUW4Blzt4Rjd" +
            b"mfpSyJVIqH5bCcwV24e+Vy3G5Os6cwyYYwTJsL4jlUqDauFCJEQ7PowIM3ve3h4eoB8GtnBXgGzb1B0jP6nNzaf8t/8DAAD/" +
            b"/wMAUEsDBBQABgAIAAAAIQA7Cv2WTwEAAPoDAAAUAAAAd29yZC93ZWJTZXR0aW5ncy54bWyc0lFvwiAQAOD3JfsPDe9KdWpM" +
            b"Y/VlWbLnbT8A4doSgWsAV/33g1pdF19kL+Voe1+OOza7k1bZN1gn0ZRkNs1JBoajkKYuydfn22RNMueZEUyhgZKcwZHd9vlp" +
            b"0xUd7D/A+/Cny4JiXKF5SRrv24JSxxvQzE2xBRM+Vmg182Fra6qZPRzbCUfdMi/3Ukl/pvM8X5GBsY8oWFWSwyvyowbj+3xq" +
            b"QQURjWtk665a94jWoRWtRQ7OhfNodfE0k+bGzBZ3kJbcosPKT8Nhhop6KqTP8j7S6hdYpgHzO2DF4ZRmrAeDhsyxI0Was7o5" +
            b"Uoyc/xUzAsQxiZi/XOuIS0wfWU540aRx1xnRmMs8a5hr/oqVShMXI/FywRTyw9iEtKYtb+BZxxlqXrzXBi3bqyCFW5mFi5X1" +
            b"cHyG+cSlD+HUv49tGYJKxSB0jW5/AAAA//8DAFBLAwQUAAYACAAAACEAre5BO2MCAAC3CAAAEgAAAHdvcmQvZm9udFRhYmxl" +
            b"LnhtbLyTzXLaMBCA753pO3h8D5aNIcAEMm0aZnpoDhn6AEKWsSb68UgCw9t3Jf/EHUKLOcQHW961Pkvfrh4ej4IHB6oNU3IZ" +
            b"xiMUBlQSlTG5W4a/N+u7WRgYi2WGuZJ0GZ6oCR9XX788VItcSWsCmC/NQpBlWFhbLqLIkIIKbEaqpBKSudICW3jVu0hg/bYv" +
            b"74gSJbZsyzizpyhBaBo2GH0NReU5I/SHIntBpfXzI005EJU0BStNS6uuoVVKZ6VWhBoDexa85gnMZIeJ0zOQYEQro3I7gs00" +
            b"K/IomB4jPxL8HTAZBkjOAFNCj8MYs4YRwcw+h2XDONOOw7Ie57bF9ADZfhAiGbfrcA83vccymc2KYbi2RpGbiy0usCn+JuZ8" +
            b"GDHtEesG44q89Zl0mLRJBzwJV0NBFj93Umm85UCCrgygsQIPdneoj3v4IT36uNPSDHLuBmBt1ZzcoFpILAD0hDnbauYTJZbK" +
            b"0BhyBwzbB01rNEFOV4JSNHb3MHIfkgJrQx2k/hDV4RwLxk9t1FTMmDpRMkuKNn7AmrlN1CnDdpDYmy1ahs8pQsnzeh3WkRhW" +
            b"B8cxSe+/N5HE/ctf8yYy7iLIRYjn+Ne45hDP6b6Bf0a1gTMTGyaoCV5oFbwqgeUFIwmagokJ+HBmxoOMaM8dZASdGYHI/Wzy" +
            b"KUae1F4zqp2TCzbuwcDcW3E20kE2hMqo/khHzo40u95FOv4MF9+gRDz4tfEiMLcvEG0X7HMf7zy+9WRcrAkWcFzxhXq4rqy7" +
            b"03XpsPN6W3eiab8iqT+vXcRVJHn3/++KzP9XkWZgVn8AAAD//wMAUEsDBBQABgAIAAAAIQB0ZHXXfQEAAN4CAAARAAgBZG9j" +
            b"UHJvcHMvY29yZS54bWwgogQBKKAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACMktFOgzAUhu9N" +
            b"fAfSe2gBnUqgBtkWNS4uGUbjXdMeZyMU0tbh3l5gA5164RXp+b/z5fSU+PKjLJwNaCMrlSDfI8gBxSsh1TpBD/ncPUeOsUwJ" +
            b"VlQKErQFgy7p8VHM64hXGpa6qkFbCcZpTcpEvE7Qq7V1hLHhr1Ay47WEasOXSpfMtke9xjXjb2wNOCBkgkuwTDDLcCd069GI" +
            b"9krBR2X9roteIDiGAkpQ1mDf8/EXa0GX5s+GPvlGltJua/gTHcKR/jByBJum8ZqwR9v5ffy0uFv1V3Wl6nbFAdFY8MhKWwB9" +
            b"UP1XxHgsdSHXwGyl6ePcvUrz7LqPh2K33YIZu2gf4kWCuNrSLF3c3KXObZrdL2bOdOa0heX9Ksa/0a5bw0Z2b0rDnhiPg3mp" +
            b"pbIgaECCU5cEbuDn/lkUXkSEPI/OAYr3W93NB8JptxHtdjckj2E2zeeo801c4rvBee6T6OR05/vR/yUs91P/33h2aBwEtB/6" +
            b"8I+knwAAAP//AwBQSwMEFAAGAAgAAAAhAI1BDsL0AQAA9QMAABAACAFkb2NQcm9wcy9hcHAueG1sIKIEASigAAEAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAnFPBbtswDL0P2D8YvjdygiZoA0VFl2JogW0NEKc9qzKdCJMlQWKC" +
            b"Zv+0r9iPjbIXz1l3qk+PjxT1RD7zm9fGZAcIUTu7yMejIs/AKldpu13km/LzxVWeRZS2ksZZWORHiPmN+PiBr4LzEFBDzKiF" +
            b"jYt8h+jnjEW1g0bGEaUtZWoXGokUhi1zda0V3Dm1b8AimxTFjMErgq2guvB9w7zrOD/ge5tWTiV98ak8euoneAmNNxJBfEsn" +
            b"DWc9wUuH0pS6ATEhug/4Sm4hijFnHeDPLlQUT6ecdZAvdzJIhTQ8cT295mwQ81vvjVYSaaziq1bBRVdj9thqzdJ5zoYlnPSv" +
            b"Qe2DxqMoOBuG/Iu2JCDd0CGSFuQ2SL+L4nKWBPYhXytpYElvF7U0ETj7S/B7kGmvK6mTwgPOD6DQhSzqH7TZSZ69yAhpYov8" +
            b"IIOWFvOurAtabHzEIMpfP3FvHGc908Jh4RDryzTHDpwXtkGrgvC5vlKjgfhY0+vwP3LHQ7mthk5sJ2djMR2v3ig83fVP96Vr" +
            b"vLRH8VDePqw22SdtpaK9JKecUmkN3+PGl+4u+ebPeM/JgSWeNe7WXqrkoWJ2NXTHIMXXxEJF6+731RP8nt4WTLqAztotVKea" +
            b"t4nkt6fuLxbj2aigrzXYiSOT9L+X+A0AAP//AwBQSwMEFAAGAAgAAAAhAAuJNPiJAQAAWQMAABMACAFkb2NQcm9wcy9jdXN0" +
            b"b20ueG1sIKIEASigAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAxJO/btswEMb3An2HA6d2oERJ" +
            b"VWy5koJY/rMkgZEqHrIEgkTZBExSIE9ujKIPlKUPkScrE9tNMmRpCwTgQnyH3338eJee3skNbLmxQquMBB4jwFWtG6FWGbku" +
            b"Z3RIwGKlmmqjFc/Ijltymn/8kC6M7rhBwS04hLIZWSN2I9+39ZrLynpOVk5ptZEVuqtZ+bptRc0nuu4lV+iHjJ34dW9RS9r9" +
            b"wZE9b7TFv0U2un50Z5flrnO8PD3Ad9BKFE1GfkziYjKJWUzDaVLQgAVjmkTJgLIhY+E4LGbJ2fQnge6xOCSgKumeXhheIW8c" +
            b"b4ujVmw4CsnzkIUxZQENBiVjo6dzk/ovK1L/2P8fnUSvnGizd7Lpvls0+cyFAjcXF7fFFSzKJwcH5b/1/3Lsf15Z/FZt3zOL" +
            b"+OjF/XTT1/x1GPPFOczX2qKtjegQEi+OvOgrSDfYreAN9NYNOIiS3+HDLxh4gRfBw72bHkZDFgz3CsyN7ju4XMKnM0ekhzX5" +
            b"/Fa4/vNO5L8BAAD//wMAUEsBAi0AFAAGAAgAAAAhAGkRHdRvAQAAzwUAABMAAAAAAAAAAAAAAAAAAAAAAFtDb250ZW50X1R5" +
            b"cGVzXS54bWxQSwECLQAUAAYACAAAACEAmVV+Bf4AAADhAgAACwAAAAAAAAAAAAAAAACoAwAAX3JlbHMvLnJlbHNQSwECLQAU" +
            b"AAYACAAAACEAq+scQSEWAAAI0AAAEQAAAAAAAAAAAAAAAADXBgAAd29yZC9kb2N1bWVudC54bWxQSwECLQAUAAYACAAAACEA" +
            b"ATOLbAgBAAC1AwAAHAAAAAAAAAAAAAAAAAAnHQAAd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc1BLAQItAAoAAAAAAAAA" +
            b"IQAxSjS0JA4AACQOAAAVAAAAAAAAAAAAAAAAAHEfAAB3b3JkL21lZGlhL2ltYWdlMS5wbmdQSwECLQAUAAYACAAAACEAlrWt" +
            b"4vEFAABQGwAAFQAAAAAAAAAAAAAAAADILQAAd29yZC90aGVtZS90aGVtZTEueG1sUEsBAi0AFAAGAAgAAAAhAH9ET72MBQAA" +
            b"ehEAABEAAAAAAAAAAAAAAAAA7DMAAHdvcmQvc2V0dGluZ3MueG1sUEsBAi0AFAAGAAgAAAAhAOdlEsTHDAAAMHsAAA8AAAAA" +
            b"AAAAAAAAAAAApzkAAHdvcmQvc3R5bGVzLnhtbFBLAQItABQABgAIAAAAIQA7Cv2WTwEAAPoDAAAUAAAAAAAAAAAAAAAAAJtG" +
            b"AAB3b3JkL3dlYlNldHRpbmdzLnhtbFBLAQItABQABgAIAAAAIQCt7kE7YwIAALcIAAASAAAAAAAAAAAAAAAAABxIAAB3b3Jk" +
            b"L2ZvbnRUYWJsZS54bWxQSwECLQAUAAYACAAAACEAdGR1130BAADeAgAAEQAAAAAAAAAAAAAAAACvSgAAZG9jUHJvcHMvY29y" +
            b"ZS54bWxQSwECLQAUAAYACAAAACEAjUEOwvQBAAD1AwAAEAAAAAAAAAAAAAAAAABjTQAAZG9jUHJvcHMvYXBwLnhtbFBLAQIt" +
            b"ABQABgAIAAAAIQALiTT4iQEAAFkDAAATAAAAAAAAAAAAAAAAAI1QAABkb2NQcm9wcy9jdXN0b20ueG1sUEsFBgAAAAANAA0A" +
            b"RQMAAE9TAAAAAA==" +
            b""
        )
    ),
    "05-18": (
        "CR - 05_18_RO_{mm}_{yyyy}.docx",
        base64.b64decode(
            b"" +
            b"UEsDBBQABgAIAAAAIQBpER3UbwEAAM8FAAATAAgCW0NvbnRlbnRfVHlwZXNdLnhtbCCiBAIooAACAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC0lMtuwjAQ" +
            b"RfeV+g+Rt1Vi6KKqKgKLPpYtUukHGHsSrPol27z+vmMCUYWAqAU2keKZe+8ZJ/ZgtNIqW4AP0pqS9IseycBwK6SpS/I1ecsf" +
            b"SRYiM4Ipa6AkawhkNLy9GUzWDkKGahNKMovRPVEa+Aw0C4V1YLBSWa9ZxFdfU8f4N6uB3vd6D5RbE8HEPCYPMhy8QMXmKmav" +
            b"K1xuSJypSfbc9KWokkid9GmdHlR4UGFPwpxTkrOIdbowYo8r3zIVqNz0hJl04Q4bjiSkyvGAre4DN9NLAdmY+fjONHbRpfWC" +
            b"CsvnGpXFaZsDnLaqJIdWn9yctxxCwK+kVdFWNJNmx3+UI8S1gnB5isa3Ox5iRME1ALbOnQhLmH5ejeKXeSdIhbkTNlVweYzW" +
            b"uhMi4pmF5tk/m2NjcyoSO8feuoB3gP/H2Lsjm9Q5DuzAR3n6r2sT0frs+SDdBgLEX7P5PESrz45vbA6E0811PPwBAAD//wMA" +
            b"UEsDBBQABgAIAAAAIQCZVX4F/gAAAOECAAALAAgCX3JlbHMvLnJlbHMgogQCKKAAAgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAArJJNSwMxEIbvgv8hzL07" +
            b"2yoi0t1eROhNZP0BQzL7gZsPkqm2/94oii7UtYceM3nnyTND1pu9HdUrxzR4V8GyKEGx094MrqvguXlY3IJKQs7Q6B1XcOAE" +
            b"m/ryYv3EI0luSv0QksoUlyroRcIdYtI9W0qFD+zyTeujJcnH2GEg/UId46osbzD+ZkA9YaqtqSBuzRWo5hD4FLZv20Hzvdc7" +
            b"y06OPIG8F3aGzSLE3B9lyNOohmLHUoHx+jGXE1IIRUYDHjdanW7097RoWciQEGofed7nIzEntDzniqaJH5s3Hw2ar/KczfU5" +
            b"bfQuibf/rOcz862Ek49ZvwMAAP//AwBQSwMEFAAGAAgAAAAhABmfcJGgIAAAnscBABEAAAB3b3JkL2RvY3VtZW50LnhtbOx9" +
            b"S2/bzJrmfoD5D4JXfYBYrnsVPf2lUbzlU3diG7aTOZidLDGJ5uhiSHIuZzuLAzQwq0ZvZjuLs55tLzt/bKqKlExSIkVRlMzk" +
            b"qwCxbuRbb1U97+WpG//xn75Nxp0v0Xwxmk1/O4NdcNaJpoPZcDT99NvZ+/vwXJx1Fsv+dNgfz6bRb2ffo8XZP73+r//lH79e" +
            b"DmeDp0k0XXaUiOni8uvj4Lezz8vl4+XFxWLwOZr0F93JaDCfLWYfl93BbHIx+/hxNIguvs7mwwsEIDDvHuezQbRYqPK8/vRL" +
            b"f3GWiBt8qyZtOO9/VTdrgeRi8Lk/X0bfnmXAvYXQC+dCbApCNQSpGiK4KQrvLYpdaK02BJFagpRWG5JoPUlbKsfqSUKbkng9" +
            b"SXhTkqgnaQNOk02Azx6jqfrx42w+6S/Vx/mni0l//penx3Ml+LG/HD2MxqPldyUTsJWY/mj6lxoaqbvWEiZ4uLcEfjGZDaMx" +
            b"Hq6kzH47e5pPL5P7z9f3a9Uv4/uTl/Ud0bhasao45yL6thwvlqt751XaLr7dTxyLabWLeTRW7TibLj6PHtfeYVJXmvrx80rI" +
            b"l7IG+DIZr677+ggrmlqRa/PjbngWWEX9pO8m41jzcokQVOhNLWJ9RxUVsmWuNJkoBD8XXKtpUo0LKzqflQC0IYANoorBYiVD" +
            b"JDIuBs/WreWMKprVSk7cK1rO6LlhYUUfmFcmJWD4tJcIhFd66Bd9e0rWYrgcft5P3KqPLvS9/WX/c3+xNppY4seKjmAlkaQk" +
            b"xgAbzwZrf6ZlRvs1Gl0L/D5J9eHjp8MM9c189vT4LG10mLTes8v+qpOnPWQlBp92QovDlLn73H9UnnwyuOx9ms7m/Yex0kiZ" +
            b"b0dZYMf0gP6rgKxfzNvom/le4yd583Gs3wyfOtolnr1WSeDDbPhdvy4fxsnLzTx5c7f8PlYyL7/0FVjudXlXuufHZxfJBf9d" +
            b"/ajcEASOgGfq/fL7o1Jp+K2/vqI3HcbXUL79AldVUSWv5tPscVWYru440ncs/vrbGTNvHvsDdS/Q7wez8UyFI2D+xaLG0cdl" +
            b"/bsfZsvlbFL//vno0+cDih9NF6Nh9PuhAj7UFXCx0RUP47f977MnXae4zz6OvkXDda+9nc3+sioMwMBI/TiaL5a3M40H/XHc" +
            b"T38yP3qz8dNEk5TV75kvprPfXUVTEh2nsw+rT2sF18B8Mx8N9dtP6lXJ6BiEMUpj/TLfcsS2fEvhtmshJ1u+RQKLbV9jslUG" +
            b"gXz719uECAc/V29Vq+Vc/aj43PBW9xFjFBHF4ZShXz725/2eahPq+DCUXvKtSnCX+lue/NPNp2+/N33sBohy15j6cp604Pz3" +
            b"KA1YyNBKi9UVg/jv6tPK0IVjwJQzY12lu8f+dCXP1Em9fxfNP639xzxSLHS+TCA0SIEta3zD2dNDY8YHUSXsP2tjPsW1fsw0" +
            b"OQEcB5g75U2e7bH4Kz/62H8aL1O/GOlJIZs+9kaV+Gnef/wc104rr+qkLnmIVOCNdJvE1Y4lzMPZdLlQP/cXg5EKd/ejSbTo" +
            b"XEVfO7ezSX+aCPnrqgiDwovk7otED/26WWUsAsl8Sg6qsnBhiOR+VR6ZoKE9ulJCFx938W9n5yQx0Hp1R6sOz1RefdxX5HR2" +
            b"M5/NPpaK/3qZpP/q7aOq0ng0jTrD0WJ5b5Co37nrd2/X73RznpnofNmfDj7P5rrNmSSEOmD1QzQcma6grvJYPvR06z5eqv7R" +
            b"Yzl62AUCpiIyPusMvqseJ1D3jVZWXfTxYzRYBvGl2nmfdXQ3nXW0TZx1HhJ/q64czpQddHQ+rbzztD9RwOtN+sqeYXLB4OrL" +
            b"G91no0E4Vz/rOvcvTS8m37xVCeJiRXhr8CXDUkyLlhd2aBEpUb7KlTtP882scbeox9Fg+TSPlDT17vJxrZZ6d7C06ZebkfFK" +
            b"+oNqipKOWV2hr9dtt3H7w3j0GI7GY11r/b4zv4wmD5ESp6CmjG2g3PRSyXycj6bGW/cvF8t5tBx81m8/qjtvFYK06NQPpphn" +
            b"yfrTwhhX//Lbx/lEv6rktvPNgOx7ArK+hmwZXi+e735U6cObSEUJ/UYHk8HS9Fv/y9tFoszqkkSbuHzzVv03V6Q6Of05Rlhs" +
            b"ocZ+14arbXnlHU1kiGNX/DcXGxnnxlXtiI2JAysJgNNRkmBn4lrybcVoBQkHIcfy5K572X+IE8j+w+oy7ce1+MfZQmdNKMma" +
            b"iq5Qjm4Vo1bCNkMgMbFcd5gGD159uH3SlCj61h8keUY6klCT5Ky987PfhqZPysNC0dVKyddecHV/e20UXkEmd/NafyPhPMkE" +
            b"S2Rq37FKWx5V5hTNvyhf0Ckro0TB4M+B9/6+9+H6v720krkyEiiU6S6/dOvVuv8Qw+x1eP0/GlWp2b7x9wFO4jxOplzvzXv5" +
            b"42/v94FN7fY7vKPl3fsrr/fj364u99A3IWsna9Id1cxpl6T6RzXCxC2WOhB1z4//13+VkXpRKSwiDLcNDeXDYqJEJiymh3TW" +
            b"QXFrrDRKVOBwnudAB+j4d9qo2EwAgyAxrh0w0x0TX1EVlF7vvS/9U1h5Tavxg7ct1i64uw9O4iP3KGN3qHh9+7TsF1u0fokv" +
            b"nG81jJRdAQcB7Hl6rKWJ4Si2HhNbXdDcaNSml0mNOhc4mZaOSDEuAheS4CBvtjkitYH3dXzw9LDI81d5d5NBT2GnHUCTdvdU" +
            b"E9SJCUxC7uqgdXCQSH650V9Job5F6Za2bGqbV7rrL4bReDzKJhvqz6qZb4yxpJpzt9Bm3b0AoNta5T6Mxlmn3iblzuRZa3U7" +
            b"b61m9/3pYB4NZ61V8Cr6Ei1OYK+MY7hhedUkrkmioC023vtofPkPAME/qbDSJB5fQ5VanJi9bYvWjTM6ikGIUdDIFFXyy9GD" +
            b"ta5Mo6H4eLywN11G86nScTbtj1trNe313P/y7viq4Vc069Aylq1f4tvXRRexOMhpSAPpl9tSZRbnOCuwry6wLM7UPDfJTjwu" +
            b"FN84yINZFrfB4pgvMHZ+qsBQfMXPx+IEFYydO/mso03OOZz9tbW6tTjZ73166v/4+1M25rRJQS+42ZgAao1ysV00qN5rZWP1" +
            b"dDGUqBEVbt97lwIAiDnm51ltLn4JmqFIRigx1A7W0oxdiNBdHl9R2WKj6XJ+Ao8nh5PRdLRYzvvL0ZdseRmc6pdY0FqJoqQZ" +
            b"UUoQD3U6aZNm0zmnWYzrhn7oNr0YdwNYf7CkGbohkzj0fiY3V3xFi5LmVTPVCa5mTJDQP2GKwDlFFG1k1NUErUdAMwKxasfj" +
            b"O96o2NcWWkvrhx7D0PdUWvAzGMvRTKFGTnCwLQAG/0Qd51w4wikZ09Yv8W3rIouCOEYIAg81FcShWMcyG8VLLAgJ4Xuh2DHg" +
            b"+ItH8UPGuDAD0Ec/FSt5AR912nDtXd388yUAXQxo1xHiQtFick5fnKJnMohip1mI+uNH44qg5w6RRLr0ZwD9rxJ2q47vmIhn" +
            b"blkXVxRyQRCEmMId0x6VQy5mK6VtyC2zHix81ycG+n+MkHuEmSXCOBQ4R5IxQyxUjGA/B5Rqwia8Dd898Lfa4Z7xJvH+9pSz" +
            b"SPXpKgKt41twe98Le54s3bii70oXb7Q9hxkMfK0ztp5Xxw/aoMVt4AVu711wdV+jUcy2zT3VqWY3bdp7wRB0XOTnPA8EjgQk" +
            b"NFGvlueps/dimw2IjAlkmle/xO26M6oxAiQXQdhQVENsbdA2qpVgCzg+VcnJjuMw/lDDwQf21H62TQIqJIS5nByqLlEEVX/7" +
            b"UiERErpqvqKgyZCZcim+gmK2npQpDKuro2fSLiXexrIFRtDs6suDZmusKLjnqw7E135372CzufMoL7deMNwsaXNX4UYN3l1/" +
            b"6JZt1dzZBll6XKGtdVGyV1LkKdqrTLmNlQEt0k0+jkeD/o+///i/G1O1p9Zyf6z1JtFw1M/td6tc9xTQLo6dedWcvNjX4Zsa" +
            b"VCCMDhIixDpBS4fW0PWE42r2/mKuHQCzdVtrvpdbRquByEP88v4A9IObF3B23u+9ktE+/RJfON/akekUi0jsenLHesrKmS0h" +
            b"K9azK7MtOFowb0mrIF5gSUeyDgC8gHAvbx0VEs94GC5pqYZMZhP/zLCaHMYevMV2mG/VreD2AhtIY+/m9toL/B//euX15P4Y" +
            b"dDCCCdrWrY2BK7izY3lCZQymzt4rx6Bg3KBkBwSTkyQyEDxknIljRAOxY1Iy21ibpCbzixnoTr46EFlJbpsZRqLHTXjD69ur" +
            b"QCHq+na3G81ikyfHaHxdC6cJ6Tk8LckZDeWe46SNpqxGiAFcUpeyW2nZfTnLTJxAK5PYzeNXmumHkEkZk/kKCr8JOsFVcPum" +
            b"J+86t8HV9Qf5Iejddd7e+9scV95QIWIQMlBpRurYhrora+KEV5iRSsylzLjLzbWuiQdXfnAb/Pjb3qOoMUU/joVXBJH8Ek1H" +
            b"w/4+Zw8l7XwyFb3+RKGgc9cfR4tXHYwA6Pxl0gGkc965Hvfno8PZUYWuqpIse92r7k33n3MJ83bzQwT7jLi5YzAwdJiArGXm" +
            b"B+kqFBVdgYmIz9csvoLyVaZRNKaF43Hj4isYXJ1dXOIodtMr07rxzDUyy1BSM9f95duov9g2d03j0f74RFeWtMcOlJU6lP3x" +
            b"FdzdV5q/qsPG9rbx1+VnBzZmd8lIaKndbdk6c5RWqdBHnAkAzxFhDTfOSR3Zu/dXPe/H/77pXZfGhfoqlZR97e3uylyNkhjf" +
            b"aEDarejVf/7HvpquzljfX9OGxxUJBSpUYMZhRu5FmuI+/03uOtb8bMlkmxl5aGLIg9MgRABW2iNwelq6Sl2T/tnzfPDtMSfu" +
            b"y412gDL0ArN4K90Oqkux8HIDo4XtAFzuONl1aHXaIbuY45DhzRoWAHneokrqXsiS9y+3WxoY9pfnFO6DOHI9nGbrAbKe6GT1" +
            b"uCjfh1qjIhtjHKepyD7DF1XsQ2TkbfcmAAjBqKy0Lu/lvGrWzyT55Kn8zM317f1150Pw9vdsury9QaHjQ6C8cbZBoY9xKMzZ" +
            b"fu1rULRfg8b11i2x30wORxAK0thmF4Krblk9YCbnJFOdzKMBAvyw8zSbmbfB8ROS4jXhQm9zTTPrp+VsEz40yYjrmWOJ3fXu" +
            b"dixrPAWJKFOwdAnoSyvXe3dzfXd/fddiFdvcfPfyz7LNbddq7Env+navxwucWkHveuN8tBZp1+aWk7f3vTdtVvDPvX2W2Z3c" +
            b"bNvcdPe3csfo9Etr6N7Ku97b8xt5K9+832s9pfXPKeUQ6wLS5aVLAF7az9zcXn9oNxhvgrfXHT/wbgNFD98Gb3p3b6V+1lHn" +
            b"6j//o4Ow+qkDHa5f40vWD0MyF3DEAdfXINEFQnVGJ+h411cffvzrVe+60/Pe3XUguODZoYiLCtQrZEQEySjpmuVDqbgDqrvp" +
            b"UTMl1zCEdWvEba1/kB+XkVYg/f3X9dV6uwE1K/Fz7Ovr6r7kYaSbV2xstRSrlV47CJ9+8uqmuKoPBT1g8d7+o+OG42+RuaJa" +
            b"pqsrHGgQ8kDg/NZAJAhxGTN6b8Jjg0EmvxjpSSF1Vv4lNDozwpC0Qyz1IWVHGtCr1zWwCzuWxYz0sLXNDXVq2YObd/Vqg5BQ" +
            b"IuR49Gld+UGkT05eX7cNLMT3EBci7ww85GIq9CDEHmBJfjEjVCnHcRz8/M/BZi1LUZX15fqKzaixsee8dx9kyUE1bJqHNW+C" +
            b"8zgoPDFiGGKUAJJbg018AAWExiT/0Ii5+vF/3gW3KheQnavre9kJe3eezD42qiKG9JO9j4ehg3GAMPc5FLldpiyQHhHmAdV/" +
            b"KBxsrDv3FX3SGV3wrnd39+N/bZstqOBFtiHgyCHuYGDAgEsS+lX2wbYEGEkLNgCMNAI+yLfXt0HZuOF2KNXail8Lo//g3r79" +
            b"UzEw9Ut85Xxrp6X6nIaAC2h20O/kFKnUsl2cQqXIK2DX5xSbtvhSNMD1QuGZOZy0f+YBRgCZTe/1zLAZZmD6I5laIqY1d5+g" +
            b"JTYMspiTr0y0mqdthEvsm/b/YkwCIwQd5GhjT9PO0GEBIqX5wK5daG0E4c5YkYFmclP6yIb4uy0RZWurHCRc+/daCwMrsJgX" +
            b"JCJQSkLDMPe8T4R8yPzyPCNuWk+5Qfx83c8PuPWeyCaAl7ROI4Vo5G2sazue5FNWpKIlbedy+3Mu6vgYo9yJ4xiGRFHyeEND" +
            b"KeQxxoGjGZuFfLMYBDtAmDR8Y+VdHM2a4KlrorLRknmNsuC0Bznef5SLuAJwlj/bX6hoDLzScdG4mX6alFrrEW+CQshk0Gm7" +
            b"M780b3Zbm6oxRLEucEAXY/YKkWJg6Zf4hrU6ReSWuwGGvr9jSZ4ltycktxhBJqjr5wIhRgw7YM85rrZYYtrMLK1tC61Fwg8E" +
            b"D3ITZERy7LuG7Fpa+4K0tlYy3m5ai7lwieflxlEIg5zK+JRuS2vrA8/S2oLisuu/KlpSQ7SWhZg7MMhtBqEepT4Injc4WFpb" +
            b"EfKNgWIXrYUOwthvDoQXG7sGGxN96pq0k9YCP6ACgRyVAQQg7rPsfmFLaw+LNK2ntdQVjBCQSzQsrdUfXojWKp4REuHrpml0" +
            b"6YSltZbW5gKBSyXwaG51AGDCIyxxn5bW1km1TpJ3t3xiVjgcOzy3MhATKJDrGbdvGWz9vMIy2ILiSrKiYktqiMFyT1ARmNQ9" +
            b"BXkoOQQ6Q9kJectgd7jV2gw2e+7JBggtgy2sSTsZLJLS5yp3yVoaV6EFY549UsUy2MMiTdMMFvGuSg1eoexRXRlU6Zf46rUu" +
            b"ma5JDxpSRgLEd3AlS19PueQY+YF0w9w4rqWv2a609DWHpxpRgGLOZZinr0xSIFwTG35WpLWYqdbKr1s+1wqFLwlIIss6bcc0" +
            b"9GVYYTjcMtUsxra2TiOFaOT9Mky1Vlrd1BJi6LsY5E8H4K7LoOf+zCunLCktLM+S0iOTUg58hh1zuEbKqFDAiM+BJaVtJqWQ" +
            b"dxlhr5yScXj9El+91qWIlEKIJeb5PUmWlOoPL0RKqc8AYoGdU7WkdB881YgCxPNA6OWHJol5MAMtZROWlNYlpTWTgTaTUoSk" +
            b"4IqCZmGkSKmHPGJ60ZLS+vmDJaUFxWUfZFHRkhoipRjTwGdmqW96OM8BDqLwZ47RlpQWlmdJ6ZFJKRWMM8Rze+QQodh3yw/o" +
            b"sqR0p9ltbarGEIVhl3PnFSk5tUO/xFevdSkipZy51HGkblxLSvWVLSClUiIAZC7Hs6Q025WWlObwVCMKQAIg5F7O+AkQIOBE" +
            b"xwZLSnemVCdJpdtNSoEIHYrzDosxwHwvRTYtKa2VP1hSWlBcyVKxYktqaleqro70cmP5GISch07wa3tOS0pPbTl/EFJKHEAd" +
            b"wbT5pIyK+k7oSnMKvSWle3Z2YVBpmpQK1hVUvNr6JNEEVfolvnqtSyEppT4QyDwE05JSfWULlu9CCXyfa2mWlBZ2pSWlOTzV" +
            b"iAIYU495Zv9oemjSw4wAd/0kcktKU779IDnaX9dKpdtNSrnrSuajnMNiwhM0rLLsypLSLMa2tk4jhWjk/TKktCQBKrakpmZK" +
            b"nVAC5OYgT0KXQwotKd3Lg1pSaklpTEo5YVzS3GG/+tEFPPAtKW0zKWWAdwXGr2gzrBQ7nGC069lFlpWekJUyhKSUq46yrNSy" +
            b"0mPRCegEHqBhbkgKQUdAAp9hZVlpg6y0Vi7d8qnSQHoydHND3MrXBoiVw8iy0t0JhGWlBcU5dSypIVYKoa9cp8gvNfQJE6DK" +
            b"mdUJz7CQL3KrdUEBN6jj1oZvrDxLVY99/JEjfAlpztKw5yGJgF3U22qq2sVCvAKgGFT6Jb54rUoRUUUhEpSZJ7RboqqvfHmi" +
            b"CihxPGoegW6JamFXWqKaw1ONIMAldAHx8/NeiAjieXb6dJtrP0iO9te10uuWT586DsXEHPufghGABCl2UuEMaEtUsxjb2jqN" +
            b"FKKRdzyimj364ugVKUmAii2pqTW9iqWGOJ8+I5dgxLwKYzOWqO5wq7WJqp1T/cWIasB8LEw2krI0ClweuMJg2hLVhiJN00SV" +
            b"8q5DYFNMlWIOuKC5U1EsU9UfXmpKlQTSdcweFstUC7vSMtUcnmpEAej6oeewXL4FQ6iyrUBvJrRMdWdKtXcqVSvBbjlVxThE" +
            b"Lsw/rohzpohBhQkmS1WzINvaOo0UopH3y1DVkvM3ii2pIapKHUZQIDRyUpAnvss54npTqqWqlqo2bahHrklLT+/F1HFJfvUC" +
            b"cbhHhXnEgKWqe3Z2YaRpN1WFQiKg0tUsECxV1R9eiKoSISUhftJRlqpaqnosikE4AkKx0izSlKOU0iGls2GWqtamqrUS7HZT" +
            b"VcI8JkJz3nOaqrIQB8Ae33toAmGpaqWKVLSkhqgqkZwxN78plXHhQWBWqViqaqlq04Z65Jq0k6piDwQS89z+RIqwlD6rYGmW" +
            b"qlaONE1TVUy6gICmqCr3sMtFkJtet1RVf3ghqgp9hwRh/iFQlqpmu9JS1RyeakQBTl3g+XmKocAnADQPOrJUdWdKtXcqVSvB" +
            b"bjdVhdLDwPE1YtIeCyEJqDnq11JVS1Wbr0jJo/aKLakpqsqpF/BAgzbtOkEoaIAtVT3cr1qqaqlqvH4BYYdirMNIehzUQR4T" +
            b"rMKJ8ZaqVo40LaeqQDhCyNzooKWq+sNLUVXPJaqxd4weWKpqqWquYvvnW8BhhMH8gCXnvkdcuwB4m28/SI7217BWgt1uqsoA" +
            b"cJMHFqVn5339gEj2DBpLVWslEJaqFhRH6lhSU1QVu5TiMDfKB5U79YDzTEEtVa3rV2tT1exZABsgtFS1sCbtpKowYFjK/BZF" +
            b"zAhkGOgFYZaq7tnZhZGmaaoKu5yCLsKNsVWkHygAaG4ZoGWr+sMLsVXkCtfx5I5DmS1btWw1V7H9Dy1geuIr1F2aWcgWhhLF" +
            b"Eciy1V1Z1d4evFaO3fI1wBi7nmueZJRmqwiAQPr2aakH5hA/EVutlew2ddaRAJiHOAdChjhhfpWnWlj+uMPTWf5o+WNsaQ4m" +
            b"rgQJk1hbGgQQeoE9lLfd/NGhpIsxaow/Opi6HNs9pC06mFeESs9dXWL5o+WPuYrt/+gPT0DpuPmFuRJBgh27h3Sbez9IjvHg" +
            b"NROCVs92UuogJHODkMRHkrpmh7Llj38M/sjqYLsh/oi4Q4jH9VFD6fnH0AkFDiusDrf8cYens/zR8sd4hWRIqGAwv0KSQA+H" +
            b"boWjvix/rOz7m+aPhJGuoPSV08zzRyliHodhzuda9qg/vBB7pJxIsjEnZNljtiste8zhqUYYoCKQALD8WllfxSz+qz/b/cXY" +
            b"Y60Mu93sEREYcNcYZDpxZ17AArfCwkHLHrMg29o6jRSikXdE9sjrYLup1auAM4D93PYv7jgwlKHpYcseD/J0lj1a9hgPOkse" +
            b"UmFy9+zsoyed8rTBssedZre1qRpDVMPskQXMl8g8Y9yyR31lC3ZaIl9iL7BrVy173AdPNcIAdWhIBMidbIFVFJCM24eCbnPu" +
            b"B8nR/hrWyrDbzR4xpy7EXg5HACL1nSzFkWWPuzOIn4g9luQkxdhuiD1iDyLhG56YBqEDMPLNAJllj5Y9Nm06R65JW5/T6Xuh" +
            b"k5/eQMxBwOEm2Fj22JDvb5o9YiC6ikS8EiVj2PolvnytTCF7FJC4EuaQYNmj/vBSOx9VjwBglgBY9ljYlZY95vBUIwxQyhhD" +
            b"Xs74KeN+CMzCFMsed+ZUe+dStTLsdrNHigPuIpybeyQoQE4A7c7HAzOIn4g9ZnlCRWw3xB65lD7kJDf3CFQ09QJsYG/Z40Ge" +
            b"zrJHyx5jd+8zgnH+mQcEBCQMWAVLs+zxxdgj7FLEupDyV6QEWPolvmGtThF/hC6AHEm787E9/BF70kEQ6VBm+WNhV1r+mMNT" +
            b"jUCAQyYFyw8j4tALAmwOVrP8cWdWdWA2VTkhaDN/5MTjoZff+UgdFIRhOY4sf9ydQ/w8/JGUnMZQjO2mZh85pkLQfCYTuqEL" +
            b"eIUHwlv+uMPT1cYbuICorYeIuq4HQzPGlR50wA4hwGRglgrVR9DWpmoOVsTpOkwRoZLlPPolvnytTBERAjLwWchyY6CWCOkP" +
            b"L0SEiBsASMzmF0uECrvSEqEcnmqEARYIwR2eQxrmiCgMlu57sUSoLhFCtZLFdhMhQKQjgcwtHAehcCQ0D+6xROiFclCSnVSo" +
            b"iLbGprYEBWTLgHvou+AXH2exLKTChIwHmMdQkpGuN4M5LJDEEFrLQuojaGtTNQYrqEgIEE2dQwmQpJj7OzYeWRJy0nMoKQ83" +
            b"HuhjSUi2Ky0JyeGpRhTAEHPJ3NwIBPBcnzjC7gWrlB3snRXUSgtbvhcsBNhjMH8EIJSYO7DCNhxLQnaArD4JyU69VERbQyQE" +
            b"BD4SjjnQNk1CAj9wvNCUYEnI0RHQYhKC/ZBilB+7oERiSpwKYxeWhLwYCcHM6UKGX7GStQX6Jb58rYxWxQ0Q5Ulyu0ICIlAF" +
            b"AVrpPMPk/lhwok+OD0DmrIBXzgcgcISZqN2B8LW47YMtYSACCPPHeXMGuXSyz3VYV34DstlfDGRTNT0xZHkGj7sS9m3+quge" +
            b"DZabW/njbzIDnK0i1lUxcs7pCpiFkjvfJuNVovM4jxbR/Et09rqzu6QSZf3gJ1H0Rr6R74Kr++tW6FumaTj7a9mdL6zdcNZi" +
            b"5Xqfnvo//v7UYg3P99DNjNo0rdve9Vf+KCPvom4Qk/oMWFFpKK1CEMMUJ4qeKIhBRrnMbYbZOuq0M4gZ6UkhNSIWMSQ1CVl0" +
            b"Hb/2CVkb7nI1QGh+1z0cX5dGTvk9GiDe9ZXf+/G3H/8e3JUgcLuTTfK+EvENBIUNjWtEryMqmisp4Q1l+m8ParGF5hGMQl94" +
            b"HGhTSI9CcKQIZzx8cro0LA1NB8Vns8cM4BwmHmnDl66b4znxNl+Vo7bMsXmzqbKoSdSJFsv+QzSOBqPhrBNNOoPZdDnvL2fd" +
            b"nY5PvzyMNxubQx+FXn7okDgORE6gnchzYzNGEXlu/1RjZ38xjS18hLEsbmxvNn+cDSNdYDKAuuk/koZMmmEeqsrqFu0vBqOR" +
            b"6q7RJFp0rqKvndvZpD/NY9D4kXyTrwC3iAbLm0wgSKpgFP10p6VojwydeJL1s+4VofyZKeTx07u+vnk5e1TlJPueYlQQZIh2" +
            b"PJSsiXfsAg1+kt8+R/1hNNdzGOa3j7PZMvXx09PSfEyKGszGusqJkepr4lrFFTBvH2bD7+bNcDZ4mii2/vr/AwAA//8DAFBL" +
            b"AwQUAAYACAAAACEAATOLbAgBAAC1AwAAHAAIAXdvcmQvX3JlbHMvZG9jdW1lbnQueG1sLnJlbHMgogQBKKAAAQAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACsk8tOwzAQRfdI/IM1e+KkQIVQnW5QpW4hfICbTByL+CF7CuTvMa2g" +
            b"qagiFlnOtebc48Ws1p+mZ+8YonZWQJHlwNDWrtFWCXitNjcPwCJJ28jeWRQwYIR1eX21esZeUlqKnfaRJYqNAjoi/8h5rDs0" +
            b"MmbOo00vrQtGUhqD4l7Wb1IhX+T5kocxA8ozJts2AsK2uQVWDR7/w3Ztq2t8cvXeoKULFfwDdy9IlD4XE1YGhSRgFGaJCPyy" +
            b"yGJOkfjH4ieZUihmVaChx7HAYZ6qX85ZT2kXT+2H8RgWUw73czq0zlIld/3I4zeakribU0KbdA8nAYONlsewyLxV3w787NjK" +
            b"LwAAAP//AwBQSwMECgAAAAAAAAAhADFKNLQkDgAAJA4AABUAAAB3b3JkL21lZGlhL2ltYWdlMS5wbmeJUE5HDQoaCgAAAA1J" +
            b"SERSAAAA6gAAALgIAwAAANoMgIAAAAFKUExURfDw8PCAcOBAMPBQMOBAIPDQ0PDgsPDAEPDAIPDgoPBwYOAwEOAgAPDQwPCw" +
            b"APDAAPDgkOAwAPBwUOAQAPDAwPDggPDg4PDg0PDw0LDQ8JDA4IDA4NDg8MDg0JDQsKDQ4ABwwNDw4ACQMACgQLDg0ACAwMDg" +
            b"8IDQoLDgwJDQ4DCQ0ACgUHCw4EDAcKDgwECg0BCwYNDw0FDAgBCAwODw4KDQwFCg0CCwYKDQsGDAkCCQ0HDA4ODw8FCw0DCw" +
            b"cHDQoDCg0BCgUGCw4NDQ0ODg4MDAwODQ0AAAADAwMGBQYJCAgCAgIBAQEGBgYEBAQHBwcLCwsFBQUKCgoBAAACAQECAQIJCQ" +
            b"kLCgoICAgGBQUBAAEEAwMDAgIKCQkFBAQDAgMIBwcHBgYMCwsKCQoNDA0FBAUPDw4JCAkEAwQNDQwNDAwHBgcFBQQIBwgB+5" +
            b"82wAAAABYktHRACIBR1IAAAACXBIWXMAAA7EAAAOxAGVKw4bAAAMc0lEQVR4nO2c+ZvcNhnHByiUHoRypfRIO026tEC5yx3O" +
            b"8UQm1ozHlsaZ9c5uDhJIC/z/vyLbkv2+8jGS7R1PQN/nyZNd6/zolV4dlnc2c3Lq0Be++KWDeunLVfyvvPzVg3r5lel4OvTq" +
            b"a4f1+teq+K/c+PpB3XhjOp4OvfraSwf1DYfqUB3q5HKoDtWhOtQTk0N1qA7VoZ6YHKpDdagO9cTkUB2qQ3WoJyaH6lAdqkM9" +
            b"MTnU/0XUb75+WN/6dhX/jRsG+s50PB26+ebNg3oTJviugaaCcXJycnJymlJvvW2kd96tktx6z0y3pqNq0vtzQ4E0H9y+Y6Tb" +
            b"H05F1aS352dGmn8PpvrIDPXO7Y+n4qrr+6akP8DpfmjKejJ2NbXp2VxLeMuwC5+MXc1JP9GT/sgQ9UTs+o4x6Vk9sSnqnds/" +
            b"Pj6ZLmObaj6p0EemXfgE+rCxTc/mP2lK/9MXxq7mNq35pEI/MzbrxHY1t+nZ/J3mLH5ujDqpXW1s+ou2TMxRJ7SrhU3P5u+2" +
            b"5fKeeReezK4WNm3xSYXMPdNUdrWxaYtPKvSphVknsauNTVt9UiELzzSFXe1s2uqTCtmgHt2uVjbt8EmFfmnThY9sVyubns1/" +
            b"dSi/X9vZ9TfHYCxkR9rpkwpZeaZj9mFb0vcPZ/lbK9SjsdqS/s4kUzvUO7ePcrb2ezvSs/ldk1w/tuvCR/FNljY9m//BLF87" +
            b"z3QMu35iSXrWcPTQqLuWqNduV1ubGvmkQpae6brtam1TM59UyBb1Wu1qbVNDn1ToQ0vPdJ3niPbjtH4c2qU/noxd7W1q7JOk" +
            b"rFGvya72Nj2bv2VXxJ96sF7DuqmHTfVXNIdl+hIHso7eh3vY1MonFTJ+iXONdrVdDeakVj6pkL1nGtuufWxq65MK9UAd1a69" +
            b"SG19UiHT18vXZNd+pH/uV9hfprRrv94771laH880ll17knYeh3bJ6qh0VLv2I+3nkwr1Qh3Brn/tR3roOLRLNi9xRrRrT5t2" +
            b"vaI5rF6eaShr3947oPsKfdAPdRir9cpuWr1g1XVycnJycnJ6YbRA8hqetcurZbZUWpiWeK/5cXsZUh6O1l5AGbQkSH7+kBjq" +
            b"b6jw+wEKpKvmWmolUvW8o5xgHW70bCIcJQZBDAeVBTO+rUTX+UMKn7WLrmBTckZRKKckaUZFeQQlams5nFJK6DpG2axQaewB" +
            b"CApg9fnoqB6htXBOdqOgSl5CoWmnQ/XrpFkxDX24J2oWl5yfAGpMGpPI/EZC3fLUnx71osmozWYdgArbbipUr9moIkp9tA5C" +
            b"3ZbDfyrUsNmokGQk1LLmU6HCBBz9wpb9ULMJJpdeFRqOiopmYK0kGBQ1ZMLpBQW1QHOvOSrfJ5l2K59osCrBSKhQHq6ZX4sg" +
            b"FIFiWYyMzKke2QiVXpTxQ8zKyWJKVIiW5bzW0Hug+jABYpUZToOaMC2HS9aRwhpVc3pySEyDuodj836WBplZm1rtUe/hOl5N" +
            b"h7oAHYynOdhDCP9oKOpsy+tBk6DC/iVrvqs/GoIa0HrQJKhbyFXMetDQW4Kn1j6oJ2LVDcKSe35oBxqh+D1Q6YmgwpmFc/nw" +
            b"MXxIUHx71JihoGgyVGjUcm30BK6f8NRqjxrgyebxVKgJnFhYeU4A+xxOZIvqabt+djkVKqwIWAVeoR4Mp1YrVC9eUUzKmTcR" +
            b"KvK1IDkaX2o3Yo5abiuYvrWZbrmPFm3p36sA2ARozT9sv7pNd1Ohos0pdLXIMcNd68CtOZtNhLqByXmQ7JSSK7TCAVPrIFRe" +
            b"ni0fHXWNCiyPDjLhgJFQWXk8enTU1OxoBu5ahxyOkqp+j4+MukvNSOGaf8iRNzh/DI+MitcxHQJTaz9UMTbIGr5vSzAqfMeB" +
            b"UbejoC7ajn/rqqZWwxPDStnAZ2kQ4i2+tjCGb8KadgdDUR+bGhUimZ0Y8kBpu1+f7zb1V7m44sDFP20JGYRqeF6ci6guZrYw" +
            b"rB+V60IVhy4e++bq/cIQ1I22ltOFGqJs3bFQkZ/g1XmzNqrKJh6EiidVGlz4WLTRE46Fio3HmWzKGAFBcw9BRc3HWe36A273" +
            b"NBkXVetTolOtw90qwKSQaADqTjNqLal2fuuPizrjmlPkDe944LHAAFS/Zfi3JFVmHw219fUfwq/i90d9ivtv010ArTHCcVEN" +
            b"VqUc3jzpj7pq7J5ICVo3yhYeD7XlVkJbrfqjak5JfwuVC/vgYvU2HupsxbpZKXoN2Bs1bp3CgbTp6NnIqLOoy66c4kmhN6pG" +
            b"EdUSZsITAqfeyKizXe3sqSqNaWNqSThcWTehoggqucfgY05qF+MKpRTGYkm9xAq1+fEBeWtSv0QgltBig3CpRV0SuJRLm1DR" +
            b"Yk9VIcSPm/tvNppq0ZbNGc5aHh+GDQPGqgk1n10JvWrwHV7rL03PbpZPmx93py5+wym9xpj/aLsw2lxIHF7tubyeGVys/lm7" +
            b"a+Lk5OTk5OTk5GSpuBJ6axAXy/lFrK+hL2O02PTiuL749HbrgBD+/FGVZRI/0MOpv3oCnl3GT3EuGy1nUZLXFX5IhJUivLrK" +
            b"S0hxaXWnPjoCIWhhHhJG9BKflQt59qwpWURSGU6C6tCWsBRnExC0p9iIktDOcU2aznzaRbl6R0rEbqG8R0bk7m5HOcPHZQyf" +
            b"tMB9XiEvR4geh6uHrNoBkWo3mDVBHu5nMR/Jx5+RLX2OMvLxbicSVWX4AbVDLfNbxKJo1bAVann1WAqj5ntR3LiB2F7JFvMu" +
            b"qLrSXKGKcPWpkBcRrvqEQNVaVUMVmzZ8ytMfNU+s7lgAVGEDmACjXlGeUHSf5T6D2/0r1VFK1DCFGVwy9RIgsypuVYyaMBpT" +
            b"VPYg1EWZV4VK1xQdrmDUrN54Wx1QOOQ8wlYyQ18ViIbkSrXuZ4Q+S1FOvvYbne1pCuAGoc64GlsVKls8RJ/1IdSEpclsTcF9" +
            b"lgXD3yms/UhmWCTbEO07BpWfQE1C1KoIdUFEUJLCc/bRUcnCI3A0ItQLSrTai7ZpnAIU6opqV2h9Sj7N/heoO9ElgDtHqCEl" +
            b"m9ldhofbAFSvoQOLml0SEAmieiS3AjxpimjzDKBQff1USrRN7qRy1AVsVYQa5OnE0P8cFDUANaSs5pYyI6xpWtoNoj4qqrkC" +
            b"lqyhzFSGRbJUPy+L0+Jdf44q5nG6r7KCV0fov7LIcHgMQQ0r62HU2ZaWh6EQVUwr2X+fs+ormbZTToXKtMkzg8hrX6DCVoWo" +
            b"kTzNxh3IEpXz5+pFsMBWaTVUMX2qIgDqUrVxUHnGtlNOieox/eR5kRauSKKK/FWrQlRlhHNaXW3pgVq+3ufbMhsNNTtU92uo" +
            b"YlwuZKzSMxJt7VRH1V4LiAnuCqIKK7MaaiJ7+ewpqZqqB6o06l4swJkyq44qypXDGKCWFvQqwMGos1AZHqDmnj5XUP40aKwu" +
            b"1rRhspFzg/CN+U8VqvARyhv9W9l3BtwKUlcHzq8RlqjZ9LMr/ldVk54+U1J1oGHz6orKi/J11JgUzVChisH9LMp17qt0g93S" +
            b"LH87lDdchfofsWY7L4q6omVbDkMtf62jZs2whqjZh8nVrVHltoIDkw1rmGx2GDVbk3CESkFJvLxuMhB1LYdCA6owWPZirUQV" +
            b"+zvwZav6YOHqwBJi37mEmJUQEUAV/h+WpHYXA1GjDtSsY3kVKrLfQiUIDywMI6p9tryWbQNRiwViiVp6elljqh4PQr2Q+TSh" +
            b"zpKsvgp1idftXE4RS305L6VQhS/DW31VAYQqFohphYrrGKkqDURVII2owgI0VIcO59g8OypvZGnb29D3ZIblvMxheKKWIQg1" +
            b"e+xHsmqide6DFE+UEx+GGqptdjNq1nkCWWetjcTmrfCM0ntJeaT0cxJVrPwegfByO45Rs1bd8iKpj3apVQ8eguqds/Z5tQAi" +
            b"6iip1hF9deeCgrOCTaqWeSWqyIKVXXwjIsvL+Rpqtr7meDZQCnP3mKOac2Y58mCVT1hrPwDnaC2oYikjL4KsdU8rupy6kSXq" +
            b"H8WfL5bJc0LJSmWo+BPhQ7erzcJb7nxWtbSOuiEStbYDvifzyvx0paY/lIMFry6w9Eo9LlGZtpO+KCrn6U2dX20ofsj+OhFl" +
            b"2XdQtLp8T+hDFfEBTavw6p4y0Y4mQ5khWApK+YVHjuBVCtJ84wZqX95wjUJwohz4Rb9K9gG+H3o38PPv6INAn1NWfqBaJdln" +
            b"X3yJf+dl4iKZ1C4QwVl4BE5qgr3215rWvp8/90P8XGS/3+UFAj3UIx1Pi2W87HIai+WmM9zJ6f9a/wUafYF7lYQr6AAAAABJ" +
            b"RU5ErkJgglBLAwQUAAYACAAAACEAlrWt4vEFAABQGwAAFQAAAHdvcmQvdGhlbWUvdGhlbWUxLnhtbOxZS28TRxy/V+p3GO0d" +
            b"/IgdkggHxY4NLQSixFBxHO+OdwfP7qxmxgm+VXCsVKkqrXooUm89VG2RQOqFfpq0VC2V+Ar9z+x6vWOPwZBUpQIfvPP4/d+P" +
            b"nbEvXrobM3REhKQ8aXm181UPkcTnAU3Clnez3zu34SGpcBJgxhPS8iZEepe2P/zgIt5SEYkJAvpEbuGWFymVblUq0odlLM/z" +
            b"lCSwN+QixgqmIqwEAh8D35hV6tXqeiXGNPFQgmNge2M4pD5Bfc3S254y7zL4SpTUCz4Th5o1sSgMNhjV9ENOZIcJdIRZywM5" +
            b"AT/uk7vKQwxLBRstr2o+XmX7YqUgYmoJbYmuZz45XU4QjOqGToSDgrDWa2xe2C34GwBTi7hut9vp1gp+BoB9HyzNdCljG72N" +
            b"WnvKswTKhou8O9VmtWHjS/zXFvCb7Xa7uWnhDSgbNhbwG9X1xk7dwhtQNmwu6t/e6XTWLbwBZcP1BXzvwuZ6w8YbUMRoMlpA" +
            b"63gWkSkgQ86uOOEbAN+YJsAMVSllV0afqGW5FuM7XPQAYIKLFU2QmqRkiH3AdXA8EBRrAXiL4NJOtuTLhSUtC0lf0FS1vI9T" +
            b"DBUxg7x4+uOLp4/Ryb0nJ/d+Obl//+Tezw6qKzgJy1TPv//i74efor8ef/f8wVduvCzjf//ps99+/dINVGXgs68f/fHk0bNv" +
            b"Pv/zhwcO+I7AgzK8T2Mi0XVyjA54DIY5BJCBeD2KfoRpmWInCSVOsKZxoLsqstDXJ5jl0bFwbWJ78JaAFuACXh7fsRQ+jMRY" +
            b"UQfwahRbwD3OWZsLp01XtayyF8ZJ6BYuxmXcAcZHLtmdufh2xynk8jQtbWhELDX3GYQchyQhCuk9PiLEQXabUsuve9QXXPKh" +
            b"QrcpamPqdEmfDqxsmhFdoTHEZeJSEOJt+WbvFmpz5mK/S45sJFQFZi6WhFluvIzHCsdOjXHMyshrWEUuJQ8nwrccLhVEOiSM" +
            b"o25ApHTR3BATS92rGHqRM+x7bBLbSKHoyIW8hjkvI3f5qBPhOHXqTJOojP1IjiBFMdrnyqkEtytEzyEOOFka7luUWOF+dW3f" +
            b"pKGl0ixB9M5Y5H3b6sAxTV7WjhmFfnzW7Rga4LNvH/6PGvEOvJNclTDffpfh5ptuh4uAvv09dxePk30Caf6+5b5vue9iy11W" +
            b"z6s22llvNcfl6aHY8IuXnpCHlLFDNWHkmjRdWYLSQQ8WzcQQFQfyNIJhLs7ChQKbMRJcfUJVdBjhFMTUjIRQ5qxDiVIu4Rpg" +
            b"lp289Qa8FVS21pxeAAGN1R4PsuW18sWwYGNmobl8TgWtaQarClu7cDphtQy4orSaUW1RWmGyU5p55N6EakBYX/tr6/VMNGQM" +
            b"ZiTQfs8YTMNy5iGSEQ5IHiNt96IhNeO3FdymL3mrS9vUbE8hbZUglcU1loibRu80UZoymEVJ1+1cObLEnqFj0KpZb3rIx2nL" +
            b"G8IhCoZxCvykbkCYhUnL81VuyiuLed5gd1rWqksNtkSkQqpdLKOMymzlRCyZ6V9vNrQfzsYARzdaTYu1jdp/qIV5lENLhkPi" +
            b"qyUrs2m+x8eKiMMoOEYDNhYHGPTWqQr2BFTCO8Pkmp4IqFCzAzO78vMqmP99Jq8OzNII5z1Jl+jUwgxuxoUOZlZSr5jN6f6G" +
            b"ppiSPyNTymn8jpmiMxeOrWuBHvpwDBAY6RxteVyoiEMXSiPq9wQcHIws0AtBWWiVENO/NmtdydGsb2U8TEHBOUQd0BAJCp1O" +
            b"RYKQfZXb+Qpmtbwr5pWRM8r7TKGuTLPngBwR1tfVu67t91A07Sa5IwxuPmj2PHfGINSF+raefLK0ed3jwUxQRr+qsFLTL70K" +
            b"Nk+nwmu+arOOtSCu3lz5VZvC5QPpL2jcVPhsdr7t8wOIPmLTEyWCRDyXHTyQLsVsNACds8VMmmaVSfi3jlGzEBRy55xdLo4z" +
            b"dHZxXJpz9svFvbmz85Hl63IeOVxdWSzRSukiY2YL/zrxwR2QvQsXpTFT0thH7sJVszP9vwD4ZBIN6fY/AAAA//8DAFBLAwQU" +
            b"AAYACAAAACEATUGfRsYFAAB+EgAAEQAAAHdvcmQvc2V0dGluZ3MueG1stFhtb9s2EP4+YP/B8Oe51isle00LvS4tknWoMwzY" +
            b"N1qibSKUKFB0HHfYf99REi0nYYu4Q/uhpu65e3g8Ho/HvH3/WLHJAxEt5fXV1H5jTSekLnhJ6+3V9M+7fBZOJ63EdYkZr8nV" +
            b"9Eja6ft3P//09rBsiZSg1k6Aom6XVXE13UnZLOfzttiRCrdveENqADdcVFjCp9jOKyzu982s4FWDJV1TRuVx7lgWmg40/Gq6" +
            b"F/VyoJhVtBC85RupTJZ8s6EFGX60hXjNvL1Jyot9RWrZzTgXhIEPvG53tGk1W/W9bADuNMnDtxbxUDGtd7CtVyz3wEV5sniN" +
            b"e8qgEbwgbQsbVDHtIK3Hib0XRKe538DcwxI7KjC3rW507rl/GYHzggAV5PEyjnDgmIPlOQ8tL+NBJx46BtZG3+fMGUG5v4jC" +
            b"cbUf6keZn3G1pSx3l9HpPZorWyzxDrenjOwZN+wyRu+MsU8wxov7c05yWdD8E+GxGvewfemWIat76IauBRZ9zRhSuiqWH7Y1" +
            b"F3jNwB1I7Qlk56TzTv0Pm6x+uiF57OQqtsNgw9QAQv8OStoXzqvJYdkQUcC5hnroWtO5AuA08c1KYgmMy7YhjHUFsmAEgwOH" +
            b"5VbgCkqblnQ2JdngPZN3eL2SvAGlBwzrDJyBcndsdqTuCtDfUFo17jn+YC7wASb5TdDymgv6hdcSs1WDCxBqZdseyEraNgwf" +
            b"R8V0tM6gvB+1hdPrFzsscCGJGAgTMBKcaa2S/85lAjVaQAkZLLqKrUZ7dicw7VwhHbRvSZ7d4CPfyzPVVX89AGWNK9iXJyX/" +
            b"lpdExW0v6OsTSBn0yx5CZJ6Iw3ph2eRO5cNKHhnJYXUr+oVEdflx30oKjF3c/4cH33IAdhVm/gQZfHdsSE6w3EMcf9Bk3Vbl" +
            b"jDa3VAguPtQlZO4Pm4xuNkTABBROwi0kNxX80MX5muASuogfNC9k2F+gDAXEhdwr7mMuJa+uxxP0/fN2B2h+nt/QC5WtHnzm" +
            b"XJ5ULYR8xwt7TxU6IpYXxFFmROJgsYiMSB64/pDKTxHbcmJdJ54hrhPmiRlxXeQakYXtxWabxLPN8zgLy01TI5IgPzPauFAu" +
            b"A6MNuJYtciPi+bk37P1TxPNQHnhGJAmyLDYime+YvfZyByULE+JbrhUb2fwc5ea4IcsNkqGUPkOQ55r35+u5gxauYxtXGsAm" +
            b"6PvgGZI7fmbc7dB2YsvoQej5nmv0IIxsd2Fmi4I0N+52GNu5Y8zrMEaZOQ/C1HFdo83C9kPbaLNAbmyOdWT5jhsYEc+2XeOe" +
            b"Rj5apMY8iEJw3DxPaGWuMaJRAofYuHOAeIExolFqeakxolGKMsfodWz5ATJ6EMeeFRlPVpx6VmzMnThz/MA4T2I5X4lo6jpJ" +
            b"YJwnjVBmGdky216ExpVmUWB5xljnyAsz40pz5CeJ0bd8EVipMa/z2E/8LqvmPQR1vVqql9ofQo9UczCpeosEV2tB8eRWveXm" +
            b"SmMt7mNaa3xNoCEl58hqv9bgbNYDbYUZy+Ga0kAXgqrr0VKy6cbsFovtyDtoCKMU+siPJy7VlxLxm+D7pkcPAjf9pa9VbM8b" +
            b"LGktb2il5e1+vdJWNbTQZ9C+Lj89iC5OY3gOSwmXaNc83eCx52zkLP7cB7tgYqUuWnKLm6a/r9db+2rK6HYnbXXFSvgq4cnf" +
            b"fay3zoA5Heb0WPeBC7Uy0B4Go8zRsjM9V8vcUeZpmTfKfC3zRxnSMqRk0IUTAc38PbQOeqjkG84YP5DyesRfiPogtDvckLTv" +
            b"9SG9eC8Ymv928rAkj/CSICWV00nb0LLC8OqFCx4p80Gbdc3zE12FKeXmKYN61w3N0vyJcZfiz3xRb5CCQjqujtV67O5/6R1n" +
            b"tIVGq4GHgORCY792mO0tS158gJMEo06O/CDKQ9SfWds/wX4P/5OhJIV/ySyBajmDR4w7gwvCmkVekFoodlFqO/8OB1H/4ejd" +
            b"fwAAAP//AwBQSwMEFAAGAAgAAAAhAOdlEsTHDAAAMHsAAA8AAAB3b3JkL3N0eWxlcy54bWy8nU1z2zgShu9btf+BpdPuwZG/" +
            b"nUmNZ8pxkrVrbcczcjZniIQsTEBCC5KWvb9+AZCUQDdBsUHEF1si1Q9BvN0NND9//f055dETlTkT2fnk4N3+JKJZLBKWPZ5P" +
            b"vj182Xs/ifKCZAnhIqPnkxeaT37/7e9/+3X9IS9eOM0jBcjyD2l8PlkWxerDdJrHS5qS/J1Y0UytXAiZkkJ9lY/TlMgf5Wov" +
            b"FumKFGzOOCtepof7+6eTGiOHUMRiwWL6ScRlSrPC2E8l5YoosnzJVnlDWw+hrYVMVlLENM/VTqe84qWEZRvMwTEApSyWIheL" +
            b"4p3ambpFBqXMD/bNp5RvASc4wCEAnMb0Gcd4XzOmytLmsATHOd1wWGJx/BpjAZIShTg8atqh/2lzi5UnRbLE4RqNptqWFGRJ" +
            b"8mWbuOA44rFFrByMi/iHzaS4TjvZAF9SrWEaf7h+zIQkc65Iyisj5ViRAeu/Sh/9z3ykz2a57pb6w4LrD6rXflOhm4j4E12Q" +
            b"khe5/irvZf21/mb+fRFZkUfrDySPGXtQ7VUbTZna/tVFlrOJWkNJXlzkjHSuXOoPnWvivLAWf2QJm0z1FvP/qZVPRHX74WGz" +
            b"5FK3oLWMk+yxWUazvW8zuyXWornink+I3JtdaMNpvWPVf2t3V6+/6X9rloj1peoAKXizsf1q+6QsxGxFVAL67Fxz11ozrbHV" +
            b"/83GpkAHlcJUQptVeVWtpYsb5UE0mRVqhYZVC79d30smpMqd55NffqkXzmjKrliS0Mz6YbZkCf2+pNm3nCbb5X98Me5ZL4hF" +
            b"manPR2enxjd4nnx+julKZ1O1NiNaqTttwPWvS7bduDH/bwM7qPXpsl9SooeU6OA1wjQfhTjUFrm1t93M8tW+m1+hNnT0Vhs6" +
            b"fqsNnbzVhk7fakNnb7Wh92+1IYP5mRtiWaJGB/N7uBlA3cVxRCOa4wg2NMcRS2iOI1TQHEckoDkOR0dzHH6M5jjcFMEpROzy" +
            b"QsvZjxze3s/dPUb4cXcPCX7c3SOAH3d3wvfj7s7vftzd6dyPuzt7+3F3J2s8t5pqRdcqzLJidJQthCgyUdCooM/jaSRTLFNn" +
            b"h+HpQY/KIDsZAFNltnogHk2Lifm+20NMkPqP54UuByOxiBbssZQ0H91wmj1RLlY0IkmieAGBkhaldPSIj09LuqCSZjEN6djh" +
            b"oJxlNMrKdB7AN1fkMRiLZkng7muIQZLCxqFVPb3UQcICOHVKYinGN02QYPnhhuXj+0pDoo8l5zQQ6y6MixnW+NrAYMaXBgYz" +
            b"vjIwmPGFgaVZqC6qaYF6qqYF6rCaFqjfKv8M1W81LVC/1bRA/VbTxvfbAyu4SfH2rONg+LG7Sy70mZHR7Zixx4yoCcD44aY+" +
            b"ZhrdE0keJVktI32suhtr7zN2Ox9F8hI9hBjTNqRQ83rjIvoANcvK8R3aooUKrg0vUHhteIECbMMbH2K3apqsJ2hXYeqZWTkv" +
            b"OoPWkAYF7YzwsprQjo82Uoz3sG0AfGEyDxYG3dgAHnynp7NazhCZb9vK8Q3bssaH1eusFLR5NTJAK/Vp1DBp+OplRaUqy36M" +
            b"Jn0RnIs1TcIRZ4UUla/ZIX9oJBkU8p/T1ZLkzNRKLcTwob65piK6JavRO3TPCcvC6PZ5LyWMR+FmEFcPtzfRg1jpMlN3TBjg" +
            b"R1EUIg3GrI8E/uM7nf8zTAMvVBGcvQTa24tAh4cM7JIFGGQqkkgCkdQ0k2UsyBhqeP+mL3NBZBKGdi9pdZVJQQMRZyRdVZOO" +
            b"ALGl8uJa5Z8AsyHD+w+RTB8XChVUD0Fg1mHDvJz/RePxqe5OREGODH0tC3P80Ux1jXU43PhpQgs3fopg1FTDg/bfADvbwo3f" +
            b"2RYu1M5ecpLnzHkK1ZsXancbXuj9HV/81TzBhVyUPFwHNsBgPdgAg3Wh4GWa5SH32PAC7rDhhd7fgC5jeAEOyRnevyRLgolh" +
            b"YKGUMLBQMhhYKA0MLKgA46/QsWDjL9OxYOOv1alggaYAFiyUnwUd/gOd5bFgofzMwEL5mYGF8jMDC+VnR58iulioSXC4IcZC" +
            b"hvI5CxluoMkKmq6EJPIlEPIzp48kwAHSinYvxULf3yKy6iLuAEh9jJoHnGxXuFAif6fzYE3TrJDtCnBElHAuRKBja9sBx1i2" +
            b"r13bZWbu7xjdhHtOYroUPKHSsU9uW1Uv63su6sP04HTfoMOeN+xxWUSz5eZov405re/u6LFsCvaW2e4NdvX5aXOXS5fZLU1Y" +
            b"mTYNhTdTnB4NNzYe3TI+3m28nUm0LE8GWsJtnu623M6SW5ZnAy3hNt8PtDRx2rLsi4dPRP7odISzPv/Z1HgO5zvr86KNcedm" +
            b"+xxpY9nlgmd9XtQKlegijvXZAqjOsJhx2w8LHrc9JorcFEw4uSmD48qN6AuwP+kT0yM7Jmma7W2ungB530yiB2XOP0pRHbdv" +
            b"nXAaflPXtZo4ZTmNOjlHw09ctbKMux8Hpxs3YnDecSMGJyA3YlAmcpqjUpKbMjg3uRGDk5Qbgc5WcETAZStoj8tW0N4nW0GK" +
            b"T7YaMQtwIwZPB9wIdKBCBDpQR8wU3AhUoAJzr0CFFHSgQgQ6UCECHahwAoYLVGiPC1Ro7xOokOITqJCCDlSIQAcqRKADFSLQ" +
            b"gQoR6ED1nNs7zb0CFVLQgQoR6ECFCHSgmvniiECF9rhAhfY+gQopPoEKKehAhQh0oEIEOlAhAh2oEIEOVIhABSow9wpUSEEH" +
            b"KkSgAxUi0IFa3WroH6jQHheo0N4nUCHFJ1AhBR2oEIEOVIhABypEoAMVItCBChGoQAXmXoEKKehAhQh0oEIEOlDNycIRgQrt" +
            b"cYEK7X0CFVJ8AhVS0IEKEehAhQh0oEIEOlAhAh2oEIEKVGDuFaiQgg5UiEAHKkT0+Wd9itJ1mf0B/qin84r94aeu6kb9ad/K" +
            b"baOOhqOaVrlZw+9F+CjEj6jzxsMjU28Mg7A5Z8IconacVre55pII1InPr5f9d/jY9JEPXarvhTDnTAH8eKglOKZy3OfytiUo" +
            b"8o77PN22BLPO477sa1uCYfC4L+mauGwuSlHDETDuSzOW8YHDvC9bW+awi/tytGUIe7gvM1uGsIP78rFleBLp5Pza+mRgP51u" +
            b"ri8FhD53tAhnbkKfW0KtmnQMA2OoaG7CUPXchKEyugkoPZ0YvLBuFFphN8pPahhmWKn9A9VNwEoNCV5SA4y/1BDlLTVE+UkN" +
            b"EyNWakjASu2fnN0EL6kBxl9qiPKWGqL8pIZDGVZqSMBKDQlYqUcOyE6Mv9QQ5S01RPlJDSd3WKkhASs1JGClhgQvqQHGX2qI" +
            b"8pYaovykBlUyWmpIwEoNCVipIcFLaoDxlxqivKWGqD6pzVGUltQohS1z3CTMMsQNyJYhLjlbhh7VkmXtWS1ZBM9qCWrVaI6r" +
            b"lmzR3ISh6rkJQ2V0E1B6OjF4Yd0otMJulJ/UuGqpS2r/QHUTsFLjqiWn1LhqqVdqXLXUKzWuWnJLjauWuqTGVUtdUvsnZzfB" +
            b"S2pctdQrNa5a6pUaVy25pcZVS11S46qlLqlx1VKX1CMHZCfGX2pctdQrNa5ackuNq5a6pMZVS11S46qlLqlx1ZJTaly11Cs1" +
            b"rlrqlRpXLbmlxlVLXVLjqqUuqXHVUpfUuGrJKTWuWuqVGlct9UqNq5ZulQkL8AioWUpkEYV7XtwVyZcFGf9wwm+ZpLngTzSJ" +
            b"wu7qDWovp+vW668027xgUP2+UH2mn4Bu3a6UVE+ArYHmh9fJ5jVV2li3JKrfwlUvNg2uT9eaz51vOtPXCpSSURnd0bWmb98t" +
            b"9mqFecMZWBrn7UVVN1kvLVsVe/cP9S43ryQze7Bjnzd7+VCUXByAvdy+Y8tsck5U537VooA+2Pp+s7aObrtz6jeh5dXNteqH" +
            b"c/28MdWoszodsSxRSzldKBnM9FfqPLjxjL/iBq6Djspqqage/HTz1H6tWvOKNKcmF5IRHt0+tAWxl9Zq2Iu0FJvvZvPbV8wd" +
            b"dbxirlo2SpZDpyz19nxkaQeMS6m2Ho7ebmLtjXv7sL5ooPVCP7Nsd2/HS9Xdcf0kOUfg6/ZTJcvjiiRSAA0cD4x29HrtwNu8" +
            b"1S2Cu8WFHnh6WqsGJqoyQl+yqgYvp1/UjrGriapBc15JrD5cGwdZ1+/tq5qaPJMKpdZfUs5vSfVrsXL/VLtYtfZg3zw75NX6" +
            b"efUYTKe9yRNuwLTdmOprv4tUL8aoL+RxdPqMplzNCkhHh5vrysb29QB3iMtcdYwZ4DpcglPH8FXNY/ozRZPNdjqEnTh+rnN0" +
            b"rUW4Blzt4RjdmfpSyJVIqH5bCcwV24e+Vy3G5Os6cwyYYwTJsL4jlUqDauFCJEQ7PowIM3ve3h4eoB8GtnBXgGzb1B0jP6nN" +
            b"zaf8t/8DAAD//wMAUEsDBBQABgAIAAAAIQA7Cv2WTwEAAPoDAAAUAAAAd29yZC93ZWJTZXR0aW5ncy54bWyc0lFvwiAQAOD3" +
            b"JfsPDe9KdWpMY/VlWbLnbT8A4doSgWsAV/33g1pdF19kL+Voe1+OOza7k1bZN1gn0ZRkNs1JBoajkKYuydfn22RNMueZEUyh" +
            b"gZKcwZHd9vlp0xUd7D/A+/Cny4JiXKF5SRrv24JSxxvQzE2xBRM+Vmg182Fra6qZPRzbCUfdMi/3Ukl/pvM8X5GBsY8oWFWS" +
            b"wyvyowbj+3xqQQURjWtk665a94jWoRWtRQ7OhfNodfE0k+bGzBZ3kJbcosPKT8Nhhop6KqTP8j7S6hdYpgHzO2DF4ZRmrAeD" +
            b"hsyxI0Was7o5Uoyc/xUzAsQxiZi/XOuIS0wfWU540aRx1xnRmMs8a5hr/oqVShMXI/FywRTyw9iEtKYtb+BZxxlqXrzXBi3b" +
            b"qyCFW5mFi5X1cHyG+cSlD+HUv49tGYJKxSB0jW5/AAAA//8DAFBLAwQUAAYACAAAACEAre5BO2MCAAC3CAAAEgAAAHdvcmQv" +
            b"Zm9udFRhYmxlLnhtbLyTzXLaMBCA753pO3h8D5aNIcAEMm0aZnpoDhn6AEKWsSb68UgCw9t3Jf/EHUKLOcQHW961Pkvfrh4e" +
            b"j4IHB6oNU3IZxiMUBlQSlTG5W4a/N+u7WRgYi2WGuZJ0GZ6oCR9XX788VItcSWsCmC/NQpBlWFhbLqLIkIIKbEaqpBKSudIC" +
            b"W3jVu0hg/bYv74gSJbZsyzizpyhBaBo2GH0NReU5I/SHIntBpfXzI005EJU0BStNS6uuoVVKZ6VWhBoDexa85gnMZIeJ0zOQ" +
            b"YEQro3I7gs00K/IomB4jPxL8HTAZBkjOAFNCj8MYs4YRwcw+h2XDONOOw7Ie57bF9ADZfhAiGbfrcA83vccymc2KYbi2RpGb" +
            b"iy0usCn+JuZ8GDHtEesG44q89Zl0mLRJBzwJV0NBFj93Umm85UCCrgygsQIPdneoj3v4IT36uNPSDHLuBmBt1ZzcoFpILAD0" +
            b"hDnbauYTJZbK0BhyBwzbB01rNEFOV4JSNHb3MHIfkgJrQx2k/hDV4RwLxk9t1FTMmDpRMkuKNn7AmrlN1CnDdpDYmy1ahs8p" +
            b"Qsnzeh3WkRhWB8cxSe+/N5HE/ctf8yYy7iLIRYjn+Ne45hDP6b6Bf0a1gTMTGyaoCV5oFbwqgeUFIwmagokJ+HBmxoOMaM8d" +
            b"ZASdGYHI/WzyKUae1F4zqp2TCzbuwcDcW3E20kE2hMqo/khHzo40u95FOv4MF9+gRDz4tfEiMLcvEG0X7HMf7zy+9WRcrAkW" +
            b"cFzxhXq4rqy703XpsPN6W3eiab8iqT+vXcRVJHn3/++KzP9XkWZgVn8AAAD//wMAUEsDBBQABgAIAAAAIQCfeOt9fwEAAN4C" +
            b"AAARAAgBZG9jUHJvcHMvY29yZS54bWwgogQBKKAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACM" +
            b"ktFOwjAUhu9NfIel96PtEMVm1ABK1LBIwojGu6Y9QuPWLW0VeXu3waaoF14tPf93vpyeLr76yLPgHazThRkh2iMoACMLpc16" +
            b"hFbpLByiwHlhlMgKAyO0A4eu+OlJLEsmCwsLW5RgvQYXVCbjmCxHaON9yTB2cgO5cL2KMFX4Uthc+Opo17gU8lWsAUeEnOMc" +
            b"vFDCC1wLw7IzooNSyU5ZvtmsESiJIYMcjHeY9ij+Yj3Y3P3Z0CTfyFz7XQl/om3Y0R9Od+B2u+1t+w1azU/xUzJfNlcNtal3" +
            b"JQHxWEnmtc+Ar0zzVTHuSnUoLQhfWP44CyfjdHrbxG2x3m4mnE+qh3jRoCY7Ph0nd/NxcD+ePiQ3wfVNUBUWD8sY/0brbgvv" +
            b"un5T3m+I7tiaF1YbD4pHJBqEJAojmtIL1r9khDx3zhaKD1vdzwcqqLbB9rtrk8f+9Dqdodp3HhIaRsOUEja42Pt+9H8J88PU" +
            b"/zRSRs6Oja2AN0Mf/5H8EwAA//8DAFBLAwQUAAYACAAAACEAupFSPfYBAAD4AwAAEAAIAWRvY1Byb3BzL2FwcC54bWwgogQB" +
            b"KKAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACcU81uEzEQviPxDivfGychtCVyXJVUqJWARsqm" +
            b"PRvvbGLhtS17GjW8E0/RF2O8S5YN5YRP33wzHn/zY3H13NhiDzEZ7xZsMhqzApz2lXHbBduUn84uWZFQuUpZ72DBDpDYlXz7" +
            b"RqyiDxDRQCoohUsLtkMMc86T3kGj0ojcjjy1j41CMuOW+7o2Gm68fmrAIZ+Ox+ccnhFcBdVZ6BOyLuN8j/+btPI660sP5SFQ" +
            b"PilKaIJVCPJrvmkF7wlRelS2NA3IC6J7Q6zUFpKcCN4B8ehjleR0RkwHxXKnotJIzZOT2buZ4ANCXIdgjVZIfZVfjI4++RqL" +
            b"+1ZskRMIPgwRVMAa9FM0eJBjwYem+GxclvL+g+AdJHFRbaMKO6Knl1ljb4u1VhaWVL6slU0g+B9C3ILKo10pkzXucb4HjT4W" +
            b"yfyg4U5Z8U0lyE1bsL2KRjlkXVhntNiGhFGWLz/xyXrBe6aFw8AhNrPcyg6cBrZGq4Lwqb7SoIV0X1N1+A+5k6HcVkMntpOz" +
            b"cZivV68UHt/6K/vSN0G5g7wrr+9Wm+KjcUrTZPKyHF15EN/TJpT+Jq/O7/aekoOteDS4Wwel29nNLob7MXCJNbFQ0cD7efWE" +
            b"uKXaos0P0F23heoY89qRN+6h+8hycj4a02lX7MjRkvQ/TP4CAAD//wMAUEsDBBQABgAIAAAAIQALiTT4iQEAAFkDAAATAAgB" +
            b"ZG9jUHJvcHMvY3VzdG9tLnhtbCCiBAEooAABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAMSTv27b" +
            b"MBDG9wJ9hwOndqBESVVsuZKCWP6zJIGRKh6yBIJE2QRMUiBPboyiD5SlD5EnKxPbTTJkaQsE4EJ8h999/HiXnt7JDWy5sUKr" +
            b"jAQeI8BVrRuhVhm5Lmd0SMBipZpqoxXPyI5bcpp//JAujO64QcEtOISyGVkjdiPft/Way8p6TlZOabWRFbqrWfm6bUXNJ7ru" +
            b"JVfoh4yd+HVvUUva/cGRPW+0xb9FNrp+dGeX5a5zvDw9wHfQShRNRn5M4mIyiVlMw2lS0IAFY5pEyYCyIWPhOCxmydn0J4Hu" +
            b"sTgkoCrpnl4YXiFvHG+Lo1ZsOArJ85CFMWUBDQYlY6Onc5P6LytS/9j/H51Er5xos3ey6b5bNPnMhQI3Fxe3xRUsyicHB+W/" +
            b"9f9y7H9eWfxWbd8zi/joxf1009f8dRjzxTnM19qirY3oEBIvjrzoK0g32K3gDfTWDTiIkt/hwy8YeIEXwcO9mx5GQxYM9wrM" +
            b"je47uFzCpzNHpIc1+fxWuP7zTuS/AQAA//8DAFBLAQItABQABgAIAAAAIQBpER3UbwEAAM8FAAATAAAAAAAAAAAAAAAAAAAA" +
            b"AABbQ29udGVudF9UeXBlc10ueG1sUEsBAi0AFAAGAAgAAAAhAJlVfgX+AAAA4QIAAAsAAAAAAAAAAAAAAAAAqAMAAF9yZWxz" +
            b"Ly5yZWxzUEsBAi0AFAAGAAgAAAAhABmfcJGgIAAAnscBABEAAAAAAAAAAAAAAAAA1wYAAHdvcmQvZG9jdW1lbnQueG1sUEsB" +
            b"Ai0AFAAGAAgAAAAhAAEzi2wIAQAAtQMAABwAAAAAAAAAAAAAAAAApicAAHdvcmQvX3JlbHMvZG9jdW1lbnQueG1sLnJlbHNQ" +
            b"SwECLQAKAAAAAAAAACEAMUo0tCQOAAAkDgAAFQAAAAAAAAAAAAAAAADwKQAAd29yZC9tZWRpYS9pbWFnZTEucG5nUEsBAi0A" +
            b"FAAGAAgAAAAhAJa1reLxBQAAUBsAABUAAAAAAAAAAAAAAAAARzgAAHdvcmQvdGhlbWUvdGhlbWUxLnhtbFBLAQItABQABgAI" +
            b"AAAAIQBNQZ9GxgUAAH4SAAARAAAAAAAAAAAAAAAAAGs+AAB3b3JkL3NldHRpbmdzLnhtbFBLAQItABQABgAIAAAAIQDnZRLE" +
            b"xwwAADB7AAAPAAAAAAAAAAAAAAAAAGBEAAB3b3JkL3N0eWxlcy54bWxQSwECLQAUAAYACAAAACEAOwr9lk8BAAD6AwAAFAAA" +
            b"AAAAAAAAAAAAAABUUQAAd29yZC93ZWJTZXR0aW5ncy54bWxQSwECLQAUAAYACAAAACEAre5BO2MCAAC3CAAAEgAAAAAAAAAA" +
            b"AAAAAADVUgAAd29yZC9mb250VGFibGUueG1sUEsBAi0AFAAGAAgAAAAhAJ94631/AQAA3gIAABEAAAAAAAAAAAAAAAAAaFUA" +
            b"AGRvY1Byb3BzL2NvcmUueG1sUEsBAi0AFAAGAAgAAAAhALqRUj32AQAA+AMAABAAAAAAAAAAAAAAAAAAHlgAAGRvY1Byb3Bz" +
            b"L2FwcC54bWxQSwECLQAUAAYACAAAACEAC4k0+IkBAABZAwAAEwAAAAAAAAAAAAAAAABKWwAAZG9jUHJvcHMvY3VzdG9tLnht" +
            b"bFBLBQYAAAAADQANAEUDAAAMXgAAAAA=" +
            b""
        )
    ),
    "17-00": (
        "CR - 17_00_MG_{mm}_{yyyy}.docx",
        base64.b64decode(
            b"" +
            b"UEsDBBQABgAIAAAAIQBpER3UbwEAAM8FAAATAAgCW0NvbnRlbnRfVHlwZXNdLnhtbCCiBAIooAACAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAC0lMtuwjAQ" +
            b"RfeV+g+Rt1Vi6KKqKgKLPpYtUukHGHsSrPol27z+vmMCUYWAqAU2keKZe+8ZJ/ZgtNIqW4AP0pqS9IseycBwK6SpS/I1ecsf" +
            b"SRYiM4Ipa6AkawhkNLy9GUzWDkKGahNKMovRPVEa+Aw0C4V1YLBSWa9ZxFdfU8f4N6uB3vd6D5RbE8HEPCYPMhy8QMXmKmav" +
            b"K1xuSJypSfbc9KWokkid9GmdHlR4UGFPwpxTkrOIdbowYo8r3zIVqNz0hJl04Q4bjiSkyvGAre4DN9NLAdmY+fjONHbRpfWC" +
            b"CsvnGpXFaZsDnLaqJIdWn9yctxxCwK+kVdFWNJNmx3+UI8S1gnB5isa3Ox5iRME1ALbOnQhLmH5ejeKXeSdIhbkTNlVweYzW" +
            b"uhMi4pmF5tk/m2NjcyoSO8feuoB3gP/H2Lsjm9Q5DuzAR3n6r2sT0frs+SDdBgLEX7P5PESrz45vbA6E0811PPwBAAD//wMA" +
            b"UEsDBBQABgAIAAAAIQCZVX4F/gAAAOECAAALAAgCX3JlbHMvLnJlbHMgogQCKKAAAgAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAArJJNSwMxEIbvgv8hzL07" +
            b"2yoi0t1eROhNZP0BQzL7gZsPkqm2/94oii7UtYceM3nnyTND1pu9HdUrxzR4V8GyKEGx094MrqvguXlY3IJKQs7Q6B1XcOAE" +
            b"m/ryYv3EI0luSv0QksoUlyroRcIdYtI9W0qFD+zyTeujJcnH2GEg/UId46osbzD+ZkA9YaqtqSBuzRWo5hD4FLZv20Hzvdc7" +
            b"y06OPIG8F3aGzSLE3B9lyNOohmLHUoHx+jGXE1IIRUYDHjdanW7097RoWciQEGofed7nIzEntDzniqaJH5s3Hw2ar/KczfU5" +
            b"bfQuibf/rOcz862Ek49ZvwMAAP//AwBQSwMEFAAGAAgAAAAhAAIkCuLnagAABXgKABEAAAB3b3JkL2RvY3VtZW50LnhtbOx9" +
            b"S28cSZLmfYH9D4RO0wBF+vuh7aqBP6vZqyIFilXb2FuKTJW4TTIJkpKq+rqHAQbY0972uoc573WOoz+24RGZyUjPd5CZGQxZ" +
            b"AaVgZnp4WLh/Zm6fubn7n//59+urvS/9u/vLwc0Pr/ABerXXvzkfXFze/PbDq1/O4mv1au/+oXdz0bsa3PR/ePVH//7VP//4" +
            b"n//Tn7++uRicf77u3zzsFVXc3L/5env+w6tPDw+3bw4P788/9a979wfXl+d3g/vBx4eD88H14eDjx8vz/uHXwd3FIUEYlX/d" +
            b"3g3O+/f3xfNc7+ZL7/7VsLrz31er7eKu97W4OVXIDs8/9e4e+r8/1oHXroQf6kM1XRFpUFHxhgRPV0XXrkocJqmmKmKNKiqk" +
            b"mqqJN6tpxsuJZjWR6Zpks5rodE2qWU1TcLqeBvjgtn9T/PhxcHfdeyg+3v12eN27+/vn29dFxbe9h8sPl1eXD38UdSIxqqZ3" +
            b"efP3BhIVd41ruKYXa9cgD68HF/0rejGqZfDDq893N2+G978e359Ef1PdP7yM7+hfrfbY4nH6sP/7w9X9w+jeu1XarrrdDw1L" +
            b"2WqHd/2roh0HN/efLm/H1uG6aW3Fj59GlXxZ1ABfrq9G5b7e4hVVbZ5p81U3PFa4ivjDvru+qiRfXCNGK/RmqmJ8xyoiTD5z" +
            b"JMl1geDHBzdqmlrj4hWNz6gCMlWBOO+vOFiM6lDDOg7PH7U71XO5olqN6ql6JdVz+diweEUbmAtTq+Di81pVEDqSI13S7bW6" +
            b"7i8eLj6tV92ojw7Tvb2H3qfe/Vhpqho/rmgIRjWyWo0VwK4G52N7lursr9dofFzhH9e1Prz97WmK+tPd4PPtY22XT6vt6NFk" +
            b"f03O0xp1DRW+boTunybM+0+928KSX5+/OfrtZnDX+3BVSFSo716hgXtlD6R/CyCnS/ln//fy+4Sf4R8fr9IfF5/3kkl89WPh" +
            b"BH4YXPyRrg8froaXd3fDP94//HFV1PnmS68Ay1l63nHq+atXh8MC/634sTBDGGmFXxV/P/xxW4h08XtvXOLo5qIqw+XsArZ4" +
            b"xcJ5LT8NbkcPS6971U933P/jh1ei/OO2d17ci9Lf54OrQTEcofK/qqqr/seH5nd/GDw8DK6b3393+dunJzz+8ub+8qL/l6dW" +
            b"8GvTCg6nuuLD1dveH4PP6Z2qPvt4+Xv/YtxrbweDv48ehnAoa/14eXf/cDpIeEgfr3r1T+WPbnD1+TqRlNHvE1/cDP5iC5oy" +
            b"lPFm8Ovo01jAMTB/uru8SH/+VlyLOvZKhAnOK/kmvpVEzPiW41llsWQzviWKqllfUzazDobl7K9nVaI0fXy90Vs93BU/Fnzu" +
            b"4jT1kRCcsILDFYr+5rZ31zsq2oRrj6Nxw28LB/chfSuH/6XmS7eflX1sA+HSlqr+cDdswbu/9OuAxYKMpBiVOK/+HX0aKbrS" +
            b"JZgyNU6v9P62dzOqr3yn4u+f+3e/je3HXb9goXcPQwid18A2qXwXg88fnk35MFkJ+4/SlJ+qt76daHKGJA1U6sVNPtlj1Ve+" +
            b"/7H3+eqh9ktZ+/Ah0zb2XfHE3+56t5+qt0vCF+9UFPnQLwbefmqT6rWrGu7i4Obhvvi5d39+WQx3Z5fX/fu94/7XvdPBde9m" +
            b"WMk/Ro8oUXg4vPtwKEe6Tr8yVcEIz9mTXllZHIlZ75Uvy0EjWfRCiPT4qot/ePWaDRW02buTUYdPvHzxcd0qbwbv7gaDjwur" +
            b"//pm6P4Xf94Wr3R1edPfu7i8fzgrkZj+suO/3o7/Ss35qhyd3/Ruzj8N7lKbC8MY12j0Q//isuwKbguL5bFLrXv7puifFMtJ" +
            b"YReMRDEi01d7538UPc5w6pskbFHo48f++UOoiibj/WovddOrvaQTr/Y+DO1tUfJiUOjBXvKnC+t807sugHd03Sv0GQ8LnB9/" +
            b"+Sn12eV5vCt+Tu/ce1P24vCbt4WDeD8ivA34UslSyhZd/LCnPqJWlS985b3Pd9Ne4/Kqbi/PHz7f9Yvair/e3I7FKv56cm03" +
            b"X95dllYpfSiaYkHHjEqk8qntpm7/cHV5Gy+vrtJbp7/37t70rz/0i+oKqBXKdl6Y6Yeiztu7y5vSWvfe3D/c9R/OP6U/PxZ3" +
            b"nhYISlXXfigf81hz+nRfKlfvze8f767TtXBu934vQfbHEGS9BNlFeD18vPu2cB9+6hejRPojDSbnD2W/9b68vR8KMyoylKZ6" +
            b"fvln8X9ZotbJ9c8VwioNLfV3rLhJl0fWsRwZqrGr+jcbG4WUpalaMjYODdiCAfDmcuhgT4xrw29XHK0wkyhKarZuuh96HyoH" +
            b"svdhVCzZ8VT97eA+eU1k6DXNK1EYutEYNapseghk5VieOiyBh44+nH5OlKj/e+986GfURxJeOjlj6/xot3HZJ4uHhXmlCyF/" +
            b"dOH47PSkFHgEmezmsfxlDa+HnuCCOpPtGLktt4Xn1L/7UtiCvUXPWCBg+Ftwv5wd/XryX3YtZPaMIRQWyW6+HDR7696HCmY/" +
            b"xpP//qwiPW/f+HWAMzQeWxPu6KdfzLd/+WUd2DRuv6d3tHn/y7E7+va/j9+sIe+QrG2tSZe8Zibd0NXfqBIOzeJCA1Lc8+3/" +
            b"9fYnaj1caVgkFM8KDeXD4lCIiWGxHtIZD4ozx8pSiBU4nHMaa5TGv+2Ois8zgGE0VK4lMEsdU5VYFZTu6Bdv/Da0vKHW+PC2" +
            b"xdKF92dhKzZyjWcsHyp+PP380Juv0elSFbybqRg1vUKaIOpcirU8RzhKjGNiowLPF42atjK1qPMcI9PSiJSQKljMwpOs2XRE" +
            b"agrv4/HBpbDI41e5uZlAz9xOewJNWt5Tz0GdhKIsSpsGrScPEsNf3qWvjCq+JfWWBjY1yyq9791f9K+uLiedjeKfUTO/K5Wl" +
            b"1pzLK31ec68QOmitcL9eXk0a9TYJ98q8aq1sr1sr2Vnv5vyufzForYDH/S/9+y3oq5AUT2neajWOSaLiLVbes/7Vm39CBP+p" +
            b"GFaeE48/4sK12DJ7mzVaPzuj4xRFSsKzTFENf9n4YJ1e5lmH4s3xwqObh/7dTSHj4KZ31Vqtaa/l/q8/b140us8nDdqEZqdL" +
            b"dfv40fNYHJY88mD8Yl1amcVpPQL7qACwuPLNs0l25qQq+MaTLBiwuCkWJ7yiVL+ogWF+iZfH4hRXQrzWudfRJuMcB/9orWwt" +
            b"dvaPfvvc+/ZvnyfHnDYJ6MK7qQmg1ghX6cUzivdjoWPNZCkp0bOIcPqLe6MQwlRS+XpSmsNO0IyCZERDcTKwQDOWISJ1eVVi" +
            b"ZY3t3zzcbcHimYvry5vL+4e73sPll8nnTeA0XaqKxkLMc5oJ54zImNxJcJrLztlOMq6NPtrnTsadAtZ35jRjG4Wh0b0kMze/" +
            b"RIuc5lEzNRlcy5gg43+inKDXnHAy5VGvVtE4AjpRIS3acfOGtz/f1s7VltaHHmP0rnALXoKybEwVGvgET9YFJPCfuNavlVZ6" +
            b"QUw7Xarbxo+cN4hTQjBy5LkGcazGYxmM4gs0iCjlXVRLAo4dH8WfEuOiAmFPXhQr2YGN2u5w7Y7f/fUNQgcU8QOt1GFBi9lr" +
            b"vnOKPuFBzDeac1G/+dF4RdBLzQwzlr8E0Hdl2F01vlOOeOUt48fNG3JRCJFyvGTaY+Uhl4qR0DDkLtIeqrz1rIT+9zHkbmBm" +
            b"iQmJFc1IMhVExIIRrGeAak34HNZGLg/8jVa4T1iTan17zVjU+nQ0Ao3Ht3B6dhSPnFm4cCXdVX98Ke1rPIGBr01i67k4PrRB" +
            b"itPggj36ORyfNWiUctnmmuKspjdtWnshCNaW+MzyYKQNYrEc9RpZniZrL2bpgJpQgYnmTZeqXZeOaoIhI1WIzzSqETFWaBjV" +
            b"FmALac8L52TJdhjfVTj4iT21nm6zwJXBOPPJcdElBUFN3+5qSMSMj5pv3qApSDnlMr8Ep2I8KTN3WB1tPVM3KdUylhkwwuWq" +
            b"vhw0M8eKOfd8TQPxiT9Ye7CZXnmU19tsMJx+0vSqwqk3+Pnk14NFSzWXtsEkPV6hrdOjzNGCR26jvRYJN5UZ0CLZzO3V5Xnv" +
            b"2799+79TU7XblnJ9rB1d9y8ue9l6t5XfvQa0w017Xg0nL9Y1+OUbrEAYNVEq0uSg1YfWaJ3SNrH3nZl2hMql20nytcwyGQUi" +
            b"n2KX1wegD+92YOzcX44WRPvSpSp4N7Mj6y4WM9Q6sySfcmXPlrER61nm2c7ZWjDXpNEgPkeTNqQdCLnApMu1YwXHswrDDVvq" +
            b"mVRmGv+iZDUZxj64+9kwnynbnNvn6EAde+9OT1zw3/712B2Z58EgRVZJvSQ9YWUM1vbeW4xBJWSJkiUQHO4kMQHBpyRjqOI/" +
            b"EbIIKfbRMOs2aXmnYTR0ZCdiRnyz3m08OT0OBXxOTpfbzEkgyuGeGV/HlfMhw3m6D1JvdMul0ykDaUJpqi9XaJhUMRGI4gXv" +
            b"l6vYUJtb6Y1O76PyDG2sPKHlJlb1Nh5+ueI7/LRCH65Y1enR1BYZzytscxSu+AbvT97+cnZ0cvx+bWC36j1m1392ao7f/3z0" +
            b"/v23/3my58NeOA6nPx2ZTQPs7ZmfNbxNxUiUcZbQLEbCDDbR2zIOtCNHWjK5wiTl0KguGgIWG/XUKk0GgnDsw2n49i9rB9ar" +
            b"qM3mx4H10GK+9G8uLxrS0B/X2dhq2GO7NDfHg/v73t77/s2nwV1v76K39+6yf9G7mMwGfEpzzn6D/Wd8BYzIwhG6AV+bidZV" +
            b"KKQ7OD54d/DXjEYmxUq/Z7lVjHrBbLY5jAiBKhLStzvj7XzkoM0rQZmqtpidX4LLkbM9L6xLq6mT+SUEHm3fvcAwLo8wlLSj" +
            b"St4gZSZWLXmj9/C237uflb7BqwmvalNjMWyPJZBK/TzXgK4PpvD+bKUp3FUBvkTF1jZOP/485bmt0Ejr691wfmCh3s1YULat" +
            b"hlqhJ6nki+zdDIO6/jMQW9QZ69c3dwXc87UKV8+Mn63a+p9/OT5y3/7Xu6OThWN+E9CljYE5rzfvUgT/eOIWddjcGrP3HvqL" +
            b"z+uSNHmd4//492d4n9FBD+u/z5ov1AA/jBcVCSrkpPdyWA+9Pf47vGtTeSMLkgBKv2PYQE/bDY+woKJZsgfhEofnefJLRmRp" +
            b"2BlrHlIwe9SvOi5/aWmCJgJlMUIkGWHMlc25wkvXzO3KLz2ZPrb2hMpIirlBswYjFD+gXBxoplPKtXydrYqe3X7cCy4jy9YR" +
            b"EiUIkpU3t6H2W5Fh06F3snrLPq0Rp6bG6y3wLI7E2WSs5MkS/3XjEv9iVwnvYO1xgZlsJgh7SqMq95Jcw/wMfynT0muv8Nzg" +
            b"IuuBa2LoSJeqfSYafNasjSQYK/Zsi6sYXXWJ9BNmDrcytS4cD4Wdedr+rc80wVOdyFWtQVBl7LdGYz8/DKbhw4fOTzPTtMgG" +
            b"vV+SRrsxr3JFARemHO9auKOf3528PzuZCvC3SMQ2N9+Z+Ztpc9u1GnvGnZyudZzFtgV0J1P78bVIuja3nDk9O/qpzQL+7Wid" +
            b"tM6tq22bm+7s1CwJBe9aQntq3h+9ff3OnJqfflkrfxfsc004Ig4QO5C0xSKad6cnv7YbjO/C25Re4E7D2cne2/DT0fu3Jp2t" +
            b"tXf8H/++R2jKPMBapmtVZHz4VllAEolkKkPUAVJFZ+yFPXdy/Ou3fz0+Otk7cj+/38PoMIvoH65AvTClVAzp5zhhDpuCO5Cm" +
            b"i2wTU7IlQxi3RtXW6Qfz8aGfBKh//3VcOi1v4eXKj4x9fR3dNzz8drrE1NJeNcosXEL40km/09WtegjtE5JF1496lvkeM+oc" +
            b"Ua2yq1fYQCPKoGi+FJUoxqwQpdzT8JhikMNfytqHD2mSaTqk0RMRhmE7VLV+qOlRAvToOgb23I4VFSN9Wi79M3XqooPCl/Xq" +
            b"M0KiqMJcXf42fvnzftqpe1xuFliYd0QqlRsDRyzlajIjYClYhr+UEaqa4dgMfv7H+fRbLkTVpC1PJaZHjak9Do7OwiQ5WA2b" +
            b"5eHg0+DcDAq3jBhBBGeIZTn/zCOsMH5MEPxeEXP87f/8HE4LX8DsHZ+cmb149N6ZyWPKVsRQOkl+cxh6Mg4IlV5ila1qFsE4" +
            b"psoD0b8rHEytc/AFfSrzTYe5p82syCwEbHiIezIwcJCGRb/KuuuWAGPYgs8AjDoCfjVvT07DorjhbCg12vqhEUb/yZ6+/dN8" +
            b"YKZLVfKu3mnKkoge/chqtpYjqflwz7bxPGpEUuFyG4elRGNYafW0Sr52EI3Cbx6hvTnRmFbQXXED66Jy5cRO3WjLQAki5c4L" +
            b"87p5Ynap/ks1IfnYfU9aUZRUsppvYuUDlm/jpqa0dD5RH+ntaub3WQjGulygY/SCEoI10fnZulpKocLk/i4zzcrLAuHSAeTr" +
            b"4zrJR4gOb67vH1J9N2O4mdk6z/KQNAg0ygpbgerskK1gYxiPMUsAwxiRyMSklwoA3DkAVZZRvCIEZzOl9RkN155SkuV9MSqF" +
            b"Q2zScQWs7BwrCB9icli4LQui4ous1hrUav0YCbMKydK+1JDEi4GQKTe5rO9lIynJUa1XSetcMlyVv7w0WGF0gDDex5PzYROo" +
            b"Speq9FiWtXiRtIFi75ekeAEv2iIvogQLxe2wo8bbd1IiqK716YvlRcCI2sKIiPJByXwDDxk8kkw8JnOCk9GK0aDRpujtZkRU" +
            b"Ksucyyg5ZZZxzdKkMQCwVYyokXv7TIxIRCo1DqnJ68ZKEe0ihG/ahpU2MyLkA1cEZT4vjoRbrbrErZMcHWNEB0zLfTS5cHoC" +
            b"VOlSFR6LshYhEsF5kQ5rAEJUldw9IRJWBxHzzZtnTuJuXDWHzbnuitmZZ56sZgyB6GQ4aWDxsaUFpc6jHKQgP1ItptTgO2zf" +
            b"yC8Id83Vks0Snadh/8nwlUpIYWWWvICcwZzqLoVwOwHfwqI0AfAKKXY7BSFGnErn891eC1ddWOBfbQPhFvlXeyBKidbMl1Cq" +
            b"h5MQJtaUR94AsWsrXskBVWSfbXCmq7BfHKtyX2ogdpmm7YjYYRKQUyzLAARiB8RuVYuPkA+Gu4zYIS0DQ35yUxtwSnZu5Bsl" +
            b"VK23fOkp+vCiOCFnIhLpMl9HBBaiQTB32zLkKySbYH+9ZVcvCr9Mcm6jySy3tMIWyIaQXMvwuys6+VLRTaORzJe7u9XRzaP3" +
            b"MQITbbWTwvdn7sw5RHm6VCXHcsztxVk0lHKPOMYwv9im+UWsOC5P0AIaCjS0gbnHIWrCfcpYq9NQaUIUZcQcnJkWWfiGPgzQ" +
            b"0BnI55IErFluO21avVRt0Q7IbxMNXZA5NR/7HaahOCirXL7OTghFrcEQRmkZfoGGrpkzbZRzUg0pyBjdnAoXKke/I+hOcnSL" +
            b"hgp0gBMVXX+fxZWpKCYpq9KmokBFM1XbFRUVQUcVMiIBVBSo6Komn6oY+VSqK1PeM8KSAQCHpk1WvpkfA1R0FvKFCgjTbDjj" +
            b"URqpy2NGAfltoqJ4QZB9PvY7TEUR8ph5nDnrTDuEiF64Hxrgd/v4RQSo6HprGJSMRGWBQla4fIbi8okdQXeSo1tUlCK20SlR" +
            b"hnhIO/hOQgN4aPqwq8xcLqlFBjJzgYc2DawTZr1zSbnq3ji2gjsKG9i1zMQ3yk4EHjrbj6cCE6yzKSVEEWXew0K5liFf4Wbn" +
            b"j3c4MxdxYoLOI4iROerKyQLAL/DQF5yZi7A1ymToRtRz52OH0J3k6NrmP4LIfb3BzX8kJ5TLkIEDmGj6sCMmKjlSiPgkKTBR" +
            b"YKJN/JkosJU232RSBDWMR4I/0yZ/vJkbA0x0lu0kvkB+OWjUYzA+aM98GuQA+a1ioo12+O0wE5VEOqXL95vIZRHeagS5LC3D" +
            b"LzDRNXdfD8ZiUx5PWY8TKkEZK/kpMNG2Ql1hdEAE2acL4ubpUhUfCzO3K2eeWOgD07jcygG4aKZrO+KinFgVAsnGI+CiwEVX" +
            b"tfnYauYxzWLrSAqJUExZ3+DRtMjM62aODHDRGcinktg4tdCOU8ERK5feA/Jb5eA02oS5w1yUeMklRXESv0IZZigpnw74BS76" +
            b"YnPPvbNO+amzkZlDhHVpGXSSo2P7FUm8rxesI0qXquhYkLndODM7V2uBmFpCeoCHbpGHIuQIV2RJaAB4aN5dwEPH3rixTtty" +
            b"n8W6N44YDl4kdgreTItMfLOlckBEZ08qIUO4ztMbOY2FTkB6Y9ugr3CjTaO7vGNR5Cxwmp1jwAkSyBsgoi3DLxDRNdEtgvEk" +
            b"P34Ry2gEQrBjUauj5QdSo32xwYWikjOKQnmuA1DRTNN2REUFL7wpVcIeqChQ0QYWvxgbMXc+iy+RIDzDGJbLtczIN1stB1R0" +
            b"ThQmUsLKcaXuynuDsS7X3gP0W0VFG/nwXaaiznGtWZZfjqKJKiigoi3DL1DRNTfPpZoLZjLXlmgZvCt36QIq2laoC6326YLV" +
            b"FOlSFR0LMrcbZ+bmOofslOEDIpo+7IiIUmEFFcvSpYGI5t0FRHQ8qy4Z1YLnE0POCkk0rJZrmYlvtlgOiOhM6DMRHBc0JaDX" +
            b"oS8NNsxBDKZl0FcYDhPN5vSp5djnC52pcT7ScuE/4BeI6MtNzi0ssyYkTqJbKhect11aNJTk6BYRlQeM8X2yIIclXarCY1Hm" +
            b"duQsKopUYdixAiraIioqJcE0ZIEjoKJARVe1+CTIwt6TjIoiFzhXsIVo24x8s7VyQEVnR929Utble74QpQMqNAKg3y7oKwKn" +
            b"uGSDPzZWMZPqruGXBRaRUTCn3zL8AhVdd8YfWctcvmeRFJYFDetEW+2lqAOp8T7f4LSotJLymO+tDFw0fdhVfq60PmXoLu4S" +
            b"4KJ5dwEXHSs1Rjo4nEcfDUUGyfQtODRtsvKNlssBF50dhmGWFeNZxkWF4Tiw8mQjgH6ruCic5JLnRDlMJM92deE0UK9cl7z1" +
            b"TuAXuOia1tmiiHyJwhq6MVVRoU6hO8nRMS56oDHdJxvctQgjioISw2+BiraAinJXEFEScyIBVBSo6IoWnxsuosr3X8aRO0Hk" +
            b"I1zAn2mHkW/oxwAVnQV9Lo1WLnPlhSMsSAQZji2DviKwfW6GX8to5CMvbTxxhCwyjJVPB/y2iIpSoKJroVsTFRDLrDMRKT+X" +
            b"ln5fR9Cd5OjYUlF1IKncX5THki5V6bEsc3tyFhelAZFgTL65MnDRP++Mi2IhPSEhW/AEXBS46Oom32Khyw1DawiizlNqIjg0" +
            b"LbPyeEGoca6aABedDX0kKBY4pGTcGvSZEkpF0yVvpxPQV4tWH83HfpePcomKOeMy/AqMHTWmfGvAL3DRF5uiywSlDmUpusLq" +
            b"gDwDLtpmqHN8gCXfRxvkopwUJo6obPdw4KLpw66WiwYjPEGpBuCiwEWbODTIFx55ubqobvKRFQw54KIts/LNdm8BLjo7DOMx" +
            b"xdLlgTwTtaM2APTbBX3VzInvMBdlqOCiNk9pQcF6F+IjLgG/rcAvcNE10Y0lIcRm6KbW6sg6tUF0kqNry0XpRokoitZ5xuEs" +
            b"l/YQ0eJtQqRhSZcAEc27C4joCEFShuCrA6Pr3gzXxhkbFyEIvJldmPhmXgwQ0VnGEyGBCEuUs248CxaqWXlSM0C/VUS0UUJA" +
            b"lydFsaY4iGzvDsqYERpOhG4bfoGIrruSHxHFaXpODd0ES6Z96NLyiSRHt4goPeAa7csNUlFivLYBAxVtDxVFXHkhybCjgIqO" +
            b"4ARUdFWLj521gdIsyQuhiBCz5RPBn2kRFdXN/BigojOgLyKSFvPc2QkkREMfIQ3QbwX0FYHTXDLTzQuPLLAsIQpRySSRsAV0" +
            b"y/ALVHRNKqq0RxxnGSvYsYKBuC5tEJ3k6BYV1YLuowUr+9OlKjoWZG43ztw/VyPmGYLk3BYRUewDMioP6wMRBSK6or2ngRV6" +
            b"7bP1GJQahFUZbgdvpkUmvtl5FkBEZyfnGuUs11lglSsTDccwJ9oy6CvSKB+gw0RUUBy4ZvlCZ+0YI+V6HcAvENGXG2YJnFJG" +
            b"8oWiUmhOVaKnQETbCnXKxUaTc4WMQaHc8AERTR92RERZZCwaAwe5ABFtnAPDUZDlzuh1e4+iJkzHRQgCb2b7Jr7ZYRZARGcb" +
            b"z+CVNeXxoXUi6tNMaafSvzoBfUUaZQN0mYhapZzM0xcxN1ZFk6YLAL9ARF8suqVmEal86QTiQkWEuxQhT3J0i4gSzjZKRIuB" +
            b"2xuql0y/ARHd5ipR72ywaklsAIho3l1ARMdz6hQL48NQ1cczolhghggckd42E7/gwOi5agJEdE7MXWGLnEzjSj0GwwQKrtwm" +
            b"A6DfJiJKG2UDdJmIIqs1oqnueiDFaM6JecQl4LcV+AUiumaYUHsvAouT6MYOSU86FWZJcnRsu6IDSdFmd85VwQSFs+lyoKLp" +
            b"w66oKDKexqnNH4GKAhVd0eJTLNNio9T9NQQVI6aMPJRPB3+mRVS00amKQEVnR91F1Bjle3XJoBxnAqIwLYO+oo3yAbq8c66N" +
            b"RGOeTQ0QwwVnEvDbMvwCFV3TMaE2amezQEvhlzAjQiKoQEXbCvUtUFGGCXcCDhRtUXouDdgYk81pARUFKrqyP0O5l15lVBST" +
            b"QASFE9LbZuSbHaoIVHQ2FWWGMxcyZ4d4IqmKsE60ZdBXtFFGQIepKGJFm3ie7duBJaZKAH7bhl+gomtSUSmiVT49ZyJnhUnr" +
            b"NcyKthnqkm72EBdJrQxOpOYGIprp2a6IqBbCcQJzokBEm3ozwkiMbRbKQB4xSlz6FryZNhHRhl4MENEZ0OdEIIp0FoNBVmFe" +
            b"LZwG6LeKiDbKB+jynGikzNt8iT91hDBNS6QAfoGIvlgiqgOSBudsQxmMIo8dQneSA4joOkSUSy6Y90kjgIhmerYjIiolNpqV" +
            b"4U8gokBEG9h7jj0OTibLXkMQc9EaUu7IDN5Mm4hooxMVgYjONp5eGBPydaIEeYZReIQ0QL8V0Fe0UTZAl2dEkaWW5ycZMKyJ" +
            b"lUBE24ZfIKJroltTXjjrGREtvpKW4bIxOoLuJEfHds49oFztowX2Ol2qwmNR5nbkzL1zuScyOKCi7aGi2FBBYtn4QEWBijaw" +
            b"+MQ6abnKqChWSAYhYWKoZUa+2YmKQEVnQ18qF6nLozARR63L2AxAv1VUtJEP3+Uti7gkpFpBUcevR94jC+tEW4ZfoKJrolvY" +
            b"6BhOIKnP+FPLfIhdipEnOTq2d64kG50TJUhRIUvDDkQ007MdEVHukJCyPOUXiCgQ0Qb2XkbiEeP5kXRWU6+AiLbOxDc6URGI" +
            b"6Jw5UWStk8NRbjwnGikVzAL0Wwb9wvdogv0uJ+cWMEXVirl6DJFboo0rnwj4BSL6YtGtOPdaprpr6BYRKR/pI2pfPrqTHB1L" +
            b"zkVyXy2AebpURceCzO3GWUSUCkWw8Bk0gIimDzsiokQLJL1csnAXiGjeXUBEx944t1rqPL2bmICI9omegjfTJiLa6ERFIKKz" +
            b"Y+5SaeTzmDtTMXJajnIA/VYR0UbZAF1Ozo1ORmlz/GIhKHVwGm7L8AtEdE10cymswmnuc8IxkZwgIKKthjpDarPbFQmNbYxA" +
            b"RFuUmss8Nj4smaQGIpp3FxDRceDRIhV8vhk2dVQpbsAbb5mJb3aiIhDRmdCnqMB4NFkUjxhrqS9TBAD6rSKijbIBOkxEpXHa" +
            b"sum9Cj0xngJ+W4ZfIKLrLpzAOJJ8Q3/isMC4U2v4kxxdWyUq0WaPcME2KIQJHOHSop1zg2RaBkjOBSradGJIRypYvv1iYe+p" +
            b"JOUCOvBn2mTkG52oCFR0NhXVIjAVMipKpaSCM4jCtAz6ijbKB+gwFeUiRORktq6CexS8oLBKtGX4BSq67vYV1gsu8mQtqiRS" +
            b"pvT7OoLuJEfH5kQPlFL7eoMbFjElpOIhM31ARdOHHVFRybCynAMVBSraNLRedLQ3PAutEy8RZyJ9C/5Mm6hooxMVgYrOTilx" +
            b"kUeFMmcHGeaFL10ggH6bqChrlBHQYSpKKNUIl/uI1kMplhe2W0MopWX4BSq6ZqDFBcuIDpPoJth4I2zZGB1Bd5KjY1QUs32+" +
            b"IGieLlXRsSBzu3HmOtFoNbc2wQ6IaKZnuyKiNtI0Kbq4S4CI5t0FRPRRqbkUAWXejKDSFTw0LkIQeDPbN/HNTlQEIjqbiCrC" +
            b"lBFmEvqYMu+ML0EG0G8TEW2UD9DlDYucD9bkuxVyFxmzEWKILcMvENE1rbM0Udh8w6IC2UbTckkFENG2Qp1isdHkXIGNiq48" +
            b"pwqIaKZnOyKiyGgtpcloBBBRIKKr2nvqVLTM5BlelIuAFUwLtc3ENzpREYjo7Cgewlh4mRBUh74J2CID0G8Z9BVrlA3Q5SNc" +
            b"pMGU4cxVFwpTF8r1dYBfIKIvd74/cEmCzeZYhCTOagRE9HsmoogSK0RZFIhopme7WiXqpJJIJz4GRBSIaAN7z6hiIvL0nDqC" +
            b"rGNegDfeOhPf0IsBIjoL+sZEp0Meczc+WK9gRqll0FesUTZAl1eJsoAEktmMPpWUO0HKtwb8AhF9qeimIaQ83DzMErDk2HUJ" +
            b"3UmObhFRciA520cLjtxKl6rwWJS5HTkzOddRbghesiQRqOg2TxP1Tosos4VOQEWBiq5q8TF1goZ8nTGPyZ1RyQCAP9MmKtro" +
            b"REWgorOdncKp4YJmC6QpFyhQWCXaNugr1igfoNOniYqCieKMikqpY+G6ARVtGX6Biq4ZaKHEUhUzdCOLow4eNiz6vqko9g4b" +
            b"Vu7KBlQ007RdUVHOMJVARYGKNvZnCtPu/NSGRdJwHGCxUduMfLMzFYGKzk4Ak0wRzYaj3DjuzhHnQwID0G8TFW3kw3eYimIh" +
            b"OMUqWy6FGWOGdCqBsRP4BSq6broW0cTL9Jx6jFwgHJztkmOS5OgWFeV6o9m5xGPJeG73gIemD7vKzvUiChmWHKsDPDTvLuCh" +
            b"YwTxiCOzmTOOlWCF/pdPB2emRTy00ZGKwENnQl8EJnzEUyEYZUhQC40nQH/70FesUTpAlzfOjcFgETNPnVpcmHRY4d82/AIP" +
            b"XdMxITIKQ7JZL2acJD4AD201DyX7esGa/nSpSo7lmNuLM1NzKWZaIDjApT08FBuvJTFJUuChwEObODMUF93N83XGihgqVViE" +
            b"IHBmtm/hm52nCDx0dmquxh5hnB+jaxB30QMPbRn0FWuUC9BlHqpsdFOb5rPIeOCLB3/A7/bxCzx0zSghMlj73DpTpoIU5Uoi" +
            b"4KFthTpWdKMTohw5IqlbkgVaEVGsmZOofDcgok/W47naiqIX1ufHbwAR3RIR3aZlf0Y4NRgWqMMBI5wF3zEXIWBePnGxPZGM" +
            b"1537797pmVtf2XGj21H535TKrDQaNDt4cXuctQNBHKG4NTHGSaUgXgbnSIrXLlMKREhtMR8oxcaVQrFGGQWbZbPf54hCkLRW" +
            b"6CyGTpDmgRILytM+5XmBVPr7VC3GseIIZc6akFJhUtGojqhWkmPbHH7zekYPJEIbZfIsKhcZXZJHC0x+m0xe4Ui8SQMfMPlm" +
            b"g8O4t75ThyoSaX3MEISZ9pqUG1oDRW8bRW90JOV6FH2mUnQhgYJYhD3L8uWoEEZVR+EAfWgd926URbEe9/7OxwBesOfoyvMt" +
            b"J8K03CFUjgygFUCqQWcmRxKHgsf5yYGEyWKAoWmLKmDLbVYgjNW+XhDVTZeqaHrc4q6ceVosMd4jnQVTgCunDzviypJS5IQH" +
            b"rgw2v+l0dkGLbYip7hqCOFFB0FVyUIErb9vMNzs1E7hyaRk5CS6EkNlLIw1xJYMGVtA2rswbZW8AV15DK3B0XEkSJ7WiAHCU" +
            b"tHT3QCuAK4POTI4k0seAeBZfYmlrCSa6FHVNcnSQKx8IpvfxgjhsulSF0wMXd+bMTbO0FXQqqwfYcvqwI7bMUCDIlI4wsGWw" +
            b"+g2sPjUmBCezxcqIuUiCLJ+4xOoDW96yoW92tCew5TLgSy0xsjQb9ew5wgJy5dm2wAtax5YbJVIAW15DK7j06fTQzIsggsXh" +
            b"alHQCmDLoDOTfhPhznKXkSEedKCqPN8G2HKbFYjLjU4sU8ypQzSbgwKqnD7sKgkbm+AQz0LCQJXB5K9q8onCwpo8NYHjKEkQ" +
            b"pUItMflAlbds5ZsdPQpUubSXFllsfebg0OT0cBRWQDuQgi2jXfFGeRRAldfQCsao1CxfyoWwDcnjA61on1YAVd61zhQWJlJN" +
            b"05hR1xmrcHRkFb8JqPJOqTLe7FFMDlsW8iMUgSqnD7vKwVYyUKlSbUCVweQ3MPnYE2Z9zJSaYKOQUykEA1S5bVS5oXsEVLlo" +
            b"Bq41RyzfckPjqHE5sAEpaB1VbpREAVR5Da1A3GjFdL720ovIeZmZDVoBVBl0ZjITo6DKCpMUSKrrjPVM4lWODgGqvFMFIgcE" +
            b"oX294HS/dKkKpwcu7syZ+3Rbh6UlsE93e9gyl8hY7FLTAFsGq9/E6iNOHDNZgBQLhZThj3CZb/WBLW/Z0Dc7wBXYcolrwhHV" +
            b"pTdTQzvjWhrJyicCL2gbW26URwFseQ2tIMY6K3G+74l2XgsOE8st1ApgyzvXGeY0tzybp2KUYyFwl+KuSY7usWV2oPFm98Km" +
            b"siCk1Rk2wJYzbdvV3DJDLDizpEuALefdBVZ/jCAbhUH5mndkbUA2QBp2Gw19o2NmgS2XQ1gUXjmezS0TJrm0GNhyC9GueCNC" +
            b"AGx5Da0QynhLSaYVHGOnkQa23EKtQAzY8o51xtjgI8vPEEEMcdmpEw2THN1jy5jqjXJlTLmJuDxeA7hypms74sqIemYMyzKo" +
            b"gCuDzV/V5mOkGXOlZ1mPkCKmmBSwF3YLzXyzQ2yBK1esmAYdy4Gibi+F40xLOCGnhWhXvFEiBXDlNbQCY+kMorlWOEq4EXCS" +
            b"eQu1ArjyrnVGcmykJEOKNN4nkopgfBmLBa7cZgXC+kBxsq82SJeR4II4kXnWQJfThx3RZSGsNywPcAFdBrO/qtnHjDPH8z2P" +
            b"iLaICLsKgQC6vGVL3+zcWaDLVcSXChFkzNAulBVRwNFRLUS74o0yKYAur6EVxFDtDA6TWoF48a2Uj2gHrWiNVgBd3rXOIIGs" +
            b"tiJftuw8VbhTIaYkRxeXLTOF9tGCgxbSpSqcHri4M2cuW+aGK0GSUwFsOdO2XU0ueyIYy6cGgS2D1V/V6mOEuY0kQxBBLMQo" +
            b"Vjk2BNjylg19s5NngS2XuPacGFvuV1pPn/NcY226NCXQGbQr3iiXAtjyGlrBpXSFi5+lqCGvJEYWYkgt1Apgy7vWGRaEQT6m" +
            b"uusjSeFNUSS7dNxakqODk8t4s4nYVATChc8CkMCV04cdcWVOVCQmZPOCwJXB5q9q87kWXqloJhGEtaJWwcxyG818s3NngSuX" +
            b"aDfEuSpRro52KnD0JukAsILWceVGiRTAldfQCkRdKMaBzO+XUiAqyqNCQSuAK4POTM4xBCalEuk5dZ2xRIcIidjtn1mWbB8t" +
            b"OJUwXaqi6XGLu3J2FnZUMoolxAy48jY3+LKaMVPO/wFXBpvfwOYjEqVQPuPKzCOKol6FPQBX3rKZb3bwLHDlhGuhZCBGZGin" +
            b"wvGIy7PGgRW0jSuLRmkUwJXX0Apmyf9n72x3G+dxNnxCQSGSEiUBz/tDn+d/SK/lzE4TTes23kntJ3vvLjbIwIiNmjfFi6LI" +
            b"Rn3dQb5VhePkXF7vDlWAlaGZO81I4JTXMwq3cVMopprWXkgz4zlej5XV61NZeQGzUFJFDfZ5WJlcycnVObsFVobP/67PN8kp" +
            b"ze3UnZZMJr6by+c+H6z8w25+3+RZsPKwa5a4GKCZ9pXF9Z5bACuf0NqD7iqjACs/ogrN2oMdi+mNKjRbZzpUcUZVgJWP1owb" +
            b"cY+bh7aq6YVqx4nl07MyPbUE27uWFmKdWyYClf85DJVN6t13GWksoDJc/g6Xb7SQOJmaVAgZy76gF/YJvfy+sbNA5dWuK0vL" +
            b"Zc72ipiecVz5jNYedFcVBVD5AVWwUmDr5hahWSvnNoJAqAKoDM3cx01elgjbzeV4Sp1bWcPSF9HMeI7XQ+UY7CU+sxF2yhJq" +
            b"n3LyYOXx5SBWVutsFg9Whs/fGycZr7WYqTDBGk6x8SBosPLZWHlnfARWHktYE/tHxw1TDfXwUpMxX8bag+6qogArP6AKW5h9" +
            b"oXkNcNKspncJQBWnUQVY+WjNLFDcmlsna95ohsml6l9qLvl4jtdjZUf2YjaaRo6P66Xjdtuv8sMZy8V6cWGYHlh50tpRJdjR" +
            b"ZgoOM5bh83f6fG+6ydSmOMk3UU51FdQXPh+s/NNuftfQWbDyWjhXlvgmyrSvbFSMxvYeuYAKTmPtQdEG+9mq0GDIq52iiOVf" +
            b"Y5C1eRFUcTZWdmDlYzVDmTmV9AuR3rOunBI7sPLZBWTdW3DhuZ2wfcpOLU4snwiXuy6w4mfYAS7D7X/T7bNJUZzp9xZkelhc" +
            b"gMXUqBN6+n1DZ4HLq79UddLn/qUmdJd6Qxn2Ca09KDphP1sV1klNoU9HcXwtbKzHieUTqgK4fLRmNIYQrcwTRGytvWfg8tkF" +
            b"JPJmiS5xY+thfFyvHnfcfpsf4bKN5MTP81iBy+PLUbhsU/HFfHGQHLg8vy64/d85sECNY5tKRkiMVonA5RN6+n1TZ4HLq2cM" +
            b"Eq1zUysjVmLu61lmgMHZcNmjGfazVWEDq+N5pIaproSwNo6HKs6GywG4fKxmDInl0Nu9Zrw30tl+pyoPuHykgPgt2nChjQYw" +
            b"4+N68bjh9sv8iJbZ28Im4tzyeWhZ1MSc5iG5oGV4/e96fW5jcnr/JfX3M2spB157x4GWz0bLu3bbQMvDrp3LTv84bWaqNhfW" +
            b"MSDggrPRcgAtP1sVnJfXI2s3r9uMaY9C3JFDOqEqTAQtH6sZSUmczk2cjPe5tbX+FrR8ZgE5a57cD7s2Z9pcrwNW/uc4Vo5d" +
            b"VdLcyRKsDJ//XZ9fXPLSpjNr4tn0SGDlE7r5fXNnwcrXJYyKj/N+gPqYrReUnJ7Q2kPA6Khnq0JNML2WaQ1gy6IaX6m378uo" +
            b"Aqx8tGZsj1KDG799oxnX2YdsX6kaYzzH67EyvUXrLrQhn/FxvXjccPtlftjli3LtLg5DBC1PajuIltUVW8M6DBG0DK+/x+vn" +
            b"bK2GiR+oW7YufidDClr+YUe/b/IsaHmNZpqRJZqZ9tBM8maJfN5NG1xwGmsPAdOjnq0KG401pHOXr9xJKXWo4nyqAC0frRmJ" +
            b"2bUFje81Q9lFLbLe/UU0M57jFWk5WLnQM5t8cWG32MO9gYCWx5eDaNl3Sbwsa9uvBLQ8vy54/d8WZFv1uvr3W37oNtpqMWv5" +
            b"hI5+3/BZ0PJKy7aWWMqUG/Jt8aFCOJ95QmsPAfOjnq0Kbj6onfv7UrGm9v5u7VDFaVQBWj5aMy7nTBwmGLKupd7Sd7q9gJaP" +
            b"FFCMT67D7uyKzD3gwMrjy0GszL1GU796JWDl+XXB5/9OgNlaxa22fsvKdomfWlzv+IXPByv/sJvfN3wWrLz6S2fL+M+9tXNx" +
            b"UUoDK5/Q2kPY6MLyubmDlR9QhWkuqneTKsgIpRZGHh6qACtDM3eaIa2t9vUPeaMZaexy51c60TOe4wV3lqN77vAo8ZV5PcQC" +
            b"Vp60dhArO+M4RB3rGVgZPn+HzzeL9UhwQzq3FuSCjRXdsM/o5nUXPICVV2tP1SzrxFRvSqJertU5oILTsfIuHAArP6CKJazL" +
            b"LZbx2zeqcN5VX16qs+/LqAKsfLRmKGRx0c+Rd+ZQemwvpJnxHK9YhU2eLnFjsMj4uF48brj9Mj+iZWNaXmLrYYig5UltR1Vh" +
            b"U2iupCm/BVqG1/+u1/c1OEp1omVuPhvzrUgJtPzDjl53Rkig5cXaVYVamq1daghk1ruDC05GyxHdsJ+tCjcOYOYwd/gKppYK" +
            b"VZxRFUSg5WM1YxKxlzR3w2bfpHVUYZ9dQPwW3HPrsE1l8bIWGYCWJ7UdRMtEXMisqgMtw+vv8PrKofnwx9mbXFujlSpAy2ej" +
            b"Zd0XIYGWlx9tmTWEXwvbb3/ZmytGRh0quOB0tIwzy89WhValRHkeClrLYsDrmQWoArQMzdxnmFxwLZip0NbGTOTKd3q9gJYP" +
            b"FZB5YzUXv9H/ZXxcrx533H6bHzbErkWX/37BZsDln8TlhVakxunAEXAZbv/bbl9ddKZOB9+JjHaX3s3lc7cPXP5hT69+X4gE" +
            b"XF5MJ/ue0uoZb6zdpZjFEIbKntDaQ0Qp9rNVwTln1bWZ140qpIlfLBibyydUxcLKwOVDNWO7xsDz4FYKVXK6+p4X0cx4jtfD" +
            b"ZRvshZ+4tUzFWHEyQgqw8qS1g1hZUgyNad4qASvD53/T55Oyt8rTEASvpnCsGB51QjevG2dtPpUKWPlaiL1QgeS1zfvthkBh" +
            b"k2gtqgMVnI6Vd1VSgJUfUIULtZk+t64gibUlBSufUBVg5cM1E3vLoUyszE5DIFnv+CKaGc/xeqws/mKf2uHLlZDWuBioPEnt" +
            b"qG3lmJOUP6oKgcpw+d90+RQypezbvQVxFWfJoMPXCb28xn3hEVB58YxiSmaaoMARW3LrTAFAwelQeVcVBVD5AVXYSMGbNBWn" +
            b"sU/MgunjZ1QFUPl4zSTvltjnXjPCUTPHdy38+zUznuMFt5UdXcwTS7A12FyjxeSo87CycbSY/Rz7gZXh87/r8w3n2E0a97m1" +
            b"IAlmoavR8QWsfDI373c1PAIrX2MZR77m6ZwZaeqlrssdqOB0rLyrigKs/IAqfHamJ5nifh+SN1RxYvmEqgArH60ZLbFay1Pk" +
            b"bfo4pLpmncDKpxaQMRd6ZnevVoKIw77yeVhZRbX3tV8lWBk+f4fPN+SYe5v2FLTGyBq+s6cAVv5hN+9pX3wEVh67AcaxyeO3" +
            b"b/eVbTIhrfkiUMHpWHlXGQVY+QFVqC3SxLV7VXitpaS14giqACtDM9NK0tVLm1YSSd0G/1IryXiOV2TlNzHxqbhsjaTFQOYM" +
            b"JHD5n+NwWbs2avNCB1yG2/+m21/0oKplSriYzgtFZ+DyCT39VgPHT6UCXL5ae28kvk/JIVLrjHWrMwEYnMva49Z4j8/NHbj8" +
            b"gCq0cfUlTQUXUnN0oXynvAiq+OloH7h8tGaYrO3+j6MLbvnrrj2/gMunFpDIhZ5Yhu1yy40KWPlEY5bZ20bui1leYOX5dcHn" +
            b"/95aDl11cdz3FiQcO1NeBfWFzwcr/7Cb97sm6YCV1win1+SNn63dsisJnbDPaO3R7KqkACs/oApOtNhqmEpKLYuxroKVT6gK" +
            b"sPLRmiETHJH5hUi/Wdnm5q28kmbGc7wgK1t9U8cX3ihcGh/Xy8ctt1/nR7zsAy0K7Ri0fKIWX03Yc5l7GYOX4fe/7fc1sdRp" +
            b"X8E7n2JVdMM+oav3dl+MBF5e7IBb7eaP/KJpbHz/TnYIZPDD1h63GrF8bu7g5QdUYSqnHOP47dv6ouR8aIRjyydUBXj5aM1I" +
            b"phr63OKLHdXqbgTy79fMeI7X42X3Fk28yEb7yPFxvXjccPtlfri7zL6xM1PxAWh5fDmIlm1My3qmU44LtAyv/22v74NzZhb1" +
            b"Ej+5ovqdiiLQ8g87er8zQgItj9yQK7masZTc1c/5UuWlJn68jLVHs6uYArT8gCqWmK5w0HavCt+i5rAWE0IVoGVo5j7yFvHN" +
            b"9Xmfytkc/HpYFbR8ZgEJvxkbL1s7D+PjevW44/bb/LDPlzct9XXHCbg8ye0oXC5sLX810gu4PL8uuP3fhXjKjpb/3VuQtSlX" +
            b"t/4rcPlsuLxr9ixw+eoZpWiMk790gbINa4k2wOB0uLyrlgK4/IAqVFIuJg7juo0iJFG4TkuAKoDL0Mx95N1N4LC2drnbZvDZ" +
            b"RRngBFw+s4DkjZgu7pltvnKKNdAXdb+g5Z+k5WSbBPfFUC/Q8vy64PV/by67anOfRS3d2BI7Jkid0NH7XeNnQcurXdcsldep" +
            b"OHfW3pOvaPN1RmuPZhcQgJYfUYWmys5OOSRLmiSkzSgCqjhGFaDlozXD2ecWadIMW6/J5Hct/Ps1M57j9WjZCl9kY9thfFwv" +
            b"HbfbfpUf7yxn6UXavXmAlceXg1hZkmhhnRp0gJXh87/r85VKoWzHfe4sKLaQAgqxT+jm/a7xs2Dl1dqbtNbilBlSl4IWHRlH" +
            b"UMHpWHlXIQVY+QFV+O6saJ2jiFii1ozmdydUBVj5aM24UpY/o5tPpfZxqGf9V7DyqQX05tW8RTUXemKjLzEl1f5HyQ6I+Z/D" +
            b"iFlTLNXS+NOAmOH5d3h+qoHYrcc2bxmit5Bj61sWBGI+xtn7XUNoQcyrZ2x+IeO1BfattdfobfTvpg02OI21R7OrmALE/IAq" +
            b"jOvNmDZFEWKpcFibWkAVIGZo5n4lKd6ZYKcsE7sSlHF0+fwCcm/EcuEnHl3mxUL0yybMwOUfxGXTSm/acXQZbn9vojTUYskO" +
            b"B38LEGSyCW69+xduH7j8w54+7BpCC1xek0O2sEtrgemNtZu42LsYFGOf0Nqj2VVPAVx+QBW+UwnMU7d4aaboEvJBFedTBXD5" +
            b"aM0YySkLzaVKlbLvClw+fTG2f6Ogl62hC+PjevW44/bb/AiX1ZC3Mc4lCMDlfw7DZV+dkEmox4bb3xsqaWZu87k1oqZcK3D5" +
            b"hJ4+7JpDC1y+ZnyTuprbvbXzKDvtfSx3AIPT4fKuYgrg8gOqME49aZsCOw3NqOvfWQOgih9WBXD5aM241rzxflpJhLuawKjH" +
            b"PruAJLx54Ut44u6yWMuidVgfcHmS21HF2L1WqhlTl+H29+63mZIMpV9Sfy/GrrUkv97xC7cPXP5hTx92jaEFLq9LmEmt+zQV" +
            b"Y3NoqaU0Qh+AwdlwmXYVUwCXH1CFFdeynWsu1JTcuONQ/wlVAVw+WjPDw9g0N9ml6Nin8C6Qf79mxnO8Hi7zmzPm4p5Jy+rZ" +
            b"1jQMEbQ8qe0gWl5WOR/ZoDE2vP7uSElTcGujo1t+4CK5RDTGPqGjD7vG0IKWrxtmoZIxU9UpNycc15aJ4ILT0fKuWgrQ8gOq" +
            b"MJqqK3Pkr9m2GDF1+YyqAC0frRm7xEfJ1LkJRjNO8nqyDbR8agGRf4veXOwTi7Fdrtw0fQFn4OWf3F0uqp7d4BrwMvz+Dr8v" +
            b"JCXJetrm1u8LZxvydwgCvPzDrn6rgOhTqYCXf7X6cppc+qPsVB2pvFIJ3ctYe6Rd6SHw8gOqcJVazitE3ahCgrdSAoaRn1AV" +
            b"5MDLB68k3Ziic1UeJ0o96vhX8PKZBWQdX/iJrGyF6hJTTIl5sPL4chAriwtc0xoXgJXh8/f4fN+Ly/MYWhOij3nt/AJWPhsr" +
            b"74yPwMrLn8G70gtNEQ750lvNGC97QmuPtCs1BFZ+QBXirInXHbHbKCLkGg0OLp9RFWDlozVjUuTuaWoZZKR7lx0OLp/+4DK/" +
            b"cbSXuDFzYXxcrx533H6bH/b5qj04377YxwQu/2QpNrWufxTSApfh9r/r9jUQ+2zavQUZcaaZdToZcPlsuLxrEC1wecXlYHyJ" +
            b"bjqiKZmrSh24ADA4HS7vIgLg8gOqsLVIaX90v8tpWQVWrUAVwGVo5j5uyrVL9lMpti2uu7puOAOXzywgeYtiL7wxcmF8XC8e" +
            b"N9x+mR/RsqecXVoHioGWJ7UdtbmsVlqpoGV4/b1eXxuzr3PFSGMtfF1Uv/D6oOUfdvRh1xBa0PKaBarUu+gwmltrpxJbju+m" +
            b"DS44jbVH2pUcAi0/oAqqJVpd29zdqkJDq5W+U2AEVfywKkDLR2vG1hStTeMPeaMZDaG4lF9JM+M5XpGWxenFP7HNF2UfevcY" +
            b"uXyivWXXqnCfCmlBy/D63/X6Y6+tmLmYX4OPsReUYp/Q0YddM2hBy6tdU6Pa2uQv3bKwOe/Xu4MLzkbLu5JDoOUHVCEk1Gyf" +
            b"aNk4rywBh/lPqArQ8tGaUeaU3Rw3kUog91IZpvEcr0fL/CYcLmZj4ML4uF48brj9Mj+iZW5FrPnjfAto+Z/DaFlYxch87BS0" +
            b"DK//Xa9POfpmwuT1PYnwdZI3aPlstLxrBC1oeV3CSqhs8q+F7f3cQStdCLR8QmuPtCs5BFp+QBVSuRZnpiN2JC13u64MUAVo" +
            b"GZq5j5t6yymuXHyjGeFlHckJtHx+WvYqT63ENk2ITAMtn4eW2cQUK8+sA1qG1/+m11cN2fY8WZDNocfav3NmDbT80/ywawIt" +
            b"aHldwqKvReNwG7eVFBwlZDcWNnDB6Wh5V3IItPyAKmQx/xDMuM9dDkmMrw0Dl0+oCtDy0ZqxoWg1duqAQb2HQhltvs5Py+Tc" +
            b"xW2MJxwf14vHDbdf5oeV2MVLyhkDpE60t9y0GKnTXgloGV7/u17fmVqXRXf89i0tt9yI1to80PLp+GFfhARaXm4QUwuqEy27" +
            b"1mLkdI0MwAXnsnbelRwCLT+iCq/eUZ72lg0bClS/U18EVfywKkDLR2tGKbtuwxx5l9Ap9PGvoOUzC8hae4kbedjxcb103G77" +
            b"VX64s8zaTNDxJ/+SlR35ZZVb3y5Y+b/W8qeKNSXSQjtfvBKw8vy6bnz+ow76f7VUry6I0cfm2y1S26Js+mbZESKnz37vL/LE" +
            b"vojpEXr+b2TyCsedXapi1lLtW0fbWyG+LhTAibOJYldO6THIxuLxLRY3lNTakXm93YVrgSRbsPgJxXMCFoe0viWtHrTKGgff" +
            b"JX9L5lzWu7+ItMZzvCCyv0WKl63iqfFxvXjccPtlfjj1OaqJkicDAbSPL0dtcHdumRwOTyNRu9Pr++q0hzZvcI/kXA9jSANo" +
            b"/EDwkH0xE/ay/2/kM/WDkzJRujE3FRkghfNY+9ZZts/NHXvZj6gikpc49yY1REYco/L7hKogxV72sZpxmQIXms8QuWqtWwMn" +
            b"gPGZBaThjSNdtgqlxsf16nHH7bf54YBnicQSpqwkyHh8OYiM2XHoxPPAIZAx3P433T63HGrgye2b4JK7BlAg4wNZYWOkwqeq" +
            b"ABlfGcDa6OM8YNFUSdXTWMPAAKcjY5yJfrYqaFSs+j6M60YV7Fy2JiNfdEJVkAcZH7ySlK7qZjKWUJqKvpJmxnO8HhkL2zcN" +
            b"9uI3iv7Gx/Xyccvt1/nhqWhHNvm53RDQeHw5atO4Gc5xzfYCjeH39/j9GFQtj/vcWlBjX4qsd/85C0JYNHn1uDMcAhovPyq5" +
            b"eNIpket8pVbyuxUDAs5j7bIrEwQ0fkAV2l3gUqcwn7PnlivaApxQFUDjozXDdpEGrUcSbkMkLs0XO1oJAI3PLCDn7VMHUZHk" +
            b"Zpr9onAXWPyDWEzeaLIGO8bw+XtrqW3pLZZJ1FrVuuQ3fT5Cos9+7++Bgu4LhYDFiwl7G4XX7vC3ef7aWmptM98DADjI2mVX" +
            b"5A8sfkAVvokjmoeJLvYbxFao4oSqABYfrRlnm2ulDdO70QzV0m1twOLTC+jNebqYJ3bRNlqZusEh4xOBsXE5dhmHQQHG8Po7" +
            b"vD67rqW5qeJgCZJKGAL+UQtCUDT59Oj3BUMA4xHsO8/ZTWBsijjl8G7FQIDzWLvsygMBjB9QBQmr82He+/JEXuPmyRmo4hhV" +
            b"AIyP1ow1PZj8R5BtzWiV/K6Ff79mxnO84H7xW2S5hCcWUrPV3qlM2UaA8fhyVCG1911qQCE1vP5eMPZjGnMa4rrlhxh6qRlg" +
            b"fKxPj7vaEQGMVyeoTVsuk2vUUtm3tZAUCHA6MN6VBwIYP6AKkm5iWq33VhXsovUR6aITqgJgfLhmFpqJPE+SIqXCvb/S4YPx" +
            b"HK8HxnZg8UYgNT6ul47bbb/KDwupkxLVr0b8Aot/EItdYZ+uhg8shs/f4fO9V24UJ3qgHly+brYBiw8EhV29iIDF13yPd9Xl" +
            b"8ae4BYDgTalXUwIAnA2L0ZT62arQFkcl0BQw2OR7TeaVikJfRhXA4qM140ozppopRGJXs/rWXkgz4zleD4u9+svW/sL4uF46" +
            b"brf9Kj/CYim82EL9YmsSWPyDWKzsVQ06UsPn78ZidlZqnnJd4g21vh5DAxYfGBJttYv4VBbg4l/FTZV8n8fSqLHqA2Yin9Hc" +
            b"o6Al9bNVQZZ9XmRxrwqTfOG0HTFAFQctAuDigzXjuCSvNGnGBe+qvlSvuvEcL7hdLPzUvltOKYduhhmCiyetHcTFRCl5F0ee" +
            b"F1wMn7/H54tWrnOxqe2RXdjeVUNI9Nnv/UUu3ugW8akswMVX39gCR5Mny5bi6KsZZCCAY8w92l1pIHDxI6qgri3RVEVBvrsW" +
            b"ZTMPClUctAiAiw/WjA2+27COK77lYmOokb7S4O/xHC94vtjGp3KxUFOf7Bc9nsDFP7lfvLwkTXMRLLgYPv+7Pl966SHOMwhs" +
            b"iUK6dqkGFx/JxRvNIj6VBbj4SgC+UvR56hJpqTaVhIk0JzT3aHelgcDFD6jCtawuhmlzw+RELdcR2kEV4GJoZqqxiLZ7P+WS" +
            b"XG1G7Us1qhjP8XpcTGwuWwfSxsf10nG77Vf5YTtqIU7FjKQiuHjS2kFcLGpdENu2Xwm4eH5d8Pm/q02lZOppsiDRxC0Qjhcf" +
            b"7NGN7IuFwMXLDThk0+N0xoQ5tZBuohQQwGnMPdpdaSBw8QOq0Nw4FJ24mCqZYg24+IyLALj4aM1UMcXpdCKHvRSqZUASuPjM" +
            b"ArJBn7pfrDVKT2W8YHDxpLWDuNhm30pUcDF8/t79g7QsuEanSnxLwtboJj0gJPrs9/4iF9t9sRC4+P9GX5SFgedTYdJrleX/" +
            b"tiwbBHCMuUe7Kw0ELn5AFTR6tLOZ9r7YsrGLMKCKEy4C4OKjNeOziXXm4iU8Urfo5oU0M57jBbnY26dysc9JUqnDEMDFk9YO" +
            b"4mKS3k2RL14JuHh+XfD5vysOUhBr5/6kGlINMW3WCCEk+uz3/iIX74yFwMXDEFrqZZ5frDZ4kutSAQI4GxfvSgOBix9QhY21" +
            b"hyxTJp2r0dobTt2fcREAFx+sGeqtpkQTF/tcImX3SivJeI4X5GJHT+ViK7Z7ttOBLXDx+HIQF7u2vL0/umiAi+Hzv+3zc00l" +
            b"znGSiaaMMzU/a0EIiSaPTkb3xULg4sV2RLX3dY7GbSUE5+xlnTUIAjgdF+8K/cHFD6iCyDtT+zxzpriQ29qnBKoAF0Mz91E2" +
            b"J9fZTSdyVKJtJODiswvI++eWUVNKueQpzgAWjy8HYbGPxrTu0XYLLn83PPRlwY1zwUEMUtz20RlERJ/93l/EYr8vFAIWL3/O" +
            b"VmuzNLfd6jaMwWRblg0AOMbco92VBQIWP6AKS8GqnRuSsK020rrjAVUAi6GZO82YbkJNdtp8GpXVnuyAZWDxuQVknsvFGjtn" +
            b"wXbxebiYuXTnePwauBg+f4/PX5w2mTSkc2NBLmVJDdvFR3t0szGN/lNZgIuvOUO3hP86HwqTZIvp63YZCOB0XLwrDQQufkAV" +
            b"2m3IMU95UBJTszZki864CICLD9aMsyaE2Ibp3WrGcHdsRoYJXHxmAbFzT+Vik2Kq4sDFJzpenBLFiP1i+Pzd+wc2xGTmdtTe" +
            b"tVxFsV98rEcnszFd4FNZgIuvBNCaUvjPIvbbsoWycR2Nd09o7tHuSgOBix9QhSmWQqz9XhXacq/VvVKM/zKqABcfrRkbHdeU" +
            b"xh/ydu+AYnH0UgdyxnNgv/hRLhbOPRg7Bxrg4n8O42KpVnrJX0yUBhfPrws+//eumrXUqpmSXRKStxjTdLhHpw13/qkswMXX" +
            b"WhrD3V+Pf91Wv9ngtDaMLz6huUe7Kw0ELn5AFc6T+mu9xK0qFijuLa93hyrAxdDM3e6Tk+CTn48Xuxi6uPWOL6KZ8Ryvx8Ua" +
            b"36Kzl61DOuPjevW44/bb/AiNuRhrU58sBGg8vhyExr5xFb++PaAx3P4Ot88+2SZpmtTELlBs4d1cfsSCEBVNTp2I9oVDQOPF" +
            b"C+Zcl4Bm6kjtQ8o2X307IOBkaOx2ZYKAxg+ogjstkKVTKtQ1bd3yZsQAVRy0CACND9YMRR8M+3avGaUYVc0rHcoZz/GCW8bW" +
            b"XmhDPOPjeum43far/IiLSXIQSf3ePMDF48tRXJy8CX3FQ3AxfP4On2+z9GB12kIgQzKOnf2sBSEkmj068b5YCFw8Yv3ik6yb" +
            b"wzeWbbW04NYJriCA03HxrjQQuPgBVXBuvlU/Rwy5sqsv1UboZVQBLj5aMz6HZup8xNgtkNPTjRb+/ZoZz/GCR4yfPMGYTbQL" +
            b"72K/+DxcbEOvVddjDuBi+PwdPt9WDkVnepDOUT2Bi4/16ESyLxYCFy+2Y1Ric+M+t5bN6pKNoz4CBHA6Lt6VBgIXP6AKH3Kt" +
            b"EqbDV8aoF+LV/qAKcDE0cwc+Tn33aeJiomozl1dqVjGe4/W4OCpfwkZTx/FxvXTcbvtVfrhf7ItvjYbpgYsnrR3ExexKcT3i" +
            b"iDF8/l6fX3w2USZ68L0VyXW08wUXH8nFdl8sBC5eftRTaXXmYraFtFLfsmwQwEEBjNuVBgIXP6AKn0v0quMvdquKHKQ3gzrq" +
            b"My4C4OKjNZNK78lPZ80MZUeF1zu+iGbGc7xgHfWbcfzcptRBG7POR7ZAxv8cRsamhkjcsWMMr7+73jQlamaKlHyx2mvYrKxD" +
            b"UPTZ7/1FMt4ZDYGMR9WDbYFLu7dsm3wsNqx3BwOcjYx3JYJAxg+owlIvtazGdVtHUbxtTO/WDlWcZxEAGR+sGSpxMWSZ9p80" +
            b"E5t4/fO+iGbGc7xgJfWbd/Zinth7yxqbffRfYBjI+CdrqZtV6eWLZAXIeH5d8PrvtXUmBqdT817mbJTaptdHUPTZ7/1FMt5w" +
            b"55/KAmT86+iP7Vzr5BtVUnCtvlKm/2XMPbpdwT/I+AFVUIjNcpnOGNtq00LHmzVCUMVBiwDI+GDNmORtLX+cN5PeLcdXOpc/" +
            b"nuP1yNjF524Y12y5zd1rgcXjy0FYrD06S2aCGmAxXP53Xb7NrRDPjXudVdvTihTA4iOxeONkzKeyABZfN4xTqJJ56ohhTfe9" +
            b"NTQZOqG5R7crCwQsfkAVzrNkFyd/b2zPrqEh3SkXAWDxwZoxvSdJfYqyJTmhEDa3DoDFH9v1zwroTaO9+CduGLuUi9c2soog" +
            b"40ltx20YB04dh4zh9XeX1iXrzFxKraamxIRS6oN9OoV90RDIeDBAbDHPvlFaiCWtSxsY4HRkvCsRBDJ+QBU+VXILBd+rwnp2" +
            b"zNgwPuUiADI+WDO2pEy+TIM7vKaQ00u1cRzP8XpkHMg8dcfY0cJgGn/9K7j4BFzscyYuhGFN8Pl76UG7y3UuEmL1tda1zx64" +
            b"+EgujvtiIXDx8mcoQWypExdbFxe3weDiE5p7dLvSQODiB1RhLWsOa8bzNluUKbquHao44SIALj5YM1Q85T8Gdziv3QTBEOPz" +
            b"7xg70aeSsY89O6FxKch4UttRZByq11i+2MQHGc+vC17/PbdiOOk8ok96T13iZqSEoOiz3/t7Pp033PmnsgAZX8m4l1jUDBu+" +
            b"sWyKalrv73EKGOA05h7drkQQyPgBVWjKvds87nPr77Wxo7TaH1QBMoZm7jRDlKOk8du3uweiY6MQO8ZnF5B/7hFj9r5rlck6" +
            b"gMXjy0FYrMWa6v/zooDF/zEnuPzvunzTIrdO7d6CyAiVGja31RARffZ7fxGLaV8oBCxebMe1YmqZAEApeZt1sxQCAHCMuUfd" +
            b"lQUCFj+iilxD9/PITU1GAmUki864CACLD9aMqSH1aKbeSixRGpfNrQNg8cd2/bMCenOeLmYjlBof14vHDbdf5kdkrLWOSOOL" +
            b"86wg4588YpzFWd/Rkxpef3cpNS1hUZtyK2KjpKbv5vIjFoSgaPbpzPuiIZDxYjuVQ/Bt8o1sokrdLoUAAxxj7lF3JYJAxg+o" +
            b"wmnnYNLcX7cVLbEjX3TGRQBkfLBmxEhLVMYf8jablKXW6NcQ9EU0M57j9cjYynOnGC/xRC6ZvzjPCi7+QS6mWG2zX/UJBxfP" +
            b"rws+/7cFeSe15YmLnVhbkkNT6mM9OrHsi4XAxcuP+mgL1XZv2UQkNtNI7oIATsfFu9JA4OIHVOFNbaxt2tzgIhLaOrEPqgAX" +
            b"QzP3MZIL6nsapncbI5mWFuQa6wu4+NQCev6OcUhUPQ1DBBlPajuIjH22ia41UCBjeP0dXl8lqngzfvvW6yfXu/eb/ICg6LPf" +
            b"+4tkbPdFQyDjYTAltJSnRC4v4UyksOkbwQDHmPviifaYO8j4AVX41EjDHwMek/ac+7sEoIrzLAIg44M1I1YNlzLXUueQsnaQ" +
            b"8f/6jjGbWnq3c89ycPE/h3GxWlt1WdC2Xwm4eH5d8Pm/99UiZ1/rVFmnKZps63AA4OIjuXhnLAQuHr4xeB/rFM3YsjjG2F+p" +
            b"YcrLmHvUXWkgcPEDqpDioo1rXui2jqKFRq6ud4cqwMXQzK1mbFANKQzTu11JcgvMfnOgJbj4Y7v+UQE56y/2mZXUjllDGy8Y" +
            b"XDxp7ahK6lIjuTRyVuBi+Pw9Pr8z+bRGlrcW5JpKXO0KXHwkF2/MpP9UFuDi61lKdsWX1UXcEkCRXkTfoxQQwGnMPequ0B9c" +
            b"/IAqLC2xfFrzQrf1QU58sWt2FKoAF0Mz9+DDVbx1s2Z88F50c+8AXPyxXf/ssmKful1sncakHY23zoPFPE45NJkSWcBiuPzv" +
            b"unzp0kyauwY4IyQubB44Q0T02e/9RSz2+0IhYPFyg0Qh+jylDE2qrVp9pXYpL2PuUXdlgYDFD6iCS1jM2v8K7X6XhFJYgvy1" +
            b"pypUASyGZu43nyL5FuM091u9KyGF8kKaGc8BLH4QiylzrWY9ggIsnqR2EBY7LUuUhypquPzdWOxYQ+W5c5uxtaTtqjpERJ/9" +
            b"3l/E4rAvFAIWD1wyRC7Mh35EM/mX6pbyMuYedVcWCFj8gCp8Ttb8eWqmqZOyTjWDKoDF0Mx9lN2zpTDvB0qp0eR1cC2w+NQC" +
            b"YrnE+Ll4xsf10nG77Vf54XZxT8ZLARefaLs4Sw/mqx18cPH8uuDzf3Nxs+xqnvuTUg5adPPkDEKiz37vL3r0DXf+qSzAxdc0" +
            b"rtDCxfN0d8lsjb8uJiCAs3HxrjQQuPgRVZBWqX8chTOSWHmzPAiqOGgRABcfrBnWViTPE4wNVddje6Vc0ngOnC5+lIu52RoS" +
            b"gYtPtF8cXOfiv2iEBi6eXxd8/nvFwRIReZq6k1JrcfFDm6fNEBJ99nt/LySSDXf+qSzAxdd+cn2JWuq6M3y7M5azGIrounVC" +
            b"c4+6Kw0ELn5EFWxKjqbfq8JWZ9i6EUdAFeBiaOZ+76CyZQ5TjQVp6L41dN06vYDelnf31Epq303yZm7LBjIeXw4iYyLbNNep" +
            b"uyTIGF7/u17fhJCLhOnwjGWqNWYcMD7Yp8vG2L1PZQEyvi5XtkYnfdznNs/fxIWugwzAAGcjY78rEQQyfkAVS2CnOfOkCvGl" +
            b"SG4g4zMuAiDjgzXjXVd2M/gILZ4nKHaMz0/GxrmnkrFpqQReiwdAxpPajqql7takOEd/IGN4/e96fdeKzRSHuO531nIreTNS" +
            b"QlD02e/9RTLmfdEQyHixnVRr0D5ZNot3wUW03jqhuUePCcZP9/c9dIk01YVqi9x5jSOgirMtAgFkfKxmyIaqhqbKTFLffXyp" +
            b"6qPxHK9HxlbCxWzMABwf10vH7bZf5UdcLOqIZO7MBi4eXw7iYi9Rml97ZoCL4fN3+HxTuEtbfeItPSRqYtboCVx8JBfvAgVw" +
            b"8WrZeXGBTdu9ZauwNuZN3wgCOMbco8cE46ergiU236aeEupyq5YLVHHCRQBcfLhmAjkuU4ZVbW2h2AFJ4OIzC0gkXra6Oo6P" +
            b"66Xjdtuv8kMutmLV1+k4Irh4fDlqv5hDL+rGL4CL4fP3+PwFH1IuEz0Yr+VXr3Nw8ZFcvAsUwMWrb1wsJl3PgN36xtD+n72z" +
            b"y5HkRu74VQQ/t9oMMhgkAWEBfhr7sLuCdy8w0rS1BqRtQRoZti+wJ/AZfBBdzElmTU8WuyurKneqMpWOl6mp7qpMdjL+wfjx" +
            b"I2IY2HZVYGM35u4MVzC+uSpKACi5ixhkCBSN510UWxwEmItX1owaUMar0GkGMtBAJXzGeOsCso+E9AC3XDGWoMPZbbtMxvfM" +
            b"vuWTtaIvSchkzF7/Yq+fIw2xZTfdpYf4Sajx8d7Pgjgo6nw6qIXREJPxYAgSlYPQ+UaJGSz4Pc3z78bcneEixrdWhdDKJ+3r" +
            b"nOc0YvCDs/etNgGrgsmYNXMcI6VhKAmvVowH4DBWtjvuRDO1HUzG8535Zr0myJqMYzLeDhkLqxP5ljWDyZi9/gKvL2QKGtpp" +
            b"4ul8qDEetJnNvnXw+qhLy/7GkVK71MnrfUZcXsQPjMvj7G4KAnR3xFIilig1g8EGzd0ZLm58a1UAxWxCqsY1UQUGWbNVc0qu" +
            b"LQ4CjMsra0Z4Aw5MN5JoIB+t2tPmi9qO/eGyIf0gZnKb1pfxo/V281355jJyUgWG0PrYPBiW65u1NlgPpEJZnNnzzrDcdxf7" +
            b"/BefT0YqEbvFNnBD9wvb7n7G5zMs3ztOUovogWG5zf3rSElTZ+4qe4+UZ2uWMRasY+7OcMXjW6sCTKFAqlsGkSV5R4mnkLY4" +
            b"CDAsr6wZysF6J7uRhIAieig70kxtx/5gWT4CqAcxk/C0vowfrjec78w3ax6DjEF6XlveUGUnoTAazl/NXn/x3lSVjfWl+vcp" +
            b"P0gZk8dLIiXG5XtHSmoRPzAuN9eIMUrvc+cwpYjg+DjmFs3dGS6EfGtVaGPzELF1ybtQS6eMaXdkVTAus2aO1hlcMiqqeu3p" +
            b"OkPx1idRyYlxecsCcnjTWk86RRsgnim5y6x8z6VlR2poaH00zMrs8he4fDKDIpTrZkiBQonY0vQxK2+OlRfBA7Nyi3ByoJB0" +
            b"9RvTqaFE0kDgpeUtBjWWSyPfWhWgrA/oakK76dIyGhSo291ZFczKrJmpZjCoYtKrcjIhUg5t1olZedMCcuqmsKzC4D697ifl" +
            b"GZa/Wg2WkSCG0Bf/ZFhmn3+pz9eGlM22mwFDY7XSF20nYli+t5vHRfTAsDxujtIluNhlvwYwFHB8QIwFW4PlmaNlp82dYfkK" +
            b"VRhBxljRTyE5VWI2FaFZFQzLrJnj0DsazNJ1C8tDPK7AyD1txqjtYFi+FpYxOBdi4JXl7cAyyXrkNJ/pEoblvrvY57/AMsQg" +
            b"qN8uIhSW4tIl9MCwfG83j4vogWG5uUaMJQ3D2LG5g7GQPPEu7A2au7MzB8tOmzvD8hWqIExh4OJDvPeysqxd8XoiAVbFdgYB" +
            b"huW1NUNWieGfY80YigP60CVb8hiW1xSQBLrpkWXlndBBnUknxbB8R1g2USqIqa4AMiyzz1/i8z0YU9qDPIJl6UzB6gAYljcH" +
            b"y4vogWG5AcDg/51ynbnXZWU/DFkXmDtjwZ3N3Vm1xNwZlq9QhVZQRDRdTQSpjTMi7mmVbDeqYFheWzPkZHbQ12hFMjrYdqCB" +
            b"YXnTAjLitivLEGn4TTVDhuVOayvBskgIKaUzXcKw3HcX+/yXGTCZTVDYl0BITgswn3z5aZ/PsHxvN4+L6IFhubnGwVl6JzqH" +
            b"qSBGDJET/27Q3J2dKYd52twZlq9QBUnCbFr8NJ0xTdGZJHkb9hYHAYbllTWjETDHV+f8Vfbaubp6xbC8ZQEhuQd5S1hOpcjk" +
            b"u5SJb8MyDlgdbetdhuV/WMszoxyUVFpcwLC8zOdf66D/n55qC1EP+NyFU2g1Ycrt7meGBmbqe4dTuAgyrmPqf0Q8O0BvHVzK" +
            b"UXeqoBiMCaXOPzFkbA69F9HFdejNQ8pltGEFJOjCSapJhiXyiYgtDinrEzpL67KzddmKAAd++wTyKmBABvnND1IgH/Qtk48h" +
            b"+YAff8ogvwGQV9kXLXNtKYM8T94u8PlkRASU9dpTCyoOQVA9dsqEvjlCXxhH8ar3YAiaYi65OwUno1fFpzqyMT1sDr1pibnz" +
            b"qvcVqsCioq3x2jFTpxyBRGZVbHAQ4FXvlTWji9Ro+1RGCtAL3wqfMCxvWUAO9U23iEtpRZ3OPzYPhuX6Zi1YDhIptmSaDMvs" +
            b"8xf4fFNIupC6LeKylFRyucTnMyzfO07CRfTAsFwNexjYRJKyW6dWVoGXXOx2k1GNNUvMnWH5GlUE62WUXZYB44SWIu9plWw3" +
            b"qmBYXlszmGNM0CBhOsGEJQXV9kExLG9ZQErftgY0qpjqyZvOpTIsf7UaLGuQmLI9s2ufYbnvLvb5L3FSNjbLVJcPJhakY5A5" +
            b"XbTUxrB87zgJF9EDw/IY4ngEaufdJuY+xC2DLxG8qXuD5u6sXWLuDMtXqEJYga7YLn+9oqAPqTZYFQzLrJnjdSokp1yr9jwN" +
            b"vbWOFZh3pJnajv3BMtmbsrJRNuosukl5ZuX6ZiVWJp0l+HSmS5iV++5il/+yWyTLUEZxTeFBDEyB5pO5nHb5zMr3DpNwETww" +
            b"KzeHOQxrGRoVT6eGCgWLWPfnMBVsjpXdEnNnVr5CFSZkEt52i2QaQyhCXXIUh1Vx70GAWXllzaCSOQroK5xgFtG3pQdm5U0L" +
            b"6FEruikug7am6FhNgXG5U9tauFxCit50KyWMy+z1L/X6uoisZekiJRwIOhG0u5/x+ozL93b0uIgfGJfHIMeB1aHeZ+owvbKg" +
            b"4552z+3G3J2bCWlOmzvj8jWqEFGBld3SMmLyKYxjLKuCcZk1c0RDxsoCuach5VRJaU9FH2o79ofLUtx2H7bJOTqVuriaYbm+" +
            b"WQmWlaeYhOzLtjMss8+/0OebYLzGVK89jZNSllGHS6ZIGZbvHSfNZXE8qRWG5THEKYDOlG73nAyIFCQXgd6guTsHS8ydYfkK" +
            b"VRgE7VNfiEEYHUONl1gVDMusmV4z2SVnqcvwhTFa1HpP+zFqO/YHy/gIwt0Wl50ILvWhBuNyfbMSLgvU0VrsNMu4zF7/Uq9P" +
            b"MaNPsRxbkMAgXRwH1TNen3H53pGSXsQPjMsNl0OO0eVudsjo+uO24sxgsDlclkvMnXH5ClUQCYfeddtKyZYMYNsdWRWMy6yZ" +
            b"o9A7mRIH2XSaieAGYr5knYFxeU0B2Ufn4MHMnGqrL+OH6w3nO/NElq9gPB5+yri8BVxWKceiOthhXGavf6nXBx1BU+iX2xyG" +
            b"4FqRTsblzeHyIn5gXG7bcbQ0JvVZvkCmTBrqTxkMNofLaom5My5foQo0IgDmVzWZSUVoeYxYFYzLrJnj0LvIGMl1GzsVCQRh" +
            b"R8hkXN4yLhPSA+Bp+dSX8cP1hvOd+RYuC0hCB6rpUBiXO7WthMtoceCVfGYGg3G57y72+i9bRgb6otzKhEy9frIqkrpkdyrj" +
            b"8r0jJb2IHxiX2xgmDYXcsr1PwUCKQmh5M/YGzd25mZDmtLkzLl+hCikspjFgmKhCB2OVC5wUe4uDAOPy2ppR6D2Jvuqawqic" +
            b"3tNIUtuxP1zWUj+4G64tK8RYXK4dzLDcaW0tWEYCCNbPdwnDct9d7PM/WpCO5EmWTtRSUjSOPpnLaZ/PsHzvOEkvogeG5eYa" +
            b"LSkM1M0NCZVA+payhbFgc7C8iAcYlq9QBaCG5HJ3cplcSoUcTyFtcRBwDMvrakYqKRyVbukQrUrJm09a+O1rprZjf7AMUj6i" +
            b"cg9yphxnfRk/Xm85351vbsYO2Shs0TEDc6e3lYBZyphdeXUUj4GZ/f6Ffp9CssLm2v1TggCPPhReXd6iq9cLgyQG5sEQXPLD" +
            b"2FTReBrmZBXRZM4AvEFzd46WmDsD8xWqkLqGdrYrrmZcUlLtqiTOblTBwLy2ZoBIgg7dJJPJCaC0MoUMzFsWkH5UQjzYGfnU" +
            b"l/HD9Ybznflmqq+Usjp7UJZx+Z7ry0UlV9yhoxiXP5oTe/1Lvb7wEmSyXQURE8EoLevkKePy5nB5ET8wLrc9UjrF/DKyvZg7" +
            b"QhQDMV9g7gwGdzZ352ZWAE6bO+PyFaowVAZ/7+t9JqrQFnMeD9+xKhiXWTPHU0wmZ+1kN8WklAkDR+9p4rW2Y3+4rB4B8YFm" +
            b"sqbWl/HD9Ybznfl2qi9pRdDdQhTjcn2zEi6Ti7kUwZmx2esv9PqowbvUT7gQgJGl7VplXN4cLi/iB8blFuQ4SKRaoY/p6rKK" +
            b"RbsmAgaDzeHyzAmz0+bOuHyFKsgYV09dHqsCiBxF90kCrIrtDAKMyytrRjl0ANitLitwEUJLAMa4vGUBKUs3LSOlChZjxZmF" +
            b"TIble8KycPXQUTcpzLDMPv9Sn6+JRC62j5OMF05bhuUNunnQi+iBYbmZe0nSQz+7iAm1V2lPtTJ3Y+7OuSXmzrB8hSpkNtYE" +
            b"1S+DYJYUPK8tb3EQYFheWTO6QLBF1gc51YzXFnXak2ZqO/YHy+T0bWsuB2+SaiXrGZY7ra0Fyx4U2baDkGGZff4Cny+0N8LH" +
            b"Prlj0UL6zBuxN+jmQS+iB4blEQC0tip1mREl6ixTq6TGWLA1cxdzMc1pe2davkIWogSB6nV9UG1cpMyy2KAsmJZX1oyxIJ3q" +
            b"z6WCRzUw9CeB/PY1U9uxw6VlUjelZZlIkUnV9JiWO62tRMsmWQxk+lQDTMvs8y/0+WS0JXJdtU1doBQc480zPp9p+d5xEi2i" +
            b"B6bltoisSfmsuulFFSh7Mry0vEVzHx76EntnWr5CFhAhp2I6WWApWuPE3FkW25EF0/LKmiFDRULLgD0dSmR0Bm1FJ6blLQtI" +
            b"PSo0j9rJh7m9S/Vl/EK96XyHvsXMJIrLUvX5E5mZv1qNmYcRrXin6xwwMzN7/gWeXyoDOuRO1JKQQKVL5kmZme8dLc3lpzip" +
            b"FWbmkZlzykH5fllAZ+NzruvODAfbY2Y+vHxrWWjhBeQ+/pcafUqu3ZFlwczMmjmKnFxIuqh+vao4iN5xrq/NC+jRavkoLdx0" +
            b"nVk4TBlityTFzFzfrLUru1ZG97oLAZmZ2fNf6vnV0M8DN3fbVLUQPkZ1CUQwM9/b2ZNcFiYxM9cEiTZE05YBpnCQJCLoPdUA" +
            b"2Y+5C8FnmG8tCyWNQleqdU1kQdKmRLSnNbP9yIKZeWXNiJAd5NgxsyiQjBA1Imdm3rKAnHSPBuBhrlhhfRk/Xm85351vF5SK" +
            b"GQL1Rx6ZmL9ajZilBxJQOt5hYma/f6nfl06TU32+FyxkI4kmqDN+n4n53rESqWVBEhPz4Bqd9hhCl/RLWyOowJ7ymu7H3AXw" +
            b"OeZbywIsGG9lf7xfG2kz8fH+LcqCiXllzejsAgjdETMlATK3rJJMzFsWEGr7KI19ADwtoPoyfrzecr4736wpZUAB+DMFjJiY" +
            b"70jMQmJxPtWrMTGz31/g91EWpW2p4poSs0nW+XFYvZ8FcVjUeXWgGXd+UhYMx6NvjH4YEl7BcfAiGsvLyVs0dwGLjhwwHF8h" +
            b"C+WVMZG6kAEl1Nl3PpmwRVkwHK+sGZN8yDbXUXU6lJRoVLCzQRLD8dt2fVcB3QOOIWpAIbtilQzH9c1acFySiUEwHLPfX7oj" +
            b"FR3CGF1OLcihUg7bHe9nQRwWdV4daGE8xHA8PM4SUGZTrWa6RCaLRcNVZDdp7gIWnS1gOL5CFjqTkb6Z71QWLuVi20kulgXD" +
            b"MWvmeEKJIkKAqo7pyrHLATDGHWmmtmOHe62BHjXY2xZYhgG/y7llSobje55OFkWZiGeSrDEc993Ffv9lUtQUGUsbQKcW5K1L" +
            b"4t4WxGFR59WBZo7OnJQFw/E4XDmBULA7GgQoiqZ0ySkCpoB7m7uARccIGI6vkAVlBWD6UjcyWOmy2tMW0f3IguF4bc1EraMS" +
            b"XZCEsUQTNCfv2ryAHoWiR6kHPJ6ZfK0v4xfqTec79M2E12iLN65zrIzH9c1KeKy0iyKcq9vFeNx3F3v+FwvKJgulu0NoIgEm" +
            b"o2ar5nBgdOp6nxGPF9XHYTxuNqy0MtTvhjPKQfBtaGMO2B4eLzpIwHh8hSwUCo0Su/MGynpD/qLcEyyLe8uC8XhlzaCNkShW" +
            b"05sGSc75KMWeSgvWduwaj2+4ejwgrw5kGI83VA9qeCyiJF49Zs+/dAOqxcH153xsQQAgs53P0cKB0anrfUY8XlQKh/G4+UY0" +
            b"VoPtLTuRc7SrGpf7MXcBiwiA8fgKWUhKyWXZ51ulCFrx1upNyoLxeGXNQBGOJBx46EUz4C0mu6f8jrUd+8Nj+TjQbMNjN7M7" +
            b"qb6MX6g3fenQjAbCYWLk0w4c0h76tOZvk3DIUpvQuvN6Ejbjz68kYTfA9xsf6VEYqN22/d0fvcb4b+dDfhMojBLAOntJ0uqX" +
            b"Ln0lx+PfNDkeftRueKkcb4bCV9ioRBBRtHotS2z0tbG4y4wFhLONG8+MOC+Xe7M3Tck2A3TH+NEQmL7Y3s178/M414OUDw9v" +
            b"0ut0qV889Z3q0L7+V//r3/2Rc3vzEi9/SrvOl/qVDfZX/uI/f/j+ozp//Onp56ef/uPpn373xfk7zTQ25d9IQ7/2/+L/kP/4" +
            b"lz9tor1zLS3P/z33zZVb9/55w437/Xe/vPv1f3/ZcAu/vKJtbQz53G27+u8f/NHR9f556SDmtUHfQuzPMYgprQ4NvdMgBqRN" +
            b"X3x8nZDk9SA2Js44jGIt4fDVo9grD/pmBHNsTPPfqTYT//TH9Ptf//7r/+Q/zxjl2363GeLs5T/DOPGqxQsGtBs2tLvTAe3n" +
            b"2v/2ODeK9tX8UUk2GtFVuAUjc8rjvPP9jHpqmk6OuSRHfP0SDk7qlXt9eRyfiLH9aN5q53xdfP7boKgfnr54+vnDu2+evn/6" +
            b"9t/fP3/x9MMX3w7h/0/vPjw/nvWF9eWb718/bANJlhi6yTp0DqTLx5N1RFrip+c/edjHvxnnGJJUyp9+2PH5px+f3z/VGx6m" +
            b"X177j8ODPDyGK1mn+ZH+kX80uJ+fvv3w9dHYcPgTWkO/+3O9SnXS4EbO/WvtFYuH2YEfv/vDu/rlD88/1nnN9omDVaBs6DxO" +
            b"RNW5sdEFNvs5/O6vT+8G0KzM2373b8/PHyZvv/vlQ3t7uNVAqvVPPoi0fmb8q8Y/oP33m+f3/9X+8/75219+ePrbh9/9HwAA" +
            b"AP//AwBQSwMEFAAGAAgAAAAhAAEzi2wIAQAAtQMAABwACAF3b3JkL19yZWxzL2RvY3VtZW50LnhtbC5yZWxzIKIEASigAAEA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAArJPLTsMwEEX3SPyDNXvipECFUJ1uUKVuIXyAm0wci/gh" +
            b"ewrk7zGtoKmoIhZZzrXm3OPFrNafpmfvGKJ2VkCR5cDQ1q7RVgl4rTY3D8AiSdvI3lkUMGCEdXl9tXrGXlJaip32kSWKjQI6" +
            b"Iv/Ieaw7NDJmzqNNL60LRlIag+Je1m9SIV/k+ZKHMQPKMybbNgLCtrkFVg0e/8N2batrfHL13qClCxX8A3cvSJQ+FxNWBoUk" +
            b"YBRmiQj8sshiTpH4x+InmVIoZlWgocexwGGeql/OWU9pF0/th/EYFlMO93M6tM5SJXf9yOM3mpK4m1NCm3QPJwGDjZbHsMi8" +
            b"Vd8O/OzYyi8AAAD//wMAUEsDBAoAAAAAAAAAIQAxSjS0JA4AACQOAAAVAAAAd29yZC9tZWRpYS9pbWFnZTEucG5niVBORw0K" +
            b"GgoAAAANSUhEUgAAAOoAAAC4CAMAAADaDICAAAABSlBMVEXw8PDwgHDgQDDwUDDgQCDw0NDw4LDwwBDwwCDw4KDwcGDgMBDg" +
            b"IADw0MDwsADwwADw4JDgMADwcFDgEADwwMDw4IDw4ODw4NDw8NCw0PCQwOCAwODQ4PDA4NCQ0LCg0OAAcMDQ8OAAkDAAoECw" +
            b"4NAAgMDA4PCA0KCw4MCQ0OAwkNAAoFBwsOBAwHCg4MBAoNAQsGDQ8NBQwIAQgMDg8OCg0MBQoNAgsGCg0LBgwJAgkNBwwODg" +
            b"8PBQsNAwsHBw0KAwoNAQoFBgsODQ0NDg4ODAwMDg0NAAAAAwMDBgUGCQgIAgICAQEBBgYGBAQEBwcHCwsLBQUFCgoKAQAAAg" +
            b"EBAgECCQkJCwoKCAgIBgUFAQABBAMDAwICCgkJBQQEAwIDCAcHBwYGDAsLCgkKDQwNBQQFDw8OCQgJBAMEDQ0MDQwMBwYHBQ" +
            b"UECAcIAfufNsAAAAAWJLR0QAiAUdSAAAAAlwSFlzAAAOxAAADsQBlSsOGwAADHNJREFUeJztnPmb3DYZxwcolB6EcqX0SDtN" +
            b"urRAucsdzvFEJtaMx5bGmfXObg4SSAv8/78i25L9vvIxku0dT0Df58mTXev86JVeHZZ3NnNy6tAXvvilg3rpy1X8r7z81YN6" +
            b"+ZXpeDr06muH9frXqviv3Pj6Qd14YzqeDr362ksH9Q2H6lAd6uRyqA7VoTrUE5NDdagO1aGemByqQ3WoDvXE5FAdqkN1qCcm" +
            b"h+pQHapDPTE51P9F1G++fljf+nYV/40bBvrOdDwduvnmzYN6Eyb4roGmgnFycnJycppSb71tpHferZLces9Mt6ajatL7c0OB" +
            b"NB/cvmOk2x9ORdWkt+dnRpp/D6b6yAz1zu2Pp+Kq6/umpD/A6X5oynoydjW16dlcS3jLsAufjF3NST/Rk/7IEPVE7PqOMelZ" +
            b"PbEp6p3bPz4+mS5jm2o+qdBHpl34BPqwsU3P5j9pSv/TF8au5jat+aRCPzM268R2Nbfp2fyd5ix+bow6qV1tbPqLtkzMUSe0" +
            b"q4VNz+bvtuXynnkXnsyuFjZt8UmFzD3TVHa1sWmLTyr0qYVZJ7GrjU1bfVIhC880hV3tbNrqkwrZoB7drlY27fBJhX5p04WP" +
            b"bFcrm57Nf3Uov1/b2fU3x2AsZEfa6ZMKWXmmY/ZhW9L3D2f5WyvUo7Hakv7OJFM71Du3j3K29ns70rP5XZNcP7brwkfxTZY2" +
            b"PZv/wSxfO890DLt+Ykl61nD00Ki7lqjXbldbmxr5pEKWnum67WptUzOfVMgW9Vrtam1TQ59U6ENLz3Sd54j247R+HNqlP56M" +
            b"Xe1tauyTpKxRr8mu9jY9m79lV8SferBew7qph031VzSHZfoSB7KO3od72NTKJxUyfolzjXa1XQ3mpFY+qZC9Zxrbrn1sauuT" +
            b"CvVAHdWuvUhtfVIh09fL12TXfqR/7lfYX6a0a7/eO+9ZWh/PNJZde5J2Hod2yeqodFS79iPt55MK9UIdwa5/7Ud66Di0SzYv" +
            b"cUa0a0+bdr2iOaxenmkoa9/eO6D7Cn3QD3UYq/XKblq9YNV1cnJycnJyemG0QPIanrXLq2W2VFqYlniv+XF7GVIejtZeQBm0" +
            b"JEh+/pAY6m+o8PsBCqSr5lpqJVL1vKOcYB1u9GwiHCUGQQwHlQUzvq1E1/lDCp+1i65gU3JGUSinJGlGRXkEJWprOZxSSug6" +
            b"RtmsUGnsAQgKYPX56KgeobVwTnajoEpeQqFpp0P166RZMQ19uCdqFpecnwBqTBqTyPxGQt3y1J8e9aLJqM1mHYAK224qVK/Z" +
            b"qCJKfbQOQt2Ww38q1LDZqJBkJNSy5lOhwgQc/cKW/VCzCSaXXhUajoqKZmCtJBgUNWTC6QUFtUBzrzkq3yeZdiufaLAqwUio" +
            b"UB6umV+LIBSBYlmMjMypHtkIlV6U8UPMysliSlSIluW81tB7oPowAWKVGU6DmjAth0vWkcIaVXN6ckhMg7qHY/N+lgaZWZta" +
            b"7VHv4TpeTYe6AB2MpznYQwj/aCjqbMvrQZOgwv4la76rPxqCGtB60CSoW8hVzHrQ0FuCp9Y+qCdi1Q3Cknt+aAcaofg9UOmJ" +
            b"oMKZhXP58DF8SFB8e9SYoaBoMlRo1HJt9ASun/DUao8a4Mnm8VSoCZxYWHlOAPscTmSL6mm7fnY5FSqsCFgFXqEeDKdWK1Qv" +
            b"XlFMypk3ESrytSA5Gl9qN2KOWm4rmL61mW65jxZt6d+rANgEaM0/bL+6TXdToaLNKXS1yDHDXevArTmbTYS6gcl5kOyUkiu0" +
            b"wgFT6yBUXp4tHx11jQosjw4y4YCRUFl5PHp01NTsaAbuWoccjpKqfo+PjLpLzUjhmn/IkTc4fwyPjIrXMR0CU2s/VDE2yBq+" +
            b"b0swKnzHgVG3o6Au2o5/66qmVsMTw0rZwGdpEOItvrYwhm/CmnYHQ1EfmxoVIpmdGPJAabtfn+829Ve5uOLAxT9tCRmEanhe" +
            b"nIuoLma2MKwfletCFYcuHvvm6v3CENSNtpbThRqibN2xUJGf4NV5szaqyiYehIonVRpc+Fi00ROOhYqNx5lsyhgBQXMPQUXN" +
            b"x1nt+gNu9zQZF1XrU6JTrcPdKsCkkGgA6k4zai2pdn7rj4s645pT5A3veOCxwABUv2X4tyRVZh8NtfX1H8Kv4vdHfYr7b9Nd" +
            b"AK0xwnFRDValHN486Y+6auyeSAlaN8oWHg+15VZCW636o2pOSX8LlQv74GL1Nh7qbMW6WSl6DdgbNW6dwoG06ejZyKizqMuu" +
            b"nOJJoTeqRhHVEmbCEwKn3sios13t7KkqjWljakk4XFk3oaIIKrnH4GNOahfjCqUUxmJJvcQKtfnxAXlrUr9EIJbQYoNwqUVd" +
            b"EriUS5tQ0WJPVSHEj5v7bzaaatGWzRnOWh4fhg0DxqoJNZ9dCb1q8B1e6y9Nz26WT5sfd6cufsMpvcaY/2i7MNpcSBxe7bm8" +
            b"nhlcrP5Zu2vi5OTk5OTk5ORkqbgSemsQF8v5RayvoS9jtNj04ri++PR264AQ/vxRlWUSP9DDqb96Ap5dxk9xLhstZ1GS1xV+" +
            b"SISVIry6yktIcWl1pz46AiFoYR4SRvQSn5ULefasKVlEUhlOgurQlrAUZxMQtKfYiJLQznFNms582kW5ekdKxG6hvEdG5O5u" +
            b"RznDx2UMn7TAfV4hL0eIHoerh6zaAZFqN5g1QR7uZzEfycefkS19jjLy8W4nElVl+AG1Qy3zW8SiaNWwFWp59VgKo+Z7Udy4" +
            b"gdheyRbzLqi60lyhinD1qZAXEa76hEDVWlVDFZs2fMrTHzVPrO5YAFRhA5gAo15RnlB0n+U+g9v9K9VRStQwhRlcMvUSILMq" +
            b"blWMmjAaU1T2INRFmVeFStcUHa5g1KzeeFsdUDjkPMJWMkNfFYiG5Eq17meEPktRTr72G53taQrgBqHOuBpbFSpbPESf9SHU" +
            b"hKXJbE3BfZYFw98prP1IZlgk2xDtOwaVn0BNQtSqCHVBRFCSwnP20VHJwiNwNCLUC0q02ou2aZwCFOqKaldofUo+zf4XqDvR" +
            b"JYA7R6ghJZvZXYaH2wBUr6EDi5pdEhAJonoktwI8aYpo8wygUH39VEq0Te6kctQFbFWEGuTpxND/HBQ1ADWkrOaWMiOsaVra" +
            b"DaI+Kqq5ApasocxUhkWyVD8vi9PiXX+OKuZxuq+ygldH6L+yyHB4DEENK+th1NmWloehEFVMK9l/n7PqK5m2U06FyrTJM4PI" +
            b"a1+gwlaFqJE8zcYdyBKV8+fqRbDAVmk1VDF9qiIA6lK1cVB5xrZTTonqMf3keZEWrkiiivxVq0JUZYRzWl1t6YFavt7n2zIb" +
            b"DTU7VPdrqGJcLmSs0jMSbe1UR9VeC4gJ7gqiCiuzGmoie/nsKamaqgeqNOpeLMCZMquOKsqVwxiglhb0KsDBqLNQGR6g5p4+" +
            b"V1D+NGisLta0YbKRc4PwjflPFarwEcob/VvZdwbcClJXB86vEZao2fSzK/5XVZOePlNSdaBh8+qKyovyddSYFM1QoYrB/SzK" +
            b"de6rdIPd0ix/O5Q3XIX6H7FmOy+KuqJlWw5DLX+to2bNsIao2YfJ1a1R5baCA5MNa5hsdhg1W5NwhEpBSby8bjIQdS2HQgOq" +
            b"MFj2Yq1EFfs78GWr+mDh6sASYt+5hJiVEBFAFf4flqR2FwNRow7UrGN5FSqy30IlCA8sDCOqfba8lm0DUYsFYolaenpZY6oe" +
            b"D0K9kPk0oc6SrL4KdYnX7VxOEUt9OS+lUIUvw1t9VQGEKhaIaYWK6xipKg1EVSCNqMICNFSHDufYPDsqb2Rp29vQ92SG5bzM" +
            b"YXiiliEINXvsR7JqonXugxRPlBMfhhqqbXYzatZ5AllnrY3E5q3wjNJ7SXmk9HMSVaz8HoHwcjuOUbNW3fIiqY92qVUPHoLq" +
            b"nbP2ebUAIuooqdYRfXXngoKzgk2qlnklqsiClV18IyLLy/kaara+5ng2UApz95ijmnNmOfJglU9Yaz8A52gtqGIpIy+CrHVP" +
            b"K7qcupEl6h/Fny+WyXNCyUplqPgT4UO3q83CW+58VrW0jrohErW2A74n88r8dKWmP5SDBa8usPRKPS5RmbaTvigq5+lNnV9t" +
            b"KH7I/joRZdl3ULS6fE/oQxXxAU2r8OqeMtGOJkOZIVgKSvmFR47gVQrSfOMGal/ecI1CcKIc+EW/SvYBvh96N/Dz7+iDQJ9T" +
            b"Vn6gWiXZZ198iX/nZeIimdQuEMFZeAROaoK99tea1r6fP/dD/Fxkv9/lBQI91CMdT4tlvOxyGovlpjPcyen/Wv8FGn2Be5WE" +
            b"K+gAAAAASUVORK5CYIJQSwMEFAAGAAgAAAAhAJa1reLxBQAAUBsAABUAAAB3b3JkL3RoZW1lL3RoZW1lMS54bWzsWUtvE0cc" +
            b"v1fqdxjtHfyIHZIIB8WODS0EosRQcRzvjncHz+6sZsYJvlVwrFSpKq16KFJvPVRtkUDqhX6atFQtlfgK/c/ser1jj8GQVKUC" +
            b"H7zz+P3fj52xL166GzN0RISkPGl5tfNVD5HE5wFNwpZ3s987t+EhqXASYMYT0vImRHqXtj/84CLeUhGJCQL6RG7hlhcplW5V" +
            b"KtKHZSzP85QksDfkIsYKpiKsBAIfA9+YVerV6nolxjTxUIJjYHtjOKQ+QX3N0tueMu8y+EqU1As+E4eaNbEoDDYY1fRDTmSH" +
            b"CXSEWcsDOQE/7pO7ykMMSwUbLa9qPl5l+2KlIGJqCW2Jrmc+OV1OEIzqhk6Eg4Kw1mtsXtgt+BsAU4u4brfb6dYKfgaAfR8s" +
            b"zXQpYxu9jVp7yrMEyoaLvDvVZrVh40v81xbwm+12u7lp4Q0oGzYW8BvV9cZO3cIbUDZsLurf3ul01i28AWXD9QV878LmesPG" +
            b"G1DEaDJaQOt4FpEpIEPOrjjhGwDfmCbADFUpZVdGn6hluRbjO1z0AGCCixVNkJqkZIh9wHVwPBAUawF4i+DSTrbky4UlLQtJ" +
            b"X9BUtbyPUwwVMYO8ePrji6eP0cm9Jyf3fjm5f//k3s8Oqis4CctUz7//4u+Hn6K/Hn/3/MFXbrws43//6bPffv3SDVRl4LOv" +
            b"H/3x5NGzbz7/84cHDviOwIMyvE9jItF1cowOeAyGOQSQgXg9in6EaZliJwklTrCmcaC7KrLQ1yeY5dGxcG1ie/CWgBbgAl4e" +
            b"37EUPozEWFEH8GoUW8A9zlmbC6dNV7WsshfGSegWLsZl3AHGRy7Znbn4dscp5PI0LW1oRCw19xmEHIckIQrpPT4ixEF2m1LL" +
            b"r3vUF1zyoUK3KWpj6nRJnw6sbJoRXaExxGXiUhDibflm7xZqc+Ziv0uObCRUBWYuloRZbryMxwrHTo1xzMrIa1hFLiUPJ8K3" +
            b"HC4VRDokjKNuQKR00dwQE0vdqxh6kTPse2wS20ih6MiFvIY5LyN3+agT4Th16kyTqIz9SI4gRTHa58qpBLcrRM8hDjhZGu5b" +
            b"lFjhfnVt36ShpdIsQfTOWOR92+rAMU1e1o4ZhX581u0YGuCzbx/+jxrxDryTXJUw336X4eabboeLgL79PXcXj5N9Amn+vuW+" +
            b"b7nvYstdVs+rNtpZbzXH5emh2PCLl56Qh5SxQzVh5Jo0XVmC0kEPFs3EEBUH8jSCYS7OwoUCmzESXH1CVXQY4RTE1IyEUOas" +
            b"Q4lSLuEaYJadvPUGvBVUttacXgABjdUeD7LltfLFsGBjZqG5fE4FrWkGqwpbu3A6YbUMuKK0mlFtUVphslOaeeTehGpAWF/7" +
            b"a+v1TDRkDGYk0H7PGEzDcuYhkhEOSB4jbfeiITXjtxXcpi95q0vb1GxPIW2VIJXFNZaIm0bvNFGaMphFSdftXDmyxJ6hY9Cq" +
            b"WW96yMdpyxvCIQqGcQr8pG5AmIVJy/NVbsori3neYHda1qpLDbZEpEKqXSyjjMps5UQsmelfbza0H87GAEc3Wk2LtY3af6iF" +
            b"eZRDS4ZD4qslK7NpvsfHiojDKDhGAzYWBxj01qkK9gRUwjvD5JqeCKhQswMzu/LzKpj/fSavDszSCOc9SZfo1MIMbsaFDmZW" +
            b"Uq+Yzen+hqaYkj8jU8pp/I6ZojMXjq1rgR76cAwQGOkcbXlcqIhDF0oj6vcEHByMLNALQVlolRDTvzZrXcnRrG9lPExBwTlE" +
            b"HdAQCQqdTkWCkH2V2/kKZrW8K+aVkTPK+0yhrkyz54AcEdbX1buu7fdQNO0muSMMbj5o9jx3xiDUhfq2nnyytHnd48FMUEa/" +
            b"qrBS0y+9CjZPp8JrvmqzjrUgrt5c+VWbwuUD6S9o3FT4bHa+7fMDiD5i0xMlgkQ8lx08kC7FbDQAnbPFTJpmlUn4t45RsxAU" +
            b"cuecXS6OM3R2cVyac/bLxb25s/OR5etyHjlcXVks0UrpImNmC/868cEdkL0LF6UxU9LYR+7CVbMz/b8A+GQSDen2PwAAAP//" +
            b"AwBQSwMEFAAGAAgAAAAhAK3IcC17BQAALBEAABEAAAB3b3JkL3NldHRpbmdzLnhtbLRYbW/bNhD+PmD/wfDnuda7bK9pYb01" +
            b"LZJ1qDMM2Ddaom0ilChQVBy32H/fkRItu2GLOEPyIaLuuXt4PB6PJ799/1jS0QPmDWHV1dh+Y41HuMpZQart1fivu2wyG48a" +
            b"gaoCUVbhq/EBN+P373795e1+0WAhQK0ZAUXVLMr8arwTol5Mp02+wyVq3rAaVwBuGC+RgFe+nZaI37f1JGdljQRZE0rEYepY" +
            b"VjDuadjVuOXVoqeYlCTnrGEbIU0WbLMhOe4f2oI/Z97OJGF5W+JKqBmnHFPwgVXNjtSNZitfygbgTpM8/GwRDyXVenvbesZy" +
            b"94wXR4vnuCcNas5y3DSwQSXVDpJqmNh7QnSc+w3M3S9RUYG5banRqef+ZQTOE4Igx4+Xccx6jilYnvKQ4jKe4MhDhsDawcuc" +
            b"OSEo2osoHFf7IR/S/ISrKUSxu4xO79FU2iKBdqg5ZmTHuKGXMXonjF2CUZbfn3Liy4LmHwkP5bCHzVO3DFndQTdkzRHvakaf" +
            b"0mW++LitGEdrCu5Aao8gO0fKO/kfNlk+1BA/KrmMbT/YUDmA0L+DkvaVsXK0X9SY53CuoR5a1ngqAThNbLMSSADjoqkxpapA" +
            b"5hQjcGC/2HJUQmnTEmVT4A1qqbhD65VgNSg9IFhn6PSUu0O9w5UqQP9AadW45/i9OUd7mOQDJ8U14+QrqwSiqxrlINTKtt2T" +
            b"FaSpKToMislgnUJ5P2gLp9PPd4ijXGDeE8ZgxBnVWgX7g4kYajSHEtJbqIotRy2944goV7CC2gZn6Q06sFacqK666wEoK1TC" +
            b"vpyV/FtWYBm3lpPnJ5A06Jbdh8g8EYP1wrLxncyHlThQnMHqVuQrXlbFp7YRBBhV3P+HBz9zAHYVZv4MGXx3qHGGkWghjq80" +
            b"mdqqjJL6lnDO+MeqgMx9tcnIZoM5TEDgJNxCchPO9irO1xgV0EW80ryQYX+DMhQQF3Ivv4+YEKy8Hk7Qy+dVB2h6mt/QCxWN" +
            b"HnxhTBxVrSDwHW/WeSrRAbG8MFqmRiQLXb9P2HPEdp1ZFpsR1w1cIzK3vchsE3u2ri3niGO7szAxIoEbhUY2Jw781Mjmen7m" +
            b"9bv1HRKEWWa2ieSFaUI8z5v5RhsvCoPYGFEvDtM0MiG+Fc5940p/vHNBFlhzoweh5TiJcedCiEESmpCZ46QzY3RmkZ05SzPi" +
            b"ZNAAm5DEcV2jzdz2Z7ZxpXPY07gv8+fI0vId1+j10g/mydyIzKR7P0BS15g7yxhOgzF7l4nlJcZYR27gpMZ5Ij+M50bfotTx" +
            b"Q2MeJMsgtYxIatvzmdGD1AmXlnHnUi+0I+P+pMvQ8oxeZ4GbLo022Ty0EmMmZqnvZmpPpx0EVahcyO+KP7keyatsVHYWMSrX" +
            b"nKDRrfzymEqNNb+PSKXxNYb2CZ8iq3atwcmkA5oSUZpBUdWACk6pOooEb9SY3iK+HXh7DW6UQtfz6cgluyjMP3DW1h2656ju" +
            b"riitYnteb0kqcUNKLW/a9UpbVdDwnUBtVXx+4CpOQ3j2CwElX131N2jokGoxib50wc4pX8lrAd+iuu5ul/XWvhpTst0JW14I" +
            b"At4K+EBVL+ut02OOwpwOUy8olysD7X4wyBwtO9FztcwdZJ6WeYPM1zJ/kAVaFkgZ9IyYQ+t5DxedHkr5hlHK9ri4HvAnoi4I" +
            b"zQ7VOOk6U0gv1gn6VrUZPSzwI/S9uCACvvtrUpToUbbBjkrlXpuqVu9MV2JSuT5nkF8h/dU+PTNWKf6dL7Jjzgmk4+pQrode" +
            b"9LfOcUoaaAtqaFsF4xr7XWG2tyhY/hFOEoyUPPDDZTYLupNp+0fY7+BvaRAn8BdPYqhiE2i53QmUZ2uy9MLECqAWJbbzb38Q" +
            b"9c8c7/4DAAD//wMAUEsDBBQABgAIAAAAIQDnZRLExwwAADB7AAAPAAAAd29yZC9zdHlsZXMueG1svJ1Nc9s4EobvW7X/gaXT" +
            b"7sGRv51JjWfKcZK1a23HM3I2Z4iELExAQguSlr2/fgGQlEA3QbFBxBdbItUPQbzdDTQ/f/39OeXRE5U5E9n55ODd/iSiWSwS" +
            b"lj2eT749fNl7P4nygmQJ4SKj55MXmk9+/+3vf/t1/SEvXjjNIwXI8g9pfD5ZFsXqw3Sax0uakvydWNFMrVwImZJCfZWP05TI" +
            b"H+VqLxbpihRszjgrXqaH+/unkxojh1DEYsFi+knEZUqzwthPJeWKKLJ8yVZ5Q1sPoa2FTFZSxDTP1U6nvOKlhGUbzMExAKUs" +
            b"liIXi+Kd2pm6RQalzA/2zaeUbwEnOMAhAJzG9BnHeF8zpsrS5rAExzndcFhicfwaYwGSEoU4PGraof9pc4uVJ0WyxOEajaba" +
            b"lhRkSfJlm7jgOOKxRawcjIv4h82kuE472QBfUq1hGn+4fsyEJHOuSMorI+VYkQHrv0of/c98pM9mue6W+sOC6w+q135ToZuI" +
            b"+BNdkJIXuf4q72X9tf5m/n0RWZFH6w8kjxl7UO1VG02Z2v7VRZaziVpDSV5c5Ix0rlzqD51r4rywFn9kCZtM9Rbz/6mVT0R1" +
            b"++Fhs+RSt6C1jJPssVlGs71vM7sl1qK54p5PiNybXWjDab1j1X9rd1evv+l/a5aI9aXqACl4s7H9avukLMRsRVQC+uxcc9da" +
            b"M62x1f/NxqZAB5XCVEKbVXlVraWLG+VBNJkVaoWGVQu/Xd9LJqTKneeTX36pF85oyq5YktDM+mG2ZAn9vqTZt5wm2+V/fDHu" +
            b"WS+IRZmpz0dnp8Y3eJ58fo7pSmdTtTYjWqk7bcD1r0u23bgx/28DO6j16bJfUqKHlOjgNcI0H4U41Ba5tbfdzPLVvptfoTZ0" +
            b"9FYbOn6rDZ281YZO32pDZ2+1ofdvtSGD+ZkbYlmiRgfze7gZQN3FcUQjmuMINjTHEUtojiNU0BxHJKA5DkdHcxx+jOY43BTB" +
            b"KUTs8kLL2Y8c3t7P3T1G+HF3Dwl+3N0jgB93d8L34+7O737c3encj7s7e/txdydrPLeaakXXKsyyYnSULYQoMlHQqKDP42kk" +
            b"UyxTZ4fh6UGPyiA7GQBTZbZ6IB5Ni4n5vttDTJD6j+eFLgcjsYgW7LGUNB/dcJo9US5WNCJJongBgZIWpXT0iI9PS7qgkmYx" +
            b"DenY4aCcZTTKynQewDdX5DEYi2ZJ4O5riEGSwsahVT291EHCAjh1SmIpxjdNkGD54Ybl4/tKQ6KPJec0EOsujIsZ1vjawGDG" +
            b"lwYGM74yMJjxhYGlWaguqmmBeqqmBeqwmhao3yr/DNVvNS1Qv9W0QP1W08b32wMruEnx9qzjYPixu0su9JmR0e2YsceMqAnA" +
            b"+OGmPmYa3RNJHiVZLSN9rLoba+8zdjsfRfISPYQY0zakUPN64yL6ADXLyvEd2qKFCq4NL1B4bXiBAmzDGx9it2qarCdoV2Hq" +
            b"mVk5LzqD1pAGBe2M8LKa0I6PNlKM97BtAHxhMg8WBt3YAB58p6ezWs4QmW/byvEN27LGh9XrrBS0eTUyQCv1adQwafjqZUWl" +
            b"Kst+jCZ9EZyLNU3CEWeFFJWv2SF/aCQZFPKf09WS5MzUSi3E8KG+uaYiuiWr0Tt0zwnLwuj2eS8ljEfhZhBXD7c30YNY6TJT" +
            b"d0wY4EdRFCINxqyPBP7jO53/M0wDL1QRnL0E2tuLQIeHDOySBRhkKpJIApHUNJNlLMgYanj/pi9zQWQShnYvaXWVSUEDEWck" +
            b"XVWTjgCxpfLiWuWfALMhw/sPkUwfFwoVVA9BYNZhw7yc/0Xj8anuTkRBjgx9LQtz/NFMdY11ONz4aUILN36KYNRUw4P23wA7" +
            b"28KN39kWLtTOXnKS58x5CtWbF2p3G17o/R1f/NU8wYVclDxcBzbAYD3YAIN1oeBlmuUh99jwAu6w4YXe34AuY3gBDskZ3r8k" +
            b"S4KJYWChlDCwUDIYWCgNDCyoAOOv0LFg4y/TsWDjr9WpYIGmABYslJ8FHf4DneWxYKH8zMBC+ZmBhfIzAwvlZ0efIrpYqElw" +
            b"uCHGQobyOQsZbqDJCpquhCTyJRDyM6ePJMAB0op2L8VC398isuoi7gBIfYyaB5xsV7hQIn+n82BN06yQ7QpwRJRwLkSgY2vb" +
            b"AcdYtq9d22Vm7u8Y3YR7TmK6FDyh0rFPbltVL+t7LurD9OB036DDnjfscVlEs+XmaL+NOa3v7uixbAr2ltnuDXb1+Wlzl0uX" +
            b"2S1NWJk2DYU3U5weDTc2Ht0yPt5tvJ1JtCxPBlrCbZ7uttzOkluWZwMt4TbfD7Q0cdqy7IuHT0T+6HSEsz7/2dR4Duc76/Oi" +
            b"jXHnZvscaWPZ5YJnfV7UCpXoIo712QKozrCYcdsPCx63PSaK3BRMOLkpg+PKjegLsD/pE9MjOyZpmu1trp4Aed9Mogdlzj9K" +
            b"UR23b51wGn5T17WaOGU5jTo5R8NPXLWyjLsfB6cbN2Jw3nEjBicgN2JQJnKao1KSmzI4N7kRg5OUG4HOVnBEwGUraI/LVtDe" +
            b"J1tBik+2GjELcCMGTwfcCHSgQgQ6UEfMFNwIVKACc69AhRR0oEIEOlAhAh2ocAKGC1RojwtUaO8TqJDiE6iQgg5UiEAHKkSg" +
            b"AxUi0IEKEehA9ZzbO829AhVS0IEKEehAhQh0oJr54ohAhfa4QIX2PoEKKT6BCinoQIUIdKBCBDpQIQIdqBCBDlSIQAUqMPcK" +
            b"VEhBBypEoAMVItCBWt1q6B+o0B4XqNDeJ1AhxSdQIQUdqBCBDlSIQAcqRKADFSLQgQoRqEAF5l6BCinoQIUIdKBCBDpQzcnC" +
            b"EYEK7XGBCu19AhVSfAIVUtCBChHoQIUIdKBCBDpQIQIdqBCBClRg7hWokIIOVIhABypE9PlnfYrSdZn9Af6op/OK/eGnrupG" +
            b"/Wnfym2jjoajmla5WcPvRfgoxI+o88bDI1NvDIOwOWfCHKJ2nFa3ueaSCNSJz6+X/Xf42PSRD12q74Uw50wB/HioJTimctzn" +
            b"8rYlKPKO+zzdtgSzzuO+7GtbgmHwuC/pmrhsLkpRwxEw7kszlvGBw7wvW1vmsIv7crRlCHu4LzNbhrCD+/KxZXgS6eT82vpk" +
            b"YD+dbq4vBYQ+d7QIZ25Cn1tCrZp0DANjqGhuwlD13IShMroJKD2dGLywbhRaYTfKT2oYZlip/QPVTcBKDQleUgOMv9QQ5S01" +
            b"RPlJDRMjVmpIwErtn5zdBC+pAcZfaojylhqi/KSGQxlWakjASg0JWKlHDshOjL/UEOUtNUT5SQ0nd1ipIQErNSRgpYYEL6kB" +
            b"xl9qiPKWGqL8pAZVMlpqSMBKDQlYqSHBS2qA8Zcaorylhqg+qc1RlJbUKIUtc9wkzDLEDciWIS45W4Ye1ZJl7VktWQTPaglq" +
            b"1WiOq5Zs0dyEoeq5CUNldBNQejoxeGHdKLTCbpSf1LhqqUtq/0B1E7BS46olp9S4aqlXaly11Cs1rlpyS42rlrqkxlVLXVL7" +
            b"J2c3wUtqXLXUKzWuWuqVGlctuaXGVUtdUuOqpS6pcdVSl9QjB2Qnxl9qXLXUKzWuWnJLjauWuqTGVUtdUuOqpS6pcdWSU2pc" +
            b"tdQrNa5a6pUaVy25pcZVS11S46qlLqlx1VKX1LhqySk1rlrqlRpXLfVKjauWbpUJC/AIqFlKZBGFe17cFcmXBRn/cMJvmaS5" +
            b"4E80icLu6g1qL6fr1uuvNNu8YFD9vlB9pp+Abt2ulFRPgK2B5ofXyeY1VdpYtySq38JVLzYNrk/Xms+dbzrT1wqUklEZ3dG1" +
            b"pm/fLfZqhXnDGVga5+1FVTdZLy1bFXv3D/UuN68kM3uwY583e/lQlFwcgL3cvmPLbHJOVOd+1aKAPtj6frO2jm67c+o3oeXV" +
            b"zbXqh3P9vDHVqLM6HbEsUUs5XSgZzPRX6jy48Yy/4gaug47KaqmoHvx089R+rVrzijSnJheSER7dPrQFsZfWatiLtBSb72bz" +
            b"21fMHXW8Yq5aNkqWQ6cs9fZ8ZGkHjEupth6O3m5i7Y17+7C+aKD1Qj+zbHdvx0vV3XH9JDlH4Ov2UyXL44okUgANHA+MdvR6" +
            b"7cDbvNUtgrvFhR54elqrBiaqMkJfsqoGL6df1I6xq4mqQXNeSaw+XBsHWdfv7auamjyTCqXWX1LOb0n1a7Fy/1S7WLX2YN88" +
            b"O+TV+nn1GEynvckTbsC03Zjqa7+LVC/GqC/kcXT6jKZczQpIR4eb68rG9vUAd4jLXHWMGeA6XIJTx/BVzWP6M0WTzXY6hJ04" +
            b"fq5zdK1FuAZc7eEY3Zn6UsiVSKh+WwnMFduHvlctxuTrOnMMmGMEybC+I5VKg2rhQiREOz6MCDN73t4eHqAfBrZwV4Bs29Qd" +
            b"Iz+pzc2n/Lf/AwAA//8DAFBLAwQUAAYACAAAACEAMicIcswBAACqBQAAFAAAAHdvcmQvd2ViU2V0dGluZ3MueG1snJTRbtsg" +
            b"FIbvJ+0dLO4b7DTNUqtJpaqqVGlXW/cAGHCMChwLSJzs6Xdw7MRddlF2Y34O/J8Oh2MeHg9GZ3vpvAK7JsUsJ5m0HISy2zX5" +
            b"9fZysyKZD8wKpsHKNTlKTx43X788dGUnq58yBNzpM6RYXxq+Jk0IbUmp5400zM+glRYXa3CGBZy6LTXMve/aGw6mZUFVSqtw" +
            b"pPM8X5IB4z5DgbpWXD4D3xlpQ++nTmokgvWNav1I6z5D68CJ1gGX3uN5jD7xDFP2jCkWVyCjuAMPdZjhYYaMehTai7xXRl8A" +
            b"d2mA+RVgyeUhjbEaGBSdU44SaZzlmaPEhPN/yUwAYpeEmN+OecQh2icsL4Jo0nDjHdHoZYE1zDcfibVOIy4mxFODaeDvU6ZM" +
            b"K9rdGXg08Q4NL1+3FhyrNJKwKzNsrKwHxy/eTxx6KQ99PJZlELWOAqu2wf9XqL0fxqwrY0cU9/lytShuv933GyoQx+d+cc+w" +
            b"DAWhMYq/73dZhzGan6M/1Lb5R/gN2uvgE4QA5q84JvIkXFTh4rH47BCc+N9xXxQt43LQHDTga8F2AU4IPckszVl9yCjN66Yn" +
            b"T7HSy6FPchx9LyYv7OYPAAAA//8DAFBLAwQUAAYACAAAACEAre5BO2MCAAC3CAAAEgAAAHdvcmQvZm9udFRhYmxlLnhtbLyT" +
            b"zXLaMBCA753pO3h8D5aNIcAEMm0aZnpoDhn6AEKWsSb68UgCw9t3Jf/EHUKLOcQHW961Pkvfrh4ej4IHB6oNU3IZxiMUBlQS" +
            b"lTG5W4a/N+u7WRgYi2WGuZJ0GZ6oCR9XX788VItcSWsCmC/NQpBlWFhbLqLIkIIKbEaqpBKSudICW3jVu0hg/bYv74gSJbZs" +
            b"yzizpyhBaBo2GH0NReU5I/SHIntBpfXzI005EJU0BStNS6uuoVVKZ6VWhBoDexa85gnMZIeJ0zOQYEQro3I7gs00K/IomB4j" +
            b"PxL8HTAZBkjOAFNCj8MYs4YRwcw+h2XDONOOw7Ie57bF9ADZfhAiGbfrcA83vccymc2KYbi2RpGbiy0usCn+JuZ8GDHtEesG" +
            b"44q89Zl0mLRJBzwJV0NBFj93Umm85UCCrgygsQIPdneoj3v4IT36uNPSDHLuBmBt1ZzcoFpILAD0hDnbauYTJZbK0BhyBwzb" +
            b"B01rNEFOV4JSNHb3MHIfkgJrQx2k/hDV4RwLxk9t1FTMmDpRMkuKNn7AmrlN1CnDdpDYmy1ahs8pQsnzeh3WkRhWB8cxSe+/" +
            b"N5HE/ctf8yYy7iLIRYjn+Ne45hDP6b6Bf0a1gTMTGyaoCV5oFbwqgeUFIwmagokJ+HBmxoOMaM8dZASdGYHI/WzyKUae1F4z" +
            b"qp2TCzbuwcDcW3E20kE2hMqo/khHzo40u95FOv4MF9+gRDz4tfEiMLcvEG0X7HMf7zy+9WRcrAkWcFzxhXq4rqy703XpsPN6" +
            b"W3eiab8iqT+vXcRVJHn3/++KzP9XkWZgVn8AAAD//wMAUEsDBBQABgAIAAAAIQBjtxyTgwEAAN4CAAARAAgBZG9jUHJvcHMv" +
            b"Y29yZS54bWwgogQBKKAAAQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACMkl9PgzAUxd9N/A6k76wF" +
            b"3NSG1cz9iZoRl4xF41vTXmcjFNLWzX17gQ2m0wefSO8595fTU+KbzzzzNmCsKvQQBT2CPNCikEqvh2iVzvwr5FnHteRZoWGI" +
            b"dmDRDTs/i0VJRWFgYYoSjFNgvYqkLRXlEL05V1KMrXiDnNte5dCV+FqYnLvqaNa45OKdrwGHhAxwDo5L7jiugX7ZEdEBKUWH" +
            b"LD9M1gCkwJBBDtpZHPQCfPQ6MLn9c6FRvjlz5XYl/Gltxc79aVVn3G63vW3UWKv8AX5O5svmqr7SdVcCEIuloE65DNhKN18Z" +
            b"425Ui8IAd4VhTzP/dpSO7xq5HdbtZty6pHqIVwXydsfGo+R+PvIeRuPHZOpNpl41WDwuY/zbWm8b2Kj6TdlF4+iOLXlhlHYg" +
            b"WUjCvk9CPwzS4JJG15SQl47ZmuJDq/t8IL2qDbrvrlWeovEknaGaN/BJ5JN+GlzT/mDPO9k/AvND6n8QgygNCSWHhKcA1oT+" +
            b"+UeyLwAAAP//AwBQSwMEFAAGAAgAAAAhAM3S3zz6AQAA+QMAABAACAFkb2NQcm9wcy9hcHAueG1sIKIEASigAAEAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAnFPNbhMxEL4j8Q6rvTfehKaEyHFVUqFWAhopm/ZsvLOJhde27EnU" +
            b"8E48RV+M8S5ZNpQTPn3zzXj8zY/59XNjsgOEqJ1d5ONRkWdglau03S7yTfnpYpZnEaWtpHEWFvkRYn4t3r7hq+A8BNQQM0ph" +
            b"4yLfIfo5Y1HtoJFxRG5LntqFRiKZYctcXWsFt07tG7DIJkVxxeAZwVZQXfg+Yd5lnB/wf5NWTiV98bE8esoneAmNNxJBfE03" +
            b"DWc9wUuH0pS6ATGefSBHb/KV3EIUl5x1gD+5UEUxezfjrIN8uZNBKqT2iWkxmXI2IPiN90YridRZ8UWr4KKrMXto5WYpAWfD" +
            b"EE4lrEHtg8ajKDgbmvyztqRgPH3PWQdJXJDbIP2Onp4lib3J10oaWFL9opYmAmd/CH4HMs12JXWSeMD5ARS6kEX9g6Y7ybNv" +
            b"MkLq2iI/yKClxbwL64wWGx8xiPLlJ+6N46xnWjgMHGJ9KcZtAIHzwNZoVRA+11dqNBAfaqoO/yF3PJTbaujEdnI2FtP16pXC" +
            b"01t/ZV+6xkt7FPflzf1qk33UVioaTNqWkyvN4Xvc+NLdpt353d5zcrAUTxp3ay8VpBkVZ+sxcPE1sVDRvPt59QS/o9qCSQ/Q" +
            b"XbuF6hTz2pEW7rH7yWJ8NSrotBt24mhJ+i8mfgEAAP//AwBQSwMEFAAGAAgAAAAhAAuJNPiJAQAAWQMAABMACAFkb2NQcm9w" +
            b"cy9jdXN0b20ueG1sIKIEASigAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA" +
            b"AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAxJO/btswEMb3An2H" +
            b"A6d2oERJVWy5koJY/rMkgZEqHrIEgkTZBExSIE9ujKIPlKUPkScrE9tNMmRpCwTgQnyH3338eJee3skNbLmxQquMBB4jwFWt" +
            b"G6FWGbkuZ3RIwGKlmmqjFc/Ijltymn/8kC6M7rhBwS04hLIZWSN2I9+39ZrLynpOVk5ptZEVuqtZ+bptRc0nuu4lV+iHjJ34" +
            b"dW9RS9r9wZE9b7TFv0U2un50Z5flrnO8PD3Ad9BKFE1GfkziYjKJWUzDaVLQgAVjmkTJgLIhY+E4LGbJ2fQnge6xOCSgKume" +
            b"XhheIW8cb4ujVmw4CsnzkIUxZQENBiVjo6dzk/ovK1L/2P8fnUSvnGizd7Lpvls0+cyFAjcXF7fFFSzKJwcH5b/1/3Lsf15Z" +
            b"/FZt3zOL+OjF/XTT1/x1GPPFOczX2qKtjegQEi+OvOgrSDfYreAN9NYNOIiS3+HDLxh4gRfBw72bHkZDFgz3CsyN7ju4XMKn" +
            b"M0ekhzX5/Fa4/vNO5L8BAAD//wMAUEsBAi0AFAAGAAgAAAAhAGkRHdRvAQAAzwUAABMAAAAAAAAAAAAAAAAAAAAAAFtDb250" +
            b"ZW50X1R5cGVzXS54bWxQSwECLQAUAAYACAAAACEAmVV+Bf4AAADhAgAACwAAAAAAAAAAAAAAAACoAwAAX3JlbHMvLnJlbHNQ" +
            b"SwECLQAUAAYACAAAACEAAiQK4udqAAAFeAoAEQAAAAAAAAAAAAAAAADXBgAAd29yZC9kb2N1bWVudC54bWxQSwECLQAUAAYA" +
            b"CAAAACEAATOLbAgBAAC1AwAAHAAAAAAAAAAAAAAAAADtcQAAd29yZC9fcmVscy9kb2N1bWVudC54bWwucmVsc1BLAQItAAoA" +
            b"AAAAAAAAIQAxSjS0JA4AACQOAAAVAAAAAAAAAAAAAAAAADd0AAB3b3JkL21lZGlhL2ltYWdlMS5wbmdQSwECLQAUAAYACAAA" +
            b"ACEAlrWt4vEFAABQGwAAFQAAAAAAAAAAAAAAAACOggAAd29yZC90aGVtZS90aGVtZTEueG1sUEsBAi0AFAAGAAgAAAAhAK3I" +
            b"cC17BQAALBEAABEAAAAAAAAAAAAAAAAAsogAAHdvcmQvc2V0dGluZ3MueG1sUEsBAi0AFAAGAAgAAAAhAOdlEsTHDAAAMHsA" +
            b"AA8AAAAAAAAAAAAAAAAAXI4AAHdvcmQvc3R5bGVzLnhtbFBLAQItABQABgAIAAAAIQAyJwhyzAEAAKoFAAAUAAAAAAAAAAAA" +
            b"AAAAAFCbAAB3b3JkL3dlYlNldHRpbmdzLnhtbFBLAQItABQABgAIAAAAIQCt7kE7YwIAALcIAAASAAAAAAAAAAAAAAAAAE6d" +
            b"AAB3b3JkL2ZvbnRUYWJsZS54bWxQSwECLQAUAAYACAAAACEAY7cck4MBAADeAgAAEQAAAAAAAAAAAAAAAADhnwAAZG9jUHJv" +
            b"cHMvY29yZS54bWxQSwECLQAUAAYACAAAACEAzdLfPPoBAAD5AwAAEAAAAAAAAAAAAAAAAACbogAAZG9jUHJvcHMvYXBwLnht" +
            b"bFBLAQItABQABgAIAAAAIQALiTT4iQEAAFkDAAATAAAAAAAAAAAAAAAAAMulAABkb2NQcm9wcy9jdXN0b20ueG1sUEsFBgAA" +
            b"AAANAA0ARQMAAI2oAAAAAA==" +
            b""
        )
    ),
}

# ── Session state defaults ────────────────────────────────────────────────────
for k, v in {
    "results": None,
}.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ═════════════════════════════════════════════════════════════════════════════
# HELPERS
# ═════════════════════════════════════════════════════════════════════════════
def parse_val(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    v = str(v).strip().replace(" ", "")
    if "." in v and "," in v:
        v = v.replace(".", "").replace(",", ".")
    elif "," in v:
        v = v.replace(",", ".")
    try: return float(v)
    except: return 0.0

def fmt_brl(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def status_icon(s: str) -> str:
    return {"OK": "✅", "PDF_AUSENTE": "❌", "DIVERGENCIA": "⚠️",
            "PDF_EXTRA": "ℹ️"}.get(s, "•")

# ═════════════════════════════════════════════════════════════════════════════
# PDF EXTRACTION
# ═════════════════════════════════════════════════════════════════════════════
def extract_pdf_data(pdf_bytes: bytes, filename: str) -> dict:
    """Extract NF number (from filename), emission date, and total from a DANFE."""
    base  = os.path.splitext(filename)[0]
    nf_num = int(base[25:34]) if len(base) >= 34 else None
    date_str = total = None

    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            text = (pdf.pages[0].extract_text() or "") if pdf.pages else ""

        # Regex patterns
        dm = re.search(r"00\.395\.988/0012-98\s*(\d{2}/\d{2}/\d{4})", text)
        if dm: date_str = dm.group(1)

        tm = re.search(r"Valor\s*L[íi]quido[:\s]*([\d.,]+)", text)
        if tm: total = parse_val(tm.group(1))


    except Exception as e:
        st.warning(f"⚠️ Erro ao ler {filename}: {e}")

    return {"nf_num": nf_num, "date": date_str, "total": total, "filename": filename}

# ═════════════════════════════════════════════════════════════════════════════
# EXCEL PARSING
# ═════════════════════════════════════════════════════════════════════════════
def parse_excel(file_bytes: bytes) -> dict[str, list]:
    """Return { cnpj_code: [ {nf_num, sit, date, total}, ... ] }"""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
    out = {}
    for sheet_name in wb.sheetnames:
        m = re.search(r"\((\d{2}-\d{2})\)", sheet_name)
        if not m: continue
        cnpj = m.group(1)
        ws   = wb[sheet_name]
        hdrs = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
        idx  = {h: i for i, h in enumerate(hdrs) if h}
        rows = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row): continue
            nf     = row[idx.get("Número da NF-e", 0)]
            sit    = row[idx.get("Situação", 22)]
            dr     = row[idx.get("Data e Hora da Emissão", 24)]
            total  = row[idx.get("Total da NF-e", 66)]
            nat_op = row[idx.get("Natureza da Operação", -1)] if "Natureza da Operação" in idx else ""
            if nf is None: continue
            if isinstance(dr, datetime):
                date_str = dr.strftime("%d/%m/%Y")
            elif dr:
                m2 = re.match(r"(\d{2}/\d{2}/\d{4})", str(dr))
                date_str = m2.group(1) if m2 else str(dr)[:10]
            else:
                date_str = ""
            sit_str = str(sit or "")
            nat_op_str = str(nat_op or "")
            if sit_str.strip().lower() == "autorizado" and not re.search(r'\b(vendas?|vend|vnd|vda|vd)\b', nat_op_str.lower()):
                sit_str = "Ignorada (Não é Venda)"

            rows.append({
                "nf_num":  int(nf),
                "sit":     sit_str,
                "date":    date_str,
                "total":   parse_val(total),
                "nat_op":  nat_op_str,
            })
        out[cnpj] = rows
    return out

# ═════════════════════════════════════════════════════════════════════════════
# DOCX MANIPULATION
# ═════════════════════════════════════════════════════════════════════════════
def _set_tc_text(tc_elem, text: str):
    para = tc_elem.find(f"{{{W_NS}}}p")
    if para is None: return
    runs = para.findall(f"{{{W_NS}}}r")
    if not runs:
        r = etree.SubElement(para, f"{{{W_NS}}}r")
        t = etree.SubElement(r, f"{{{W_NS}}}t")
        t.text = text
        return
    t_elem = runs[0].find(f"{{{W_NS}}}t")
    if t_elem is None:
        t_elem = etree.SubElement(runs[0], f"{{{W_NS}}}t")
    t_elem.text = text
    for r in runs[1:]: para.remove(r)


def fill_template(template_bytes: bytes, nf_rows: list) -> bytes:
    """Replace data rows in a CR template with nf_rows. Returns DOCX bytes."""
    doc   = Document(io.BytesIO(template_bytes))
    table = doc.tables[0]
    tbl   = table._tbl
    rows  = table.rows

    # Locate header row
    header_idx = next(
        (i for i, r in enumerate(rows)
         if "NÚMERO DA NOTA FISCAL" in " ".join(c.text for c in r.cells)),
        None
    )
    if header_idx is None:
        raise ValueError("Cabeçalho 'NÚMERO DA NOTA FISCAL' não encontrado")

    # Locate PRAÇA DE PAGAMENTO row (search from bottom)
    praca_idx = next(
        (i for i in range(len(rows)-1, -1, -1)
         if any("PRAÇA DE PAGAMENTO" in c.text for c in rows[i].cells)),
        None
    )
    if praca_idx is None:
        raise ValueError("Linha 'PRAÇA DE PAGAMENTO' não encontrada")

    # Walk back past empty separator rows
    footer_start = praca_idx
    while footer_start > header_idx + 1:
        if not any(c.text.strip() for c in rows[footer_start - 1].cells):
            footer_start -= 1
        else:
            break

    # Clone first data row (before deletion)
    tmpl_tr = copy.deepcopy(rows[header_idx + 1]._tr)

    # Delete existing data rows
    for row in list(rows)[header_idx + 1: footer_start]:
        tbl.remove(row._tr)

    # Insert new rows in reverse so final order is correct
    header_tr = table.rows[header_idx]._tr
    for i, nf in reversed(list(enumerate(nf_rows))):
        new_tr = copy.deepcopy(tmpl_tr)
        tcs    = new_tr.findall(f"{{{W_NS}}}tc")
        if len(tcs) >= 5:
            _set_tc_text(tcs[1], str(i + 1))
            _set_tc_text(tcs[2], str(nf["nf_num"]))
            _set_tc_text(tcs[3], nf["date"])
            _set_tc_text(tcs[4], fmt_brl(nf["total"]))
        header_tr.addnext(new_tr)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

# ═════════════════════════════════════════════════════════════════════════════
# MAIN PROCESSING PIPELINE
# ═════════════════════════════════════════════════════════════════════════════
def run_pipeline(excel_bytes, zips_dict):
    results     = []
    output_docs = {}
    grand_total = 0.0
    all_discrepancies = []

    prog  = st.progress(0, text="Iniciando…")
    steps = []  # for log display

    def log(msg): steps.append(msg); st.write(msg)

    # ── 1. Parse Excel ──────────────────────────────────────────────────────
    prog.progress(5, "📊 Lendo Excel…")
    log("📊 Lendo relatório Excel…")
    ex_data = parse_excel(excel_bytes)
    for c, rows in ex_data.items():
        auth = sum(1 for r in rows if r["sit"] == "Autorizado")
        log(f"  → CNPJ {c}: {len(rows)} NFs no Excel, {auth} autorizadas")

    # ── 2. Process ZIPs ─────────────────────────────────────────────────────
    all_pdfs = {}  # { cnpj: { nf_num: data } }
    n_zips   = len(zips_dict)

    for zi, (cnpj, zip_bytes) in enumerate(zips_dict.items()):
        prog.progress(10 + int(zi / n_zips * 50), f"📦 Processando ZIP CNPJ {cnpj}…")
        log(f"📦 ZIP CNPJ {cnpj}")
        z = zipfile.ZipFile(io.BytesIO(zip_bytes))
        pdf_names = [n for n in z.namelist() if n.lower().endswith(".pdf")]
        log(f"  → {len(pdf_names)} PDFs encontrados")
        all_pdfs[cnpj] = {}
        for pi, pdf_name in enumerate(pdf_names):
            prog.progress(
                10 + int((zi + pi / len(pdf_names)) / n_zips * 50),
                f"CNPJ {cnpj}: PDF {pi+1}/{len(pdf_names)}"
            )
            d = extract_pdf_data(z.read(pdf_name), os.path.basename(pdf_name))
            if d["nf_num"]:
                all_pdfs[cnpj][d["nf_num"]] = d
        log(f"  → {len(all_pdfs[cnpj])} PDFs processados com sucesso")

    # ── 3. Validate ─────────────────────────────────────────────────────────
    prog.progress(65, "🔍 Validando notas fiscais…")
    log("🔍 Validando…")

    for cnpj, ex_rows in ex_data.items():
        authorized = [r for r in ex_rows if r["sit"] == "Autorizado"]
        inut       = [r for r in ex_rows if r["sit"] != "Autorizado"]
        pdf_map    = all_pdfs.get(cnpj, {})
        cr = {"cnpj": cnpj, "rows": [], "ok": 0, "issues": 0,
              "total_brl": 0.0, "total_auth": len(authorized)}

        for exr in authorized:
            nf  = exr["nf_num"]
            pdf = pdf_map.get(nf)
            if pdf is None:
                cr["rows"].append({**exr, "status": "PDF_AUSENTE",
                                   "obs": "PDF não encontrado no ZIP"})
                cr["issues"] += 1
                all_discrepancies.append({
                    "cnpj": cnpj, "nf": nf, "tipo": "PDF_AUSENTE",
                    "detalhe": "PDF não encontrado no ZIP"
                })
                continue
            errs = []
            if pdf["date"] and exr["date"] and pdf["date"] != exr["date"]:
                errs.append(f"Data: Excel={exr['date']} PDF={pdf['date']}")
            if pdf["total"] is not None and abs(pdf["total"] - exr["total"]) > 0.05:
                errs.append(f"Valor: Excel=R${fmt_brl(exr['total'])} PDF=R${fmt_brl(pdf['total'])}")
            if errs:
                cr["rows"].append({**exr, "status": "DIVERGENCIA",
                                   "obs": " | ".join(errs)})
                cr["issues"] += 1
                all_discrepancies.append({
                    "cnpj": cnpj, "nf": nf, "tipo": "DIVERGENCIA",
                    "detalhe": " | ".join(errs)
                })
            else:
                cr["rows"].append({**exr, "status": "OK", "obs": "✔ Validado"})
                cr["ok"] += 1
            cr["total_brl"] += exr["total"]
            grand_total     += exr["total"]

        # Extra PDFs not in authorized list
        auth_set = {r["nf_num"] for r in authorized}
        for nf_num, pdf in pdf_map.items():
            if nf_num not in auth_set:
                cr["rows"].append({
                    "nf_num": nf_num, "date": pdf["date"] or "—",
                    "total": pdf["total"] or 0, "sit": "—",
                    "status": "PDF_EXTRA",
                    "obs": "PDF no ZIP mas NF não Autorizada no Excel"
                })

        # Inutilized rows (informational)
        for r in inut:
            obs_text = f"Natureza: {r.get('nat_op', 'N/A')}" if "Não é Venda" in str(r.get("sit", "")) else "Não incluída no CR"
            cr["rows"].append({**r, "status": f"ℹ️ {r['sit']}", "obs": obs_text})

        flag = "✅" if cr["issues"] == 0 else "⚠️"
        log(f"  {flag} CNPJ {cnpj}: {cr['ok']}/{len(authorized)} OK | {cr['issues']} alertas")
        results.append(cr)

    # ── 4. Fill templates ───────────────────────────────────────────────────
    prog.progress(75, "📝 Preenchendo templates Word…")
    log("📝 Gerando Certificados de Recebimento…")

    for cr in results:
        cnpj = cr["cnpj"]
        tmpl_entry = _TEMPLATES.get(cnpj)
        if not tmpl_entry:
            log(f"  ⚠️ CNPJ {cnpj}: template não disponível (CNPJs suportados: {list(_TEMPLATES)})")
            continue
        name_tpl, tmpl_bytes = tmpl_entry
        pdf_map = all_pdfs.get(cnpj, {})
        # Build CR rows using PDF data (source of truth); Excel only decides which NFs are authorized
        auth_sorted = []
        for exr in sorted(
            [r for r in ex_data[cnpj] if r["sit"] == "Autorizado"],
            key=lambda r: r["nf_num"]
        ):
            nf_num = exr["nf_num"]
            pdf    = pdf_map.get(nf_num)
            if pdf:
                auth_sorted.append({
                    "nf_num": nf_num,
                    "date":   pdf["date"]  or exr["date"],   # fallback to Excel if PDF missing field
                    "total":  pdf["total"] if pdf["total"] is not None else exr["total"],
                })
            else:
                # PDF absent — include with Excel data so the CR still lists the NF
                auth_sorted.append({
                    "nf_num": nf_num,
                    "date":   exr["date"],
                    "total":  exr["total"],
                })
        try:
            first_date  = auth_sorted[0]["date"] if auth_sorted else ""
            mm   = first_date[3:5] or "XX"
            yyyy = first_date[6:10] or "XXXX"
            filename = name_tpl.replace("{mm}", mm).replace("{yyyy}", yyyy)
            output_docs[cnpj] = {
                "bytes":    fill_template(tmpl_bytes, auth_sorted),
                "filename": filename,
                "count":    len(auth_sorted),
            }
            log(f"  ✅ CR CNPJ {cnpj}: {len(auth_sorted)} NFs → {filename}")
        except Exception as e:
            log(f"  ❌ Erro CNPJ {cnpj}: {e}")

    prog.progress(100, "✅ Concluído!")
    log(f"🎉 Concluído: {sum(r['ok'] for r in results)} NFs OK | Total R$ {fmt_brl(grand_total)}")

    return {
        "results":       results,
        "output_docs":   output_docs,
        "grand_total":   grand_total,
        "discrepancies": all_discrepancies,
    }


# ═════════════════════════════════════════════════════════════════════════════
# REPORT GENERATION
# ═════════════════════════════════════════════════════════════════════════════
def build_excel_report(results: list) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    HDR  = PatternFill("solid", fgColor="1F4E79")
    OK   = PatternFill("solid", fgColor="C6EFCE")
    WARN = PatternFill("solid", fgColor="FFEB9C")
    ERR  = PatternFill("solid", fgColor="FFC7CE")
    GRAY = PatternFill("solid", fgColor="D9D9D9")
    bd   = Border(*(Side(style="thin"),)*4)

    def hcell(ws, r, c, v):
        cell = ws.cell(r, c, v)
        cell.fill = HDR; cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = bd; return cell

    # Summary sheet
    ws = wb.create_sheet("Resumo")
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:E1")
    ws["A1"] = f"Validação de Notas Fiscais – {datetime.now().strftime('%d/%m/%Y %H:%M')}"
    ws["A1"].fill = HDR; ws["A1"].font = Font(bold=True, color="FFFFFF", size=13)
    ws["A1"].alignment = Alignment(horizontal="center"); ws.row_dimensions[1].height = 26
    for ci, h in enumerate(["CNPJ","NFs Autorizadas","NFs OK","Alertas","Total (R$)"], 1):
        hcell(ws, 3, ci, h)
    gt = 0.0
    for ri, r in enumerate(results, 4):
        fill = OK if r["issues"] == 0 else WARN
        for ci, v in enumerate([f"CNPJ {r['cnpj']}", r["total_auth"], r["ok"],
                                  r["issues"], fmt_brl(r["total_brl"])], 1):
            c = ws.cell(ri, ci, v); c.fill = fill; c.border = bd
            c.alignment = Alignment(horizontal="center" if ci != 1 else "left")
        gt += r["total_brl"]
    for ci, v in enumerate(["TOTAL GERAL","","","",fmt_brl(gt)], 1):
        c = ws.cell(len(results)+4, ci, v); c.fill = GRAY
        c.font = Font(bold=True); c.border = bd
    for ci, w in zip("ABCDE", [16,18,10,10,20]):
        ws.column_dimensions[ci].width = w

    # Per-CNPJ sheets
    for r in results:
        ws2 = wb.create_sheet(f"CNPJ {r['cnpj']}")
        ws2.sheet_view.showGridLines = False
        for ci, h in enumerate(["Nº NF","Data","Valor Excel (R$)","Status","Observação"], 1):
            hcell(ws2, 1, ci, h)
        for ri2, row in enumerate(r["rows"], 2):
            fill = OK if row["status"] == "OK" else \
                   ERR if row["status"] == "PDF_AUSENTE" else \
                   WARN if row["status"] in ("DIVERGENCIA","PDF_EXTRA") else \
                   PatternFill("solid", fgColor="F2F2F2")
            for ci, v in enumerate([row["nf_num"], row["date"],
                                     fmt_brl(row["total"]), row["status"], row["obs"]], 1):
                c = ws2.cell(ri2, ci, v); c.fill = fill; c.border = bd
                c.font = Font(color="808080" if row["status"].startswith("ℹ️") else "000000",
                              size=9 if row["status"].startswith("ℹ️") else 10)
        for ci, w in zip("ABCDE", [10,14,20,14,50]):
            ws2.column_dimensions[ci].width = w

    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()

# ═════════════════════════════════════════════════════════════════════════════
# STREAMLIT UI
# ═════════════════════════════════════════════════════════════════════════════

# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚙️ Configurações")
    st.divider()

    st.markdown("### ℹ️ Sobre")
    st.caption(
        "Sistema CR v2 – Itaipu Binacional\n"
        "Valida notas fiscais (PDFs) contra o relatório Excel "
        "e preenche automaticamente os Certificados de Recebimento."
    )

# ── Main header ───────────────────────────────────────────────────────────────
st.markdown("# 📋 Sistema CR – Certificados de Recebimento")
st.markdown("**Itaipu Binacional** · Validação automatizada · Preenchimento de CR")
st.divider()

# ── If results exist, show them; otherwise show upload form ───────────────────
if st.session_state.results:
    data        = st.session_state.results
    results     = data["results"]
    output_docs = data["output_docs"]
    grand_total = data["grand_total"]
    # ── Top metrics ───────────────────────────────────────────────────────────
    total_ok     = sum(r["ok"]     for r in results)
    total_issues = sum(r["issues"] for r in results)
    total_auth   = sum(r["total_auth"] for r in results)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("NFs Autorizadas", total_auth)
    c2.metric("NFs Validadas ✅", total_ok,
              delta=f"{round(total_ok/total_auth*100,1)}% OK" if total_auth else "0%")
    c3.metric("Alertas", total_issues,
              delta="Sem alertas" if total_issues == 0 else f"{total_issues} para revisar",
              delta_color="normal" if total_issues == 0 else "inverse")
    c4.metric("Total (R$)", f"R$ {fmt_brl(grand_total)}")

    st.divider()

    # ── Tabs ──────────────────────────────────────────────────────────────────
    tab_val, tab_dl = st.tabs(["📊 Validação", "⬇️ Downloads"])

    # ── Tab: Validação ────────────────────────────────────────────────────────
    with tab_val:
        for cr in results:
            auth_rows = [r for r in cr["rows"] if not str(r["status"]).startswith("ℹ️")]
            issues_rows = [r for r in auth_rows if r["status"] != "OK"]
            icon = "✅" if cr["issues"] == 0 else "⚠️"
            with st.expander(
                f"{icon} CNPJ {cr['cnpj']} — {cr['ok']}/{cr['total_auth']} OK "
                f"| Total R$ {fmt_brl(cr['total_brl'])}",
                expanded=(cr["issues"] > 0),
            ):
                import pandas as pd
                df = pd.DataFrame([
                    {
                        "Nº NF":   r["nf_num"],
                        "Data":    r["date"],
                        "Valor (R$)": fmt_brl(r["total"]),
                        "Status":  r["status"],
                        "Observação": r["obs"],
                    }
                    for r in auth_rows
                ])
                if not df.empty:
                    st.dataframe(
                        df,
                        column_config={
                            "Status": st.column_config.TextColumn(width="small"),
                            "Valor (R$)": st.column_config.TextColumn(width="medium"),
                        },
                        use_container_width=True,
                        hide_index=True,
                    )
                if issues_rows:
                    st.warning(f"**{len(issues_rows)} nota(s) com divergência ou ausência de PDF**")

    # ── Tab: Downloads ────────────────────────────────────────────────────────
    with tab_dl:
        st.markdown("### Certificados de Recebimento")
        for cnpj, doc_data in output_docs.items():
            col1, col2 = st.columns([3, 1])
            with col1:
                st.markdown(f"**📝 {doc_data['filename']}**  \n"
                            f"CNPJ {cnpj} · {doc_data['count']} NFs")
            with col2:
                st.download_button(
                    label="⬇️ Baixar",
                    data=doc_data["bytes"],
                    file_name=doc_data["filename"],
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key=f"dl_cr_{cnpj}",
                )
            st.divider()

        st.markdown("### Relatório de Validação")
        rpt_bytes = build_excel_report(results)
        st.download_button(
            label="⬇️ Baixar Relatório Excel",
            data=rpt_bytes,
            file_name=f"Relatorio_Validacao_{datetime.now().strftime('%m_%Y')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="dl_report",
        )

        # Download all as ZIP
        st.markdown("### Tudo de uma vez")
        all_zip_buf = io.BytesIO()
        with zipfile.ZipFile(all_zip_buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for cnpj, doc_data in output_docs.items():
                zout.writestr(doc_data["filename"], doc_data["bytes"])
            zout.writestr(f"Relatorio_Validacao_{datetime.now().strftime('%m_%Y')}.xlsx", rpt_bytes)
        st.download_button(
            label="📦 Baixar Todos (ZIP)",
            data=all_zip_buf.getvalue(),
            file_name=f"CR_Resultados_{datetime.now().strftime('%m_%Y')}.zip",
            mime="application/zip",
            key="dl_all",
        )

    st.divider()
    if st.button("🔄 Processar Novo Lote", type="secondary"):
        st.session_state.results = None
        st.rerun()

# ── Upload form (shown when no results) ──────────────────────────────────────
else:
    col_up, col_tip = st.columns([3, 1])

    with col_up:
        # Excel
        st.markdown("### 1️⃣ Relatório Excel")
        excel_file = st.file_uploader(
            "Arquivo Excel com as notas (abas por CNPJ)",
            type=["xlsx", "xls"],
            help="Ex: 'Relatorio de notas Itaipu 02_2026.xlsx' — deve ter abas '(04-37)', '(17-00)', etc."
        )

        # ZIPs
        st.markdown("### 2️⃣ ZIPs com PDFs das Notas")
        zip_files = st.file_uploader(
            "Arquivos ZIP (pode selecionar vários)",
            type=["zip"],
            accept_multiple_files=True,
            help="O CNPJ é detectado automaticamente pelo nome do arquivo (ex: 'CNPJ 04-37.zip')"
        )

        # Show detected ZIPs
        zips_dict = {}
        if zip_files:
            st.markdown("**ZIPs detectados:**")
            for f in zip_files:
                m = re.search(r"(\d{2}-\d{2})", f.name)
                cnpj = m.group(1) if m else f.name.replace(".zip", "")
                zips_dict[cnpj] = f.read()
                supported = "✅" if cnpj in _TEMPLATES else "⚠️ CNPJ sem template"
                st.markdown(f"- 📦 CNPJ **{cnpj}** ← `{f.name}` {supported}")

        # Process button
        st.divider()
        ready = excel_file and zips_dict
        if not ready:
            missing = []
            if not excel_file: missing.append("Excel")
            if not zips_dict:  missing.append("ZIPs")
            st.info(f"⏳ Aguardando: {', '.join(missing)}")

        if st.button(
            "⚡ Validar e Gerar Certificados de Recebimento",
            type="primary",
            disabled=not ready,
            use_container_width=True,
        ):
            with st.container():
                result = run_pipeline(
                    excel_bytes=excel_file.read(),
                    zips_dict=zips_dict,
                )
            st.session_state.results = result
            st.rerun()

    with col_tip:
        st.markdown("### 💡 Como usar")
        st.markdown("""
**1. Excel**
Relatório de notas com abas por CNPJ contendo `(04-37)`, `(17-00)` etc.

**2. ZIPs**
Cada ZIP com os PDFs das notas de um CNPJ.
Nome sugerido: `CNPJ 04-37.zip`

**Validação verifica:**
- ✅ Número da NF
- ✅ Data de emissão
- ✅ Valor total
        """)
