# -*- coding: utf-8 -*-
"""图谱添加小工具 —— 桌面窗口界面（tkinter）。

六个页签：
    图谱加标题 / 书签转目录 / 书签 & 链接 / 纸张与页码（A4·Letter + 连续页码）/ 清理与统计 / 文档规范化
所有处理都在本机完成，不联网。
"""

import base64
import os
import queue
import sys
import tempfile
import threading
import traceback

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, simpledialog, ttk

import core

APP_TITLE = "图谱添加小工具"
APP_VERSION = "v1.2"

BG = "#eef2f8"
CARD = "#ffffff"
ACCENT = "#1f6feb"
TEXT = "#1b2430"
MUTED = "#5b6b80"
OK_COLOR = "#137333"
ERR_COLOR = "#c5221f"

# 圆角复选框图标（PNG，base64；未选 / 已选 / 未选禁用 / 已选禁用）
_CHECK_PNG = {
    "off":
    "iVBORw0KGgoAAAANSUhEUgAAABMAAAAPCAYAAAAGRPQsAAABiElEQVR42uWUvU9UQRTFz5mZ3SfhQ8GNBSEYGxokNhv9B+xobE20obOUikY2S7HQGSo6ChStKCUmRknsFrcgURsIJGLExCwuH0tg3TdzKF4Woj60wcpfcoubTH43OZN7CQCVSiXz/PXqhPe4Z4x6IRn8ChlC4JY1eHr39sB4Pp9vSiJJnTxZXFyNXq0sL/T39Q7nB/uQ6+6EBJCnnlZfre3j3cfP2Pzy9eW1Gz13vpfLzWKxKACJ8GFpbvLx3Bvt7B/+kBT0Z8Ju/agx/eytRkvzjwCgUFhyraEu9mHk5tDVcLHjgjtsBFpLCL9DAN6LXe2Ru3W9P6ytb9yXVCLpT2QZ565cvtQOCTCWIAkiHWMTb667gxlnc1MzL7oA1FrZmSQT/ZTR35CUPgznyP8kI4kzMk2FZ/yWacbxt+2dg0BCwQuSEFJKEoIXAKhaq4dm7KtjD4b3EneyUsZZM7v8/pPZrR/FbZFR1hFRSmUd0RYZ7R004vKHTZO1mSckfaGwZP/JbvI8r8Yxq3MCszOsbAcAAAAASUVORK5CYII=",
    "on":
    "iVBORw0KGgoAAAANSUhEUgAAABMAAAAPCAYAAAAGRPQsAAACTklEQVR42q2UPWiTURSGn3O/L1/SpGn6ExWkuFQLioOiONTBxUGISBcHiz+gxUUEFVtwUevioCK4KEVdDA4VJ3+ws4hUdOkk/oEVpNhU0zTpT777fcchTRNt6uQ7neGc977vufe9ArDj5NvIdKLrioo5TOCvBzWsgIQ4ke+iYbaj9Pniu+GdPqiA6HLHxtMa9U3usWnqyOhCHtWARhDAOA54Kez8zxde+Kv3U/smnyG0SmjKZuqy05TOhPM5X9VqQyKBQGF2ztdgfrrsJtL7ytI6yJCEXMKp9hmQ4+FCPgTcythKIhtAc1TY1eWJb9XVxWKIyBEOqsMQy1aMwFpVa0BWMi3ZKy0q1/qaeXq+lb1bo1Io+cYVTW9Iz7RULKosKaspCLVWA7gOTBeVCwfiZLZFmZwJ+ZoL8CJCo32Y6nDZgmNAtVJ7LuQKyqGeKAOZBMUF5ejtGca/WeJe7eA/yKo7ScWF5wOtPDyVIu7BZD6kpzvCjb4kqnAmO8ubL5b2ZiEIG154RZkCEQfWpRx2d0e429/Clk6X4RNJElHh6pMSI2OLpJOCtawKowqeU1HSezPPVCFkz2aP0cE2OtsdRsYWuP5sjjVJwQb8EwYq/pMxYXzC0n+vQHFRScWF1x99zmWLJGPScEd/w1X4YcRN28CXjqTIy/c+x+4U2L/d49boHMGS8rC2J0VcVWxuIpcq1EfKgN43sVaDYH2r2pYQXn0oczZbJDerNEXqiVQVrIk1G1Qf8EiC+gQ0zKaR2rtTrU+Dg8RSBKtkU/7nr/Eb8xcf6el4OTwAAAAASUVORK5CYII=",
    "off_d":
    "iVBORw0KGgoAAAANSUhEUgAAABMAAAAPCAYAAAAGRPQsAAABNUlEQVR42u2UrU5DURCEZ/fcc6ughhRSgavE9S0wPAAY3gNCEPAWGEDica0m1xVVRUpS0ZLw09Bwz7lnB1UgJC0hgWCYZNTOfqtmBQCKovBuqXkIynayqkkzBQTvIkTVnGZDI8/4PNxvt9uRpIgIZynp91l7CLcXa6uNTa8JmROA+MwCBKgSEZJiNB5d1n25dd5qxQOAb8Cr3s3xYPzCyTSEMtJeIjnPZaRNpqEc3icW14M9AOh0OtnsZgbIbu7Mcl/LYmWiirkyg+TeZ3kVLZntkDwCkGZzFZGGUyiBhSAAUAWMJk6horrSGzwuiwhJCgB8sf49/cP+GkZylAwmAM0Wh80AFWUyGM3uNtbrTx8rpQBPQlINMVY+U6oq5tlnyhBjFZJTp3oqIqnb7bpf6ab85Nd4BQdy6Rdtomv9AAAAAElFTkSuQmCC",
    "on_d":
    "iVBORw0KGgoAAAANSUhEUgAAABMAAAAPCAYAAAAGRPQsAAACR0lEQVR42q3Uv09TURQH8O+59773oH0tULAIogmiiWhwAU3YTHQwYXGByd3/wNGA/4ULi466Ehe1A5ogDAQVjFFCjUAohJa29P267x4HaNNIGxbPcpebT84595xLAPBiZcXKVlPPSeBxrPUgMwv8E0RkpFI7bMyrgnv87MnERMTMRETcuLOw8MOpOeGbdFfPVLVShjEx2oWUEgk3hcrR0dtEYD1aWroezc2CcQqKYzuYTXdnpsqlYhTHmttBzEAQhFwpFcNM74WHnhM+nZsj8yGXk43MXr/7uiel6tM6IiKi1hDDUhJuwsbhUc10dibg+94vPtwYnZ6eNvVSBYBsHGvRDiICdGwwPjqI+3dGMNCXIs8PhCDqSwzcSBMRMzPVsbPA6SmIEIQxxq71YyjbBS+IUK2FkJLALRrSwIzhBhIzQwiCH2oMD/bg1tV+aG2wuJpHseJDCoFWzVX15tqWxL3xYQRhjI9reXi+Rn8miYmblwAAn9f/4KBUg2PJllk1ZcYQROh0LGQzSUyOXUF3qgOTty9DSYEvP/eQ3y2hw1Yw3PbBTzAhBLwgwvuVTfihxsVeFw/ujiDRYWNrp4hvm3twzoEaGDNDKYlSxcOntd/QsYFtSewXj7G8sQ1LSfA5UL1nhfqcOZaiwmEVi6t5DGXT2NjaBxggQQ2MAJZKsdbRQW33e7l5pQQzzydTaUEgHRvDtqVQKFaxvL6NINSQTRAzMwPaddNCEL2cmZmJc80b0Go3T8aXzpQmhETSTaFSbr2b9D9/jb/1wj7WT4KURAAAAABJRU5ErkJggg==",
}

# 左导航图标（28x28 PNG，base64；彩色线性图标，透明底）
_NAV_PNG = {
    "chart": "iVBORw0KGgoAAAANSUhEUgAAABwAAAAcCAYAAAByDd+UAAAEdUlEQVR4nN1VXWgcVRT+7p2f3exsutlk1zSWltikP5EWbIsPrY1Jq1R9MC+SqigKPkRCobEUoVFwsoLGKAoRLTQiKpRWkz4YRFC0NIsaQSqGQgppmya1Stom3U1202ZmZ+YeuZu0JptsE7Eg9rzOnPPd7zvfOQe404Mt/gsx1PQoS6oWr/UARvi/MGSSXumzfYbwUs8TCYsROSCWk+MBXGXE9ZBG1pGRozvGsqrkYarmhas5oSC+w3XtiUa9ePU7wkoALI+y5IL7I3CS56oANGZbEIf7zwBrawXikqZ3wkv/0UvCKSQSDJSrCoExLsi1bAb25ezcpUlqEgfAgR6ZCcRY9qVbGkgLlmFBmSZHwH7tyP5HMEm9mQsIxJjIS2oG7PaGObfmLIbTjb678exKLbDiAfIsBSLDgMUnQmMOV+FwF5pwSBPgIHA/uGedHG6PDoCIgU2baBqwnhR0Ma+86fIjpBpfqAVGSIq6lJAFbA+YtADDBwR0wJMiEuBNXc941uSLFz8o/fQGBssyI6CmBcpQcvSU4i+q8qxkN2MYy7YymyqYCuKyjoDi3QBTmMenhN/drPdV1BUdrz6WfPSnH+1tv5UqV0IcYplQAk8IN5NiTL3nQnt4AiQdN0N3VeN4GJpzESARDEcjp2Msk4/RbOcEAFx7t6QXAX0rLPd3YPQA24ej8lt506UzUINr4E6tz0prEr8pHNMlPGVfn0pNBKXbthw6qZlmpy6ZDrdtfOjCG5urCRzt7e2+T0zTL/s71Lr+cxQu3zo6vqw/4RSXIbTxSKJt3bdDb99/33UqcDgEcSKx8BzOzJgiSNrZ/cys1zfEujJjrZUvlBiZj23HQqJt9Z7ipqaD8r9Ea8WecBhPXkvbw9EAtiVtXj41bh0Kl2i7wumRXTv9PzjHrZ1suW+SLzr4ZIKzWFdm9M2KukKDf5Se8iwieOGQ+uHVtyqDqsLiPg3v2ZawbYeeCe4fTAE4dcJE9Sax9tWgwh9PeuFKhVHI8XS6JWBV4GeNxSCutK55MFiAw5yD2y49xRgfyVhed3FQaRufdNM+Q9WvTjgvRZrP95JZowJxwWJypZ2JAYjdtXdDv6GJUMb5G3Ce+RVGyjfnHktYbSXrDB875td54UTKbYo2D3ZHDpz9JZESD0/Zor8oohcm015npPl8uwRjsbgrH2kCnDqhEMAKYKm5q2kOIGfELdKtr+9trhBKsDtQqEQTKff1yCvn3z/ZsEWjznql7LXB/oFUZrvriroxP56ThdESvzkqMTlnuyHnTVpi3irMkZRJq4oq/3ffF0SNlZdGqKPswLApHbkfLW68v4fVm/X6ptjT44D4CqbgNSaUeEsPYGZ3JzDSwVDWQDjdNQNGc0DnzCHX7D+vU0G6b8X2g2W+gSDbZ7+cz1S587hQrNp7eYBrxtrZc7jgpklcE4cd+Eaj6tgyuVtkWxapnfMWARIwuObfPX/TLLBLdcMIybsuaHEWeYPy7tJ/fy3mBc9/Lf7Le5h78W9LiFtf/Dsx/gISYTW5TftC7QAAAABJRU5ErkJggg==",
    "bookmark": "iVBORw0KGgoAAAANSUhEUgAAABwAAAAcCAYAAAByDd+UAAADS0lEQVR4nO1VPWwURxT+3uze3trHnX0mRlEoIhEsAYdoiESD5HSgFIjmjjZRCiqqSEGhYG9REsVCqVBEw5+oiLeKKChjqJAsCqTYUiw5SqTEwjiczz5ze/v3XjS7xj/4zomTNET+pNmdffPmffPmm30D/N9BrxvEgQJGVVfvykOhGhK8kRmK4yhyXV6+evCToq1OLnaEFSjLVCC2yeRH8qx8cfbzDXNlp4TmendCB2cWPoX+XLUU+TBI0rAiBOrLw1+KnwHICB2HqpWKOjI11ZN0ulIhr1plkA60hfAVjBZW/Dg69nHMbx00JYkgUYcx+a2ChA1QugLAddnbaXroRkikIGIawyPI7T9uShyAgxVOlKkgMMBMesWfXr1bKBdLhzudeMnKAwg2xMgDYQDYtjkQkZp2z59pA0IASffTqMWJOpDwZdai9ppczsSEod+FvH2nUByczFlqhig3Q/aGRrkZbdfjCIM72n983FM9tnQtU6Rn5lVbRWVhIWMmPGq3W8eSOEaCpMvChdvtlk7skf7yVve/N2EP1M6dS//DKxdq1wDo9rfgebVke0J9MLr0hZmISC59M76/v9j/ftLxG7GIUoZac+KEySRiw+4bioJ40r1wdk5E0nk9CAUwrXWytJ/Fq2caxlYON4b27jvdWl6EUqmsm8CcoFgqY37ulwcAPvS8VMOkCyEDygQ3f4Psq7AYFrgxK0TalTG9qiET3Wq8mM9Fga/XojYVSUk15igKATJuadPUVFVeqzSjJrkP4+bYe7cHCtZHzdZKWDpyylL5Ipaefs+23af8wP+p/NnPh/AvYG6xEIQl4cFSn9V8ev8LTsLf+wf2XgeHuuyw4zjKdV3WGhYK+RNhFDZYESHeHFWxiJWzhsJIHm+voYCUbajlZuiWLz+va0NzbHixuIfu+SFbLuoAXGgNy8Nvn24tN7fRcBDzc7/+hYaEPc1G9GX54mz9B2fU/OCdFaLzT7578dUBZRjq0o+omUeBUAQ3FxsLFHTaWpZuBYTjOBKGurlRwy344+uRw+v3YqaxjCNN4fnYgRG5/a6N//IC1hABEW2+eqQKg7z1y9dxRKW7W08f2Ip6NlbXdZ64i8Nq4CyzHY/tYhe7wD/Fn9rAhrfQXScnAAAAAElFTkSuQmCC",
    "link": "iVBORw0KGgoAAAANSUhEUgAAABwAAAAcCAYAAAByDd+UAAADZUlEQVR4nO1VP2gbVxj/vu90Op9OOkkOSjGBDg1tCYZAunRphqQZOpTS6RYrXroUgoeuJUS+obTQOhBIh4S04PPFpCewIVuWFgId2qmLKEkoHTqFc0gkn3y2pPe+8p5lYzmKLTke81vu3b1339/f73sAb3DMwAN3mRHm5w2YnmZoNBgASK89Txx3IAC1Gh1p70gZKoO+L2FhwS6eOjUDzB8DQAmInkC3u9qsVn/T2SOqrF/TYW3bWeHu3XcNw/gFbPscZrPbe8zASQK8tfVjs1qdg/l5BN9XTkd2TMMCmLp/P4e93go4zjlutRIRxz/LtTVfPHv2K0gJVC5fccPwa12FKKKjZ1irZcD3e8Uw/AILhTsySZrE/NmLavXhzhE3DBfItr+SGxuJJHonmZlZG6e8NPCmGKjqI+UnaFkShIi0sxs3LIiirDJsS3mN0zSmfL5gCPGR/k8xeUTQwNs29RXKeo/oX5311JSSQhfqdXo6O9tmKWPVVwI4CVGknJE+F+n1gcgMCUAi4hOQ8iIwXwLf/3aXTJ4n8ouLZ9A0T/P6OqOUv/c1KV5i+Eg9VBF6nigtLZ0Hy3rIUjJ3u9cl0XdJkjSLjjPNiD+RbX/ASfIYEL+HTEZJpgxEj0eRzMuy6DstLi7epMnJK9zpALfbMSCuAcD76DjE7TYwc0q5nI35vJbLqJLBoUHUamqksbu8fBUNYw4tq4KmCTJJADqdRwDwNlqWzb3eBgtxDxH/Y4DzZJoXVQDi+fOrrcuXv9kJ/jCHA3CC4KSZzX7ImcwJTtMGIp7FXO4Wb25uoJSfHqdkYBjr3CColx88YDcIbusPeyTzVhA4xTB8Wlpd5WIQfD7Mxn6WDkKVQ0VYrxM0GurWEJCmk7pn+yUTRVoybhDEZJoVZp7UNhqNgSoePpZUObb7INUTFRul5L5keuB5Hd3zHclkMqe53UYyjEd7h8loGe5F/0cEWOYk+RJN84K7tPTDrmTC8Cwg3kHHmeBm8+8Xafpnv39yLNKMLBnm99B1DU5TiUJc0GQawtLxLlLPk2qSNGdn50SrdY273RgLhQqVSmdwYsKAzc2/YGvrknbWn0z7TYyX4SskA0QlIcQ/6ysrf0C9Lg4bb0fDqwY184FVe60MdyVTqSDEsWKzHOf2fwM4DvwP/KfbGX74Vp0AAAAASUVORK5CYII=",
    "page": "iVBORw0KGgoAAAANSUhEUgAAABwAAAAcCAYAAAByDd+UAAAEaElEQVR4nK1WS2hcVRj+/nPuY246Jo2QRpRYtQElKlErVtBoLLioG+kibdFCQVBxV1RqaRaTWYiuqoJuChLtSpOFoCtBpaltVTAiCKlWsYRI8xjN1M7jzn2c88u5E01uk7kZSz+4DOcx5/vf/0/IAIMJbYBA3M69DDAVCizQJszd9oXLwJsvcJcfZN/xXPDRE/Q32gSll5zY5ugIOt0cxkF4QmkI4o1JmcCSoAn4JiI8//pJXBoDqAjSrQhTZis8Dmn8YTt4I9+BvUrBMWTcwhLmTGnYWzzsIYUTiS8L2RpaqdUwNKZMsGBAayhBOLDVxdmGhgwFVOquhHBtcFDBjnqAcwTcabaLRaOd8efGgZQmXEVonhSE8ivv03KWxC8/zR1d3ZAMRNm6ZRAa8YiAMAD/cLoxEISuBR34URSQbbtsfoVwqcMTnac/i/DXoq2J0u75f4QCou4D/YPRQ5ZtHfdcIFYuQG7zHC60Bjq3Anc/3Pj5iwlbOTnIliybETKDHQdYXqLZKApOxtq9LYwj45M1wUOstdCNmjgnJF5j6LaS39pwl8GWBSzPW4s7H7MPZT3wZC9ve3QPRsNYqGsnXIMfz1buIZXvDWI/psSzTShlkeuCz3yK6tJ8kot0XXwohHe8qxPQ2ks9yRpwPeCuXY3zf3ycu34+jONwvFSyXMXaB2mCqSEC0DHgdTg3BjUxQxJHTPJhhJukSyBsY8akuZ3Ox0wflhashQeG7OeyJB4Z5FsG78MxFSHCJK33o2kCSTHIImxqCS8HZ2IikVr29CS6reAUSqVhcWC/CIfuhfOrpXFFRvlbD5d2AzGAHIR0Y3/xwvRikWprK09m0GgN3reP1MgIYzIlPRMK0AMvLeTfssvvamkh1o0+z9nypTmNkwxheDf1X+w7vHRo7m36+l9N2+55aTNBmj/XbHGE8t1PIW7Elib8Wa7q0nJV66CuOazGJN3bhaYPthcu5jBmSjTTpmnRSvlET+YhhA0dKlB/r8TeBztEEDPGp3z4IRH8soYQd9Dl/HYQ/WK0vFbCBERQIBJKQ72428Ozj+SSevPRtw3UAg0phWA2O6v51IZJmZZMmCeOX/lmVtamV5rgsoHiJ1X8NBejETHiVKyuFouWhMbYyaF5EsTDpk82+3Dzm0jnlxRAqcKo+AxHXl1wjEibEBLDBicNIUnkmUSjNRhrrrVRsSkgLAHkcwRLrjEgM4OSCeU/nrQPTyUCmN52QQgMK4UPRw9y3bw7enBVUv4N5D3D/FVY6TsvK/A0OGchPjZRQadHqAdmEIKGdB2ooAxY80mnGQOnCaeMz5lGgbFqA4OujV1pg6Rxv5/HgqNQ9/KWQwLTlzQUA3mXYBvJVcBQ/OrsO92Xk7JHpDao8M2qYGZNOYsdZtZAsP5WbIF6NehMLnS/u6E2JEn2SAqYmEgxMVu5WPtXPp977+bvUSgIFIstJ7m2J+62cNVA3WKmMRFopu/2elwREDvnp9fdnS7/rlFMF/R/ACc2AVGioaNxAAAAAElFTkSuQmCC",
    "stat": "iVBORw0KGgoAAAANSUhEUgAAABwAAAAcCAYAAAByDd+UAAADLElEQVR4nO1WTYgcRRT+vqqu7umdyc9mJxm8eVg8ZD3JejFoiAHJLSC6R8nJXARFc3Ax0llyNPcQAi6CiTiDIQS8BWb3FMRAkGTjQV3wsARN2E1cZ7p7u6deqJ6dzeyOmMQdFcEPGrreV/W+eu911WvgfwwZHJonEaIxpbCwX4rxxG1iqmEdg/92hFGkMDNja7PvPgtfPkFuR6kVJe/cKMnvJ38+9lm6rlJEqra/564Py2xa7y6/QaMPQ/NVPVb5IJGRoyAEUaR7kz0MCYQKpJ10ZC3L3Vg87QEsb503NEEQFqDu+0g0NTvbExThwblTG+lxmJ97xA1Mt4O2pxMkZR4oUraBen3TBh6HJxN0uyflxUsfjjEMp0Wwhx4oib3x7Z2rZwF0hip4cO6ULiLz/ZNBded72YMWoBR01RybRG3pOvAVu/V7LJ6yhhzLVpM8b6dFWqlgBKwWHAfr9cSCdanrhbm9hYPbd+/Kr1joUTnZt0agIVtq+lcEpzi1qSZvXz9n5gv/fxAFLbct+PHCF0eVMqPGaKT3V78/PfnWNxgSVO8lajYL8ejmlyd2Vscu+4GZ1b6ZNTvK1z767vNXHEeIHppgDxb2hTxZ6yStdtK+v5qYMKCAzzvOnQ1sE95WA8kY3UjE3fJirYhIiiFBDVhki41d/G2CAheQ9HdpS6WKMSEF3c9hnXMLN3Ni/1RwOY51vV7XSvSICQJS6LnHD0sKuZSiqOkp6LIOfCoozz1eyVc6R8FpqLL2H3E6CJRHz3c+909MbOgMpOr9Hz59aZfZfTGL05BaKZKLP47/dOQip1f2fv3OgWf8PRdsmoVUVEIu3qpcOYKXb67g/OsHKuV9F5jmIZRSlrLYis+/huN40O+fkYiaIe25RvNEGJYPJa34l8xfew6GFTdBp1hSHW9ZIL4PE9/Db+OZZwuukgdLFfjLGawfKBPfyVbGU90puFGESzsY3vNGStW43Woef/PQGaflTTQaRZQE3F02KbQwmcmYdjuAaNTQvc5kTTI1ynLC3DVWgSVqOaTgUpupfd6uRK13jhxSy8TSuMME3HK2nta/g8j9ff0Dvh8Cq1Q/F3orrT8AAAAASUVORK5CYII=",
    "doc": "iVBORw0KGgoAAAANSUhEUgAAABwAAAAcCAYAAAByDd+UAAAE/klEQVR4nJ1WTWxUVRQ+597305nptK+UCgRogzaEQMDgwh3BGuPGrR1NECtCwj9FV2JiZp4LMCSGGJCmKAK6qE4XRlmw0IQq4MKdQcYEmhQR0HYsnc5M5+e9d+8x972WlvZ12vot5k3u33fO99177kUIBSEQLAz0fxYzsgaSxGAp6EzzKerFYNZAwqmIW9+jJizfJQBrnqkWxFzwMmexuJT48InMbJRrj45u4kz/kkg8Q9JV0oZGj8gkcNMBUU3HrOZ3MylwAf2hNSWeli8FtD1JGpL4mhnx50C4qg/D6BARiSQjUWnQ4s0Hi2MjRwGRIElK3prQgg+hmjC0PxcHHZ72SiMFkMaz9XphXJoMWVU+EXWF6VqddL2CiCSAwRlEtnEholmEAdAgIgBPJVbfbGUzdlNNf9qOZPMAwIHAgf9D6IN8xTCbBUie7lvPo00Rp1AseZz54mpCEkYaLUs+eHjyli7iOJ/wiyRERCYIKy+vvtaKwH43OUMeNVW73y+lhEjMgOq4dscyyh+5shGUn6GrJ5MMXgAGAyDBtmUoocqRgdTzRWsUG/4+51TKG1ynqjycWlQCaowj/DAhjLKpDlJ4mUCfxAZZM0PybQS8Udxcvnx4yz6ogdYj2TeCf4zmZGbbcuXnB9qwOfqazBXSw7t676r2sAx9E3UdxPHTfesp0rS6MpGXjAWaSklk1DfpUefBHyczumPMdo8AoX8TdqY7+c8l/JZH67aK8fKrAPB8TQ9fWnatzUV+syEaYaapP94XRBJ0MwalUf12ozZx0pvtYSrJwU54P50/cJzVG1vFaEHVrr+Cvnk8RCBNeUiN/5zLj+cs6TkTavMGCUjSzYplAPxWcutKMz1sX3aFD3bb1RUX93eArh0jVxAJeb/OkHuACCGVCvcQAfgvw5tLl09s2V/LwzWHsztmeji4qui1Xei2ykxcQiCp6h+S6Lq3o2cM9H852P0i1EPFGzPvaS+m03xjSwvCwHRHBgbYCKSk0mfo0QwplXeYEOULB3uZoa9Vacti9cTI7p6rkExqkLC9UA8fe2k0UH8iIXwpOp688xpPgTX+jp1rPXLIbyfmKZPpqc+697IoS4CQIKvur9vj2Q/6FVnKFmBPagGLRbrTL8wtlw7sjK6rZlr6dqR4aXkOOQG68dzyK9tWYR2cIlcIKeSExmBnf6JfBOd2+pwu4bLtDDKXuAcRV6FrHqu2f7NPFhAIyxZ7tO4L1HgEdc7R8bofdn1625dyssJMYV5J5+DWLb8gEHjvi8LEj4hRQ6y5/oqbXw+iefB1kNxEjYEoldMju3vOT5L5vs3EvBmSkw/KcioVfFWk6TTL7uq9AVWvC7nGgITntF8kseKawXi9FJXy/Qhoe/1Ko6QMwVzCSb21hriaQPChL0nggdpEV5Pa8O6zaVGpHkTd0IAJCZw8AM6Q5Jt/7vokB5syQYALEZKjjjCqzUGOw4LbW6pjOQMdtge9vXr27Z6zlI+cgigBxjVdlp0Tw29NHQF/s4RiejEi3J4CPjSWvcnrrA2yOnaHiMvgYeUX9BmzEAEFohsxoX2wtRL5/qvhvakuSA1wsDtErXfN3EfUoZFt3Iz0AcBqn2fyHpwDvw+AquZ3sTNGIkPgTgZDS34mth++3SBirSuxlJ9/smmCJ6V37+OmoSmFFiILx1Ifwn7pneVzDYQP9Cv7It8pNobuxvnwH1ysRgVXvqhmAAAAAElFTkSuQmCC",
}

POS_LABELS = [("底部居中", "bottom-center"), ("底部靠右", "bottom-right"), ("底部靠左", "bottom-left"),
              ("顶部居中", "top-center"), ("顶部靠右", "top-right"), ("顶部靠左", "top-left")]

# 左侧导航：图标键 + 模块名（顺序与页签一致）
NAV_ITEMS = [("chart", "图谱加标题"), ("bookmark", "书签转目录"), ("link", "书签 & 链接"),
             ("page", "纸张与页码"), ("stat", "清理与统计"), ("doc", "注册文档规范化")]
NAV_W = 178          # 左导航宽度
NAV_ROW_H = 46       # 导航行高
NAV_LINE = "#e3eaf3"

# 每个模块的页头一句话说明
PAGE_HINTS = [
    "选 PDF 与 TOC.xlsx → 核对页数 → 预览标题落位 → 生成",
    "选 PDF → 调目录样式 → 预览后插到第 N 页或另存",
    "选 PDF → 在对应卡片里点按钮；结果另存，原文件不动",
    "三件事分开做：纸张转换 / 连续页码 / 删除空白页",
    "改名与统计按文件夹批量执行，可先「只预览」",
    "注册文档：选文件夹 + 勾规则 → 点「开始批量处理」",
]


def base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _round_rect_points(x1, y1, x2, y2, r, steps=7):
    """圆角矩形的点列（顺时针），供 Canvas polygon 使用。"""
    import math
    pts = []
    corners = [(x2 - r, y1 + r, -90, 0), (x2 - r, y2 - r, 0, 90),
               (x1 + r, y2 - r, 90, 180), (x1 + r, y1 + r, 180, 270)]
    for cx, cy, a0, a1 in corners:
        for i in range(steps + 1):
            a = math.radians(a0 + (a1 - a0) * i / steps)
            pts.append(cx + r * math.cos(a))
            pts.append(cy + r * math.sin(a))
    return pts


class RoundCard(tk.Frame):
    """圆角分组卡片：白底 + 1px 圆角描边 + 标题压在顶边线上，内容放 .body。"""

    def __init__(self, parent, title="", padding=(6, 4), radius=10, **kw):
        super().__init__(parent, bg=BG, **kw)
        self._pad = padding
        self._r = radius
        self._title = (title or "").strip()
        self._cap = 9          # 标题上半伸出卡片顶边的像素
        self._gap = 9          # 标题下半到内容之间的像素
        self._busy = False
        self._canvas = tk.Canvas(self, bg=BG, highlightthickness=0, bd=0, height=30)
        self._canvas.pack(fill="both", expand=True)
        self.body = tk.Frame(self._canvas, bg=CARD)
        self._win = self._canvas.create_window(0, 0, anchor="nw", window=self.body)
        self._canvas.bind("<Configure>", self._redraw)
        self.body.bind("<Configure>", self._on_body)

    def _on_body(self, _e=None):
        if self._busy:
            return
        self._busy = True
        try:
            bh = self.body.winfo_reqheight()
            h = self._cap + self._gap + self._pad[1] + bh + self._pad[1] + self._r
            c = self._canvas
            if abs(int(c["height"]) - h) > 1:
                c.configure(height=h)
        finally:
            self._busy = False
        self._redraw()

    def _redraw(self, _e=None):
        c = self._canvas
        w, h = c.winfo_width(), int(c.winfo_height())
        if w < 20 or h < 20:
            return
        c.delete("bg")
        top = self._cap
        c.create_polygon(_round_rect_points(1.5, top + 1.5, w - 1.5, h - 1.5, self._r),
                         fill=CARD, outline="#dde6f2", width=1, tags="bg")
        c.coords(self._win, self._r, top + self._gap + self._pad[1])
        c.itemconfigure(self._win, width=max(20, w - 2 * self._r))
        if self._title:
            tid = c.create_text(16, top + 1, text=self._title, anchor="w", fill=ACCENT,
                                font=("Microsoft YaHei UI", 10, "bold"), tags="bg")
            x1, y1, x2, y2 = c.bbox(tid)
            rid = c.create_rectangle(x1 - 5, y1 - 2, x2 + 5, y2 + 2, fill=BG, outline="", tags="bg")
            c.tag_lower(rid, tid)


class RoundCheck(ttk.Checkbutton):
    """圆角复选框：按变量的选中状态切换自绘指示图（未选 / 已选），底盘与文字跟随卡片或状态栏。"""

    def __init__(self, parent, **kw):
        surf = kw.pop("surface", "card")
        self._surf = "B" if surf == "bar" else ""
        self._var = kw.get("variable")
        kw.setdefault("style", "RC%s.TCheckbutton" % self._surf)
        super().__init__(parent, **kw)
        self._sync()
        if self._var is not None:
            self._trace = self._var.trace_add("write", lambda *_: self._sync())

    def _sync(self):
        on = bool(self._var.get()) if self._var is not None else bool(self.instate(["selected"]))
        self.configure(style="RC%s%s.TCheckbutton" % (self._surf, "O" if on else ""))


# ---------------------------------------------------------------- 圆角输入控件
FIELD_BORDER = "#bfcde0"
FIELD_DISABLED_BG = "#f5f7fb"


class RoundInput(tk.Frame):
    """圆角输入外壳：Canvas 画圆角白底 + 1px 描边，内部嵌真实输入控件。

    为什么不用 ttk 的图片换肤：ttk 的 image element 每绘制一个控件都要按控件实际
    面积重新合成一张图（宽 900px 的路径框单个 50–180 ms），全应用 81 个输入控件会
    让首帧多花 5–15 秒；Canvas 的圆角多边形由 GDI 直接画，单个 1–2 ms。
    外层是 Frame，所以 grid / pack / place 用法与原来的 ttk 控件完全一致。
    """

    FONT = None          # 由 App._init_style 填成 (ui_font, 10)
    CHAR_W = 8           # ttk 的 width 是字符数，这里按每字 8px 折算成像素
    HEIGHT = 26

    def __init__(self, master, width=None, height=None, radius=8, textvariable=None,
                 values=None, state="normal", justify="left", **kw):
        tk.Frame.__init__(self, master, bg=CARD, highlightthickness=0, bd=0)
        self._r = radius
        self._h = int(height or self.HEIGHT)
        self._wpx = max(52, int((width or 12) * self.CHAR_W + 22))
        self._cv = tk.Canvas(self, bg=CARD, highlightthickness=0, bd=0,
                             width=self._wpx, height=self._h)
        self._cv.pack(fill="both", expand=True)
        self._paint_border(self._wpx, self._h, FIELD_BORDER)
        self._pad_r = 9
        self._inner = self._make_inner(textvariable, values, state, justify)
        self._inner.bind("<FocusIn>", lambda _e: self._paint_border(None, None, ACCENT))
        self._inner.bind("<FocusOut>", lambda _e: self._paint_border(None, None, FIELD_BORDER))
        # 用 canvas window 嵌入真实控件（而不是 place 子窗口）：这样描边可以画在它上面，
        # 圆角线不会被输入框的白色底遮掉
        self._win = self._cv.create_window(10, 2, anchor="nw", window=self._inner,
                                           width=self._inner_width(self._wpx),
                                           height=max(10, self._h - 4))
        self._cv.bind("<Configure>", self._on_resize)
        self._place_inner(self._wpx, self._h)
        self._after_paint(self._wpx, self._h)

    # 子类实现 -------------------------------------------------------------
    def _make_inner(self, textvariable, values, state, justify):
        raise NotImplementedError

    def _inner_width(self, w):
        return max(10, w - 10 - self._pad_r)

    def _font(self):
        return self.FONT or ("TkDefaultFont", 10)

    # 圆角底与 1px 描边：矩形十字填充 + 四角扇形，描边用四段 arc + 四条直线
    # （polygon smooth=True 在半径小时会把角"斜切"掉，弧线更干净）
    def _paint_border(self, w, h, color):
        cv = self._cv
        if w is None or h is None:
            cv.itemconfigure("fld_arc", outline=color)
            cv.itemconfigure("fld_seg", fill=color)
            return
        cv.delete("fld_fill")
        cv.delete("fld_arc")
        cv.delete("fld_seg")
        x1, y1, x2, y2 = 1.0, 1.0, w - 1.0, h - 1.0
        r = self._r
        d = 2 * r
        white = "#ffffff"
        cv.create_rectangle(x1 + r, y1, x2 - r, y2, fill=white, outline="", tags="fld_fill")
        cv.create_rectangle(x1, y1 + r, x2, y2 - r, fill=white, outline="", tags="fld_fill")
        corners = ((x1, y1, 90), (x2 - d, y1, 0), (x1, y2 - d, 180), (x2 - d, y2 - d, 270))
        for ax, ay, start in corners:
            cv.create_arc(ax, ay, ax + d, ay + d, start=start, extent=90, style="pieslice",
                          fill=white, outline="", tags="fld_fill")
        for ax, ay, start in corners:
            cv.create_arc(ax, ay, ax + d, ay + d, start=start, extent=90, style="arc",
                          outline=color, width=1, tags="fld_arc")
        cv.create_line(x1 + r, y1, x2 - r, y1, fill=color, width=1, tags="fld_seg")
        cv.create_line(x2, y1 + r, x2, y2 - r, fill=color, width=1, tags="fld_seg")
        cv.create_line(x1 + r, y2, x2 - r, y2, fill=color, width=1, tags="fld_seg")
        cv.create_line(x1, y1 + r, x1, y2 - r, fill=color, width=1, tags="fld_seg")

    # 尺寸变化 -------------------------------------------------------------
    def _on_resize(self, e):
        self._paint_border(e.width, e.height, FIELD_BORDER)
        self._place_inner(e.width, e.height)
        self._after_paint(e.width, e.height)

    def _after_paint(self, w, h):
        """子类在这里画叠加在圆角底之上的装饰（数字框/下拉框的箭头）"""

    def _place_inner(self, w, h):
        self._cv.coords(self._win, 10, 2)
        self._cv.itemconfigure(self._win, width=self._inner_width(w), height=max(10, h - 4))
        self._cv.tag_raise(self._win)
        self._cv.tag_raise("fld_arc")
        self._cv.tag_raise("fld_seg")

    # 对外代理：ttk 控件常用的方法转给内部真实控件 -------------------------
    def __getattr__(self, name):
        inner = self.__dict__.get("_inner")
        if inner is not None and not name.startswith("__"):
            try:
                return getattr(inner, name)
            except AttributeError:
                pass
        raise AttributeError("'%s' object has no attribute '%s'" % (type(self).__name__, name))

    def bind(self, sequence=None, func=None, add=None):
        return self._inner.bind(sequence, func, add)

    def unbind(self, sequence, funcid=None):
        return self._inner.unbind(sequence, funcid)

    def configure(self, cnf=None, **kw):
        return self._inner.configure(cnf, **kw)

    config = configure

    def cget(self, key):
        return self._inner.cget(key)

    def focus_set(self):
        return self._inner.focus_set()

    def state(self, *args):
        fn = getattr(self._inner, "state", None)
        if fn is None:
            return None
        return fn(*args)


class RoundEntry(RoundInput):
    """圆角单行输入框"""

    def _make_inner(self, textvariable, values, state, justify):
        e = tk.Entry(self._cv, bd=0, highlightthickness=0, relief="flat", bg="#ffffff",
                     fg=TEXT, insertbackground=TEXT, justify=justify, textvariable=textvariable,
                     font=self._font(), disabledbackground=FIELD_DISABLED_BG,
                     disabledforeground="#9aa6b6", readonlybackground=FIELD_DISABLED_BG,
                     selectbackground="#cfe0ff", selectforeground=TEXT)
        if state and state != "normal":
            e.configure(state=state)
        return e


class RoundSpin(RoundInput):
    """圆角数字框：右侧自绘上下箭头，点击按 increment 步进并夹在 from_ / to 之间"""

    def __init__(self, master, from_=None, to=None, increment=1, **kw):
        self._from = from_
        self._to = to
        self._inc = increment if increment else 1
        RoundInput.__init__(self, master, **kw)

    def _inner_width(self, w):
        return max(10, w - 10 - 20)

    def _make_inner(self, textvariable, values, state, justify):
        e = tk.Entry(self._cv, bd=0, highlightthickness=0, relief="flat", bg="#ffffff",
                     fg=TEXT, insertbackground=TEXT, justify=justify, textvariable=textvariable,
                     font=self._font(), disabledbackground=FIELD_DISABLED_BG,
                     disabledforeground="#9aa6b6", selectbackground="#cfe0ff",
                     selectforeground=TEXT)
        self._cv.tag_bind("spin_up", "<Button-1>", lambda _e: self._step(1))
        self._cv.tag_bind("spin_dn", "<Button-1>", lambda _e: self._step(-1))
        self._cv.tag_bind("spin_up", "<Enter>", lambda _e: self._cv.configure(cursor="hand2"))
        self._cv.tag_bind("spin_up", "<Leave>", lambda _e: self._cv.configure(cursor=""))
        return e

    def _after_paint(self, w, h):
        self._cv.delete("spin_up", "spin_dn")
        cx = w - 13
        my = h / 2.0
        self._cv.create_polygon(cx - 4.2, my - 5.2, cx + 4.2, my - 5.2, cx, my - 0.6,
                                fill="#7b8a9e", outline="", tags="spin_up")
        self._cv.create_polygon(cx - 4.0, my + 5.0, cx + 4.0, my + 5.0, cx, my + 0.6,
                                fill="#7b8a9e", outline="", tags="spin_dn")

    def _step(self, sign):
        if str(self._inner.cget("state")) == "disabled":
            return
        raw = self._inner.get().strip()
        try:
            cur = float(raw)
        except ValueError:
            cur = 0.0
        nxt = cur + sign * self._inc
        if self._from is not None:
            nxt = max(float(self._from), nxt)
        if self._to is not None:
            nxt = min(float(self._to), nxt)
        txt = ("%d" % nxt) if float(nxt).is_integer() and float(self._inc).is_integer() else ("%g" % nxt)
        self._inner.delete(0, "end")
        self._inner.insert(0, txt)


class RoundCombo(RoundInput):
    """圆角下拉框：内部是去掉边框的 ttk.Combobox，右侧自绘箭头，点击箭头弹出列表"""

    def _inner_width(self, w):
        return max(10, w - 10 - 20)

    def _make_inner(self, textvariable, values, state, justify):
        cb = ttk.Combobox(self._cv, textvariable=textvariable, values=values or [],
                          state=state or "normal", style="Flat.TCombobox",
                          font=self._font(), justify=justify)
        self._cv.tag_bind("cb_arrow", "<Button-1>", lambda _e: self._popup())
        self._cv.tag_bind("cb_arrow", "<Enter>", lambda _e: self._cv.configure(cursor="hand2"))
        self._cv.tag_bind("cb_arrow", "<Leave>", lambda _e: self._cv.configure(cursor=""))
        return cb

    def _after_paint(self, w, h):
        self._cv.delete("cb_arrow")
        cx = w - 13
        my = h / 2.0 - 1
        self._cv.create_polygon(cx - 4.6, my - 2.4, cx + 4.6, my - 2.4, cx, my + 3.6,
                                fill="#7b8a9e", outline="", tags="cb_arrow")

    def _popup(self):
        try:
            self._cv.focus_set()
            self._inner.tk.call("ttk::combobox::Post", self._inner._w)
        except tk.TclError:
            pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE} {APP_VERSION}")
        # 按屏幕可用尺寸自适应；放宽最小高度，避免 1366×768 笔记本上窗口底部出屏
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        win_w = min(1244, max(1000, sw - 40))
        win_h = min(986, max(660, sh - 90))
        self.geometry("%dx%d+%d+0" % (win_w, win_h, max(0, (sw - win_w) // 2)))
        self.minsize(1000, 660)
        self.configure(bg=BG)
        self.ui_font = self._pick_ui_font()
        self._init_style()
        self._build_header()
        self._build_footer()

        # 主体：左侧竖导航 + 右侧内容（Notebook 自带页签条已隐藏）
        self.body = tk.Frame(self, bg=BG)
        self.body.pack(fill="both", expand=True)
        self.nav = tk.Frame(self.body, bg=CARD, width=NAV_W)
        self.nav.pack(side="left", fill="y")
        self.nav.pack_propagate(False)
        tk.Frame(self.body, bg=NAV_LINE, width=1).pack(side="left", fill="y")

        self.nb = ttk.Notebook(self.body)
        self.nb.pack(side="left", fill="both", expand=True, padx=(0, 12), pady=(4, 2))

        self._build_tab_titles()
        self._build_tab_toc_from_bookmarks()
        self._build_tab_bookmarks()
        self._build_tab_convert()
        self._build_tab_cleanup_stats()
        self._build_tab_normalize()

        self._build_nav()
        self.nb.bind("<<NotebookTabChanged>>", lambda _e: self._on_tab_changed())
        self._on_tab_changed()

    # ------------------------------------------------------------------ 基础
    def _pick_ui_font(self):
        fams = set(tkfont.families(self))
        for f in ("Microsoft YaHei UI", "Microsoft YaHei", "PingFang SC", "Hiragino Sans GB",
                  "Noto Sans CJK SC", "WenQuanYi Micro Hei", "Source Han Sans SC",
                  "AR PL UMing CN"):
            if f in fams:
                return f
        return "TkDefaultFont"

    def _init_style(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        f = self.ui_font
        st.configure(".", font=(f, 10), background=BG, foreground=TEXT)
        st.configure("TFrame", background=CARD)
        st.configure("Card.TFrame", background=CARD)
        st.configure("TLabel", background=CARD, foreground=TEXT)
        st.configure("Muted.TLabel", background=CARD, foreground=MUTED, font=(f, 9))
        st.configure("TLabelframe", background=CARD)
        st.configure("TLabelframe.Label", background=CARD, foreground=ACCENT, font=(f, 10, "bold"))
        st.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 4, 0, 0))
        st.configure("TNotebook.Tab", font=(f, 10), padding=(12, 3), background="#d5e1f2",
                     foreground="#3a4a5e", borderwidth=0)
        st.map("TNotebook.Tab",
               background=[("selected", CARD), ("active", "#e6eef9")],
               foreground=[("selected", ACCENT)],
               font=[("selected", (f, 10, "bold"))])
        st.configure("TLabelframe", background=CARD, bordercolor="#dde6f2",
                     lightcolor="#dde6f2", darkcolor="#dde6f2")
        st.configure("TButton", font=(f, 10), padding=(8, 2), background="#ffffff",
                     foreground=TEXT, borderwidth=0, focusthickness=0)
        st.map("TButton",
               background=[("pressed", "#dbe7fb"), ("active", "#eef4ff"), ("disabled", "#f5f7fb")],
               foreground=[("active", ACCENT), ("disabled", "#9aa6b6")])
        st.configure("Accent.TButton", font=(f, 11, "bold"), padding=(18, 4),
                     background=ACCENT, foreground="#ffffff", borderwidth=0, focusthickness=0)
        st.map("Accent.TButton",
               background=[("pressed", "#0f4aa8"), ("active", "#1558c0"), ("disabled", "#9db8e6")],
               foreground=[("disabled", "#f0f4fb")])
        # 输入框类：交给 RoundInput 自绘圆角（Canvas），这里只给内嵌 Combobox 一个无边框样式
        RoundInput.FONT = (f, 10)
        st.configure("Flat.TCombobox", padding=(0, 0), background="#ffffff", fieldbackground="#ffffff",
                     foreground=TEXT, borderwidth=0, relief="flat", arrowsize=1,
                     lightcolor="#ffffff", darkcolor="#ffffff", bordercolor="#ffffff",
                     insertcolor=TEXT, selectbackground="#cfe0ff", selectforeground=TEXT)
        st.map("Flat.TCombobox", fieldbackground=[("readonly", "#ffffff"), ("disabled", FIELD_DISABLED_BG)],
               foreground=[("disabled", "#9aa6b6")])
        st.configure("TCheckbutton", background=CARD)
        self._apply_round_checks(st)
        self._apply_round_fields(st)

    def _apply_round_checks(self, st):
        """圆角复选框：4 张指示图（未选 / 已选 / 未选禁用 / 已选禁用）× 2 种底盘（卡片 / 状态栏）。"""
        self._check_imgs = {}
        for key, data in _CHECK_PNG.items():
            self._check_imgs[key] = tk.PhotoImage(master=self, data=data)
        for key, img in self._check_imgs.items():
            st.element_create("RoundCheck.ind." + key, "image", img,
                              sticky="", width=19, height=15)
        suffix = {"off": "", "on": "O", "off_d": "D", "on_d": "OD"}
        for key, sfx in suffix.items():
            elem = "RoundCheck.ind." + key
            for surf, bg, fnt in (("", CARD, (self.ui_font, 10)), ("B", BG, (self.ui_font, 9))):
                name = "RC%s%s.TCheckbutton" % (surf, sfx)
                st.layout(name, [("Checkbutton.padding", {"sticky": "nswe", "children": [
                    ("Checkbutton.focus", {"side": "left", "sticky": "", "children": [
                        (elem, {"side": "left", "sticky": ""}),
                        ("Checkbutton.label", {"side": "left", "sticky": ""})]})]})])
                st.configure(name, background=bg, foreground=TEXT, font=fnt, padding=(0, 3))
                st.map(name, background=[("disabled", bg), ("active", bg), ("pressed", bg)],
                       foreground=[("disabled", "#9aa6b6")])

    def _round_field_image(self, border_color):
        """生成圆角输入框用的九宫格图：角部固定，边上中段可拉伸。"""
        r = 7
        w = h = 2 * r + 2
        rows = []
        for y in range(h):
            line = []
            for x in range(w):
                cx = (x + 0.5) if x < w / 2.0 else (w - x - 0.5)
                cy = (y + 0.5) if y < h / 2.0 else (h - y - 0.5)
                dx = max(0.0, r - cx)
                dy = max(0.0, r - cy)
                d = (dx * dx + dy * dy) ** 0.5
                if d > r:
                    line.append(CARD)
                elif d > r - 1.0:
                    line.append(border_color)
                else:
                    line.append("#ffffff")
            rows.append("{" + " ".join(line) + "}")
        img = tk.PhotoImage(master=self, width=w, height=h)
        img.put(" ".join(rows))
        return img

    def _round_arrow_image(self):
        """下拉框右侧的小三角：三角画在左侧，右侧留白当间距（白底与框内同色）。"""
        w, h, tri = 19, 7, 9
        img = tk.PhotoImage(master=self, width=w, height=h)
        rows = []
        for y in range(h):
            line = []
            for x in range(w):
                dy = y - 1
                line.append(MUTED if (0 <= dy <= 4 and x < tri and abs(x - (tri - 1) / 2.0) <= (4 - dy))
                            else "#ffffff")
            rows.append("{" + " ".join(line) + "}")
        img.put(" ".join(rows))
        return img

    def _round_outline_image(self, border_color, r=7, bottom=True):
        """只画圆角描边，内部与圆角外全部透明：底色由 style 的 background 透出，
        因此同一张图就能随 normal / hover / pressed / disabled 自动换底色。

        四条直边必须画在九宫格的「边」区域里（y=0 / y=h-1 的中间列、x=0 / x=w-1 的
        中间行），否则拉伸后只有四个角的弧、四周断框，按钮看起来就像一段纯文字。
        """
        w = h = 2 * r + 2
        img = tk.PhotoImage(master=self, width=w, height=h)
        img.put(border_color, to=(0, 0, w, h))
        for y in range(h):
            for x in range(w):
                cx = (x + 0.5) if x < w / 2.0 else (w - x - 0.5)
                cy = (y + 0.5) if y < h / 2.0 else (h - y - 0.5)
                dx = max(0.0, r - cx)
                dy = max(0.0, r - cy)
                d = (dx * dx + dy * dy) ** 0.5
                on_edge = (r - 1.0) < d <= r
                if not on_edge:
                    if (y == 0 or y == h - 1) and r <= x < w - r:
                        on_edge = True          # 上下直边（九宫格会横向拉伸）
                    elif (x == 0 or x == w - 1) and r <= y < h - r:
                        on_edge = True          # 左右直边（纵向拉伸）
                if not bottom and y == h - 1:
                    on_edge = False
                if not on_edge:
                    img.transparency_set(x, y, True)
        return img

    def _apply_round_fields(self, st):
        """按钮与页签保留图片圆角；输入框类（Entry / Spinbox / Combobox）改用 clam 的直角描边。

        为什么不给输入框做图片圆角：ttk 的 image element 每次绘制都要按控件尺寸重新合成一张图，
        全应用 187 个换肤控件实测会花掉 11 秒以上（启动 12s、切页每页 1.5–5s 卡顿）。
        输入框类是数量与面积最大的一类，去掉它们后启动回落到 2 秒内，视觉上 26px 高的浅灰描边
        直角框与卡片、按钮的圆角搭配不冲突。
        """
        def swap(lay, mapping=None):
            mapping = mapping or {}
            out = []
            for item in lay:
                name = item[0]
                opts = dict(item[1]) if len(item) > 1 and item[1] else {}
                kids = opts.get("children")
                if kids is not None:
                    opts["children"] = swap(kids, mapping)
                if name in mapping:
                    opts.pop("border", None)  # 图片元素不接受 layout 里的 border 厚度
                    name = mapping[name]
                out.append((name, opts))
            return out

        # 按钮：白底圆角 + 蓝底主按钮，悬停 / 按下换底色（图片内部透明，底色透出来）
        self._round_btn_img = self._round_outline_image("#c2cede", r=5)
        self._round_accent_img = self._round_outline_image(ACCENT, r=5)
        try:
            st.element_create("RoundBtn.border", "image", self._round_btn_img,
                              border=(5, 5, 5, 5), sticky="nsew")
            st.element_create("RoundAccent.border", "image", self._round_accent_img,
                              border=(5, 5, 5, 5), sticky="nsew")
        except tk.TclError:
            pass
        for sname, target in (("TButton", "RoundBtn.border"),):
            lay = st.layout(sname)
            if lay:
                st.layout(sname, swap(lay, {"Button.border": target}))
        # 主按钮单独给一套 layout：蓝底要有蓝边，且去掉焦点虚线框
        st.layout("Accent.TButton", [
            ("RoundAccent.border", {"sticky": "nswe", "children": [
                ("Button.padding", {"sticky": "nswe", "children": [
                    ("Button.label", {"sticky": "nswe"})]})]})])

        # 页签：下开口圆角（底边不描边），选中白底与下方内容区自然连成一片
        self._round_tab_img = self._round_outline_image("#c9d5e6", r=6, bottom=False)
        try:
            st.element_create("RoundTab.tab", "image", self._round_tab_img,
                              border=(6, 6, 6, 0), sticky="nsew")
        except tk.TclError:
            pass
        # 页签条整条隐藏：模块切换改由左侧竖导航承担（导航项自绘圆角胶囊 + 彩色图标）
        st.layout("TNotebook.Tab", [])
        st.configure("TNotebook", background=BG, borderwidth=0, tabmargins=(0, 0, 0, 0))

    def _build_header(self):
        f = self.ui_font
        h = tk.Frame(self, bg=BG)
        h.pack(fill="x", padx=18, pady=(8, 2))
        bar = tk.Frame(h, bg=ACCENT, width=5, height=46)
        bar.pack(side="left", fill="y", padx=(0, 12))
        bar.pack_propagate(False)
        col = tk.Frame(h, bg=BG)
        col.pack(side="left", fill="x", expand=True)
        tk.Label(col, text=APP_TITLE, bg=BG, fg="#16324f",
                 font=(f, 17, "bold")).pack(anchor="w")
        self._subtitle = tk.Label(col, text="", bg=BG, fg=MUTED, font=(f, 9))
        self._subtitle.pack(anchor="w", pady=(2, 0))
        tk.Label(h, text=APP_VERSION, bg=BG, fg=MUTED, font=(f, 9)).pack(side="right", anchor="n")

    # ------------------------------------------------------------------ 左侧导航
    def _build_nav(self):
        f = self.ui_font
        tk.Label(self.nav, text="功能模块", bg=CARD, fg="#8f9cb0",
                 font=(f, 9)).pack(anchor="w", padx=18, pady=(14, 8))
        self._nav_imgs = {}
        self._nav_rows = {}
        for i, (key, _name) in enumerate(NAV_ITEMS):
            img = None
            data = _NAV_PNG.get(key)
            if data:
                try:
                    img = tk.PhotoImage(data=data)
                except tk.TclError:
                    img = None
            self._nav_imgs[key] = img
            cv = tk.Canvas(self.nav, width=NAV_W - 22, height=NAV_ROW_H, bg=CARD,
                           highlightthickness=0, bd=0, cursor="hand2")
            cv.pack(padx=(10, 12), pady=1)
            self._nav_rows[i] = cv
            cv.bind("<Button-1>", lambda _e, idx=i: self._nav_click(idx))
            cv.bind("<Enter>", lambda _e, idx=i: self._paint_nav_row(idx, "hover"))
            cv.bind("<Leave>", lambda _e, idx=i: self._paint_nav_row(idx, "normal"))
        tk.Label(self.nav, text="所有处理都在本机完成\n文件不上传网络", bg=CARD, fg="#9aa6b6",
                 font=(f, 8), justify="left").pack(side="bottom", anchor="w", padx=18, pady=14)

    def _paint_nav_row(self, idx, state=None):
        cv = self._nav_rows.get(idx)
        if cv is None:
            return
        if state is None:
            state = "active" if idx == getattr(self, "_nav_cur", -1) else "normal"
        on = state == "active"
        cv.delete("all")
        w = NAV_W - 22
        if state != "normal":
            cv.create_polygon(_round_rect_points(0.5, 3.5, w - 0.5, NAV_ROW_H - 3.5, 9),
                              fill="#e9f1fe" if on else "#f5f9ff",
                              outline="#cfe0fb" if on else "#e6eefa", width=1)
        key, name = NAV_ITEMS[idx]
        img = self._nav_imgs.get(key)
        if img is not None:
            cv.create_image(15, NAV_ROW_H / 2, image=img, anchor="w")
        cv.create_text(52, NAV_ROW_H / 2, text=name, anchor="w",
                       fill=ACCENT if on else "#3c4a5c",
                       font=(self.ui_font, 10, "bold" if on else "normal"))

    def _nav_click(self, idx):
        try:
            self.nb.select(idx)
        except tk.TclError:
            pass
        self._on_tab_changed()

    def _on_tab_changed(self):
        try:
            cur = self.nb.index(self.nb.select())
        except tk.TclError:
            cur = 0
        self._nav_cur = cur
        for i in self._nav_rows:
            self._paint_nav_row(i)
        if getattr(self, "_subtitle", None) is not None:
            hint = PAGE_HINTS[cur] if cur < len(PAGE_HINTS) else ""
            self._subtitle.configure(text="%s　|　本机离线处理" % hint)

    def _build_footer(self):
        bar = tk.Frame(self, bg=BG)
        bar.pack(side="bottom", fill="x", padx=18, pady=(2, 4))
        self.auto_open = tk.BooleanVar(value=False)
        RoundCheck(bar, text="完成后自动打开输出目录", variable=self.auto_open,
                   surface="bar").pack(side="left")
        tk.Label(bar, text="　|　所有处理都在本机完成，文件不会上传网络", bg=BG, fg=MUTED,
                 font=(self.ui_font, 8)).pack(side="left")

    def _auto_open_dir(self, path):
        """成功后按“自动打开输出目录”勾选打开所在文件夹。"""
        if not path:
            return
        try:
            if not self.auto_open.get():
                return
            target = path if os.path.isdir(path) else os.path.dirname(os.path.abspath(path))
            if target and os.path.isdir(target):
                os.startfile(target)
        except Exception:
            pass

    # ------------------------------------------------------------------ 小工具
    def _new_tab(self):
        t = ttk.Frame(self.nb, style="Card.TFrame", padding=(4, 6))
        t.columnconfigure(1, weight=1)
        return t

    def _file_row(self, parent, row, label, var, browse_cmd, btn_text="浏览…"):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=(18, 10), pady=5)
        RoundEntry(parent, textvariable=var).grid(row=row, column=1, columnspan=2, sticky="ew", pady=5, padx=(0, 6))
        ttk.Button(parent, text=btn_text, command=browse_cmd, width=8).grid(row=row, column=3, padx=(4, 18), pady=5)

    def _param(self, parent, row, col, label, widget):
        """在 grid 里放一个 标签+控件，col 为 0/2/4 起始列。"""
        ttk.Label(parent, text=label).grid(row=row, column=col, sticky="e", padx=(18 if col == 0 else 12, 6), pady=6)
        widget.grid(row=row, column=col + 1, sticky="w", pady=6, padx=(0, 6))

    def _browse_open(self, var, title, types):
        p = filedialog.askopenfilename(title=title, filetypes=types)
        if p:
            var.set(p)

    def _browse_save(self, var, title, defname, types):
        p = filedialog.asksaveasfilename(title=title, initialfile=defname, defaultextension=".pdf",
                                         filetypes=types)
        if p:
            var.set(p)

    def _set_status(self, label, text, ok=None):
        color = MUTED if ok is None else (OK_COLOR if ok else ERR_COLOR)
        label.configure(text=text, fg=color)

    def _run_async(self, btn, status, work, on_done, out_var=None, out_path=None):
        """后台线程执行 work()，主线程轮询队列取结果（tkinter 只能在主线程操作界面）。
        成功后按“自动打开输出目录”勾选打开文件夹：优先 out_var（路径变量），
        其次 out_path（固定路径/文件夹字符串）。"""
        btn.configure(state="disabled")
        self._set_status(status, "处理中，请稍候…")
        self.update_idletasks()
        q = queue.Queue()

        def runner():
            try:
                q.put((work(), None))
            except Exception as e:  # noqa: BLE001
                traceback.print_exc()
                q.put((None, e))

        threading.Thread(target=runner, daemon=True).start()

        def poll():
            try:
                res, err = q.get_nowait()
            except queue.Empty:
                self.after(60, poll)
                return
            self._finish(btn, status, res, err, on_done)
            if err is None:
                try:
                    if out_var is not None:
                        target = out_var.get().strip()
                    elif out_path:
                        target = out_path
                    else:
                        target = ""
                    self._auto_open_dir(target)
                except Exception:
                    pass

        self.after(60, poll)

    def _finish(self, btn, status, res, err, on_done):
        btn.configure(state="normal")
        if err is not None:
            self._set_status(status, "✘ 处理失败：" + str(err), ok=False)
        else:
            on_done(res)

    # ================================================================== 页签1：图谱加标题
    def _build_tab_titles(self):
        t = self._new_tab()
        self.nb.add(t, text="  图谱加标题  ")

        self.pdf1 = tk.StringVar()
        self.toc_path = tk.StringVar()
        self.title_font = tk.StringVar(value=core.MIXED_CN_LATIN)
        self.title_size = tk.StringVar(value="10")
        self.title_left = tk.StringVar(value="0")
        self.title_bottom = tk.StringVar(value="2")
        self.title_wrap = tk.StringVar(value="42")
        self.title_align = tk.StringVar(value="居中对齐")
        self.title_out = tk.StringVar()
        self._toc_titles = []
        self._pv_cache = None

        self._file_row(t, 0, "图谱 PDF", self.pdf1,
                       lambda: self._pick_pdf(self.pdf1, lambda: (self._default_title_out(), self._check_toc_pages(True))), "选择…")
        self._file_row(t, 1, "标题表 TOC.xlsx", self.toc_path,
                       self._pick_toc, "选择…")
        # 页数核对提示紧跟在 TOC 行下方，选完 PDF / TOC 立即反馈
        self.title_match = tk.Label(t, text="选择 PDF 和 TOC 后自动核对页数", bg=CARD, fg=MUTED,
                                    font=(self.ui_font, 10), anchor="w", justify="left")
        self.title_match.grid(row=2, column=0, columnspan=4, sticky="w", padx=(20, 18), pady=(0, 2))

        # 参数区
        box = RoundCard(t, title=" 标题参数（在软件里设置：字体 / 字号 / 对齐 / 间距 / 换行） ", padding=(4, 6))
        box.grid(row=3, column=0, columnspan=4, sticky="ew", padx=14, pady=(8, 4))
        for c in (1, 3, 5):
            box.body.columnconfigure(c, weight=1)

        ttk.Label(box.body, text="字体").grid(row=0, column=0, sticky="e", padx=(14, 6), pady=6)
        cb = RoundCombo(box.body, textvariable=self.title_font,
                          values=[core.MIXED_CN_LATIN, core.PURE_SONG, core.PURE_TIMES],
                          state="readonly", width=18)
        cb.grid(row=0, column=1, sticky="w", pady=6)
        ttk.Label(box.body, text="字号 (pt)").grid(row=0, column=2, sticky="e", padx=(16, 6), pady=6)
        RoundSpin(box.body, from_=6, to=36, textvariable=self.title_size, width=8).grid(row=0, column=3, sticky="w", pady=6)
        ttk.Label(box.body, text="对齐方式").grid(row=0, column=4, sticky="e", padx=(16, 6), pady=6)
        RoundCombo(box.body, textvariable=self.title_align, values=["左对齐", "居中对齐", "右对齐"],
                     state="readonly", width=10).grid(row=0, column=5, sticky="w", pady=6)

        ttk.Label(box.body, text="与左侧间距").grid(row=1, column=0, sticky="e", padx=(14, 6), pady=6)
        RoundSpin(box.body, from_=0, to=600, increment=1, textvariable=self.title_left, width=8).grid(row=1, column=1, sticky="w", pady=6)
        ttk.Label(box.body, text="与底部间距").grid(row=1, column=2, sticky="e", padx=(16, 6), pady=6)
        RoundSpin(box.body, from_=0, to=400, increment=1, textvariable=self.title_bottom, width=8).grid(row=1, column=3, sticky="w", pady=6)
        ttk.Label(box.body, text="每行字数(换行)").grid(row=1, column=4, sticky="e", padx=(16, 6), pady=6)
        RoundSpin(box.body, from_=5, to=200, textvariable=self.title_wrap, width=8).grid(row=1, column=5, sticky="w", pady=6)

        ttk.Button(t, text="重读TOC并核对页数", command=self._load_toc_params).grid(
            row=4, column=0, columnspan=2, sticky="w", padx=18, pady=(2, 4))

        # 预览：第 1 页实图 + 标题落位（改任一参数即时重画）
        pv = RoundCard(t, title=" 预览（第 1 页实图 + 标题落位，改参数即时更新） ", padding=(4, 6))
        pv.grid(row=5, column=0, columnspan=4, sticky="ew", padx=14, pady=(6, 4))
        self.pv_canvas = tk.Canvas(pv.body, height=302, bg=CARD, highlightthickness=0, bd=0)
        self.pv_canvas.pack(fill="x")
        self.pv_canvas.bind("<Configure>", lambda _e: self._draw_title_preview())
        for _var in (self.title_size, self.title_left, self.title_bottom,
                     self.title_wrap, self.title_align):
            _var.trace_add("write", lambda *_a: self._draw_title_preview())

        self._file_row(t, 6, "输出 PDF", self.title_out,
                       lambda: self._browse_save(self.title_out, "保存为", "Result.pdf", [("PDF", "*.pdf")]), "另存…")

        self.btn1 = ttk.Button(t, text="一键生成标题 + 书签", style="Accent.TButton", command=self.do_titles)
        self.btn1.grid(row=7, column=0, columnspan=4, pady=(10, 6))
        self.status1 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=900, justify="left")
        self.status1.grid(row=8, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 6))

    def _pick_pdf(self, var, after=None):
        p = filedialog.askopenfilename(title="选择 PDF", filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")])
        if p:
            var.set(p)
            if after:
                after()

    def _pick_toc(self):
        p = filedialog.askopenfilename(title="选择标题表", filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")])
        if p:
            self.toc_path.set(p)
            self._load_toc_params()

    # ------------------------------------------------------------------ 标题预览（实页）
    def _pv_params(self):
        """读回界面上的四个数值参数与对齐方式，非法值退回默认，避免边输边报错。"""
        def num(var, default):
            try:
                return float(str(var.get()).strip())
            except (ValueError, tk.TclError):
                return default
        align = {"左对齐": "left", "居中对齐": "center", "右对齐": "right"}.get(
            self.title_align.get(), "center")
        return num(self.title_size, 10.0), num(self.title_left, 0.0), \
            num(self.title_bottom, 2.0), int(num(self.title_wrap, 42) or 0), align

    def _pv_title_text(self):
        for one in self._toc_titles:
            if str(one).strip():
                return str(one).strip()
        return "图 1　化合物结构确证谱图（示例）"

    def _pv_pixmap(self, clip=None, target=260, mode="h"):
        """把第 1 页（或它的局部 clip，PDF 坐标）渲染成图片；带 mtime 缓存。

        mode="h" 表示 target 是目标高度像素，"w" 表示目标宽度像素。
        返回 (PhotoImage, 宽px, 高px, scale)；失败返回 None。
        """
        path = self.pdf1.get().strip()
        if not path or not os.path.isfile(path):
            return None
        try:
            stamp = (path, os.path.getmtime(path))
        except OSError:
            return None
        cache = self._pv_cache if isinstance(self._pv_cache, dict) else {}
        ck = (stamp, tuple(clip) if clip else None, round(float(target), 1), mode)
        if ck in cache:
            return cache[ck]
        try:
            import pymupdf
            doc = pymupdf.open(path)
            try:
                if doc.page_count < 1:
                    return None
                page = doc.load_page(0)
                rect = page.rect
                if mode == "h" or not clip:
                    base = rect.height or 842.0
                else:
                    base = max(1.0, clip[2] - clip[0])
                scale = float(target) / float(base)
                mat = pymupdf.Matrix(scale, scale)
                if clip:
                    pm = page.get_pixmap(matrix=mat, clip=pymupdf.Rect(*clip), alpha=False)
                else:
                    pm = page.get_pixmap(matrix=mat, alpha=False)
                png = base64.b64encode(pm.tobytes("png")).decode("ascii")
                iw, ih = pm.width, pm.height
            finally:
                doc.close()
            img = tk.PhotoImage(data=png)
        except Exception:  # noqa: BLE001  预览失败不影响主流程
            return None
        out = (img, iw, ih, scale)
        cache[ck] = out
        if len(cache) > 10:
            cache.clear()
            cache[ck] = out
        self._pv_cache = cache
        return out

    def _draw_title_preview(self):
        """左：第 1 页实图；右：底部放大区。标题位置按 core.add_titles 同一套算法。"""
        cv = getattr(self, "pv_canvas", None)
        if cv is None:
            return
        cv.delete("all")
        W, H = cv.winfo_width(), int(cv.winfo_height())
        if W < 160 or H < 90:
            return
        f = self.ui_font
        size, left, bottom, wrap, align = self._pv_params()
        text = self._pv_title_text()
        if wrap > 0 and len(text) > wrap:
            lines = [text[i:i + wrap] for i in range(0, len(text), wrap)]
        else:
            lines = [text]
        line_h = size * 1.2
        block_h = (len(lines) - 1) * line_h

        # ---------------- 左：整页缩略 ----------------
        page_h = max(120, min(H - 36, 258))
        info = self._pv_pixmap(None, page_h, "h")
        if info:
            img, iw, ih, sc = info
            pw, ph = iw / sc, ih / sc
        else:
            pw, ph = 595.2756, 841.8898
            sc = page_h / ph
            iw, ih = int(pw * sc), int(ph * sc)
        x0, y0 = 26, max(6, (H - ih) // 2)
        if info:
            cv.create_image(x0, y0, image=img, anchor="nw")
            cv.create_rectangle(x0, y0, x0 + iw, y0 + ih, outline="#c9d5e6")
        else:
            cv.create_rectangle(x0, y0, x0 + iw, y0 + ih, fill="#ffffff", outline="#c9d5e6")
            cv.create_text(x0 + iw / 2, y0 + ih / 2, text="选择 PDF 后\n这里显示第 1 页实图",
                           fill="#b9c4d4", font=(f, 9), justify="center")
        by = y0 + ih - bottom * sc
        if y0 + 2 < by < y0 + ih - 1:
            cv.create_rectangle(x0 + 1, by, x0 + iw - 1, y0 + ih - 1,
                                fill="#f5e3cc", stipple="gray25", outline="")
            cv.create_line(x0, by, x0 + iw, by, fill="#e08a2e", dash=(4, 3))
        # 左整页缩略图：叠加标题落位标记（与放大区同一套坐标，浅蓝块示意标题行）
        y_pt_l = bottom + block_h
        base_l = y0 + ih - y_pt_l * sc
        th_l = max(2.0, line_h * sc)
        if align == "center":
            tx0 = x0 + iw / 2 - 0.35 * iw
            tx1 = x0 + iw / 2 + 0.35 * iw
        elif align == "right":
            tx1 = x0 + iw - left * sc
            tx0 = tx1 - 0.7 * iw
        else:
            tx0 = x0 + left * sc
            tx1 = tx0 + 0.7 * iw
        tx0 = max(x0, tx0)
        tx1 = min(x0 + iw, tx1)
        if base_l < y0 + ih - 1 and tx1 - tx0 >= 1:
            cv.create_rectangle(tx0, base_l - th_l, tx1, base_l + 1,
                                fill="#dce9fb", outline=ACCENT, width=1)
        cv.create_text(x0 + iw / 2, y0 + ih + 8, text="第 1 页（整页）", fill=MUTED, font=(f, 8))

        # ---------------- 右：底部放大区 ----------------
        xs = x0 + iw + 26
        rarea = max(180, W - xs - 16)
        cw = pw                              # 整页宽渲染：对齐/边距基准与成品一致，长标题不出框
        ch = min(ph, max(96.0, bottom + block_h + 3.4 * line_h + 30.0))
        clip = (0.0, max(0.0, ph - ch), cw, ph)
        room = max(60.0, H - 26 - 106)        # 底部给说明文字留够高度
        # 下限放宽到 0.05：超大幅面/窄窗口时按可用宽度缩放，放大图不出右缘
        s2 = max(0.05, min(1.45, rarea / cw, room / ch))
        zoom = self._pv_pixmap(clip, cw * s2, "w")
        ys = 26
        if zoom:
            img2, iw2, ih2, s2 = zoom
            s2 = iw2 / cw
        cv.create_text(xs, 8, anchor="nw",
                       text="底部放大 %.1f×（标题与底间距的真实效果）" % (s2 / sc if sc else 1),
                       fill=TEXT, font=(f, 9, "bold"))
        if zoom:
            cv.create_image(xs, ys, image=img2, anchor="nw")
            cv.create_rectangle(xs, ys, xs + iw2, ys + ih2, outline="#c9d5e6")
            # 底部留白区
            by2 = ys + ih2 - bottom * s2
            if ys + 1 < by2 < ys + ih2 - 1:
                cv.create_rectangle(xs + 1, by2, xs + iw2 - 1, ys + ih2 - 1,
                                    fill="#f5e3cc", stipple="gray25", outline="")
                cv.create_line(xs, by2, xs + iw2, by2, fill="#e08a2e", dash=(4, 3))
                cv.create_text(xs + iw2 - 6, (by2 + ys + ih2) / 2, anchor="e",
                               text="底 %.0fpt" % bottom, fill="#b8722a", font=(f, 8))
            # 左间距线
            lx2 = xs + left * s2
            if xs < lx2 < xs + iw2:
                cv.create_line(lx2, ys, lx2, ys + ih2, fill="#e08a2e", dash=(4, 3))
                cv.create_text(lx2 + 3, ys + 4, anchor="nw", text="左 %.0fpt" % left,
                               fill="#b8722a", font=(f, 8))
            # 标题（y_pt 为 reportlab 基线；Tk 的 s/sw/se 锚字形底边，补偿降部 descent 后对齐到基线）
            lpt = max(6, int(round(size * s2 * 0.75)))
            desc_px = 0.2 * size * s2
            for n, line in enumerate(lines):
                y_pt = bottom + block_h - n * line_h
                base_px = ys + ih2 - y_pt * s2
                y_edge = base_px + desc_px
                if align == "center":
                    cv.create_text(xs + iw2 / 2, y_edge, text=line, anchor="s",
                                   fill=ACCENT, font=(f, lpt))
                elif align == "right":
                    cv.create_text(xs + iw2 - left * s2, y_edge, text=line, anchor="se",
                                   fill=ACCENT, font=(f, lpt))
                else:
                    cv.create_text(xs + left * s2, y_edge, text=line, anchor="sw",
                                   fill=ACCENT, font=(f, lpt))
        else:
            bw, bh = min(rarea, 520), 116
            cv.create_rectangle(xs, ys, xs + bw, ys + bh, fill="#fbfcfe",
                                outline="#dbe4f0", dash=(5, 4))
            cv.create_text(xs + bw / 2, ys + bh / 2, width=bw - 24, fill="#a8b6c8",
                           font=(f, 9), justify="center",
                           text="选好 PDF 后\n这里放大显示页面底部：标题落位、左右间距、底间距")

        # ---------------- 说明 ----------------
        ly = ys + ((ih2 + 26) if zoom else 150)
        notes = ["· 浅橙块 = 页面底部留白，高度就是「与底部间距」；竖虚线 = 「与左侧间距」",
                 "· 标题取 TOC 第 1 条，超出「每行字数」自动换行并整体上移（与生成结果一致）",
                 "· 改字号 / 间距 / 对齐 / 每行字数，两张图立即重画，不用先生成文件"]
        cv.create_text(xs, ly, anchor="nw", text="\n".join(notes), fill=MUTED,
                       font=(f, 9), justify="left", width=max(200, W - xs - 16))
        cv.create_text(xs, ly + 52, anchor="nw",
                       text="当前：字号 %.0fpt　左间距 %.0fpt　底间距 %.0fpt　每行 %d 字　共 %d 行"
                            % (size, left, bottom, wrap, len(lines)),
                       fill=TEXT, font=(f, 9), width=max(200, W - xs - 16))

    def _load_toc_params(self):
        p = self.toc_path.get().strip()
        if not p:
            self._set_status(self.status1, "请先选择 TOC.xlsx", ok=False)
            return
        try:
            cfg = core.read_toc_xlsx(p)
        except Exception as e:  # noqa: BLE001
            self._set_status(self.status1, "✘ 读取 TOC 失败：" + str(e), ok=False)
            return
        # 字体/字号/对齐等一律以界面当前设置为准，TOC 只提供标题列表
        titles = cfg.get("titles") or []
        self._toc_titles = list(titles)
        preview = titles[0] if titles else ""
        self._default_title_out()
        self._draw_title_preview()
        if self.pdf1.get().strip():
            self._check_toc_pages(True)
        else:
            self._check_toc_pages(False)
            self._set_status(self.status1, "已读取 TOC：共 %d 条标题（如“%s”）；字体、字号、对齐等按界面设置为准"
                             % (len(titles), preview), ok=True)

    @staticmethod
    def _count_diff_text(pages, num):
        """返回 TOC 相比 PDF 多了/少了多少条的人话说明。"""
        if num < pages:
            diff = pages - num
            if diff == 1:
                return "TOC 少了 1 条（缺第 %d 页对应的标题）" % pages
            return "TOC 少了 %d 条（缺第 %d～%d 页对应的标题）" % (diff, num + 1, pages)
        if num > pages:
            diff = num - pages
            if diff == 1:
                return "TOC 多了 1 条（多在第 %d 行）" % num
            return "TOC 多了 %d 条（多在第 %d～%d 行）" % (diff, pages + 1, num)
        return ""

    def _check_toc_pages(self, show_status=True):
        """核对 PDF 页数与 TOC 行数（每行一个标题，应一一相等）。"""
        self._draw_title_preview()
        pdf = self.pdf1.get().strip()
        toc = self.toc_path.get().strip()
        pages = None
        num = None
        if pdf and os.path.isfile(pdf):
            try:
                pages = core.count_pdf_pages(pdf)
            except Exception:
                pages = None
        if toc and os.path.isfile(toc):
            try:
                num = len(core.read_toc_xlsx(toc).get("titles") or [])
            except Exception:
                num = None
        lb = getattr(self, "title_match", None)
        if lb is None:
            return None
        if pages is None and num is None:
            lb.configure(text="选择 PDF 和 TOC 后自动核对页数", fg=MUTED)
        elif pages is None:
            lb.configure(text="TOC：%d 条标题 ｜ 待选 PDF" % num, fg=MUTED)
        elif num is None:
            lb.configure(text="PDF：%d 页 ｜ 待选 TOC" % pages, fg=MUTED)
        elif pages == num:
            lb.configure(text="✔ PDF：%d 页 ｜ TOC：%d 条 → 数量一致" % (pages, num), fg=OK_COLOR)
            return True
        else:
            diff_text = self._count_diff_text(pages, num)
            lb.configure(text="✘ PDF：%d 页 ｜ TOC：%d 条 → %s" % (pages, num, diff_text), fg=ERR_COLOR)
            return False
        return None

    def _default_title_out(self):
        p = self.pdf1.get().strip()
        if p:
            d = os.path.dirname(p)
            stem = os.path.splitext(os.path.basename(p))[0]
            self.title_out.set(os.path.join(d, stem + "_图谱标题.pdf"))

    def do_titles(self):
        pdf = self.pdf1.get().strip()
        toc = self.toc_path.get().strip()
        out = self.title_out.get().strip()
        if not pdf or not toc:
            self._set_status(self.status1, "请先选择图谱 PDF 和 TOC.xlsx", ok=False)
            return
        if not out:
            self._default_title_out()
            out = self.title_out.get()
        try:
            size = float(self.title_size.get())
            left = float(self.title_left.get())
            bottom = float(self.title_bottom.get())
            wrap_len = int(float(self.title_wrap.get()))
        except ValueError:
            self._set_status(self.status1, "字号/间距/换行长度必须是数字", ok=False)
            return
        align_text = self.title_align.get()
        align = {"左对齐": "left", "居中对齐": "center", "右对齐": "right"}.get(align_text, "center")
        font = self.title_font.get()

        # 生成前先核对页数，不匹配直接红字提示，不启动处理
        try:
            pages = core.count_pdf_pages(pdf)
            nt = len(core.read_toc_xlsx(toc).get("titles") or [])
        except Exception as e:  # noqa: BLE001
            self._set_status(self.status1, "✘ 读取失败：" + str(e), ok=False)
            return
        if pages != nt:
            self._check_toc_pages(False)
            self._set_status(self.status1, "✘ 数量不一致：PDF 共 %d 页，TOC 共 %d 条标题——%s。"
                             "TOC 每行对应 PDF 一页，请据提示补齐或删减后再生成。"
                             % (pages, nt, self._count_diff_text(pages, nt)), ok=False)
            return

        def work():
            cfg = core.read_toc_xlsx(toc)
            n = core.add_titles(pdf, out, cfg["titles"], font=font, size=size, left_margin=left,
                                bottom_margin=bottom, wrap_length=wrap_len, align=align)
            return n, len(cfg["titles"]), core.describe_fonts(font)

        self._run_async(self.btn1, self.status1, work, lambda r: self._set_status(
            self.status1, "✔ 完成：共 %d 页，已写入 %d 条标题并生成同名书签（%s）\n实际使用字体：%s\n输出：%s"
            % (r[0], r[1], self.title_align.get(), r[2], out), ok=True),
            out_var=self.title_out)

    # ================================================================== 页签2：书签转目录
    def _new_scroll_tab(self):
        """可纵向滚动的页签，返回 (holder, inner)。"""
        holder = ttk.Frame(self.nb, style="Card.TFrame")
        can = tk.Canvas(holder, bg=CARD, highlightthickness=0, bd=0)
        vs = ttk.Scrollbar(holder, orient="vertical", command=can.yview)
        can.configure(yscrollcommand=vs.set)
        can.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")
        inner = ttk.Frame(can, style="Card.TFrame", padding=(4, 6))
        inner.columnconfigure(1, weight=1)
        win = can.create_window((0, 0), window=inner, anchor="nw")
        inner.bind("<Configure>", lambda e: can.configure(scrollregion=can.bbox("all")))
        can.bind("<Configure>", lambda e: can.itemconfigure(win, width=e.width))
        self._scroll_pairs = getattr(self, "_scroll_pairs", [])
        self._scroll_pairs.append((inner, can))
        return holder, inner

    def _bind_wheel(self, frame, can):
        """滚轮滚动（鼠标停在页签任意控件上都能滚）。"""
        def on_wheel(e):
            can.yview_scroll(int(-1 * (e.delta / 120)), "units")
        def walk(w):
            w.bind("<MouseWheel>", on_wheel)
            for c in w.winfo_children():
                walk(c)
        walk(frame)

    def _build_tab_toc_from_bookmarks(self):
        holder, t = self._new_scroll_tab()
        self.nb.add(holder, text="  书签转目录  ")

        self.toc2_pdf = tk.StringVar()
        self.toc2_heading = tk.StringVar(value="目  录")
        self.toc2_font = tk.StringVar(value=core.MIXED_CN_LATIN)
        self.toc2_size = tk.StringVar(value="10.5")
        self.toc2_link = tk.BooleanVar(value=True)
        self.toc2_out = tk.StringVar()
        self.toc2_level_vars = []          # 5 行：{enabled,font,size,color,bold,indent,leading,dots}
        self.toc2_unit = tk.StringVar(value="pt")
        self.toc2_factor = tk.StringVar(value=core.TOC_LEADING_DEFAULT)
        self.toc2_dot = tk.StringVar(value=core.TOC_DOT_STYLES[0])
        self.toc2_count = tk.StringVar(value="目录页计入页码（正文页码顺延）")
        self.toc2_page = tk.StringVar(value="自动（跟随正文）")
        self.toc2_orient = tk.StringVar(value="纵向")
        self.toc2_margin = {"上": tk.StringVar(value="80"), "下": tk.StringVar(value="72"),
                            "左": tk.StringVar(value="72"), "右": tk.StringVar(value="72")}
        self.toc2_insert = tk.StringVar(value="1")
        self.toc2_sep = tk.BooleanVar(value=False)
        self.toc2_head_align = tk.StringVar(value="居中")
        self.toc2_preset = tk.StringVar()
        self._toc_unit_prev = "pt"
        self._toc_loading = False
        self._toc_preview_path = ""

        self._file_row(t, 0, "PDF（已有书签）", self.toc2_pdf,
                       lambda: self._pick_pdf(self.toc2_pdf, self._default_toc2_out), "选择…")

        # ---------------- 目录样式 ----------------
        box = RoundCard(t, title=" 目录样式 ", padding=(4, 6))
        box.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(8, 4))
        box.body.columnconfigure(8, weight=1)          # 右侧留白吸收多余宽度，输入框不被拉伸
        ttk.Label(box.body, text="目录标题").grid(row=0, column=0, sticky="e", padx=(14, 6), pady=3)
        RoundEntry(box.body, textvariable=self.toc2_heading, width=24).grid(row=0, column=1, sticky="w", pady=3)
        ttk.Label(box.body, text="字体").grid(row=0, column=2, sticky="e", padx=(14, 6), pady=3)
        RoundCombo(box.body, textvariable=self.toc2_font,
                     values=[core.MIXED_CN_LATIN, core.PURE_SONG, core.PURE_TIMES],
                     state="readonly", width=16).grid(row=0, column=3, sticky="w", pady=3)
        ttk.Label(box.body, text="基础字号 (pt)").grid(row=0, column=4, sticky="e", padx=(14, 6), pady=3)
        RoundSpin(box.body, from_=6, to=24, increment=0.5, textvariable=self.toc2_size, width=6).grid(
            row=0, column=5, sticky="w", pady=3)
        ttk.Label(box.body, text="标题对齐").grid(row=0, column=6, sticky="e", padx=(14, 6), pady=3)
        RoundCombo(box.body, textvariable=self.toc2_head_align, values=core.TOC_ALIGNS,
                     state="readonly", width=8).grid(row=0, column=7, sticky="w", pady=3)
        ttk.Label(box.body, text="条目缩放").grid(row=1, column=0, sticky="e", padx=(14, 6), pady=3)
        self.toc2_zoom_mode = tk.StringVar(value=core.ZOOM_DEFAULT)
        self.toc2_zoom_pct = tk.StringVar(value="100")
        tzf = ttk.Frame(box.body, style="Card.TFrame")
        tzf.grid(row=1, column=1, sticky="w", pady=3)
        RoundCheck(box.body, text="超链接样式（条目正蓝色、鼠标变手型、点击跳转）",
                        variable=self.toc2_link).grid(row=1, column=2, columnspan=4, sticky="w",
                                                      padx=(14, 6), pady=3)
        RoundCombo(tzf, textvariable=self.toc2_zoom_mode, values=core.ZOOM_MODES,
                     state="readonly", width=10).pack(side="left")
        self.toc2_zoom_spin = RoundSpin(tzf, from_=1, to=6400, increment=5, width=6,
                                          textvariable=self.toc2_zoom_pct)
        self.toc2_zoom_spin.pack(side="left", padx=(6, 2))
        tk.Label(tzf, text="%", bg=CARD, fg=TEXT, font=(self.ui_font, 10)).pack(side="left")
        self.toc2_zoom_mode.trace_add("write", lambda *_: self._sync_zoom_pct(self.toc2_zoom_mode, self.toc2_zoom_spin))

        # ---------------- 按大纲级别样式 ----------------
        style_box = RoundCard(t, title=" 按大纲级别样式（1～4 级；更深的层级沿用第 4 级） ", padding=(4, 3))
        style_box.grid(row=2, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        table = ttk.Frame(style_box.body, style="Card.TFrame", padding=(8, 3))
        table.grid(row=0, column=0, sticky="w", padx=6, pady=(0, 0))
        headers = ["启用", "大纲级别", "字体", "字号 (pt)", "颜色 R,G,B", "加粗", "对齐",
                   "缩进量 (pt)", "行距 (pt)", "引导线"]
        self._toc_indent_head = tk.Label(table, text=headers[7], bg=CARD, fg=TEXT,
                                         font=(self.ui_font, 10, "bold"))
        for c, htxt in enumerate(headers):
            w = self._toc_indent_head if c == 7 else tk.Label(
                table, text=htxt, bg=CARD, fg=TEXT, font=(self.ui_font, 10, "bold"))
            w.grid(row=0, column=c, padx=(4, 8), pady=(0, 2), sticky="w")
        for i in range(1, core.TOC_LEVEL_COUNT + 1):
            row_vars = {
                "name": tk.StringVar(value="%d 级" % i),
                "enabled": tk.BooleanVar(value=True),
                "size": tk.StringVar(value=""),
                "bold": tk.BooleanVar(value=False),
                "indent": tk.StringVar(value=""),
                "leading": tk.StringVar(value=""),
                "dots": tk.BooleanVar(value=True),
                "font": tk.StringVar(value="（用全局字体）"),
                "color": tk.StringVar(value=""),
                "align": tk.StringVar(value="左对齐"),
            }
            self.toc2_level_vars.append(row_vars)
            RoundCheck(table, variable=row_vars["enabled"]).grid(
                row=i, column=0, padx=(4, 8), pady=3, sticky="w")
            # 级别名就地可编辑：只影响界面显示（方便区分用途），不进 PDF；不再另开弹窗
            RoundEntry(table, textvariable=row_vars["name"], width=7).grid(
                row=i, column=1, padx=(4, 8), pady=3, sticky="w")
            RoundCombo(table, textvariable=row_vars["font"],
                         values=["（用全局字体）", core.MIXED_CN_LATIN, core.PURE_SONG, core.PURE_TIMES],
                         state="readonly", width=14).grid(row=i, column=2, padx=(4, 8), pady=3, sticky="w")
            RoundSpin(table, from_=4, to=72, increment=0.5, textvariable=row_vars["size"], width=6).grid(
                row=i, column=3, padx=(4, 8), pady=3, sticky="w")
            RoundEntry(table, textvariable=row_vars["color"], width=9).grid(
                row=i, column=4, padx=(4, 8), pady=3, sticky="w")
            RoundCheck(table, variable=row_vars["bold"]).grid(
                row=i, column=5, padx=(4, 8), pady=3, sticky="w")
            RoundCombo(table, textvariable=row_vars["align"], values=core.TOC_ALIGNS,
                         state="readonly", width=7).grid(row=i, column=6, padx=(4, 8), pady=3, sticky="w")
            RoundSpin(table, from_=0, to=500, increment=1, textvariable=row_vars["indent"], width=6).grid(
                row=i, column=7, padx=(4, 8), pady=3, sticky="w")
            RoundSpin(table, from_=4, to=200, increment=0.5, textvariable=row_vars["leading"], width=6).grid(
                row=i, column=8, padx=(4, 8), pady=3, sticky="w")
            RoundCheck(table, variable=row_vars["dots"]).grid(
                row=i, column=9, padx=(4, 8), pady=3, sticky="w")

        sbar = ttk.Frame(style_box.body)
        sbar.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 2))
        ttk.Button(sbar, text="恢复默认样式", width=14, command=self._reset_toc_level_vars).pack(side="left")
        ttk.Label(sbar, text="颜色留空＝跟随（黑字 / 链接蓝）；勾掉“启用”则整级不进目录；级别名只影响界面显示。",
                  style="Muted.TLabel").pack(side="left", padx=(12, 0))

        # ---------------- 版式与页码 ----------------
        lay = RoundCard(t, title=" 版式与页码 ", padding=(4, 6))
        lay.grid(row=3, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        for c in (1, 3, 5, 7):
            lay.body.columnconfigure(c, weight=0)
        ttk.Label(lay.body, text="计量单位").grid(row=0, column=0, sticky="e", padx=(14, 6), pady=5)
        cb_unit = RoundCombo(lay.body, textvariable=self.toc2_unit, values=list(core.TOC_UNITS.keys()),
                               state="readonly", width=8)
        cb_unit.grid(row=0, column=1, sticky="w", pady=5)
        cb_unit.bind("<<ComboboxSelected>>", lambda e: self._on_toc_unit_change())
        ttk.Label(lay.body, text="行间距倍数").grid(row=0, column=2, sticky="e", padx=(24, 6), pady=5)
        cb_fac = RoundCombo(lay.body, textvariable=self.toc2_factor, values=core.TOC_LEADING_FACTORS,
                              state="readonly", width=10)
        cb_fac.grid(row=0, column=3, sticky="w", pady=5)
        cb_fac.bind("<<ComboboxSelected>>", lambda e: self._apply_leading_factor())
        ttk.Label(lay.body, text="分隔符").grid(row=0, column=4, sticky="e", padx=(24, 6), pady=5)
        RoundCombo(lay.body, textvariable=self.toc2_dot, values=core.TOC_DOT_STYLES,
                     state="readonly", width=8).grid(row=0, column=5, sticky="w", pady=5)
        ttk.Label(lay.body, text="页码计算").grid(row=0, column=6, sticky="e", padx=(24, 6), pady=5)
        RoundCombo(lay.body, textvariable=self.toc2_count,
                     values=["目录页计入页码（正文页码顺延）", "目录页不计入页码（按正文原页码）"],
                     state="readonly", width=26).grid(row=0, column=7, columnspan=2, sticky="w", pady=5)

        ttk.Label(lay.body, text="目录纸张").grid(row=1, column=0, sticky="e", padx=(14, 6), pady=5)
        RoundCombo(lay.body, textvariable=self.toc2_page,
                     values=["自动（跟随正文）", "A4", "Letter", "A3", "B5"],
                     state="readonly", width=14).grid(row=1, column=1, sticky="w", pady=5)
        ttk.Label(lay.body, text="方向").grid(row=1, column=2, sticky="e", padx=(24, 6), pady=5)
        RoundCombo(lay.body, textvariable=self.toc2_orient, values=core.TOC_ORIENTATIONS,
                     state="readonly", width=8).grid(row=1, column=3, sticky="w", pady=5)
        self._toc_margin_head = ttk.Label(lay.body, text="边距 (pt)")
        self._toc_margin_head.grid(row=1, column=4, columnspan=2, sticky="e", padx=(24, 6), pady=5)
        mf = ttk.Frame(lay.body, style="Card.TFrame")
        mf.grid(row=1, column=6, columnspan=3, sticky="w", pady=5)
        for idx, name in enumerate(["上", "下", "左", "右"]):
            RoundSpin(mf, from_=0, to=400, increment=2, width=5,
                        textvariable=self.toc2_margin[name]).pack(side="left", padx=(0, 6))
            tk.Label(mf, text=name, bg=CARD, fg=TEXT, font=(self.ui_font, 9)).pack(side="left", padx=(0, 10))

        # ---------------- 目标与配置 ----------------
        goal = RoundCard(t, title=" 插入位置与配置 ", padding=(4, 6))
        goal.grid(row=4, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        gf = ttk.Frame(goal.body)
        gf.grid(row=0, column=0, sticky="w", padx=12, pady=(2, 4))
        ttk.Label(gf, text="插入到第").pack(side="left")
        self.toc2_insert_spin = RoundSpin(gf, from_=1, to=9999, increment=1, width=6,
                                            textvariable=self.toc2_insert)
        self.toc2_insert_spin.pack(side="left", padx=(6, 4))
        ttk.Label(gf, text="页（1 = 文首）").pack(side="left")
        RoundCheck(gf, text="输出为独立目录文件（不合并正文）", variable=self.toc2_sep,
                        command=self._on_toc_sep).pack(side="left", padx=(28, 0))

        pf = ttk.Frame(goal.body)
        pf.grid(row=1, column=0, sticky="ew", padx=12, pady=(2, 4))
        ttk.Label(pf, text="配置").pack(side="left")
        self.toc2_preset_cb = RoundCombo(pf, textvariable=self.toc2_preset, values=[],
                                           state="readonly", width=22)
        self.toc2_preset_cb.pack(side="left", padx=(8, 10))
        ttk.Button(pf, text="载入", width=7, command=self.load_toc_preset).pack(side="left", padx=(0, 6))
        ttk.Button(pf, text="保存为…", width=9, command=self.save_toc_preset_dialog).pack(side="left", padx=(0, 6))
        ttk.Button(pf, text="删除", width=7, command=self.delete_toc_preset).pack(side="left")

        self._file_row(t, 5, "输出 PDF", self.toc2_out,
                       lambda: self._browse_save(self.toc2_out, "保存为", "带目录.pdf", [("PDF", "*.pdf")]), "另存…")

        btn_row = ttk.Frame(t)
        btn_row.grid(row=6, column=0, columnspan=4, pady=(8, 4))
        self.btn2 = ttk.Button(btn_row, text="生成目录页", style="Accent.TButton", command=self.do_toc_from_bookmarks)
        self.btn2.pack(side="left", padx=(0, 10))
        self.btn2_preview = ttk.Button(btn_row, text="预览", width=10, command=self.preview_toc)
        self.btn2_preview.pack(side="left")
        self.status2 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=900, justify="left")
        self.status2.grid(row=7, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 8))

        self._reset_toc_level_vars()
        self._refresh_toc_presets()
        self._bind_wheel(t, self._scroll_pairs[-1][1])

    # ------------------------------------------------------------ 目录参数读写
    def _default_toc2_out(self):
        p = self.toc2_pdf.get().strip()
        if not p:
            return
        suffix = "_目录" if self.toc2_sep.get() else "_带目录"
        self.toc2_out.set(os.path.join(os.path.dirname(p),
                                       os.path.splitext(os.path.basename(p))[0] + suffix + ".pdf"))

    def _on_toc_sep(self):
        self.toc2_insert_spin.configure(state="disabled" if self.toc2_sep.get() else "normal")
        self._default_toc2_out()

    def _toc_base_size(self):
        try:
            v = float(self.toc2_size.get())
            return v if v > 0 else 10.5
        except Exception:
            return 10.5

    def _toc_unit_name(self):
        return self.toc2_unit.get() or "pt"

    def _to_pt(self, text, label):
        try:
            v = float(str(text).replace("，", ".").strip())
        except (TypeError, ValueError):
            raise ValueError("%s必须是数字" % label)
        return core.toc_unit_to_pt(v, self._toc_unit_name())

    def _on_toc_unit_change(self):
        """切换计量单位：把缩进量与四个边距的数值按新单位换算显示。"""
        old = getattr(self, "_toc_unit_prev", "pt")
        new = self._toc_unit_name()
        if old != new and not self._toc_loading:
            k = core.TOC_UNITS.get(old, 1.0) / core.TOC_UNITS.get(new, 1.0)
            for row in self.toc2_level_vars:
                try:
                    row["indent"].set("%g" % round(float(row["indent"].get()) * k, 3))
                except (TypeError, ValueError):
                    pass
            for var in self.toc2_margin.values():
                try:
                    var.set("%g" % round(float(var.get()) * k, 3))
                except (TypeError, ValueError):
                    pass
        self._toc_unit_prev = new
        self._toc_indent_head.configure(text="缩进量 (%s)" % new)
        self._toc_margin_head.configure(text="边距 (%s)" % new)

    def _leading_factor(self):
        """从“单倍(1.0)/1.15 倍/…”里取出倍数。"""
        txt = (self.toc2_factor.get() or "1").replace("倍", "")
        digits = "".join(c for c in txt if c.isdigit() or c == ".")
        try:
            v = float(digits)
        except ValueError:
            v = 1.0
        return v if v > 0 else 1.0

    def _apply_leading_factor(self):
        """按倍数重算各行行距 = 该级字号 × 倍数。"""
        f = self._leading_factor()
        for row in self.toc2_level_vars:
            try:
                sz = float(row["size"].get())
            except (TypeError, ValueError):
                continue
            row["leading"].set("%g" % round(sz * f, 2))

    def _reset_toc_level_vars(self):
        """把 5 行级别样式恢复为当前基础字号下的默认值。"""
        if not self.toc2_level_vars:
            return
        defaults = core.normalize_toc_level_styles(self._toc_base_size())
        unit = self._toc_unit_name()
        for row, lv in zip(self.toc2_level_vars, range(1, core.TOC_LEVEL_COUNT + 1)):
            st = defaults[lv]
            row["size"].set("%g" % st["size"])
            row["bold"].set(bool(st["bold"]))
            row["indent"].set("%g" % core.toc_pt_to_unit(st["indent"], unit))
            row["leading"].set("%g" % round(st["leading"], 2))
            row["dots"].set(bool(st["dots"]))
            row["enabled"].set(True)
            row["font"].set("（用全局字体）")
            row["color"].set("")
            row["align"].set("左对齐")

    def _sync_zoom_pct(self, mode_var, spin):
        """只有选“百分比”时百分比输入框才可编辑。"""
        try:
            spin.configure(state="normal" if mode_var.get() == "百分比" else "disabled")
        except Exception:
            pass

    def _zoom_pick(self, mode_var, pct_var, label="缩放"):
        """读取下拉 + 百分比，返回 (mode, percent)；mode 为“不设置”时返回 (None, 100)。"""
        mode = (mode_var.get() or core.ZOOM_DEFAULT).strip()
        if mode == "不设置":
            return None, 100.0
        if mode not in core.ZOOM_MODES:
            raise ValueError("%s方式不受支持：%s" % (label, mode))
        try:
            pct = float(pct_var.get())
        except (TypeError, ValueError):
            raise ValueError("%s百分比必须是数字" % label)
        if mode == "百分比" and not (core.ZOOM_PERCENT_RANGE[0] <= pct <= core.ZOOM_PERCENT_RANGE[1]):
            raise ValueError("%s百分比应在 1～6400 之间" % label)
        return mode, pct

    def _parse_toc_color(self, text, label):
        """把“0,0,0”这种 0～255 的 R,G,B 解析成 0～1 三元组；留空返回 None。"""
        t = (text or "").strip()
        if not t:
            return None
        parts = [x for x in t.replace("，", ",").replace(" ", ",").split(",") if x]
        if len(parts) != 3:
            raise ValueError("%s请填 3 个 0～255 的数（R,G,B），或留空跟随默认" % label)
        try:
            vals = [float(x) for x in parts]
        except ValueError:
            raise ValueError("%s必须是 3 个 0～255 的数字" % label)
        if any(not (0 <= v <= 255) for v in vals):
            raise ValueError("%s的每个分量应在 0～255 之间" % label)
        return tuple(round(v / 255.0, 4) for v in vals)

    def _read_toc_level_styles(self):
        """读取 5 行级别样式；不合法时抛 ValueError（带中文说明）。"""
        unit = self._toc_unit_name()
        styles = {}
        for i, row in enumerate(self.toc2_level_vars, 1):
            try:
                sz = float(row["size"].get())
            except (TypeError, ValueError):
                raise ValueError("第 %d 级的字号、缩进量、行距都必须是数字" % i)
            indent = self._to_pt(row["indent"].get(), "第 %d 级缩进量" % i)
            try:
                leading = float(row["leading"].get())
            except (TypeError, ValueError):
                raise ValueError("第 %d 级的字号、缩进量、行距都必须是数字" % i)
            if not (4 <= sz <= 72):
                raise ValueError("第 %d 级字号应在 4～72 pt 之间" % i)
            if not (0 <= indent <= 500):
                raise ValueError("第 %d 级缩进量应在 0～500 pt 之间" % i)
            if not (4 <= leading <= 200):
                raise ValueError("第 %d 级行距应在 4～200 pt 之间" % i)
            if leading < sz * 1.05 - 1e-6:
                raise ValueError("第 %d 级行距 %.2g pt 小于字号的 1.05 倍（约 %.1f pt），多行标题会重叠；请调大行距"
                                 % (i, leading, sz * 1.05))
            font = row["font"].get()
            styles[i] = {
                "size": sz,
                "bold": bool(row["bold"].get()),
                "indent": indent,
                "leading": leading,
                "dots": bool(row["dots"].get()),
                "font": None if font in ("", "（用全局字体）") else font,
                "color": self._parse_toc_color(row["color"].get(), "第 %d 级颜色" % i),
                "align": core.TOC_ALIGN_MAP.get((row["align"].get() or "左对齐").strip(), "left"),
                "enabled": bool(row["enabled"].get()),
            }
        if not any(st["enabled"] for st in styles.values()):
            raise ValueError("各级都被取消勾选，目录会是空的；请至少启用一级")
        return styles

    def _toc_params(self):
        """把界面参数收成一个字典，直接喂给 core.bookmarks_to_toc。"""
        try:
            size = float(self.toc2_size.get())
        except (TypeError, ValueError):
            raise ValueError("基础字号必须是 6～24 之间的数字")
        if not (6 <= size <= 24):
            raise ValueError("基础字号必须是 6～24 之间的数字")
        level_styles = self._read_toc_level_styles()
        zoom_mode, zoom_pct = self._zoom_pick(self.toc2_zoom_mode, self.toc2_zoom_pct, "条目")
        margins = {}
        for name in ("上", "下", "左", "右"):
            margins[name] = self._to_pt(self.toc2_margin[name].get(), "%s边距" % name)
        try:
            insert_at = int(float(self.toc2_insert.get()))
        except (TypeError, ValueError):
            raise ValueError("插入位置必须是整数页码")
        if insert_at < 1:
            raise ValueError("插入位置从第 1 页起")
        page = self.toc2_page.get()
        page_size = "自动" if page.startswith("自动") else page
        return dict(
            heading=(self.toc2_heading.get() or "目  录"),
            font=self.toc2_font.get(),
            size=size,
            link_style=bool(self.toc2_link.get()),
            level_styles=level_styles,
            zoom_mode=zoom_mode, percent=zoom_pct,
            page_size=page_size, orientation=self.toc2_orient.get(),
            margin_left=margins["左"], margin_right=margins["右"],
            margin_top=margins["上"], margin_bottom=margins["下"],
            dot_style=self.toc2_dot.get(),
            heading_align=(self.toc2_head_align.get() or "居中"),
            count_toc_pages=self.toc2_count.get().startswith("目录页计入"),
            insert_at=insert_at,
            separate=bool(self.toc2_sep.get()),
        )

    def do_toc_from_bookmarks(self):
        pdf = self.toc2_pdf.get().strip()
        if not pdf:
            self._set_status(self.status2, "请先选择 PDF", ok=False)
            return
        try:
            params = self._toc_params()
        except ValueError as e:
            self._set_status(self.status2, "✘ " + str(e), ok=False)
            return
        out = self.toc2_out.get().strip()
        if not out:
            self._default_toc2_out()
            out = self.toc2_out.get()
        if not out:
            self._set_status(self.status2, "请指定输出 PDF", ok=False)
            return

        def work():
            return core.bookmarks_to_toc(pdf, out, **params)

        def done(k):
            if params["separate"]:
                msg = "✔ 完成：生成 %d 页目录，另存为独立文件（不含正文）\n输出：%s" % (k, out)
            else:
                msg = ("✔ 完成：生成 %d 页带超链接的目录，插入到第 %d 页起（点击条目/页码可跳转）\n输出：%s"
                       % (k, params["insert_at"], out))
            self._set_status(self.status2, msg, ok=True)

        self._run_async(self.btn2, self.status2, work, done, out_var=self.toc2_out)

    def preview_toc(self):
        """把目录单独渲染到临时文件并用系统阅读器打开（不写正文，速度快）。"""
        pdf = self.toc2_pdf.get().strip()
        if not pdf:
            self._set_status(self.status2, "请先选择 PDF", ok=False)
            return
        try:
            params = self._toc_params()
            params["separate"] = True
            folder = tempfile.mkdtemp(prefix="目录预览_")
            path = os.path.join(folder, "目录预览.pdf")
            core.bookmarks_to_toc(pdf, path, **params)
        except Exception as e:
            self._set_status(self.status2, "✘ 预览失败：%s" % e, ok=False)
            return
        self._toc_preview_path = path
        try:
            os.startfile(path)
        except Exception:
            pass
        self._set_status(self.status2, "✔ 预览已生成（仅目录页，供核对版式）：%s" % path, ok=True)

    # ------------------------------------------------------------ 配置保存 / 删除
    def _toc_state(self):
        """收集当前界面参数（全部保存为界面上的原始字符串，便于原样回填）。"""
        return {
            "heading": self.toc2_heading.get(), "font": self.toc2_font.get(),
            "size": self.toc2_size.get(), "link": bool(self.toc2_link.get()),
            "head_align": self.toc2_head_align.get(),
            "zoom_mode": self.toc2_zoom_mode.get(), "zoom_pct": self.toc2_zoom_pct.get(),
            "unit": self.toc2_unit.get(), "factor": self.toc2_factor.get(),
            "dot": self.toc2_dot.get(), "count": self.toc2_count.get(),
            "page": self.toc2_page.get(), "orient": self.toc2_orient.get(),
            "margins": {k: v.get() for k, v in self.toc2_margin.items()},
            "insert_at": self.toc2_insert.get(), "separate": bool(self.toc2_sep.get()),
            "levels": [{k: (v.get() if k != "enabled" and k != "bold" and k != "dots" else bool(v.get()))
                        for k, v in row.items()} for row in self.toc2_level_vars],
        }

    def _apply_toc_state(self, data):
        """把一套配置回填到界面。"""
        if not isinstance(data, dict):
            raise ValueError("配置内容不是一个字典")
        self._toc_loading = True
        try:
            for key, var in (("heading", self.toc2_heading), ("font", self.toc2_font),
                             ("size", self.toc2_size), ("zoom_mode", self.toc2_zoom_mode),
                             ("zoom_pct", self.toc2_zoom_pct), ("unit", self.toc2_unit),
                             ("factor", self.toc2_factor), ("dot", self.toc2_dot),
                             ("count", self.toc2_count), ("page", self.toc2_page),
                             ("orient", self.toc2_orient), ("insert_at", self.toc2_insert),
                             ("head_align", self.toc2_head_align)):
                if key in data and data[key] is not None:
                    var.set(str(data[key]))
            if "link" in data:
                self.toc2_link.set(bool(data["link"]))
            if "separate" in data:
                self.toc2_sep.set(bool(data["separate"]))
            margins = data.get("margins") or {}
            for name, var in self.toc2_margin.items():
                if name in margins:
                    var.set(str(margins[name]))
            levels = data.get("levels") or []
            for row, src in zip(self.toc2_level_vars, levels):
                if not isinstance(src, dict):
                    continue
                for key in ("size", "indent", "leading", "font", "color", "name", "align"):
                    if key in src and src[key] is not None:
                        row[key].set(str(src[key]))
                for key in ("bold", "dots", "enabled"):
                    if key in src:
                        row[key].set(bool(src[key]))
        finally:
            self._toc_loading = False
        self._toc_unit_prev = self._toc_unit_name()
        self._toc_indent_head.configure(text="缩进量 (%s)" % self._toc_unit_prev)
        self._toc_margin_head.configure(text="边距 (%s)" % self._toc_unit_prev)
        self._on_toc_sep()
        self._sync_zoom_pct(self.toc2_zoom_mode, self.toc2_zoom_spin)

    def _refresh_toc_presets(self):
        try:
            names = sorted(core.load_toc_presets().keys())
        except Exception:
            names = []
        self.toc2_preset_cb.configure(values=names)
        if self.toc2_preset.get() not in names:
            self.toc2_preset.set(names[0] if names else "")

    def save_toc_preset_dialog(self):
        name = simpledialog.askstring("保存目录配置", "配置名（同名覆盖）：",
                                      initialvalue=self.toc2_preset.get() or "我的目录样式",
                                      parent=self)
        if not name:
            return
        try:
            core.save_toc_preset(name, self._toc_state())
        except Exception as e:
            messagebox.showerror("保存失败", str(e), parent=self)
            return
        self.toc2_preset.set(name.strip())
        self._refresh_toc_presets()
        self._set_status(self.status2, "✔ 已保存配置“%s”，下次可直接载入" % name.strip(), ok=True)

    def load_toc_preset(self):
        name = self.toc2_preset.get()
        if not name:
            self._set_status(self.status2, "还没有保存过配置", ok=False)
            return
        data = core.load_toc_presets().get(name)
        if data is None:
            self._set_status(self.status2, "配置“%s”不存在" % name, ok=False)
            self._refresh_toc_presets()
            return
        try:
            self._apply_toc_state(data)
        except Exception as e:
            self._set_status(self.status2, "✘ 载入失败：%s" % e, ok=False)
            return
        self._set_status(self.status2, "✔ 已载入配置“%s”" % name, ok=True)

    def delete_toc_preset(self):
        name = self.toc2_preset.get()
        if not name:
            self._set_status(self.status2, "请先在左侧选择一个配置", ok=False)
            return
        if not messagebox.askyesno("删除配置", "确定删除配置“%s”？" % name, parent=self):
            return
        ok = core.delete_toc_preset(name)
        self._refresh_toc_presets()
        self._set_status(self.status2, "已删除配置“%s”" % name if ok else "配置“%s”已不存在" % name,
                         ok=True)

    # ================================================== 页签4：纸张与页码（A4·Letter + 连续页码）
    def _build_tab_convert(self):
        t = self._new_tab()
        self.nb.add(t, text="  纸张与页码  ")

        # ---------------- 一、A4 / Letter 转换 ----------------
        f1 = RoundCard(t, title=" 一、纸张转换：A4 / Letter ", padding=(4, 4))
        f1.grid(row=0, column=0, columnspan=4, sticky="ew", padx=8, pady=(6, 4))
        f1.body.columnconfigure(1, weight=1)

        self.conv_pdf = tk.StringVar()
        self.conv_target = tk.StringVar(value="A4")
        self.conv_out = tk.StringVar()

        self._file_row(f1.body, 0, "原 PDF", self.conv_pdf,
                       lambda: self._pick_pdf(self.conv_pdf, self._default_conv_out), "选择…")

        rb = ttk.Frame(f1.body)
        rb.grid(row=1, column=0, columnspan=4, sticky="w", padx=18, pady=(0, 2))
        ttk.Radiobutton(rb, text="A4（210 × 297 mm）", variable=self.conv_target, value="A4",
                        command=self._default_conv_out).pack(side="left", padx=(0, 28))
        ttk.Radiobutton(rb, text="Letter（8.5 × 11 in）", variable=self.conv_target, value="Letter",
                        command=self._default_conv_out).pack(side="left")

        ttk.Label(f1.body, text="页面等比缩放并居中到目标纸张，不裁剪、不变形；横版页面保持横版；原有书签保留。",
                  style="Muted.TLabel", wraplength=880, justify="left").grid(
            row=2, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 2))

        self._file_row(f1.body, 3, "输出 PDF", self.conv_out,
                       lambda: self._browse_save(self.conv_out, "保存为", "转换.pdf", [("PDF", "*.pdf")]), "另存…")

        self.btn4 = ttk.Button(f1.body, text="开始转换", style="Accent.TButton", command=self.do_convert)
        self.btn4.grid(row=4, column=0, columnspan=4, pady=(3, 1))
        self.status4 = tk.Label(f1.body, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=880, justify="left")
        self.status4.grid(row=5, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 2))

        # ---------------- 二、连续页码 ----------------
        f2 = RoundCard(t, title=" 二、连续页码 ", padding=(4, 4))
        f2.grid(row=1, column=0, columnspan=4, sticky="ew", padx=8, pady=(4, 8))
        f2.body.columnconfigure(1, weight=1)

        self.pn_pdf = tk.StringVar()
        self.pn_fmt = tk.StringVar(value="第 {n} 页 共 {total} 页")
        self.pn_start = tk.StringVar(value="1")
        self.pn_size = tk.StringVar(value="9")
        self.pn_pos = tk.StringVar(value="底部居中")
        self.pn_margin = tk.StringVar(value="24")
        self.pn_skip = tk.BooleanVar(value=False)
        self.pn_out = tk.StringVar()

        self._file_row(f2.body, 0, "PDF", self.pn_pdf,
                       lambda: self._pick_pdf(self.pn_pdf, self._default_pn_out), "选择…")

        box = RoundCard(f2.body, title=" 页码设置 ", padding=(4, 6))
        box.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 2))
        for c in (1, 3, 5):
            box.body.columnconfigure(c, weight=1)

        ttk.Label(box.body, text="格式").grid(row=0, column=0, sticky="e", padx=(14, 6), pady=6)
        RoundCombo(box.body, textvariable=self.pn_fmt, width=24,
                     values=["第 {n} 页 共 {total} 页", "{n} / {total}", "第 {n} 页", "- {n} -", "{n}"]).grid(
            row=0, column=1, sticky="w", pady=6)
        ttk.Label(box.body, text="起始页码").grid(row=0, column=2, sticky="e", padx=(16, 6), pady=6)
        RoundSpin(box.body, from_=1, to=99999, textvariable=self.pn_start, width=8).grid(row=0, column=3, sticky="w", pady=6)
        ttk.Label(box.body, text="字号 (pt)").grid(row=0, column=4, sticky="e", padx=(16, 6), pady=6)
        RoundSpin(box.body, from_=5, to=24, textvariable=self.pn_size, width=8).grid(row=0, column=5, sticky="w", pady=6)

        ttk.Label(box.body, text="位置").grid(row=1, column=0, sticky="e", padx=(14, 6), pady=6)
        RoundCombo(box.body, textvariable=self.pn_pos, values=[x[0] for x in POS_LABELS],
                     state="readonly", width=10).grid(row=1, column=1, sticky="w", pady=6)
        ttk.Label(box.body, text="边距 (pt)").grid(row=1, column=2, sticky="e", padx=(16, 6), pady=6)
        RoundSpin(box.body, from_=0, to=200, textvariable=self.pn_margin, width=8).grid(row=1, column=3, sticky="w", pady=6)
        RoundCheck(box.body, text="跳过第 1 页（封面）", variable=self.pn_skip).grid(
            row=1, column=4, columnspan=2, sticky="w", padx=(16, 6), pady=6)

        ttk.Label(f2.body, text="格式里 {n} 是当前页码、{total} 是总页数。若标题已居中放在页脚，页码建议选“顶部靠右”或“底部靠右”，避免重叠。",
                  style="Muted.TLabel", wraplength=880, justify="left").grid(
            row=2, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 2))

        self._file_row(f2.body, 3, "输出 PDF", self.pn_out,
                       lambda: self._browse_save(self.pn_out, "保存为", "页码.pdf", [("PDF", "*.pdf")]), "另存…")

        self.btn5 = ttk.Button(f2.body, text="添加连续页码", style="Accent.TButton", command=self.do_pagenum)
        self.btn5.grid(row=4, column=0, columnspan=4, pady=(3, 1))
        self.status5 = tk.Label(f2.body, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=880, justify="left")
        self.status5.grid(row=5, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 2))

        # ---------------- 三、删除空白页 ----------------
        f3 = RoundCard(t, title=" 三、删除空白页 ", padding=(4, 4))
        f3.grid(row=2, column=0, columnspan=4, sticky="ew", padx=8, pady=(0, 8))
        f3.body.columnconfigure(1, weight=1)

        self.blank_pdf = tk.StringVar()
        self.blank_mode = tk.StringVar(value="all")
        self.blank_out = tk.StringVar()

        self._file_row(f3.body, 0, "PDF", self.blank_pdf,
                       lambda: self._pick_pdf(self.blank_pdf, self._default_blank_out), "选择…")

        row1 = ttk.Frame(f3.body)
        row1.grid(row=1, column=0, columnspan=4, sticky="ew", padx=(18, 12), pady=(0, 2))
        row1.columnconfigure(4, weight=1)
        ttk.Radiobutton(row1, text="全部空白页", variable=self.blank_mode, value="all").grid(
            row=0, column=0, sticky="w", padx=(0, 14), pady=4)
        ttk.Radiobutton(row1, text="仅末尾", variable=self.blank_mode, value="trailing").grid(
            row=0, column=1, sticky="w", padx=(0, 18), pady=4)
        ttk.Label(row1, text="输出 PDF").grid(row=0, column=2, sticky="e", padx=(0, 8), pady=4)
        RoundEntry(row1, textvariable=self.blank_out).grid(row=0, column=3, columnspan=2, sticky="ew", pady=4)
        ttk.Button(row1, text="另存…", width=8,
                   command=lambda: self._browse_save(self.blank_out, "保存为", "去空白页.pdf",
                                                     [("PDF", "*.pdf")])).grid(
            row=0, column=5, padx=(6, 0), pady=4)

        row2 = ttk.Frame(f3.body)
        row2.grid(row=2, column=0, columnspan=4, sticky="ew", padx=(18, 12), pady=(2, 2))
        self.btn_blank = ttk.Button(row2, text="删除空白页", style="Accent.TButton", width=14,
                                    command=self.do_blank_remove)
        self.btn_blank.pack(side="left")
        self.status_blank = tk.Label(row2, text="空白页＝无文字、无注释、无图像；有书签跳转到的空白页会保留。",
                                     bg=CARD, fg=MUTED, font=(self.ui_font, 9),
                                     justify="left", anchor="w", wraplength=700)
        self.status_blank.pack(side="left", padx=(12, 0))

    def _default_blank_out(self):
        p = self.blank_pdf.get().strip()
        if p:
            stem = os.path.splitext(os.path.basename(p))[0]
            self.blank_out.set(os.path.join(os.path.dirname(p), stem + "_去空白页.pdf"))

    def do_blank_remove(self):
        pdf = self.blank_pdf.get().strip()
        if not pdf:
            self._set_status(self.status_blank, "请先选择 PDF", ok=False)
            return
        if not self.blank_out.get().strip():
            self._default_blank_out()
        out = self.blank_out.get().strip()
        mode = self.blank_mode.get()

        def work():
            return core.remove_blank_pages(pdf, out, mode=mode)

        def done(res):
            text = core.format_blank_report(res)
            self._set_status(self.status_blank, "✔ " + text.replace("\n", "　") + "\n输出：" + out, ok=True)
            self._show_report_window("删除空白页结果", text + "\n\n输出：" + out)

        self._run_async(self.btn_blank, self.status_blank, work, done, out_var=self.blank_out)

    def _default_conv_out(self):
        p = self.conv_pdf.get().strip()
        if p:
            stem = os.path.splitext(os.path.basename(p))[0]
            self.conv_out.set(os.path.join(os.path.dirname(p), "%s_%s.pdf" % (stem, self.conv_target.get())))

    def do_convert(self):
        pdf = self.conv_pdf.get().strip()
        out = self.conv_out.get().strip()
        if not pdf:
            self._set_status(self.status4, "请先选择 PDF", ok=False)
            return
        if not out:
            self._default_conv_out()
            out = self.conv_out.get()
        target = self.conv_target.get()

        def work():
            return core.convert_page_size(pdf, out, target=target)

        self._run_async(self.btn4, self.status4, work, lambda n: self._set_status(
            self.status4, "✔ 完成：%d 页已转换为 %s（等比缩放、居中、书签保留）\n输出：%s" % (n, target, out), ok=True),
            out_var=self.conv_out)

    def _default_pn_out(self):
        p = self.pn_pdf.get().strip()
        if p:
            stem = os.path.splitext(os.path.basename(p))[0]
            self.pn_out.set(os.path.join(os.path.dirname(p), stem + "_页码.pdf"))

    def do_pagenum(self):
        pdf = self.pn_pdf.get().strip()
        out = self.pn_out.get().strip()
        if not pdf:
            self._set_status(self.status5, "请先选择 PDF", ok=False)
            return
        if not out:
            self._default_pn_out()
            out = self.pn_out.get()
        try:
            start = int(float(self.pn_start.get()))
            size = float(self.pn_size.get())
            margin = float(self.pn_margin.get())
        except ValueError:
            self._set_status(self.status5, "起始页码/字号/边距必须是数字", ok=False)
            return
        pos = dict(POS_LABELS).get(self.pn_pos.get(), "bottom-center")
        fmt = self.pn_fmt.get()
        skip = bool(self.pn_skip.get())

        def work():
            return core.add_page_numbers(pdf, out, fmt=fmt, start=start, font="宋体", size=size,
                                         position=pos, margin=margin, skip_first=skip)

        self._run_async(self.btn5, self.status5, work, lambda n: self._set_status(
            self.status5, "✔ 完成：已为 %d 页添加页码（%s，位置：%s）\n输出：%s" % (n, fmt, self.pn_pos.get(), out), ok=True),
            out_var=self.pn_out)

    # ================================================================== 页签3：书签 & 链接
    def _build_tab_bookmarks(self):
        t = self._new_tab()
        self.nb.add(t, text="  书签 & 链接  ")

        self.bm_pdf = tk.StringVar()
        self.bm_panel = tk.BooleanVar(value=True)
        self.bm_out = tk.StringVar()
        self.link_r = tk.StringVar(value="0")
        self.link_g = tk.StringVar(value="0")
        self.link_b = tk.StringVar(value="255")

        self._file_row(t, 0, "PDF（书签/链接）", self.bm_pdf,
                       lambda: self._pick_pdf(self.bm_pdf, self._default_bm_out), "选择…")

        box = RoundCard(t, title=" 书签操作 ", padding=(4, 8))
        box.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(8, 4))

        ttk.Label(box.body, text="缩放", width=8).grid(row=0, column=0, sticky="e", padx=(14, 6), pady=5)
        self.bm_zoom_mode = tk.StringVar(value=core.ZOOM_DEFAULT)
        self.bm_zoom_pct = tk.StringVar(value="100")
        zf = ttk.Frame(box.body, style="Card.TFrame")
        zf.grid(row=0, column=1, sticky="w", pady=5, padx=(0, 10))
        RoundCombo(zf, textvariable=self.bm_zoom_mode, values=core.ZOOM_MODES,
                     state="readonly", width=10).pack(side="left")
        self.bm_zoom_spin = RoundSpin(zf, from_=1, to=6400, increment=5, width=6,
                                        textvariable=self.bm_zoom_pct)
        self.bm_zoom_spin.pack(side="left", padx=(6, 2))
        tk.Label(zf, text="%", bg=CARD, fg=TEXT, font=(self.ui_font, 10)).pack(side="left")
        self.btn_bm_zoom = ttk.Button(box.body, text="应用书签缩放", width=16, command=self.do_bm_inherit_zoom)
        self.btn_bm_zoom.grid(row=0, column=2, sticky="w", pady=5, padx=(0, 10))
        ttk.Label(box.body, text="全部书签按所选方式设置跳转缩放：承前缩放＝跳到位置但保留你当前的放大比例；其余五种把打开后的比例固定成该模式。",
                  style="Muted.TLabel", wraplength=430, justify="left").grid(
            row=0, column=3, columnspan=2, sticky="w", pady=5, padx=(0, 10))
        self.bm_zoom_mode.trace_add("write", lambda *_: self._sync_zoom_pct(self.bm_zoom_mode, self.bm_zoom_spin))

        ttk.Label(box.body, text="展开/折叠", width=8).grid(row=1, column=0, sticky="e", padx=(14, 6), pady=5)
        bf = ttk.Frame(box.body, style="Card.TFrame")
        bf.grid(row=1, column=1, columnspan=2, sticky="w", pady=5, padx=(0, 10))
        self.btn_bm_expand = ttk.Button(bf, text="一键全部展开", width=14, command=lambda: self.do_bm_expanded(True))
        self.btn_bm_expand.pack(side="left")
        self.btn_bm_collapse = ttk.Button(bf, text="一键全部折叠", width=14, command=lambda: self.do_bm_expanded(False))
        self.btn_bm_collapse.pack(side="left", padx=(8, 0))
        ttk.Label(box.body, text="展开/折叠全部层级；同时把文档打开时的默认状态设为在左侧显示书签面板。",
                  style="Muted.TLabel", wraplength=430, justify="left").grid(
            row=1, column=3, columnspan=2, sticky="w", pady=5)
        RoundCheck(box.body, text="打开文档时自动显示书签面板（书签栏）", variable=self.bm_panel).grid(
            row=2, column=1, columnspan=3, sticky="w", pady=(0, 2))

        lbox = RoundCard(t, title=" 书签清理 ", padding=(4, 6))
        lbox.grid(row=2, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        self.bm_del_plain = tk.BooleanVar(value=False)

        ttk.Label(lbox.body, text="外部链接", width=8).grid(row=0, column=0, sticky="e", padx=(14, 6), pady=3)
        self.btn_bm_del_ext = ttk.Button(lbox.body, text="一键删除书签外部链接", width=20, command=self.do_bm_del_external)
        self.btn_bm_del_ext.grid(row=0, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox.body, text="去掉书签上的网址/外部文件跳转（URI、GoToR、Launch 等），书签标题保留。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=0, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        ttk.Label(lbox.body, text="无效书签", width=8).grid(row=1, column=0, sticky="e", padx=(14, 6), pady=3)
        self.btn_bm_del_invalid = ttk.Button(lbox.body, text="一键删除无效书签", width=20, command=self.do_bm_del_invalid)
        self.btn_bm_del_invalid.grid(row=1, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox.body, text="删除目标页不存在/越界、命名目标失效、动作损坏的书签，并自动重算书签层级计数。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=1, column=2, columnspan=2, sticky="w", pady=3, padx=(0, 8))
        RoundCheck(lbox.body, text="同时删除只有标题、无跳转目标的书签", variable=self.bm_del_plain).grid(
            row=1, column=4, sticky="w", pady=3, padx=(0, 8))

        ttk.Label(lbox.body, text="未知动作", width=8).grid(row=2, column=0, sticky="e", padx=(14, 6), pady=3)
        self.btn_bm_del_unknown = ttk.Button(lbox.body, text="一键删除未知动作书签", width=20, command=self.do_bm_del_unknown)
        self.btn_bm_del_unknown.grid(row=2, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox.body, text="删除动作类型不是 GoTo/URI/GoToR/Named 的书签（如 JavaScript 等脚本动作）。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=2, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        mbox = RoundCard(t, title=" 链接管理 · 书签&链接审计 ", padding=(4, 6))
        mbox.grid(row=3, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        # 下面沿用 lbox.body 变量名，保持原有布局代码不变（指向卡片内容区）
        lbox = mbox.body

        # 1) 链接缩放
        ttk.Label(lbox, text="链接缩放", width=8).grid(row=0, column=0, sticky="e", padx=(14, 6), pady=4)
        self.link_zoom_mode = tk.StringVar(value=core.ZOOM_DEFAULT)
        self.link_zoom_pct = tk.StringVar(value="100")
        lzf = ttk.Frame(lbox, style="Card.TFrame")
        lzf.grid(row=0, column=1, sticky="w", pady=3, padx=(0, 8))
        RoundCombo(lzf, textvariable=self.link_zoom_mode, values=core.ZOOM_MODES,
                     state="readonly", width=10).pack(side="left")
        self.link_zoom_spin = RoundSpin(lzf, from_=1, to=6400, increment=5, width=6,
                                          textvariable=self.link_zoom_pct)
        self.link_zoom_spin.pack(side="left", padx=(6, 2))
        tk.Label(lzf, text="%", bg=CARD, fg=TEXT, font=(self.ui_font, 10)).pack(side="left")
        self.btn_link_zoom = ttk.Button(lzf, text="应用链接缩放", width=14, command=self.do_link_zoom)
        self.btn_link_zoom.pack(side="left", padx=(8, 0))
        ttk.Label(lbox, text="只改内部链接的跳转缩放到所选方式，保留目标页与位置；不改颜色。",
                  style="Muted.TLabel", wraplength=300, justify="left").grid(
            row=0, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))
        self.link_zoom_mode.trace_add("write", lambda *_: self._sync_zoom_pct(self.link_zoom_mode, self.link_zoom_spin))

        # 2) 链接颜色（任意 RGB）
        ttk.Label(lbox, text="链接颜色", width=8).grid(row=1, column=0, sticky="e", padx=(14, 6), pady=4)
        cf = ttk.Frame(lbox, style="Card.TFrame")
        cf.grid(row=1, column=1, sticky="w", pady=3, padx=(0, 8))
        for ch, var in (("R", self.link_r), ("G", self.link_g), ("B", self.link_b)):
            tk.Label(cf, text=ch, bg=CARD, fg=TEXT, font=(self.ui_font, 10)).pack(side="left")
            RoundSpin(cf, from_=0, to=255, increment=1, textvariable=var, width=4).pack(side="left", padx=(2, 7))
            var.trace_add("write", self._update_link_swatch)
        self.btn_link_color = ttk.Button(cf, text="应用链接颜色", width=14, command=self.do_link_color)
        self.btn_link_color.pack(side="left", padx=(2, 0))
        self.link_swatch = tk.Label(cf, width=3, bg="#0000ff", relief="solid", borderwidth=1)
        self.link_swatch.pack(side="left", padx=(8, 0))
        ttk.Label(lbox, text="按 RGB（0～255）设置有效链接颜色，默认正蓝 0,0,255；右侧方块可预览。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=1, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        # 3) 无效清理
        ttk.Label(lbox, text="无效清理", width=8).grid(row=2, column=0, sticky="e", padx=(14, 6), pady=4)
        self.btn_link_clean = ttk.Button(lbox, text="一键删除无效链接", width=20, command=self.do_link_clean)
        self.btn_link_clean.grid(row=2, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox, text="删除目标失效的无效链接；有效链接保持原样。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=2, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        # 4) 书签&链接审计
        ttk.Label(lbox, text="书签审计", width=8).grid(row=3, column=0, sticky="e", padx=(14, 6), pady=4)
        self.btn_audit = ttk.Button(lbox, text="审计书签和链接", width=20, command=self.do_audit)
        self.btn_audit.grid(row=3, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox, text="逐条检查书签与链接是否有效，弹窗查看并保存 TXT 报告。",
                  style="Muted.TLabel", wraplength=325, justify="left").grid(
            row=3, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        ttk.Label(lbox, text="文档检测", width=8).grid(row=4, column=0, sticky="e", padx=(14, 6), pady=4)
        self.btn_detect = ttk.Button(lbox, text="检测批注与失效引用", width=20, command=self.do_detect_doc)
        self.btn_detect.grid(row=4, column=1, sticky="w", pady=3, padx=(0, 8))
        ttk.Label(lbox, text="统计批注数量/类型，并扫描“错误！未找到引用源”等 Word 失效引用文字；只读不改文件。",
                  style="Muted.TLabel", wraplength=480, justify="left").grid(
            row=4, column=2, columnspan=3, sticky="w", pady=3, padx=(0, 8))

        ttk.Label(t, text="提示：处理结果另存为新 PDF，原文件不会被改动；如输出路径与原文件相同则覆盖原文件（建议先另存）。书签清理按钮的结果默认保存在原文件同目录。",
                  style="Muted.TLabel", wraplength=880, justify="left").grid(
            row=4, column=0, columnspan=4, sticky="w", padx=20, pady=(0, 4))

        self._file_row(t, 5, "输出 PDF", self.bm_out,
                       lambda: self._browse_save(self.bm_out, "保存为", "书签管理.pdf", [("PDF", "*.pdf")]), "另存…")

        self.status6 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=880, justify="left")
        self.status6.grid(row=6, column=0, columnspan=4, sticky="w", padx=20, pady=(8, 6))

    def _default_bm_out(self):
        p = self.bm_pdf.get().strip()
        if p:
            self.bm_out.set(os.path.join(os.path.dirname(p), os.path.splitext(os.path.basename(p))[0] + "_书签管理.pdf"))

    def _bm_prepare(self):
        pdf = self.bm_pdf.get().strip()
        if not pdf:
            self._set_status(self.status6, "请先选择 PDF", ok=False)
            return None, None
        out = self.bm_out.get().strip()
        if not out:
            self._default_bm_out()
            out = self.bm_out.get()
        return pdf, out

    def do_bm_inherit_zoom(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return
        show_panel = bool(self.bm_panel.get())
        try:
            mode, pct = self._zoom_pick(self.bm_zoom_mode, self.bm_zoom_pct, "书签")
        except ValueError as e:
            self._set_status(self.status6, "✘ " + str(e), ok=False)
            return

        def work():
            return core.bookmarks_inherit_zoom(pdf, out, show_panel=show_panel, mode=mode, percent=pct)

        word = mode if mode != "百分比" else "百分比 %g%%" % pct
        self._run_async(self.btn_bm_zoom, self.status6, work, lambda n: self._set_status(
            self.status6, "✔ 完成：%d 条书签已按“%s”设置跳转缩放\n输出：%s" % (n, word, out), ok=True),
            out_var=self.bm_out)

    def do_bm_expanded(self, expand):
        pdf, out = self._bm_prepare()
        if not pdf:
            return
        btn = self.btn_bm_expand if expand else self.btn_bm_collapse
        show_panel = bool(self.bm_panel.get())

        def work():
            return core.set_bookmarks_expanded(pdf, out, expand=expand, show_panel=show_panel)

        word = "展开" if expand else "折叠"
        self._run_async(btn, self.status6, work, lambda n: self._set_status(
            self.status6, "✔ 完成：已一键%s全部书签（共 %d 条）\n输出：%s" % (word, n, out), ok=True),
            out_var=self.bm_out)

    def _link_rgb(self):
        vals = []
        for name, var in (("R", self.link_r), ("G", self.link_g), ("B", self.link_b)):
            txt = var.get().strip()
            try:
                v = int(float(txt))
            except Exception:
                raise ValueError("%s 必须是 0～255 的整数" % name)
            if v < 0 or v > 255:
                raise ValueError("%s 必须在 0～255 之间" % name)
            vals.append(v)
        return tuple(vals)

    def _update_link_swatch(self, *_):
        try:
            rgb = self._link_rgb()
            self.link_swatch.configure(bg="#%02x%02x%02x" % rgb)
        except Exception:
            pass

    def do_link_zoom(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return

        try:
            mode, pct = self._zoom_pick(self.link_zoom_mode, self.link_zoom_pct, "链接")
        except ValueError as e:
            self._set_status(self.status6, "✘ " + str(e), ok=False)
            return
        word = mode if mode != "百分比" else "百分比 %g%%" % pct

        def work():
            return core.links_inherit_zoom(pdf, out, mode=mode, percent=pct)

        def done(st):
            if st["total"] == 0:
                msg = "✔ 完成：文档中没有链接注解（Link），已另存副本。\n输出：%s" % out
            elif st["internal"] == 0:
                msg = ("✔ 完成：共检查 %d 条链接，其中没有内部跳转链接（外部链接无需缩放），颜色未改动。\n输出：%s"
                       % (st["total"], out))
            else:
                msg = ("✔ 完成：共检查 %d 条链接，其中 %d 条内部链接已按“%s”设置缩放"
                       "（%d 条原有缩放被改写；其余 %d 条外部链接或无效链接未改动，颜色保持不变）\n输出：%s"
                       % (st["total"], st["internal"], word, st["zoom_changed"],
                          st["total"] - st["internal"], out))
            self._set_status(self.status6, msg, ok=True)

        self._run_async(self.btn_link_zoom, self.status6, work, done, out_var=self.bm_out)

    def do_link_color(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return
        try:
            rgb = self._link_rgb()
        except ValueError as e:
            self._set_status(self.status6, "✘ " + str(e), ok=False)
            return

        def work():
            return core.links_set_color(pdf, out, color=rgb)

        def done(st):
            if st["total"] == 0:
                msg = "✔ 完成：文档中没有链接注解（Link），已另存副本。\n输出：%s" % out
            else:
                msg = ("✔ 完成：%d 条有效链接的颜色已设为 RGB(%d,%d,%d)；%d 条无效链接未改动（跳转/缩放保持不变）\n输出：%s"
                       % (st["colored"], rgb[0], rgb[1], rgb[2], st["total"] - st["colored"], out))
            self._set_status(self.status6, msg, ok=True)

        self._run_async(self.btn_link_color, self.status6, work, done, out_var=self.bm_out)

    def do_link_clean(self):
        pdf, out = self._bm_prepare()
        if not pdf:
            return

        def work():
            return core.remove_invalid_links(pdf, out)

        def done(st):
            if st["removed"] == 0:
                msg = "✔ 完成：检查 %d 条链接，未发现无效链接，全部保留。\n输出：%s" % (st["total"], out)
            else:
                samples = []
                for it in st["removed_items"][:3]:
                    samples.append("第%d页第%d个链接：%s" % (it["page"], it["link_index"], it["reason"]))
                extra = "；".join(samples)
                if st["removed"] > 3:
                    extra += " 等"
                msg = ("✔ 完成：检查 %d 条链接，删除 %d 条无效链接，保留 %d 条有效链接。\n已删除示例：%s\n输出：%s"
                       % (st["total"], st["removed"], st["kept"], extra, out))
            self._set_status(self.status6, msg, ok=True)

        self._run_async(self.btn_link_clean, self.status6, work, done, out_var=self.bm_out)

    # ------------------------------------------------------------------ 书签清理
    def _bm_clean_output(self, pdf, suffix):
        stem = os.path.splitext(os.path.basename(pdf))[0]
        return os.path.join(os.path.dirname(pdf), stem + suffix + ".pdf")

    def _bm_clean_prepare(self, suffix):
        pdf = self.bm_pdf.get().strip()
        if not pdf:
            self._set_status(self.status6, "请先选择 PDF", ok=False)
            return None, None, None
        out = self._bm_clean_output(pdf, suffix)
        if os.path.normcase(os.path.abspath(out)) == os.path.normcase(os.path.abspath(pdf)):
            out = self._bm_clean_output(pdf, suffix + "_清理后")
        return pdf, out, os.path.splitext(os.path.basename(pdf))[0]

    @staticmethod
    def _bm_items_text(res, empty_text):
        if not res.get("items"):
            return empty_text
        lines = ["  层级  书签标题                                       说明"]
        lines.append("  " + "-" * 74)
        for it in res["items"][:200]:
            note = it.get("reason") or ("外部动作 %s" % it.get("action", "")) or ""
            title = (it.get("title") or "(无标题)")[:34]
            lines.append("  %-4s  %-34s  %s" % ("  " * (int(it.get("level", 1)) - 1), title, note))
        if len(res["items"]) > 200:
            lines.append("  …… 共 %d 条，仅列出前 200 条" % len(res["items"]))
        return "\n".join(lines)

    def do_bm_del_external(self):
        pdf, out, stem = self._bm_clean_prepare("_无外部链接书签")
        if not pdf:
            return

        def work():
            return core.strip_bookmark_external_links(pdf, out)

        def done(res):
            if res["removed"] == 0:
                msg = "✔ 完成：共 %d 条书签，没有书签带外部链接，已另存副本。\n输出：%s" % (res["total"], out)
                body = "没有书签带外部链接（URI / GoToR / Launch 等），未做改动。"
            else:
                msg = ("✔ 完成：共 %d 条书签，已去掉 %d 条书签的外部链接（标题保留），其余 %d 条未改动。\n输出：%s"
                       % (res["total"], res["removed"], res["kept"], out))
                body = self._bm_items_text(res, "")
            self._set_status(self.status6, msg, ok=True)
            self._show_report_window("书签外部链接清理报告", body + "\n\n输出文件：" + out, "")

        self._run_async(self.btn_bm_del_ext, self.status6, work, done, out_path=out)

    def do_bm_del_invalid(self):
        pdf, out, stem = self._bm_clean_prepare("_无无效书签")
        if not pdf:
            return
        include_plain = bool(self.bm_del_plain.get())

        def work():
            return core.remove_invalid_bookmarks(pdf, out, include_plain=include_plain)

        def done(res):
            if res["removed"] == 0:
                msg = "✔ 完成：共 %d 条书签，未发现无效书签，全部保留。\n输出：%s" % (res["total"], out)
                body = "没有发现无效书签（目标页均存在、命名目标均可解析）。"
            else:
                msg = ("✔ 完成：共 %d 条书签，删除 %d 条无效书签，保留 %d 条。\n输出：%s"
                       % (res["total"], res["removed"], res["kept"], out))
                body = self._bm_items_text(res, "")
            self._set_status(self.status6, msg, ok=True)
            self._show_report_window("无效书签清理报告", body + "\n\n输出文件：" + out, "")

        self._run_async(self.btn_bm_del_invalid, self.status6, work, done, out_path=out)

    def do_bm_del_unknown(self):
        pdf, out, stem = self._bm_clean_prepare("_无未知动作书签")
        if not pdf:
            return

        def work():
            return core.remove_unknown_action_bookmarks(pdf, out)

        def done(res):
            if res["removed"] == 0:
                msg = "✔ 完成：共 %d 条书签，没有未知动作书签，已另存副本。\n输出：%s" % (res["total"], out)
                body = "没有发现未知动作书签。"
            else:
                msg = ("✔ 完成：共 %d 条书签，删除 %d 条未知动作书签，保留 %d 条。\n输出：%s"
                       % (res["total"], res["removed"], res["kept"], out))
                body = self._bm_items_text(res, "")
            self._set_status(self.status6, msg, ok=True)
            self._show_report_window("未知动作书签清理报告", body + "\n\n输出文件：" + out, "")

        self._run_async(self.btn_bm_del_unknown, self.status6, work, done, out_path=out)

    def do_detect_doc(self):
        pdf = self.bm_pdf.get().strip()
        if not pdf:
            self._set_status(self.status6, "请先选择 PDF", ok=False)
            return
        stem = os.path.splitext(os.path.basename(pdf))[0]
        report_path = os.path.join(os.path.dirname(pdf), stem + "_文档检测.txt")

        def work():
            res = core.detect_document(pdf)
            text = core.format_detect_report(res)
            try:
                with open(report_path, "w", encoding="utf-8") as f:
                    f.write(text)
                res["_report_saved"], res["_report_error"] = True, ""
            except Exception as e:   # 写不进去不能假装已保存
                res["_report_saved"], res["_report_error"] = False, str(e)
            return res, text

        def done(pack):
            res, text = pack
            a = res["annots"]
            b = res["bad_refs"]
            if res.get("_report_saved"):
                report_line = "报告：%s" % report_path
            else:
                report_line = "报告未能写入（%s），请检查输出目录权限。" % (res.get("_report_error") or "未知原因")
            self._set_status(
                self.status6,
                "✔ 检测完成：批注 %d 条（%s）；失效引用文字 %d 处。\n%s"
                % (a["total"], "、".join("%s %d" % (k, v) for k, v in a["by_type"].items()) or "无",
                   b["total"], report_line),
                ok=True)
            self._show_report_window("文档检测报告", text,
                                     ("报告已保存：" + report_path) if res.get("_report_saved")
                                     else ("报告未保存：" + (res.get("_report_error") or "")))

        self._run_async(self.btn_detect, self.status6, work, done, out_path=report_path)

    def do_audit(self):
        pdf = self.bm_pdf.get().strip()
        if not pdf:
            self._set_status(self.status6, "请先选择 PDF", ok=False)
            return
        stem = os.path.splitext(os.path.basename(pdf))[0]
        report_path = os.path.join(os.path.dirname(pdf), stem + "_书签链接审计.txt")

        def work():
            return core.audit_bookmarks_links(pdf, report_path)

        def done(res):
            bm = res["bookmarks"]
            lk = res["links"]
            icon = "✔" if res["ok"] else "✘"
            self._set_status(
                self.status6,
                "%s 审计完成：书签 %d 条（有效 %d，无效 %d）；链接 %d 条（有效 %d，无效 %d）\n报告：%s"
                % (icon, bm["total"], bm["valid"], bm["invalid_count"],
                   lk["total"], lk["valid"], lk["invalid_count"], report_path),
                ok=res["ok"])
            self._show_audit_window(res.get("report_text", ""), report_path)

        self._run_async(self.btn_audit, self.status6, work, done, out_path=report_path)

    # ================================================================== 页签6：清理与统计
    def _build_tab_cleanup_stats(self):
        t = self._new_tab()
        self.nb.add(t, text="  清理与统计  ")

        self.sfx_dir = tk.StringVar()
        self.sfx_recursive = tk.BooleanVar(value=True)
        self.sfx_dry = tk.BooleanVar(value=False)
        self.list_file = tk.StringVar()

        box1 = RoundCard(t, title=" 文件批量重命名 ", padding=(4, 6))
        box1.grid(row=0, column=0, columnspan=4, sticky="ew", padx=14, pady=(8, 4))
        box1.body.columnconfigure(1, weight=1)
        ttk.Label(box1.body, text="文件夹").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=6)
        RoundEntry(box1.body, textvariable=self.sfx_dir).grid(row=0, column=1, columnspan=2, sticky="ew", pady=6)
        ttk.Button(box1.body, text="浏览…", width=8, command=self._pick_folder).grid(row=0, column=3, padx=(6, 8), pady=6)
        self.btn_rn = ttk.Button(box1.body, text="一键合规重命名", width=14, command=self.do_ectd_rename)
        self.btn_rn.grid(row=0, column=4, sticky="e", padx=(0, 14), pady=6)
        chk = ttk.Frame(box1.body)
        chk.grid(row=1, column=1, columnspan=2, sticky="w", pady=(0, 4))
        RoundCheck(chk, text="包含子文件夹", variable=self.sfx_recursive).pack(side="left")
        RoundCheck(chk, text="只预览（不改名）", variable=self.sfx_dry).pack(side="left", padx=(16, 0))
        self.btn_rn_low = ttk.Button(box1.body, text="仅英文转小写", width=13,
                                     command=lambda: self.do_ectd_rename(lower_only=True))
        self.btn_rn_low.grid(row=1, column=3, sticky="we", padx=(6, 8), pady=(0, 4))
        self.btn_sfx = ttk.Button(box1.body, text="只改扩展名", width=13, command=self.do_suffix_fix)
        self.btn_sfx.grid(row=1, column=4, sticky="we", padx=(0, 14), pady=(0, 4))
        affix = ttk.Frame(box1.body)
        affix.grid(row=2, column=1, columnspan=2, sticky="w", pady=(2, 2))
        ttk.Label(affix, text="前缀").pack(side="left")
        self.affix_prefix = tk.StringVar()
        RoundEntry(affix, textvariable=self.affix_prefix, width=14).pack(side="left", padx=(6, 16))
        ttk.Label(affix, text="后缀").pack(side="left")
        self.affix_suffix = tk.StringVar()
        RoundEntry(affix, textvariable=self.affix_suffix, width=14).pack(side="left", padx=(6, 0))
        self.btn_affix = ttk.Button(box1.body, text="加前缀/后缀", width=13, command=self.do_add_affix)
        self.btn_affix.grid(row=2, column=3, columnspan=2, sticky="we", padx=(0, 14), pady=(2, 2))
        ttk.Label(box1.body, text="按列表改名：先导列表 → Excel 第 3 列填新名 → 选回该表执行",
                  style="Muted.TLabel", wraplength=430, justify="left").grid(
            row=3, column=1, columnspan=2, sticky="w", pady=(1, 1))
        self.btn_list = ttk.Button(box1.body, text="生成文件列表", width=13, command=self.do_export_file_list)
        self.btn_list.grid(row=3, column=3, sticky="we", padx=(6, 8), pady=(1, 1))
        self.btn_list_rename = ttk.Button(box1.body, text="按列表改名…", width=13, command=self.do_rename_by_list)
        self.btn_list_rename.grid(row=3, column=4, sticky="we", padx=(0, 14), pady=(1, 1))
        self.status7 = tk.Label(box1.body, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=880, justify="left")
        self.status7.grid(row=4, column=0, columnspan=5, sticky="w", padx=16, pady=(2, 4))

        # ---------------- 删除 JavaScript / 动态内容
        self.js_pdf = tk.StringVar()
        self.js_out = tk.StringVar()
        self.js_dynamic = tk.BooleanVar(value=True)
        self.js_xfa = tk.BooleanVar(value=False)
        self.js_launch = tk.BooleanVar(value=False)

        box2 = RoundCard(t, title=" 删除 JavaScript 与动态内容 ", padding=(4, 6))
        box2.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        box2.body.columnconfigure(1, weight=1)
        ttk.Label(box2.body, text="PDF（含脚本）").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=5)
        RoundEntry(box2.body, textvariable=self.js_pdf).grid(row=0, column=1, sticky="ew", pady=5)
        ttk.Button(box2.body, text="选择…", width=8,
                   command=lambda: self._pick_pdf(self.js_pdf, self._default_js_out)).grid(
            row=0, column=2, padx=(6, 8), pady=5)
        self.btn_js = ttk.Button(box2.body, text="开始清理", width=14, command=self.do_js_clean)
        self.btn_js.grid(row=0, column=3, rowspan=2, padx=(0, 14), pady=5)
        ttk.Label(box2.body, text="输出 PDF").grid(row=1, column=0, sticky="e", padx=(14, 8), pady=5)
        RoundEntry(box2.body, textvariable=self.js_out).grid(row=1, column=1, sticky="ew", pady=5)
        ttk.Button(box2.body, text="另存…", width=8,
                   command=lambda: self._browse_save(self.js_out, "保存为", "已清理JS.pdf", [("PDF", "*.pdf")])).grid(
            row=1, column=2, padx=(6, 8), pady=5)
        RoundCheck(box2.body, text="删除动态内容（RichMedia / 影片 / 声音 / 屏幕 / 3D 注释）",
                        variable=self.js_dynamic).grid(row=2, column=1, columnspan=3, sticky="w", pady=(2, 2))
        RoundCheck(box2.body, text="删除 XFA 动态表单包", variable=self.js_xfa).grid(
            row=3, column=1, sticky="w", pady=(0, 2))
        RoundCheck(box2.body, text="同时删除 /Launch 动作（可启动外部程序）", variable=self.js_launch).grid(
            row=3, column=2, columnspan=2, sticky="w", pady=(0, 2))
        ttk.Label(box2.body, text="清理项：打开动作脚本、文档/页/注释/表单域/书签上的脚本、/Names/JavaScript 名称树。",
                  style="Muted.TLabel", wraplength=880, justify="left").grid(
            row=4, column=0, columnspan=4, sticky="w", padx=(16, 10), pady=(0, 2))
        self.status8 = tk.Label(box2.body, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=880, justify="left", anchor="w")
        self.status8.grid(row=5, column=0, columnspan=4, sticky="w", padx=16, pady=(2, 4))

        # ---------------- PDF 统计
        self.st_pdf = tk.StringVar()
        box3 = RoundCard(t, title=" PDF 统计（字数 / 结构） ", padding=(4, 6))
        box3.grid(row=2, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 4))
        box3.body.columnconfigure(1, weight=1)
        ttk.Label(box3.body, text="PDF（统计）").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=5)
        RoundEntry(box3.body, textvariable=self.st_pdf).grid(row=0, column=1, sticky="ew", pady=5)
        ttk.Button(box3.body, text="选择…", width=8,
                   command=lambda: self._pick_pdf(self.st_pdf, None)).grid(row=0, column=2, padx=(6, 8), pady=5)
        self.btn_stat = ttk.Button(box3.body, text="开始统计", width=14, command=self.do_pdf_stats)
        self.btn_stat.grid(row=0, column=3, padx=(0, 14), pady=5)
        ttk.Label(box3.body, text="字数口径同 Word：中文按字、英文按词、数字按串；同时统计页数、图片、字体、书签、链接、注释、表单与脚本。报告自动存为同名 TXT。",
                  style="Muted.TLabel", wraplength=880, justify="left").grid(
            row=1, column=0, columnspan=4, sticky="w", padx=(16, 10), pady=(0, 2))
        self.status9 = tk.Label(box3.body, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                wraplength=880, justify="left", anchor="w")
        self.status9.grid(row=2, column=0, columnspan=4, sticky="w", padx=16, pady=(2, 4))

        # ---------------- Word / PDF 字数统计（整文件夹）
        self.mm_dir = tk.StringVar()
        self.mm_recursive = tk.BooleanVar(value=True)
        self.word_exact = tk.BooleanVar(value=False)

        box4 = RoundCard(t, title=" Word / PDF 字数统计（整文件夹汇总成 Excel） ", padding=(4, 6))
        box4.grid(row=3, column=0, columnspan=4, sticky="ew", padx=14, pady=(4, 8))
        box4.body.columnconfigure(1, weight=1)
        ttk.Label(box4.body, text="文件夹").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=5)
        RoundEntry(box4.body, textvariable=self.mm_dir).grid(row=0, column=1, sticky="ew", pady=5)
        ttk.Button(box4.body, text="浏览…", width=8, command=self._pick_mm_folder).grid(
            row=0, column=2, padx=(6, 8), pady=5)
        self.btn_mm = ttk.Button(box4.body, text="开始统计", width=13, command=self.do_count_chars)
        self.btn_mm.grid(row=0, column=3, sticky="e", padx=(0, 14), pady=5)
        RoundCheck(box4.body, text="包含子文件夹（输出 Excel 生成在所选文件夹内）",
                        variable=self.mm_recursive).grid(
            row=1, column=1, columnspan=2, sticky="w", pady=(0, 3))
        RoundCheck(box4.body, text="用本机 Word 精确统计页数（需装 Office）",
                        variable=self.word_exact).grid(row=1, column=3, sticky="e", padx=(0, 14), pady=(0, 3))
        self.status11 = tk.Label(box4.body, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                 wraplength=880, justify="left", anchor="w")
        self.status11.grid(row=2, column=0, columnspan=4, sticky="w", padx=16, pady=(2, 4))

    def _pick_folder(self):
        p = filedialog.askdirectory(title="选择文件夹")
        if p:
            self.sfx_dir.set(p)

    def _pick_mm_folder(self):
        p = filedialog.askdirectory(title="选择要统计的文件夹")
        if p:
            self.mm_dir.set(p)


    def do_count_chars(self):
        folder = self.mm_dir.get().strip()
        if not folder:
            self._set_status(self.status11, "请先选择文件夹", ok=False)
            return
        recursive = bool(self.mm_recursive.get())
        exact = bool(self.word_exact.get())

        def progress(idx, total, path):
            txt = "正在统计 %d/%d：%s" % (idx, total, os.path.basename(path))
            self.after(0, lambda: self.status11.configure(text=txt, fg=MUTED))

        def work():
            return core.batch_count_chars(folder, recursive=recursive,
                                          progress_cb=progress,
                                          exact_word_pages=exact)

        def done(res):
            if not res["files"]:
                self._set_status(self.status11, "✘ 该文件夹下没有找到 .docx / .pdf 文件", ok=False)
                return
            msg = "✔ 完成：%d 个文件（Word %d、PDF %d），合计 %s 页，字符数合计 %s，合计字数 %s，总大小 %.2f KB" % (
                res["files"],
                sum(1 for r in res["rows"] if r["kind"] == "Word"),
                sum(1 for r in res["rows"] if r["kind"] == "PDF"),
                format(res["sum_pages"], ","),
                format(res["sum_chars"], ","), format(res["sum_total"], ","), res["sum_size_kb"])
            if exact:
                if res.get("exact_word"):
                    msg += "\nWord 页数由本机 Word 重排版后统计（精确值）。"
                elif res.get("exact_note"):
                    msg += "\n✘ 本机 Word 统计失败，已回退为文档内保存的页数：%s" % res["exact_note"]
            if res["failed"]:
                msg += "\n读取失败 %d 个：%s" % (
                    len(res["failed"]), "；".join(os.path.basename(x["path"]) for x in res["failed"][:3]))
            if res["output"]:
                msg += "\n结果表：%s" % res["output"]
            self._set_status(self.status11, msg, ok=True)

        self._run_async(self.btn_mm, self.status11, work, done, out_path=folder)

    def do_suffix_fix(self):
        folder = self.sfx_dir.get().strip()
        if not folder:
            self._set_status(self.status7, "请先选择文件夹", ok=False)
            return
        recursive = bool(self.sfx_recursive.get())
        dry = bool(self.sfx_dry.get())

        def work():
            return core.batch_lowercase_pdf_ext(folder, recursive=recursive, dry_run=dry)

        def done(res):
            renamed = res["renamed"]
            if not renamed:
                self._set_status(self.status7,
                                 "✔ 完成：扫描 %d 个 .pdf 文件，扩展名都已是小写，无需改名。" % res["scanned"], ok=True)
                return
            names = "、".join(os.path.basename(x["dst"]) for x in renamed[:6])
            if len(renamed) > 6:
                names += " 等"
            skip_txt = ""
            if res["skipped"]:
                skip_txt = "\n跳过 %d 个：%s" % (
                    len(res["skipped"]), "；".join(os.path.basename(x["path"]) for x in res["skipped"][:4]))
            if dry:
                msg = "✔ 预览：扫描 %d 个，将改名 %d 个 → %s%s\n（勾掉“只预览”后点按钮才会真正改名）" % (
                    res["scanned"], len(renamed), names, skip_txt)
            else:
                msg = "✔ 完成：扫描 %d 个，已改名 %d 个 → %s%s" % (res["scanned"], len(renamed), names, skip_txt)
            self._set_status(self.status7, msg, ok=True)

        self._run_async(self.btn_sfx, self.status7, work, done, out_path=folder)

    def do_export_file_list(self):
        folder = self.sfx_dir.get().strip()
        if not folder:
            self._set_status(self.status7, "请先选择文件夹", ok=False)
            return
        recursive = bool(self.sfx_recursive.get())
        exact = bool(self.word_exact.get())

        def progress(idx, total, path):
            txt = ("正在读取 %d/%d：%s" % (idx, total, os.path.basename(path))) if idx <= total \
                else str(path)
            self.after(0, lambda: self.status7.configure(text=txt, fg=MUTED))

        def work():
            return core.export_file_list(folder, recursive=recursive, progress_cb=progress,
                                         exact_word_pages=exact)

        def done(res):
            if not res["files"]:
                self._set_status(self.status7, "✘ 该文件夹下没有找到文件", ok=False)
                return
            msg = ("✔ 完成：已导出 %d 个文件、合计 %s 页、%.2f KB → %s\n在 Excel 第 3 列「修改后的文件名（不带扩展名）」填新名字（不填＝不改），"
                   "保存关闭后点「按列表改名…」选回这张表执行。" % (
                       res["files"], format(res["total_pages"], ","), res["total_size_kb"], res["output"]))
            if exact and res.get("exact_word"):
                msg += "\nWord 页数由本机 Word 重排版后统计（精确值）。"
            elif exact and res.get("exact_note"):
                msg += "\n✘ 本机 Word 统计失败，已回退为文档内保存的页数：%s" % res["exact_note"]
            if res.get("page_read_failed"):
                msg += "\n有 %d 个 PDF 读不到页数（加密或损坏），页数列留空，不影响改名。" % res["page_read_failed"]
            self._set_status(self.status7, msg, ok=True)

        self._run_async(self.btn_list, self.status7, work, done, out_path=folder)

    def do_rename_by_list(self):
        path = self.list_file.get().strip()
        if not path:
            path = filedialog.askopenfilename(title="选择「文件信息列表」Excel",
                                              filetypes=[("Excel 文件", "*.xlsx")])
            if not path:
                return
            self.list_file.set(path)
        dry = bool(self.sfx_dry.get())

        def work():
            return core.rename_by_list(path, dry_run=dry)

        def done(res):
            renamed = res["renamed"]
            n_skip = len(res["skipped"])
            if not renamed:
                msg = "✔ 完成：表里 %d 行，没有需要改名的（未填新名或与原名相同 %d 行）" % (
                    res["scanned"], res["unchanged"])
                if n_skip:
                    msg += "\n跳过 %d 个：%s" % (
                        n_skip, "；".join(os.path.basename(x["path"]) for x in res["skipped"][:3]))
                self._set_status(self.status7, msg, ok=True)
                return
            pairs = "；".join("%s → %s" % (os.path.basename(x["src"]), os.path.basename(x["dst"]))
                             for x in renamed[:3])
            if len(renamed) > 3:
                pairs += " 等"
            msg = "✔ %s：表里 %d 行，%s %d 个（未改 %d 个，跳过 %d 个）\n%s" % (
                "预览" if dry else "完成", res["scanned"], "将改名" if dry else "已改名",
                len(renamed), res["unchanged"], n_skip, pairs)
            if n_skip:
                msg += "\n跳过：" + "；".join(
                    "%s（%s）" % (os.path.basename(x["path"]), x["reason"]) for x in res["skipped"][:3])
            if dry:
                msg += "\n（勾掉“只预览”后点按钮才会真正改名）"
            elif res.get("report"):
                msg += "\n结果表：%s" % os.path.basename(res["report"])
            self._set_status(self.status7, msg, ok=True)

        self._run_async(self.btn_list_rename, self.status7, work, done, out_path=path)

    def do_ectd_rename(self, lower_only=False):
        folder = self.sfx_dir.get().strip()
        if not folder:
            self._set_status(self.status7, "请先选择文件夹", ok=False)
            return
        recursive = bool(self.sfx_recursive.get())
        dry = bool(self.sfx_dry.get())

        def work():
            return core.batch_ectd_rename(folder, recursive=recursive, dry_run=dry,
                                          lower_only=lower_only)

        def done(res):
            renamed = res["renamed"]
            n_skip = len(res["skipped"])
            tag = "「仅英文转小写」" if lower_only else ""
            if not renamed:
                msg = "✔ 完成%s：扫描 %d 个文件，都符合要求，无需改名。" % (tag, res["scanned"])
                if n_skip:
                    msg += "\n跳过 %d 个：%s" % (
                        n_skip, "；".join(os.path.basename(x["path"]) for x in res["skipped"][:4]))
                self._set_status(self.status7, msg, ok=True)
                return
            pairs = "；".join("%s → %s" % (os.path.basename(x["src"]), os.path.basename(x["dst"]))
                             for x in renamed[:3])
            if len(renamed) > 3:
                pairs += " 等"
            head = "预览%s" % tag if dry else "完成%s" % tag
            verb = "将改名" if dry else "已改名"
            msg = "✔ %s：扫描 %d 个，%s %d 个（无需改 %d 个，跳过 %d 个）\n%s" % (
                head, res["scanned"], verb, len(renamed), res["unchanged"], n_skip, pairs)
            if n_skip:
                msg += "\n跳过：" + "；".join(
                    "%s（%s）" % (os.path.basename(x["path"]), x["reason"]) for x in res["skipped"][:3])
            if dry:
                msg += "\n（勾掉“只预览”后点按钮才会真正改名）"
            elif res.get("report"):
                msg += "\n结果表：%s" % os.path.basename(res["report"])
            self._set_status(self.status7, msg, ok=True)

        self._run_async(self.btn_rn, self.status7, work, done, out_path=folder)

    def do_add_affix(self):
        folder = self.sfx_dir.get().strip()
        prefix = self.affix_prefix.get()
        suffix = self.affix_suffix.get()
        if not folder:
            self._set_status(self.status7, "请先选择文件夹", ok=False)
            return
        if not prefix.strip() and not suffix.strip():
            self._set_status(self.status7, "请填写前缀或后缀（只填一个也可以）", ok=False)
            return
        recursive = bool(self.sfx_recursive.get())
        dry = bool(self.sfx_dry.get())

        def work():
            return core.batch_add_affix(folder, prefix=prefix, suffix=suffix,
                                        recursive=recursive, dry_run=dry)

        def done(res):
            renamed = res["renamed"]
            n_skip = len(res["skipped"])
            parts = []
            if prefix.strip():
                parts.append("前缀“%s”" % prefix.strip())
            if suffix.strip():
                parts.append("后缀“%s”" % suffix.strip())
            head = ("预览" if dry else "完成") + "（加" + "、".join(parts) + "）"
            if not renamed:
                msg = "✔ %s：扫描 %d 个文件，没有可改的。" % (head, res["scanned"])
                if n_skip:
                    msg += "\n跳过 %d 个：%s" % (
                        n_skip, "；".join(os.path.basename(x["path"]) for x in res["skipped"][:4]))
                self._set_status(self.status7, msg, ok=True)
                return
            pairs = "；".join("%s → %s" % (os.path.basename(x["src"]), os.path.basename(x["dst"]))
                             for x in renamed[:3])
            if len(renamed) > 3:
                pairs += " 等"
            verb = "将改名" if dry else "已改名"
            msg = "✔ %s：扫描 %d 个，%s %d 个（跳过 %d 个）\n%s" % (
                head, res["scanned"], verb, len(renamed), n_skip, pairs)
            if n_skip:
                msg += "\n跳过：" + "；".join(
                    "%s（%s）" % (os.path.basename(x["path"]), x["reason"]) for x in res["skipped"][:3])
            if dry:
                msg += "\n（勾掉“只预览”后点按钮才会真正改名）"
            elif res.get("report"):
                msg += "\n结果表：%s" % os.path.basename(res["report"])
            self._set_status(self.status7, msg, ok=True)

        self._run_async(self.btn_affix, self.status7, work, done, out_path=folder)

    def _default_js_out(self):
        p = self.js_pdf.get().strip()
        if p:
            self.js_out.set(os.path.join(os.path.dirname(p),
                                         os.path.splitext(os.path.basename(p))[0] + "_已清理JS.pdf"))

    def do_js_clean(self):
        pdf = self.js_pdf.get().strip()
        if not pdf:
            self._set_status(self.status8, "请先选择 PDF", ok=False)
            return
        out = self.js_out.get().strip()
        if not out:
            self._default_js_out()
            out = self.js_out.get()
        dynamic = bool(self.js_dynamic.get())
        xfa = bool(self.js_xfa.get())
        launch = bool(self.js_launch.get())

        def work():
            return core.remove_javascript_and_dynamic(pdf, out, dynamic=dynamic, xfa=xfa, launch=launch)

        def done(st):
            head = ("✔ 完成：删除 JavaScript/脚本入口 %d 处，动态内容 %d 处，XFA 表单 %d 个，Launch 动作 %d 个。"
                    % (st["js_removed"], st["dynamic"], st["xfa"], st["launch"]))
            detail = ("明细：打开动作 %d、文档附加动作 %d、名称树 %d、页面动作 %d、注释脚本 %d、表单域脚本 %d、书签脚本 %d"
                      % (st["open_action"], st["catalog_aa"], st["names_js"], st["page_aa"],
                         st["annot_js"], st["field_js"], st["outline_js"]))
            tail = "\n复核：输出文件中剩余 JavaScript 入口 %d 个。\n输出：%s" % (st["js_left"], out)
            self._set_status(self.status8, (head if st["js_removed"] or st["dynamic"] or st["xfa"] else
                                            "✔ 完成：未发现 JavaScript 或动态内容，已另存干净副本。")
                             + "\n" + detail + tail, ok=True)

        self._run_async(self.btn_js, self.status8, work, done, out_var=self.js_out)

    def do_pdf_stats(self):
        pdf = self.st_pdf.get().strip()
        if not pdf:
            self._set_status(self.status9, "请先选择 PDF", ok=False)
            return
        stem = os.path.splitext(os.path.basename(pdf))[0]
        report_path = os.path.join(os.path.dirname(pdf), stem + "_统计报告.txt")

        def work():
            st = core.pdf_statistics(pdf)
            try:
                with open(report_path, "w", encoding="utf-8") as f:
                    f.write(st["report_text"])
                st["_report_saved"], st["_report_error"] = True, ""
            except Exception as e:   # 写不进去不能假装已保存
                st["_report_saved"], st["_report_error"] = False, str(e)
            return st

        def done(st):
            if st.get("_report_saved"):
                report_line = "报告：%s" % report_path
            else:
                report_line = "报告未能写入（%s），请检查输出目录权限。" % (st.get("_report_error") or "未知原因")
            self._set_status(
                self.status9,
                "✔ 统计完成：%d 页，总字数 %d（中文 %d 字 / 英文 %d 词 / 数字 %d 串），图片 %d、字体 %d 种、书签 %d 条。\n%s"
                % (st["pages"], st["word_count"], st["chinese_chars"], st["english_words"],
                   st["number_units"], st["images"], len(st["fonts"]), st["bookmarks"], report_line),
                ok=True)
            self._show_report_window("PDF 统计报告", st["report_text"],
                                     ("报告已保存：" + report_path) if st.get("_report_saved")
                                     else ("报告未保存：" + (st.get("_report_error") or "")))

        self._run_async(self.btn_stat, self.status9, work, done, out_path=report_path)

    def _show_audit_window(self, text, report_path):
        return self._show_report_window("书签 & 链接审计报告", text, report_path)

    def _show_report_window(self, title, text, note=""):
        win = tk.Toplevel(self)
        win.title(title)
        win.geometry("840x580")
        win.configure(bg=BG)
        frame = ttk.Frame(win, padding=12)
        frame.pack(fill="both", expand=True)
        txt = tk.Text(frame, wrap="word", font=(self.ui_font, 10), bg="#ffffff", fg=TEXT,
                      relief="solid", borderwidth=1, padx=10, pady=8)
        sb = ttk.Scrollbar(frame, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        txt.insert("1.0", text)
        txt.configure(state="disabled")
        bar = ttk.Frame(win, style="Card.TFrame")
        bar.pack(fill="x", padx=12, pady=(0, 10))
        if note:
            tk.Label(bar, text=note, bg=CARD, fg=MUTED, font=(self.ui_font, 9)).pack(side="left")
        ttk.Button(bar, text="关闭", command=win.destroy).pack(side="right")
        return win


    # =============================================================== 页签7：文档规范化
    def _build_tab_normalize(self):
        t = self._new_tab()
        self.nb.add(t, text="  注册文档规范化  ")

        self.norm_pdf = tk.StringVar()
        self.norm_out = tk.StringVar()
        self.nv_layout = tk.BooleanVar(value=True)
        self.nv_zoom = tk.BooleanVar(value=True)
        self.nv_first = tk.BooleanVar(value=True)
        self.nv_panel = tk.BooleanVar(value=True)
        self.cl_info = tk.BooleanVar(value=True)
        self.cl_xmp = tk.BooleanVar(value=True)
        self.cl_att = tk.BooleanVar(value=True)
        self.cl_annot = tk.BooleanVar(value=False)

        # ---------- 文件与现状
        box0 = RoundCard(t, title=" 文件与现状 ", padding=(4, 4))
        box0.grid(row=0, column=0, columnspan=4, sticky="ew", padx=14, pady=(6, 2))
        box0.body.columnconfigure(1, weight=1)
        ttk.Label(box0.body, text="PDF").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=5)
        RoundEntry(box0.body, textvariable=self.norm_pdf).grid(row=0, column=1, sticky="ew", pady=5)
        ttk.Button(box0.body, text="选择…", width=8,
                   command=lambda: self._pick_pdf(self.norm_pdf, self._default_norm_out)).grid(
            row=0, column=2, padx=(6, 6), pady=5)
        self.btn_ov = ttk.Button(box0.body, text="读取现状", width=12, command=self.do_doc_overview)
        self.btn_ov.grid(row=0, column=3, padx=(0, 14), pady=5)
        ttk.Label(box0.body, text="输出 PDF").grid(row=1, column=0, sticky="e", padx=(14, 8), pady=5)
        RoundEntry(box0.body, textvariable=self.norm_out).grid(row=1, column=1, sticky="ew", pady=5)
        ttk.Button(box0.body, text="另存…", width=8,
                   command=lambda: self._browse_save(self.norm_out, "保存为", "已规范化.pdf",
                                                     [("PDF", "*.pdf")])).grid(
            row=1, column=2, padx=(6, 6), pady=5)
        ttk.Label(box0.body, text="现状", style="Muted.TLabel").grid(row=2, column=0, sticky="ne",
                                                             padx=(14, 8), pady=(2, 4))
        self.ov_label = tk.Label(box0.body, text="选择 PDF 后点“读取现状”", bg=CARD, fg=MUTED,
                                 font=(self.ui_font, 9), justify="left", anchor="w", wraplength=760)
        self.ov_label.grid(row=2, column=1, columnspan=3, sticky="w", pady=(2, 4))

        # ---------- PDF 版本
        box1 = RoundCard(t, title=" PDF 版本（eCTD 常用 1.7） ", padding=(4, 4))
        box1.grid(row=1, column=0, columnspan=4, sticky="ew", padx=14, pady=(1, 1))
        self.btn_ver_fix = ttk.Button(box1.body, text="仅改不合规 → 1.7", width=18,
                                     command=lambda: self._do_version(True))
        self.btn_ver_fix.grid(row=0, column=0, padx=(14, 6), pady=5)
        self.btn_ver_all = ttk.Button(box1.body, text="全部改为 1.7", width=14,
                                     command=lambda: self._do_version(False))
        self.btn_ver_all.grid(row=0, column=1, padx=(0, 6), pady=5)
        ttk.Label(box1.body, text="版本号写在文件头；已是 1.7 的文件在“仅改不合规”模式下会原样输出。",
                  style="Muted.TLabel", wraplength=640, justify="left").grid(
            row=0, column=2, sticky="w", padx=(6, 14), pady=5)

        # ---------- 打开视图
        box2 = RoundCard(t, title=" 打开文档时的视图 ", padding=(4, 4))
        box2.grid(row=2, column=0, columnspan=4, sticky="ew", padx=14, pady=(1, 1))
        RoundCheck(box2.body, text="页面布局改为默认（单页）", variable=self.nv_layout).grid(
            row=0, column=0, sticky="w", padx=(16, 10), pady=4)
        RoundCheck(box2.body, text="放大率改为默认", variable=self.nv_zoom).grid(
            row=0, column=1, sticky="w", padx=(0, 10), pady=4)
        RoundCheck(box2.body, text="打开时跳到第一页", variable=self.nv_first).grid(
            row=0, column=2, sticky="w", padx=(0, 10), pady=4)
        RoundCheck(box2.body, text="显示书签面板（导览标签）", variable=self.nv_panel).grid(
            row=1, column=0, columnspan=2, sticky="w", padx=(16, 10), pady=4)
        self.btn_view = ttk.Button(box2.body, text="一键应用视图", width=14, command=self.do_set_view)
        self.btn_view.grid(row=1, column=2, padx=(0, 8), pady=4)
        self.btn_lin = ttk.Button(box2.body, text="快速网页浏览", width=14, command=self.do_linearize)
        self.btn_lin.grid(row=1, column=3, padx=(0, 14), pady=4)
        ttk.Label(box2.body, text="打开时缩放").grid(row=2, column=0, sticky="w", padx=(16, 10), pady=4)
        self.nv_zoom_mode = tk.StringVar(value="不设置")
        self.nv_zoom_pct = tk.StringVar(value="100")
        vzf = ttk.Frame(box2.body, style="Card.TFrame")
        vzf.grid(row=2, column=1, columnspan=3, sticky="w", pady=4)
        RoundCombo(vzf, textvariable=self.nv_zoom_mode, values=["不设置"] + core.ZOOM_MODES,
                     state="readonly", width=10).pack(side="left")
        self.nv_zoom_spin = RoundSpin(vzf, from_=1, to=6400, increment=5, width=6,
                                        textvariable=self.nv_zoom_pct)
        self.nv_zoom_spin.pack(side="left", padx=(6, 2))
        tk.Label(vzf, text="%", bg=CARD, fg=TEXT, font=(self.ui_font, 10)).pack(side="left")
        ttk.Label(vzf, text="　选“不设置”则沿用原文件的打开比例；六种方式与书签/链接一致。",
                  style="Muted.TLabel").pack(side="left", padx=(10, 0))
        self.nv_zoom_mode.trace_add("write", lambda *_: self._sync_zoom_pct(self.nv_zoom_mode, self.nv_zoom_spin))

        # ---------- 文档清理
        box3 = RoundCard(t, title=" 元数据 / 附件 / 注释清理 ", padding=(4, 4))
        box3.grid(row=3, column=0, columnspan=4, sticky="ew", padx=14, pady=(1, 1))
        box3.body.columnconfigure(3, weight=1)
        RoundCheck(box3.body, text="删除文档说明（/Info：标题、作者等）", variable=self.cl_info).grid(
            row=0, column=0, sticky="w", padx=(16, 10), pady=4)
        RoundCheck(box3.body, text="删除文档标签（XMP）", variable=self.cl_xmp).grid(
            row=1, column=0, sticky="w", padx=(16, 10), pady=(0, 4))
        RoundCheck(box3.body, text="删除文档附件", variable=self.cl_att).grid(
            row=0, column=1, columnspan=2, sticky="w", padx=(0, 10), pady=4)
        RoundCheck(box3.body, text="删除 PDF 注释（保留超链接）", variable=self.cl_annot).grid(
            row=1, column=1, columnspan=2, sticky="w", padx=(0, 10), pady=(0, 4))
        self.btn_clean = ttk.Button(box3.body, text="一键清理", width=14, command=self.do_clean_meta)
        self.btn_clean.grid(row=0, column=3, rowspan=2, padx=(0, 14), pady=6)

        # ---------- 打开方式 + 链接整理
        box4 = RoundCard(t, title=" 打开方式与链接整理（Acrobat / 福昕生效） ", padding=(4, 4))
        box4.grid(row=4, column=0, columnspan=4, sticky="ew", padx=14, pady=(1, 1))
        self.btn_link_nw = ttk.Button(box4.body, text="链接改新窗口打开", width=18, command=self.do_link_new_window)
        self.btn_link_nw.grid(row=0, column=0, padx=(14, 6), pady=5)
        self.btn_bm_nw = ttk.Button(box4.body, text="书签改新窗口打开", width=18, command=self.do_bm_new_window)
        self.btn_bm_nw.grid(row=0, column=1, padx=(0, 6), pady=5)
        self.btn_drop_all = ttk.Button(box4.body, text="删除所有链接和书签", width=18, command=self.do_drop_all)
        self.btn_drop_all.grid(row=0, column=2, padx=(0, 14), pady=5)
        ttk.Label(box4.body, text="最后一项为破坏性操作，会二次确认。", style="Muted.TLabel").grid(
            row=0, column=3, sticky="w", padx=(6, 10), pady=5)

        row2 = ttk.Frame(box4.body, style="Card.TFrame")
        row2.grid(row=1, column=0, columnspan=4, sticky="w", padx=(14, 10), pady=(0, 2))
        self.btn_link_ext = ttk.Button(row2, text="删链接外部链接", width=15,
                                       command=self.do_link_strip_ext)
        self.btn_link_ext.pack(side="left", padx=(0, 6))
        self.btn_link_unk = ttk.Button(row2, text="删未知动作链接", width=15,
                                       command=self.do_link_drop_unknown)
        self.btn_link_unk.pack(side="left", padx=(0, 6))
        self.btn_link_noborder = ttk.Button(row2, text="去掉链接边框", width=13,
                                            command=self.do_link_no_border)
        self.btn_link_noborder.pack(side="left", padx=(0, 6))
        self.btn_doc_title = ttk.Button(row2, text="按文件名写标题", width=15,
                                        command=self.do_title_from_name)
        self.btn_doc_title.pack(side="left", padx=(0, 10))
        ttk.Label(row2, text="删链接只去跳转、文字保留。",
                  style="Muted.TLabel").pack(side="left")

        # ---------- 批量处理整个文件夹
        box5 = RoundCard(t, title=" 批量处理整个文件夹（队列） ", padding=(4, 4))
        box5.grid(row=5, column=0, columnspan=4, sticky="ew", padx=14, pady=(1, 1))
        box5.body.columnconfigure(1, weight=1)
        self.batch_in = tk.StringVar()
        self.batch_out = tk.StringVar()
        self.bv_version = tk.BooleanVar(value=True)
        self.bv_view = tk.BooleanVar(value=False)
        self.bv_clean = tk.BooleanVar(value=True)
        self.bv_lin = tk.BooleanVar(value=False)
        self.bv_blank = tk.BooleanVar(value=False)
        self.bv_recursive = tk.BooleanVar(value=True)

        ttk.Label(box5.body, text="源文件夹").grid(row=0, column=0, sticky="e", padx=(14, 8), pady=2)
        RoundEntry(box5.body, textvariable=self.batch_in).grid(row=0, column=1, sticky="ew", pady=2)
        ttk.Button(box5.body, text="浏览…", width=8, command=self._pick_batch_in).grid(
            row=0, column=2, padx=(6, 14), pady=2)
        ttk.Label(box5.body, text="输出到").grid(row=1, column=0, sticky="e", padx=(14, 8), pady=2)
        RoundEntry(box5.body, textvariable=self.batch_out).grid(row=1, column=1, sticky="ew", pady=2)
        ttk.Button(box5.body, text="浏览…", width=8, command=self._pick_batch_out).grid(
            row=1, column=2, padx=(6, 14), pady=2)

        row2 = ttk.Frame(box5.body, style="Card.TFrame")
        row2.grid(row=2, column=0, columnspan=3, sticky="w", padx=18, pady=(1, 1))
        RoundCheck(row2, text="版本→1.7", variable=self.bv_version).pack(side="left", padx=(0, 10))
        RoundCheck(row2, text="视图", variable=self.bv_view).pack(side="left", padx=(0, 10))
        RoundCheck(row2, text="清理", variable=self.bv_clean).pack(side="left", padx=(0, 10))
        RoundCheck(row2, text="线性化", variable=self.bv_lin).pack(side="left", padx=(0, 10))
        RoundCheck(row2, text="删空白页", variable=self.bv_blank).pack(side="left", padx=(0, 10))
        RoundCheck(row2, text="含子文件夹", variable=self.bv_recursive).pack(side="left", padx=(0, 16))
        self.btn_batch = ttk.Button(row2, text="开始批量处理", style="Accent.TButton",
                                    width=14, command=self.do_batch_normalize)
        self.btn_batch.pack(side="left")

        self.status10 = tk.Label(t, text="", bg=CARD, fg=MUTED, font=(self.ui_font, 10),
                                 wraplength=940, justify="left", anchor="w")
        self.status10.grid(row=6, column=0, columnspan=4, sticky="w", padx=18, pady=(1, 1))
        self.batch_status = self.status10

    # ---------------------------------------------------------------- 批量
    def _pick_batch_in(self):
        p = filedialog.askdirectory(title="选择要批量处理的文件夹")
        if p:
            self.batch_in.set(p)
            if not self.batch_out.get().strip():
                self.batch_out.set(os.path.join(os.path.dirname(p),
                                                os.path.basename(p) + "_规范化"))

    def _pick_batch_out(self):
        p = filedialog.askdirectory(title="选择输出文件夹")
        if p:
            self.batch_out.set(p)

    def do_batch_normalize(self):
        folder = self.batch_in.get().strip()
        out_root = self.batch_out.get().strip()
        if not folder:
            self._set_status(self.status10, "请先选择源文件夹", ok=False)
            return
        if not out_root:
            self._set_status(self.status10, "请选择输出文件夹（不能与源文件夹相同）", ok=False)
            return
        opts = {}
        if self.bv_version.get():
            opts["version"] = "fix"
        if self.bv_view.get():
            opts["view"] = {"layout": "single",
                            "zoom_default": bool(self.nv_zoom.get()),
                            "first_page": bool(self.nv_first.get()),
                            "panel": bool(self.nv_panel.get())}
        if self.bv_clean.get():
            opts["clean"] = {"info": bool(self.cl_info.get()), "xmp": bool(self.cl_xmp.get()),
                             "attachments": bool(self.cl_att.get()),
                             "annotations": bool(self.cl_annot.get())}
        if self.bv_lin.get():
            opts["linearize"] = True
        if self.bv_blank.get():
            opts["blank"] = {"mode": "all"}
        recursive = bool(self.bv_recursive.get())
        if not opts:
            self._set_status(self.status10, "请至少勾选一项要执行的处理", ok=False)
            return

        self.btn_batch.configure(state="disabled")
        self._set_status(self.status10, "批量处理中，请稍候…")
        self.update_idletasks()
        q = queue.Queue()

        def progress_cb(done, total, name, state):
            q.put(("progress", done, total, name, state))

        def runner():
            try:
                res = core.batch_normalize(folder, out_root, opts, recursive=recursive,
                                           progress_cb=progress_cb)
                q.put(("done", res, None))
            except Exception as e:  # noqa: BLE001
                traceback.print_exc()
                q.put(("done", None, e))

        threading.Thread(target=runner, daemon=True).start()

        def poll():
            while True:
                try:
                    item = q.get_nowait()
                except queue.Empty:
                    self.after(100, poll)
                    return
                if item[0] == "progress":
                    _, done, total, name, state = item
                    mark = {"ok": "✔", "fail": "✘", "skip": "—"}.get(state, "")
                    self._set_status(self.status10, "批量处理中 %d/%d %s %s" % (done, total, mark, name))
                    self.update_idletasks()
                    continue
                _, res, err = item
                self.btn_batch.configure(state="normal")
                if err is not None:
                    self._set_status(self.status10, "✘ 批量处理失败：" + str(err), ok=False)
                    return
                self._set_status(
                    self.status10,
                    "✔ 批量完成：共 %d 个 PDF，成功 %d，失败 %d，跳过 %d\n输出目录：%s"
                    % (res["total"], len(res["ok"]), len(res["failed"]), len(res["skipped"]), out_root),
                    ok=not res["failed"])
                if res["total"]:
                    self._show_report_window("批量处理结果", core.format_batch_report(res),
                                             "输出目录：" + out_root)
                self._auto_open_dir(out_root)
                return

        self.after(100, poll)

    def _default_norm_out(self):
        p = self.norm_pdf.get().strip()
        if p:
            self.norm_out.set(os.path.join(os.path.dirname(p),
                                          os.path.splitext(os.path.basename(p))[0] + "_规范化.pdf"))
            self.do_doc_overview()

    def _norm_paths(self):
        pdf = self.norm_pdf.get().strip()
        if not pdf:
            self._set_status(self.status10, "请先选择 PDF", ok=False)
            return None, None
        out = self.norm_out.get().strip() or os.path.join(
            os.path.dirname(pdf), os.path.splitext(os.path.basename(pdf))[0] + "_规范化.pdf")
        self.norm_out.set(out)
        return pdf, out

    def _chain_norm(self, out):
        """连续操作时把输入切换成刚生成的文件，便于“版本 → 视图 → 清理”一次串下来。"""
        if out and os.path.isfile(out):
            self.norm_pdf.set(out)
        self.do_doc_overview(silent=True)

    def do_doc_overview(self, silent=False):
        pdf = self.norm_pdf.get().strip()
        if not pdf:
            if not silent:
                self._set_status(self.status10, "请先选择 PDF", ok=False)
            return
        if silent:
            # 后台静默刷新“现状”，不碰状态栏（保留上一步的结果文字）
            q = queue.Queue()

            def runner():
                try:
                    q.put((core.doc_overview(pdf), None))
                except Exception as e:  # noqa: BLE001
                    q.put((None, e))

            threading.Thread(target=runner, daemon=True).start()

            def poll():
                try:
                    ov, err = q.get_nowait()
                except queue.Empty:
                    self.after(60, poll)
                    return
                if ov is not None:
                    self.ov_label.configure(text=core.format_overview(ov), fg=TEXT)

            self.after(60, poll)
            return

        def work():
            return core.doc_overview(pdf)

        def done(ov):
            self.ov_label.configure(text=core.format_overview(ov), fg=TEXT)
            self._set_status(self.status10, "✔ 已读取现状", ok=True)

        self._run_async(self.btn_ov, self.status10, work, done)

    def _do_version(self, only_fix):
        pdf, out = self._norm_paths()
        if not pdf:
            return
        btn = self.btn_ver_fix if only_fix else self.btn_ver_all

        def work():
            return core.set_pdf_version(pdf, out, "1.7", only_noncompliant=only_fix)

        def done(res):
            if res["changed"]:
                msg = "✔ 完成：PDF 版本 %s → %s" % (res["from"], res["to"])
            else:
                msg = "✔ 完成：版本已是 %s，未改动（输出与原结构一致）" % res["to"]
            self._set_status(self.status10, msg + "\n输出：" + out, ok=True)
            self._chain_norm(out)

        self._run_async(btn, self.status10, work, done, out_var=self.norm_out)

    def do_set_view(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return
        layout = "single" if self.nv_layout.get() else None
        zoom = bool(self.nv_zoom.get())
        first = bool(self.nv_first.get())
        panel = bool(self.nv_panel.get())
        try:
            zoom_mode, zoom_pct = self._zoom_pick(self.nv_zoom_mode, self.nv_zoom_pct, "打开时缩放")
        except ValueError as e:
            self._set_status(self.status10, "✘ " + str(e), ok=False)
            return
        if not any([layout, zoom, first, panel]):
            self._set_status(self.status10, "请至少勾选一项视图设置", ok=False)
            return

        def work():
            return core.set_open_view(pdf, out, page_layout=layout, zoom_default=zoom,
                                      first_page=first, show_bookmarks_panel=panel,
                                      zoom_mode=zoom_mode, percent=zoom_pct)

        def done(res):
            parts = []
            if res.get("open_page"):
                parts.append("打开第 %d 页" % res["open_page"])
            if res.get("page_layout"):
                zh = {"SinglePage": "单页", "OneColumn": "连续滚动",
                      "TwoColumnLeft": "双栏左", "TwoColumnRight": "双栏右"}
                parts.append("布局 %s" % zh.get(res["page_layout"].lstrip("/"),
                                               res["page_layout"].lstrip("/")))
            if res.get("page_mode"):
                parts.append("显示书签面板")
            if res.get("zoom"):
                parts.append("放大率%s" % res["zoom"])
            self._set_status(self.status10, "✔ 完成：" + "、".join(parts) + "\n输出：" + out, ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_view, self.status10, work, done, out_var=self.norm_out)

    def do_linearize(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return

        def work():
            # 规范化页签连续操作后输入会被切到刚生成的文件，可能恰与输出同名；
            # 此时先写临时文件再原子替换，避免 linearize_pdf 拒绝同路径。
            if os.path.normcase(os.path.abspath(pdf)) == os.path.normcase(os.path.abspath(out)):
                tmp = out + ".linearize.tmp"
                res = core.linearize_pdf(pdf, tmp)
                os.replace(tmp, out)
                return res
            return core.linearize_pdf(pdf, out)

        def done(res):
            size = res.get("size") or 0
            self._set_status(self.status10,
                             "✔ 完成：已生成线性化（快速网页浏览）PDF\n"
                             "引擎：%s　输出体积：%.1f KB\n输出：%s"
                             % (res.get("tool", "?"), size / 1024.0, out), ok=True)

        self._run_async(self.btn_lin, self.status10, work, done, out_var=self.norm_out)

    def do_clean_meta(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return
        if not any([self.cl_info.get(), self.cl_xmp.get(), self.cl_att.get(), self.cl_annot.get()]):
            self._set_status(self.status10, "请至少勾选一项清理内容", ok=False)
            return
        drop_info = bool(self.cl_info.get())
        drop_xmp = bool(self.cl_xmp.get())
        drop_att = bool(self.cl_att.get())
        drop_annot = bool(self.cl_annot.get())

        def work():
            return core.clean_document_metadata(pdf, out, drop_info=drop_info, drop_xmp=drop_xmp,
                                                drop_attachments=drop_att,
                                                drop_annotations=drop_annot, keep_links=True)

        def done(res):
            self._set_status(self.status10, "✔ 完成：共处理 %d 项\n输出：%s" % (res["changed"], out), ok=True)
            self._show_report_window("文档清理报告", core.format_clean_report(res), "输出文件：" + out)
            self._chain_norm(out)

        self._run_async(self.btn_clean, self.status10, work, done, out_var=self.norm_out)

    def do_link_new_window(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return

        def work():
            return core.links_open_in_new_window(pdf, out)

        def done(res):
            if res["changed"]:
                msg = "✔ 完成：%d 条外部目标链接已设为在新窗口打开（内部跳转不适用）\n输出：%s" \
                      % (res["changed"], out)
            else:
                msg = "✔ 完成：未找到可在新窗口打开的外部目标链接（内部跳转、网址链接不适用）\n输出：%s" \
                      % out
            self._set_status(self.status10, msg, ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_link_nw, self.status10, work, done, out_var=self.norm_out)

    def do_link_strip_ext(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return

        def work():
            return core.strip_link_external_links(pdf, out)

        def done(res):
            self._set_status(self.status10, "✔ 完成：共 %d 条链接，删除外部跳转 %d 条，保留 %d 条\n输出：%s"
                             % (res["total"], res["removed"], res["kept"], out), ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_link_ext, self.status10, work, done, out_var=self.norm_out)

    def do_link_drop_unknown(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return

        def work():
            return core.remove_unknown_action_links(pdf, out)

        def done(res):
            self._set_status(self.status10, "✔ 完成：共 %d 条链接，删除未知动作 %d 条，保留 %d 条\n输出：%s"
                             % (res["total"], res["removed"], res["kept"], out), ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_link_unk, self.status10, work, done, out_var=self.norm_out)

    def do_link_no_border(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return

        def work():
            return core.set_link_border(pdf, out, width=0)

        def done(res):
            self._set_status(self.status10, "✔ 完成：%d 条链接已去掉边框%s\n输出：%s"
                             % (res["total"], "（%d 条原本带边框）" % res["changed"] if res["changed"] else "",
                                out), ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_link_noborder, self.status10, work, done, out_var=self.norm_out)

    def do_title_from_name(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return

        def work():
            return core.set_title_from_filename(pdf, out)

        def done(res):
            self._set_status(self.status10, "✔ 完成：文档标题写入“%s”%s\n输出：%s"
                             % (res["new"], "（原为“%s”）" % res["old"] if res["old"] else "", out), ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_doc_title, self.status10, work, done, out_var=self.norm_out)

    def do_bm_new_window(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return

        def work():
            return core.bookmarks_open_in_new_window(pdf, out)

        def done(res):
            if res["changed"]:
                msg = "✔ 完成：%d 条外部目标书签已设为在新窗口打开（内部跳转不适用）\n输出：%s" \
                      % (res["changed"], out)
            else:
                msg = "✔ 完成：未找到可在新窗口打开的外部目标书签（内部跳转不适用）\n输出：%s" \
                      % out
            self._set_status(self.status10, msg, ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_bm_nw, self.status10, work, done, out_var=self.norm_out)

    def do_drop_all(self):
        pdf, out = self._norm_paths()
        if not pdf:
            return
        if not messagebox.askyesno("确认删除", "将删除该 PDF 里的【全部链接】和【全部书签】，"
                                     "只保留文字内容。\n\n此操作不可撤销（原文件不动，结果另存为\n%s）。\n\n确定继续？"
                                     % out, icon="warning"):
            self._set_status(self.status10, "已取消", ok=None)
            return

        def work():
            return core.remove_all_links_and_bookmarks(pdf, out)

        def done(res):
            self._set_status(self.status10, "✔ 完成：删除链接 %d 条、书签 %d 条\n输出：%s"
                             % (res["links"], res["bookmarks"], out), ok=True)
            self._chain_norm(out)

        self._run_async(self.btn_drop_all, self.status10, work, done, out_var=self.norm_out)


def _check_pypdf_version():
    """pypdf 4.x 清理文档属性等功能会崩溃，启动前提示版本过低（冻结打包环境不受影响）。"""
    try:
        import pypdf
        nums = [int(x) for x in pypdf.__version__.split(".")[:2] if x.isdigit()]
        if len(nums) >= 2 and tuple(nums) < (5, 4):
            messagebox.showwarning(
                "依赖版本过低",
                "当前 pypdf %s，本工具需 pypdf>=5.4。\n请执行：pip install -U \"pypdf>=5.4\"" % pypdf.__version__)
    except Exception:
        pass


def main():
    _check_pypdf_version()
    core.set_local_font_dir(os.path.join(base_dir(), "fonts"))
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
