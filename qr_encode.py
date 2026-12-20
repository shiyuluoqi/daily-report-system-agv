"""纯标准库 QR 码编码（Byte 模式，版本 1-10，纠错等级 L）——q16 PC 扫码同步用。

不联网、不依赖第三方编码库；PNG 渲染才用 PIL（延迟导入，缺 PIL 只影响出图）。
对外只给两个入口：
    encode_matrix(text, mask=None) -> list[list[bool]]   真=True 的模块是黑块
    matrix_to_png(matrix, scale=8, border=4) -> bytes    PNG 字节（含 4 模块静区）
"""
from __future__ import annotations

import io

# --------------------------------------------------------------------------
# 版本容量表（纠错等级 L）：ecc_per_block, [(块数, 每块数据码字数), ...]
# 版本 10-L 是 2 块 68 + 2 块 69：274 数据码字 + 18*4 纠错码字 = 346 码字。
# --------------------------------------------------------------------------
_ECC_L = {
    1: (7, [(1, 19)]),
    2: (10, [(1, 34)]),
    3: (15, [(1, 55)]),
    4: (20, [(1, 80)]),
    5: (26, [(1, 108)]),
    6: (18, [(2, 68)]),
    7: (20, [(2, 78)]),
    8: (24, [(2, 97)]),
    9: (30, [(2, 116)]),
    10: (18, [(2, 68), (2, 69)]),
}

_MAX_VERSION = 10

_ALIGN = {
    1: [6],
    2: [6, 18],
    3: [6, 22],
    4: [6, 26],
    5: [6, 30],
    6: [6, 34],
    7: [6, 22, 38],
    8: [6, 24, 42],
    9: [6, 26, 46],
    10: [6, 28, 50],
}

# 纠错等级 L 的 2 位编码
_ECL_L_BITS = 0b01


def _data_codewords(version: int) -> int:
    _, groups = _ECC_L[version]
    return sum(cnt * ln for cnt, ln in groups)


def _choose_version(payload_len: int) -> int:
    for version in range(1, _MAX_VERSION + 1):
        count_bits = 8 if version < 10 else 16
        if payload_len * 8 + 4 + count_bits <= _data_codewords(version) * 8:
            return version
    raise ValueError("内容太长，超出二维码容量（版本 1-10，ECC L）")


# --------------------------------------------------------------------------
# GF(256) 与 Reed-Solomon（生成多项式 0x11D）
# --------------------------------------------------------------------------
_GF_EXP = [0] * 512
_GF_LOG = [0] * 256


def _init_gf() -> None:
    x = 1
    for i in range(255):
        _GF_EXP[i] = x
        _GF_LOG[x] = i
        x <<= 1
        if x & 0x100:
            x ^= 0x11D
    for i in range(255, 512):
        _GF_EXP[i] = _GF_EXP[i - 255]


_init_gf()


def _gf_mul(a: int, b: int) -> int:
    if a == 0 or b == 0:
        return 0
    return _GF_EXP[_GF_LOG[a] + _GF_LOG[b]]


def _rs_generator(degree: int) -> list[int]:
    poly = [1]
    for i in range(degree):
        new = [0] * (len(poly) + 1)
        alpha = _GF_EXP[i]
        for j, coef in enumerate(poly):
            new[j] ^= coef
            new[j + 1] ^= _gf_mul(coef, alpha)
        poly = new
    return poly


def _rs_remainder(data: list[int], degree: int) -> list[int]:
    gen = _rs_generator(degree)
    rem = [0] * degree
    for byte in data:
        factor = byte ^ rem[0]
        rem = rem[1:] + [0]
        for j in range(degree):
            rem[j] ^= _gf_mul(gen[j + 1], factor)
    return rem


def _append_bits(buf: list[int], value: int, count: int) -> None:
    for k in range(count - 1, -1, -1):
        buf.append((value >> k) & 1)


def _make_codewords(version: int, payload: bytes) -> list[int]:
    ecc_len, groups = _ECC_L[version]
    total_data_cw = _data_codewords(version)
    total_bits = total_data_cw * 8
    count_bits = 8 if version < 10 else 16
    bits: list[int] = []
    _append_bits(bits, 0b0100, 4)            # Byte 模式
    _append_bits(bits, len(payload), count_bits)
    for byte in payload:
        _append_bits(bits, byte, 8)
    # 结束符最多 4 位 0，然后补到整字节
    term = min(4, total_bits - len(bits))
    if term:
        _append_bits(bits, 0, term)
    while len(bits) % 8:
        bits.append(0)
    data_bytes: list[int] = []
    for i in range(0, len(bits), 8):
        value = 0
        for bit in bits[i:i + 8]:
            value = (value << 1) | bit
        data_bytes.append(value)
    pads = (0xEC, 0x11)
    k = 0
    while len(data_bytes) < total_data_cw:
        data_bytes.append(pads[k % 2])
        k += 1
    # 分块 + 各自算纠错
    blocks: list[list[int]] = []
    pos = 0
    for cnt, ln in groups:
        for _ in range(cnt):
            blocks.append(data_bytes[pos:pos + ln])
            pos += ln
    eccs = [_rs_remainder(block, ecc_len) for block in blocks]
    # 交织：数据码字逐列、再纠错码字逐列
    out: list[int] = []
    max_len = max(len(block) for block in blocks)
    for i in range(max_len):
        for block in blocks:
            if i < len(block):
                out.append(block[i])
    for i in range(ecc_len):
        for ecc in eccs:
            out.append(ecc[i])
    return out


# --------------------------------------------------------------------------
# 矩阵构建
# --------------------------------------------------------------------------
def _build_base(version: int):
    size = 17 + 4 * version
    modules = [[False] * size for _ in range(size)]
    func = [[False] * size for _ in range(size)]

    def setf(r: int, c: int, value: bool) -> None:
        if 0 <= r < size and 0 <= c < size:
            modules[r][c] = bool(value)
            func[r][c] = True

    def draw_finder(r0: int, c0: int) -> None:
        for dr in range(-1, 8):
            for dc in range(-1, 8):
                rr, cc = r0 + dr, c0 + dc
                if not (0 <= rr < size and 0 <= cc < size):
                    continue
                if 0 <= dr <= 6 and 0 <= dc <= 6:
                    d = max(abs(dr - 3), abs(dc - 3))
                    dark = d == 3 or d <= 1
                else:
                    dark = False
                func[rr][cc] = True
                modules[rr][cc] = dark

    draw_finder(0, 0)
    draw_finder(0, size - 7)
    draw_finder(size - 7, 0)

    # 定位时序
    for i in range(8, size - 8):
        setf(6, i, i % 2 == 0)
        setf(i, 6, i % 2 == 0)

    # 校正图形
    positions = _ALIGN[version]
    for r in positions:
        for c in positions:
            if ((r == 6 and c == 6) or (r == 6 and c == size - 7)
                    or (r == size - 7 and c == 6)):
                continue
            for dr in range(-2, 3):
                for dc in range(-2, 3):
                    setf(r + dr, c + dc, max(abs(dr), abs(dc)) != 1)

    # 预留格式信息区 + 固定暗模块
    format_cells = []
    for i in range(6):
        format_cells.append((i, 8))
    format_cells += [(7, 8), (8, 8), (8, 7)]
    for i in range(9, 15):
        format_cells.append((8, 14 - i))
    for i in range(8):
        format_cells.append((8, size - 1 - i))
    for i in range(8, 15):
        format_cells.append((size - 15 + i, 8))
    for r, c in format_cells:
        func[r][c] = True
    func[size - 8][8] = True
    modules[size - 8][8] = True

    # 版本信息（版本 >= 7）
    if version >= 7:
        rem = version
        for _ in range(12):
            rem = (rem << 1) ^ ((rem >> 11) * 0x1F25)
        bits = (version << 12) | rem
        for i in range(18):
            bit = bool((bits >> i) & 1)
            a = size - 11 + i % 3
            b = i // 3
            setf(b, a, bit)
            setf(a, b, bit)

    return modules, func, size


def _place_data(modules, func, bits: list[int], size: int) -> None:
    nbits = len(bits)
    i = 0
    right = size - 1
    while right > 0:
        col = right - 1 if right <= 6 else right
        upward = ((col + 1) & 2) == 0
        for vert in range(size):
            for j in range(2):
                x = col - j
                y = (size - 1 - vert) if upward else vert
                if not func[y][x]:
                    modules[y][x] = bool(bits[i]) if i < nbits else False
                    i += 1
        right -= 2


def _mask_cond(mask: int, r: int, c: int) -> bool:
    if mask == 0:
        return (r + c) % 2 == 0
    if mask == 1:
        return r % 2 == 0
    if mask == 2:
        return c % 3 == 0
    if mask == 3:
        return (r + c) % 3 == 0
    if mask == 4:
        return (r // 2 + c // 3) % 2 == 0
    if mask == 5:
        return (r * c) % 2 + (r * c) % 3 == 0
    if mask == 6:
        return ((r * c) % 2 + (r * c) % 3) % 2 == 0
    if mask == 7:
        return ((r + c) % 2 + (r * c) % 3) % 2 == 0
    raise ValueError(f"mask 只能是 0-7：{mask}")


def _apply_mask(modules, func, size: int, mask: int):
    grid = [row[:] for row in modules]
    for r in range(size):
        for c in range(size):
            if not func[r][c] and _mask_cond(mask, r, c):
                grid[r][c] = not grid[r][c]
    return grid


def _draw_format(grid, size: int, mask: int) -> None:
    data = (_ECL_L_BITS << 3) | mask
    rem = data
    for _ in range(10):
        rem = (rem << 1) ^ ((rem >> 9) * 0x537)
    bits = ((data << 10) | rem) ^ 0x5412

    def bit(i: int) -> bool:
        return bool((bits >> i) & 1)

    for i in range(6):
        grid[i][8] = bit(i)
    grid[7][8] = bit(6)
    grid[8][8] = bit(7)
    grid[8][7] = bit(8)
    for i in range(9, 15):
        grid[8][14 - i] = bit(i)
    for i in range(8):
        grid[8][size - 1 - i] = bit(i)
    for i in range(8, 15):
        grid[size - 15 + i][8] = bit(i)
    grid[size - 8][8] = True


def _penalty(grid, size: int) -> int:
    score = 0
    # 规则 1：同色连续 5 个及以上
    for r in range(size):
        run = 1
        for c in range(1, size):
            if grid[r][c] == grid[r][c - 1]:
                run += 1
            else:
                if run >= 5:
                    score += 3 + run - 5
                run = 1
        if run >= 5:
            score += 3 + run - 5
    for c in range(size):
        run = 1
        for r in range(1, size):
            if grid[r][c] == grid[r - 1][c]:
                run += 1
            else:
                if run >= 5:
                    score += 3 + run - 5
                run = 1
        if run >= 5:
            score += 3 + run - 5
    # 规则 2：2x2 同色块
    for r in range(size - 1):
        for c in range(size - 1):
            v = grid[r][c]
            if v == grid[r][c + 1] == grid[r + 1][c] == grid[r + 1][c + 1]:
                score += 3
    # 规则 3：类定位图形 1:1:3:1:1 找 40 分
    p_a = [True, False, True, True, True, False, True, False, False, False, False]
    p_b = [False, False, False, False, True, False, True, True, True, False, True]
    for r in range(size):
        row = grid[r]
        for c in range(size - 10):
            seg = row[c:c + 11]
            if seg == p_a or seg == p_b:
                score += 40
    for c in range(size):
        col = [grid[r][c] for r in range(size)]
        for r in range(size - 10):
            seg = col[r:r + 11]
            if seg == p_a or seg == p_b:
                score += 40
    # 规则 4：黑块比例
    dark = sum(1 for row in grid for v in row if v)
    k = abs(dark * 100 // (size * size) - 50) // 5
    score += k * 10
    return score


def encode_matrix(text: str, mask: int | None = None) -> list[list[bool]]:
    """把文本编码成 QR 模块矩阵（Byte 模式，ECC L，版本按长度自适应 1-10）。"""
    payload = str(text).encode("utf-8")
    version = _choose_version(len(payload))
    codewords = _make_codewords(version, payload)
    bits: list[int] = []
    for byte in codewords:
        _append_bits(bits, byte, 8)
    modules, func, size = _build_base(version)
    _place_data(modules, func, bits, size)
    if mask is not None:
        if not (0 <= int(mask) <= 7):
            raise ValueError("mask 只能是 0-7")
        grid = _apply_mask(modules, func, size, int(mask))
        _draw_format(grid, size, int(mask))
        return grid
    best_score = None
    best_grid = None
    for m in range(8):
        grid = _apply_mask(modules, func, size, m)
        _draw_format(grid, size, m)
        score = _penalty(grid, size)
        if best_score is None or score < best_score:
            best_score = score
            best_grid = grid
    return best_grid


def matrix_to_png(matrix, scale: int = 8, border: int = 4) -> bytes:
    """把模块矩阵画成 PNG（1 位黑白图，含静区）；需要 PIL。"""
    from PIL import Image

    n = len(matrix)
    scale = max(1, int(scale))
    border = max(0, int(border))
    image = Image.new("1", ((n + border * 2) * scale, (n + border * 2) * scale), 1)
    px = image.load()
    for r in range(n):
        for c in range(n):
            if matrix[r][c]:
                y0 = (r + border) * scale
                x0 = (c + border) * scale
                for dy in range(scale):
                    for dx in range(scale):
                        px[x0 + dx, y0 + dy] = 0
    buf = io.BytesIO()
    image.save(buf, format="PNG")
    return buf.getvalue()
