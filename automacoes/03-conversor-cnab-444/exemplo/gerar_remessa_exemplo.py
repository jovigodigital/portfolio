"""Gera uma remessa CNAB 444 FICTÍCIA (remessa_exemplo.txt) para testar o conversor.
Nomes, CPFs e valores são inventados."""
import random, datetime as dt
random.seed(3)

def linha(campos):
    l = [" "] * 444
    for ini, txt in campos:
        for i, ch in enumerate(txt): l[ini - 1 + i] = ch
    return "".join(l)
num = lambda v, n: str(int(round(v))).zfill(n)[-n:]
alf = lambda s, n: s.upper()[:n].ljust(n)
ddmmaa = lambda d: d.strftime("%d%m%y")

def cpf_ficticio():
    b = [random.randint(0, 9) for _ in range(9)]
    for n in (10, 11):
        s = sum(x * (n - i) for i, x in enumerate(b)); b.append((s * 10) % 11 % 10)
    return "".join(map(str, b)).zfill(14)

hoje = dt.date(2026, 11, 20)
linhas = [linha([(1, "01REMESSA01COBRANCA       "), (27, num(12345, 20)), (47, alf("ORIGINADORA EXEMPLO LTDA", 30)),
                 (77, "611"), (80, alf("BANCO EXEMPLO", 15)), (95, ddmmaa(hoje)), (109, "MX"), (111, num(523, 7)), (439, num(1, 6))])]
nomes = ["ANA SOUZA", "BRUNO LIMA", "CARLA DIAS", "DANIEL ROCHA", "EDUARDA MELO", "FABIO NUNES", "GABRIELA REIS", "HUGO PINTO"]
for i in range(1, 41):
    face = random.uniform(150, 900); pv = face * random.uniform(0.80, 0.93)
    venc = hoje + dt.timedelta(days=30 * random.randint(1, 36))
    linhas.append(linha([(1, "1"), (2, "000000"), (8, "0"), (11, num(0, 10)), (21, "01"), (23, "00"), (25, "0000"), (29, "00"), (31, "0000"),
        (35, "AA"), (37, "0"), (38, alf(f"CTR{100000 + i}-{i % 12 + 1:02d}", 25)), (63, "000"), (83, num(0, 10)), (95, "000000"),
        (109, "01"), (111, alf(f"DOC{i:06d}", 10)), (121, ddmmaa(venc)), (127, num(face * 100, 13)), (140, "000"), (143, "00000"),
        (148, "01"), (151, ddmmaa(hoje)), (157, "00"), (159, "0"), (160, "02"), (174, alf("TC-000523/2026", 19)),
        (193, num(pv * 100, 13)), (206, num(0, 13)), (219, "01"), (221, cpf_ficticio()), (235, alf(random.choice(nomes), 40)),
        (275, alf("RUA EXEMPLO, 100 - CENTRO", 40)), (315, alf("", 9)), (324, "   "), (327, "01001000"),
        (335, alf("CEDENTE EXEMPLO S/A", 46)), (381, num(11111111000191, 14)), (395, num(0, 44)), (439, num(i + 1, 6))]))
linhas.append(linha([(1, "9"), (439, num(len(linhas) + 1, 6))]))
open("remessa_exemplo.txt", "w", encoding="cp1252", newline="\r\n").write("\n".join(linhas) + "\n")
print(len(linhas), "registros gravados em remessa_exemplo.txt")
