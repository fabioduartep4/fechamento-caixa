"""Fechamento de caixa: confere o que entrou com o total vendido no sistema."""
import csv
import json
import msvcrt
import os
import re
import shutil
import sys
import time
import tkinter as tk
from datetime import datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# No .exe, os recursos ficam numa pasta temporária; o histórico fica ao lado do programa.
RECURSOS = Path(__file__).resolve().parent
PASTA = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else RECURSOS
NOME_PLANILHA = "historico_fechamentos.csv"
# Escolhas deste computador (caixa e pasta da planilha), fora da pasta compartilhada.
CONFIG = Path(os.environ.get("APPDATA", PASTA)) / "FechamentoCaixa" / "config.json"
CAIXAS = ["Caixa 1", "Caixa 2"]
COLUNAS = ["Data", "Caixa", "Dinheiro contado", "Troco inicial", "Retiradas",
           "Dinheiro que entrou", "Cartão", "Pix", "A prazo (fiado)",
           "Recebimentos de fiado", "Total apurado", "Total no sistema",
           "Diferença", "Situação"]
NOMES_ANTIGOS = {"Dinheiro de vendas": "Dinheiro que entrou"}

VERDE, VERMELHO, AMARELO, CINZA = "#1b7f3b", "#b3261e", "#8a5a00", "#5f6368"


def ler_config():
    try:
        dados = json.loads(CONFIG.read_text(encoding="utf-8"))
        return dados if isinstance(dados, dict) else {}
    except (OSError, ValueError):
        return {}


def gravar(planilha, linha):
    """Acrescenta uma linha; a trava faz um caixa esperar o outro terminar."""
    with planilha.with_suffix(".lock").open("a+b") as trava:
        limite = time.monotonic() + 8
        while True:
            try:
                trava.seek(0)
                msvcrt.locking(trava.fileno(), msvcrt.LK_NBLCK, 1)
                break
            except OSError:
                if time.monotonic() > limite:
                    raise
                time.sleep(0.05)
        try:
            ajustar_colunas(planilha)
            novo = not planilha.exists() or planilha.stat().st_size == 0
            # utf-8-sig e ';' para abrir direto no Excel em português
            with planilha.open("a", newline="",
                               encoding="utf-8-sig" if novo else "utf-8") as arq:
                escritor = csv.writer(arq, delimiter=";")
                if novo:
                    escritor.writerow(COLUNAS)
                escritor.writerow(linha)
        finally:
            trava.seek(0)
            msvcrt.locking(trava.fileno(), msvcrt.LK_UNLCK, 1)


def ajustar_colunas(planilha):
    """Planilha de versão anterior: guarda uma cópia e aproveita os fechamentos."""
    if not planilha.exists() or planilha.stat().st_size == 0:
        return
    with planilha.open(encoding="utf-8-sig", errors="replace", newline="") as arq:
        linhas = list(csv.reader(arq, delimiter=";"))
    if linhas and linhas[0] == COLUNAS:
        return
    antigo = planilha.with_name(f"historico_antigo_{datetime.now():%Y%m%d_%H%M%S}.csv")
    cabecalho = [NOMES_ANTIGOS.get(c, c) for c in linhas[0]] if linhas else []
    if "Dinheiro contado" in cabecalho and set(cabecalho) <= set(COLUNAS):
        nova = planilha.with_suffix(".tmp")
        with nova.open("w", encoding="utf-8-sig", newline="") as arq:
            escritor = csv.DictWriter(arq, COLUNAS, restval="", delimiter=";")
            escritor.writeheader()
            escritor.writerows(dict(zip(cabecalho, l)) for l in linhas[1:] if l)
        shutil.copy2(planilha, antigo)
        nova.replace(planilha)
    else:
        planilha.rename(antigo)


def ler_valor(texto):
    """Converte '1.234,56', '1234,56' ou '1234.56' em Decimal. Vazio vale zero."""
    t = texto.replace("R$", "").replace(" ", "")
    if not t:
        return Decimal("0.00")
    if re.fullmatch(r"[1-9]\d{0,2}(\.\d{3})+(,\d{1,2})?", t):  # ponto de milhar
        t = t.replace(".", "")
    t = t.replace(",", ".")
    if not re.fullmatch(r"\d+(\.\d{1,2})?", t, re.ASCII):
        raise ValueError(texto)
    return Decimal(t).quantize(Decimal("0.01"))


def calcular_expressao(texto):
    """Resolve contas com + - × ÷ (multiplicação e divisão primeiro)."""
    t = re.sub(r"\s", "", texto).replace("*", "×").replace("/", "÷").replace("−", "-")
    partes = re.split(r"([-+×÷])", t)
    if partes[0] == "" and len(partes) > 2 and partes[1] == "-":  # começa negativo
        partes = ["0"] + partes[1:]
    numeros = []
    for n in partes[::2]:
        if re.fullmatch(r"[1-9]\d{0,2}(\.\d{3})+(,\d+)?", n):  # ponto de milhar
            n = n.replace(".", "")
        n = n.replace(",", ".")
        if not re.fullmatch(r"\d+(\.\d+)?", n, re.ASCII):
            raise ValueError(texto)
        numeros.append(Decimal(n))
    parcelas = [numeros[0]]
    for op, n in zip(partes[1::2], numeros[1:]):
        if op == "×":
            parcelas[-1] *= n
        elif op == "÷":
            parcelas[-1] /= n
        else:
            parcelas.append(n if op == "+" else -n)
    return sum(parcelas).quantize(Decimal("0.01"), ROUND_HALF_UP)


def formatar(valor):
    texto = f"{abs(valor):,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return ("-" if valor < 0 else "") + "R$ " + texto


def calcular(contado, troco, retiradas, cartao, pix, prazo, recebimentos, sistema):
    # o que foi retirado durante o dia também entrou como venda em dinheiro
    dinheiro = contado - troco + retiradas
    # fiado antigo recebido hoje entrou no caixa, mas não é venda de hoje
    apurado = dinheiro + cartao + pix + prazo - recebimentos
    diferenca = apurado - sistema
    situacao = "BATEU" if diferenca == 0 else "SOBROU" if diferenca > 0 else "FALTOU"
    return dinheiro, apurado, diferenca, situacao


class Calculadora(tk.LabelFrame):
    TECLAS = ["C", "⌫", "÷", "×",
              "7", "8", "9", "-",
              "4", "5", "6", "+",
              "1", "2", "3", "=",
              "0", "00", ","]

    def __init__(self, pai, ao_usar):
        super().__init__(pai, text=" Calculadora ", font=("Segoe UI", 11),
                         fg=CINZA, padx=12, pady=10)
        self.ao_usar = ao_usar
        self.pronto = False  # True logo após "=": o próximo número começa outra conta
        self.var = tk.StringVar()
        self.var.trace_add("write", lambda *_: self.atualizar())
        self.visor = tk.Entry(self, textvariable=self.var, font=("Segoe UI", 15),
                              width=18, justify="right")
        self.visor.grid(row=0, column=0, columnspan=4, sticky="ew")
        self.visor.bind("<Key>", self.digitou)
        self.visor.bind("<Return>", self.igual)
        self.visor.bind("<KP_Enter>", self.igual)
        self.visor.bind("<space>", self.espaco)
        self.visor.bind("<Escape>", lambda _: self.tecla("C"))
        self.lbl_resultado = tk.Label(self, font=("Segoe UI", 13, "bold"), anchor="e")
        self.lbl_resultado.grid(row=1, column=0, columnspan=4, sticky="ew", pady=6)

        for i, t in enumerate(self.TECLAS):
            tk.Button(self, text=t, font=("Segoe UI", 13), width=4, takefocus=0,
                      command=lambda t=t: self.tecla(t)).grid(
                row=2 + i // 4, column=i % 4, padx=2, pady=2, sticky="nsew",
                rowspan=2 if t == "=" else 1)

        self.btn_usar = tk.Button(self, font=("Segoe UI", 11, "bold"), command=self.usar,
                                  wraplength=230)
        self.btn_usar.grid(row=7, column=0, columnspan=4, sticky="ew", pady=(10, 0))
        self.atualizar()

    def valor(self):
        try:
            return calcular_expressao(self.var.get())
        except (ValueError, ArithmeticError):
            return None

    def atualizar(self):
        v = self.valor()
        self.lbl_resultado.config(text="" if v is None else "= " + formatar(v))
        self.btn_usar.config(state="disabled" if v is None or v < 0 else "normal")

    def digitou(self, evento):
        c = evento.char
        if not c or not c.isprintable():
            self.pronto = False  # setas, apagar etc. editam o resultado
            return None
        if c in "0123456789.,+-*/=":
            self.tecla(c.replace("*", "×").replace("/", "÷"))
        return "break"

    def tecla(self, t):
        if t == "=":
            self.igual()
            return
        if t == "C" or (self.pronto and t[0] in "0123456789.,"):
            self.var.set("")
        self.pronto = False
        if t == "⌫":
            self.var.set(self.var.get()[:-1])
        elif t != "C":
            if self.visor.selection_present():
                self.visor.delete("sel.first", "sel.last")
            self.visor.insert("insert", t)
        self.visor.focus()
        if t in ("C", "⌫"):
            self.visor.icursor("end")
        self.visor.xview("insert")

    def igual(self, _evento=None):
        v = self.valor()
        if v is None:
            if self.var.get().strip():
                self.lbl_resultado.config(text="Conta incompleta")
        else:
            self.var.set(formatar(v).replace("R$ ", ""))
            self.pronto = True
        self.visor.focus()
        self.visor.icursor("end")
        return "break"

    def espaco(self, _evento=None):
        """Espaço manda o resultado para o campo; Enter e '=' só fazem a conta."""
        v = self.valor()
        if v is None:
            self.igual()
        elif v < 0:
            self.lbl_resultado.config(text="Valor negativo")
        else:
            self.usar()
        return "break"

    def usar(self):
        v = self.valor()
        if v is not None and v >= 0:
            self.ao_usar(formatar(v).replace("R$ ", ""))
            self.pronto = True


class App(tk.Tk):
    CAMPOS = [("contado", "Dinheiro contado no caixa"),
              ("troco", "(–) Troco inicial"),
              ("retiradas", "(+) Retiradas do caixa"),
              ("cartao", "(+) Vendas no cartão"),
              ("pix", "(+) Pix fora da maquininha"),
              ("prazo", "(+) Vendas a prazo (fiado)"),
              ("recebimentos", "(–) Recebimentos de fiado"),
              ("sistema", "Total vendido no sistema")]

    def __init__(self):
        super().__init__()
        self.title("Fechamento de Caixa")
        try:
            self.iconbitmap(default=str(RECURSOS / "icone.ico"))
        except tk.TclError:
            pass  # sem o ícone o programa funciona igual
        self.resizable(False, False)
        self.configure(padx=24, pady=18)
        self.vars, self.entradas = {}, {}
        self.resultado = None
        config = ler_config()
        self.planilha = Path(config.get("pasta") or PASTA) / NOME_PLANILHA

        tk.Label(self, text="Fechamento de Caixa", font=("Segoe UI", 18, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w")
        tk.Label(self, text=datetime.now().strftime("%d/%m/%Y"), fg=CINZA,
                 font=("Segoe UI", 11)).grid(row=1, column=0, sticky="w", pady=(0, 10))

        self.caixa = tk.StringVar(
            value=config.get("caixa") if config.get("caixa") in CAIXAS else "Escolha o caixa")
        lista = ttk.Combobox(self, textvariable=self.caixa, values=CAIXAS, width=14,
                             state="readonly", font=("Segoe UI", 12))
        lista.grid(row=1, column=1, sticky="e", pady=(0, 10))
        lista.bind("<<ComboboxSelected>>", self.escolheu_caixa)
        lista.bind("<MouseWheel>", lambda _: "break")  # não troca de caixa sem querer

        for i, (nome, rotulo) in enumerate(self.CAMPOS):
            # espaço extra separa o que foi apurado do total do sistema
            espaco = (18, 5) if nome == "sistema" else 5
            tk.Label(self, text=rotulo, font=("Segoe UI", 12)).grid(
                row=i + 2, column=0, sticky="w", pady=espaco, padx=(0, 24))
            var = tk.StringVar()
            var.trace_add("write", lambda *_: self.atualizar())
            campo = tk.Entry(self, textvariable=var, font=("Segoe UI", 14),
                             width=13, justify="right")
            campo.grid(row=i + 2, column=1, pady=espaco)
            campo.bind("<Return>", self.proximo)
            campo.bind("<FocusIn>", lambda _, n=nome: self.escolher_campo(n))
            self.vars[nome], self.entradas[nome] = var, campo

        self.lbl_dinheiro = self.linha_total(10, "Dinheiro que entrou")
        self.lbl_apurado = self.linha_total(11, "Total apurado")

        self.lbl_status = tk.Label(self, font=("Segoe UI", 16, "bold"), fg="white",
                                   pady=12, width=30)
        self.lbl_status.grid(row=12, column=0, columnspan=2, sticky="ew", pady=14)

        tk.Button(self, text="Limpar", font=("Segoe UI", 12), command=self.limpar).grid(
            row=13, column=0, sticky="w", ipadx=10)
        self.btn_salvar = tk.Button(self, text="Salvar fechamento",
                                    font=("Segoe UI", 12, "bold"), command=self.salvar)
        self.btn_salvar.grid(row=13, column=1, sticky="e", ipadx=6)

        self.calculadora = Calculadora(self, self.receber_da_calculadora)
        self.calculadora.grid(row=0, column=2, rowspan=14, sticky="n", padx=(28, 0))

        rodape = tk.Frame(self)
        rodape.grid(row=14, column=0, columnspan=3, sticky="ew", pady=(16, 0))
        tk.Button(rodape, text="Escolher pasta da planilha", font=("Segoe UI", 10),
                  command=self.escolher_pasta).pack(side="left")
        self.lbl_planilha = tk.Label(rodape, font=("Segoe UI", 9), fg=CINZA,
                                     wraplength=440, justify="left")
        self.lbl_planilha.pack(side="left", padx=(10, 0))
        self.mostrar_planilha()

        self.escolher_campo("contado")
        self.atualizar()
        self.entradas["contado"].focus()

    def mostrar_planilha(self):
        self.lbl_planilha.config(text=f"Salvando em: {self.planilha.parent}")

    def guardar_config(self):
        dados = {"pasta": str(self.planilha.parent)}
        if self.caixa.get() in CAIXAS:
            dados["caixa"] = self.caixa.get()
        try:
            CONFIG.parent.mkdir(parents=True, exist_ok=True)
            CONFIG.write_text(json.dumps(dados, ensure_ascii=False), encoding="utf-8")
        except OSError as erro:
            messagebox.showwarning("Atenção", "A escolha vale só até fechar o "
                                   f"programa, pois não foi possível guardar:\n{erro}")

    def escolheu_caixa(self, _evento=None):
        self.guardar_config()
        self.entradas["contado"].focus()

    def escolher_pasta(self):
        pasta = filedialog.askdirectory(title="Pasta compartilhada da planilha",
                                        initialdir=self.planilha.parent, mustexist=True)
        if not pasta:
            return
        nova = Path(pasta) / NOME_PLANILHA
        try:
            if self.planilha.exists() and not nova.exists():
                shutil.copy2(self.planilha, nova)  # leva junto o que já foi salvo
        except OSError as erro:
            messagebox.showerror("Não foi possível usar esta pasta", str(erro))
            return
        self.planilha = nova
        self.mostrar_planilha()
        self.guardar_config()

    def escolher_campo(self, nome):
        """O resultado da calculadora vai para o último campo em que se clicou."""
        self.campo_atual = nome
        rotulo = re.sub(r"^\(.\) ", "", dict(self.CAMPOS)[nome])
        self.calculadora.btn_usar.config(text=f"Usar em: {rotulo}")

    def receber_da_calculadora(self, texto):
        self.vars[self.campo_atual].set(texto)
        self.entradas[self.campo_atual].focus()
        self.entradas[self.campo_atual].icursor("end")

    def linha_total(self, linha, texto):
        topo = 14 if linha == 10 else 0
        tk.Label(self, text=texto, font=("Segoe UI", 11), fg=CINZA).grid(
            row=linha, column=0, sticky="w", pady=(topo, 0))
        valor = tk.Label(self, font=("Segoe UI", 12, "bold"))
        valor.grid(row=linha, column=1, sticky="e", pady=(topo, 0))
        return valor

    def proximo(self, evento):
        evento.widget.tk_focusNext().focus()

    def status(self, texto, cor):
        self.lbl_status.config(text=texto, bg=cor)

    def atualizar(self):
        self.resultado = None
        self.btn_salvar.config(state="disabled")
        valores, invalido = {}, False
        for nome, var in self.vars.items():
            try:
                valores[nome] = ler_valor(var.get())
                self.entradas[nome].config(bg="white")
            except ValueError:
                invalido = True
                self.entradas[nome].config(bg="#ffd9d6")
        if invalido:
            self.lbl_dinheiro.config(text="—")
            self.lbl_apurado.config(text="—")
            self.status("Confira o valor em vermelho", AMARELO)
            return

        dinheiro, apurado, diferenca, situacao = calcular(**valores)
        self.lbl_dinheiro.config(text=formatar(dinheiro))
        self.lbl_apurado.config(text=formatar(apurado))
        if not self.vars["sistema"].get().strip():
            self.status("Informe o total do sistema", CINZA)
            return
        if situacao == "BATEU":
            self.status("BATEU! Caixa certo", VERDE)
        else:
            self.status(f"{situacao} {formatar(abs(diferenca))}",
                        VERMELHO if situacao == "FALTOU" else AMARELO)
        self.resultado = [valores["contado"], valores["troco"], valores["retiradas"],
                          dinheiro, valores["cartao"], valores["pix"],
                          valores["prazo"], valores["recebimentos"], apurado,
                          valores["sistema"], diferenca, situacao]
        self.btn_salvar.config(state="normal")

    def salvar(self):
        if self.resultado is None:
            return
        if self.caixa.get() not in CAIXAS:
            messagebox.showwarning("Escolha o caixa",
                                   "Selecione Caixa 1 ou Caixa 2 antes de salvar.")
            return
        linha = [datetime.now().strftime("%d/%m/%Y %H:%M"), self.caixa.get()]
        linha += [str(v).replace(".", ",") for v in self.resultado]
        try:
            gravar(self.planilha, linha)
        except PermissionError:
            messagebox.showerror("Não foi possível salvar",
                                 "A planilha está aberta no Excel, neste ou no outro "
                                 "caixa, ou a pasta não permite gravar.\n\nFeche a "
                                 "planilha e clique em Salvar de novo. Os valores "
                                 "continuam na tela.")
            return
        except OSError as erro:
            messagebox.showerror("Não foi possível salvar",
                                 "Confira se a pasta da planilha está acessível. Os "
                                 f"valores continuam na tela.\n\n{erro}")
            return
        messagebox.showinfo("Salvo", f"Fechamento do {self.caixa.get()} salvo em:\n"
                                     f"{self.planilha}")
        self.limpar()

    def limpar(self):
        for var in self.vars.values():
            var.set("")
        self.entradas["contado"].focus()


if __name__ == "__main__":
    App().mainloop()
