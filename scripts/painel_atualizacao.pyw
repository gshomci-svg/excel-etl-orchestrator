"""
Painel de atualização das importações LATAM.

Abre uma janela que roda o rodar_organizadores.py e mostra o passo a passo ao vivo
(organizadores -> atualização da 1.Normalização -> relatórios).

Abrir com dois cliques no "Atualizar_Importacoes.bat" (pasta Importações). Na primeira vez
em cada computador, o .bat cria um ambiente Python local com os pacotes necessários.
"""
import os
import json
import queue
import re
import statistics
import subprocess
import sys
import threading
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, ttk

# ---------------- Caminhos ----------------
if getattr(sys, "frozen", False):                       # se virar .exe (PyInstaller)
    _aqui = Path(sys.executable).resolve().parent
else:
    _aqui = Path(__file__).resolve().parent
PASTA_SCRIPTS = _aqui if (_aqui / "rodar_organizadores.py").exists() else _aqui / ".scripts"
PASTA_BASE = PASTA_SCRIPTS.parent if PASTA_SCRIPTS.name.lower() in (".scripts", "scripts") else PASTA_SCRIPTS
if os.environ.get("IMPORTACOES_BASE"):          # permite apontar para outra pasta (ex.: dados de demonstração)
    PASTA_BASE = Path(os.environ["IMPORTACOES_BASE"]).resolve()
SCRIPT = PASTA_SCRIPTS / "rodar_organizadores.py"
PASTA_AUX = PASTA_BASE / ".aux"


def python_para_rodar() -> str:
    """Python que roda os scripts.

    Usa o ambiente LOCAL deste computador (o mesmo que abriu o painel, criado pelo
    Atualizar_Importacoes.bat em %LOCALAPPDATA%\\ImportacoesLATAM). Não usa a .venv da
    pasta Importações, porque um ambiente Python só funciona no computador em que foi criado.
    """
    if os.environ.get("PAINEL_PYTHON"):
        return os.environ["PAINEL_PYTHON"]
    if not getattr(sys, "frozen", False):
        atual = Path(sys.executable)
        if atual.name.lower() == "pythonw.exe" and atual.with_name("python.exe").exists():
            return str(atual.with_name("python.exe"))
        return str(atual)
    local = Path(os.environ.get("LOCALAPPDATA", "")) / "ImportacoesLATAM" / "venv" / "Scripts" / "python.exe"
    return str(local) if local.exists() else "python"


# ---------------- Cores e etapas ----------------
NAVY, NAVY2, GOLD, BRANCO, CINZA = "#061a33", "#0a2448", "#f5b400", "#ffffff", "#9fb0c8"
VERDE, VERMELHO, AMARELO = "#3ccf8e", "#ff6b5e", "#f5b400"

ETAPAS = [  # (textos que marcam o início da etapa no log, rótulo do passo)
    (("Preparando o backup", "Restaurando o backup"), "1. Backup da execução"),
    (("organizador_",), "2. Organizando a .temp"),
    (("Atualizando 1.Normalização",), "3. Atualizando a 1.Normalização"),
    (("Gerando relatórios",), "4. Gerando os relatórios"),
]


ARQ_TEMPOS = PASTA_AUX / "logs" / "tempos_execucoes.json"
PADRAO = {  # usados só enquanto não há histórico (1ª execução): segundos
    "backup": 3, "org_por_arquivo": 6, "org": 10, "sync": 70,
    "norm_por_arquivo": 20, "n_norm": 30, "rel": 30,
}


class Previsao:
    """Estima o tempo restante: histórico das últimas execuções + ritmo ao vivo da 1.Normalização."""

    def __init__(self):
        self.hist = []
        try:
            self.hist = json.loads(ARQ_TEMPOS.read_text(encoding="utf-8"))
        except Exception:
            pass
        self.inicio_etapa = {}          # etapa -> instante de início
        self.fim_etapa = {}
        self.etapa = None
        self.n_temp = None              # arquivos na .temp
        self.n_norm = None              # arquivos da 1.Normalização a atualizar
        self.t_lista_norm = None        # quando a lista foi impressa (fim da espera do OneDrive)
        self.norm_feitos = 0

    def tem_historico(self) -> bool:
        return bool(self.hist)

    def _med(self, chave):
        vals = [h[chave] for h in self.hist[-10:] if isinstance(h.get(chave), (int, float))]
        return statistics.median(vals) if vals else PADRAO[chave]

    # -- eventos vindos do log --
    def nova_etapa(self, i, agora):
        if self.etapa is not None and self.etapa not in self.fim_etapa:
            self.fim_etapa[self.etapa] = agora
        self.etapa = i
        self.inicio_etapa.setdefault(i, agora)

    def linha(self, txt, agora):
        m = re.search(r"\| arquivos: (\d+)", txt)
        if m:
            self.n_temp = int(m.group(1))
        m = re.match(r"(\d+) arquivo\(s\) para atualizar", txt)
        if m:
            self.n_norm = int(m.group(1))
            self.t_lista_norm = agora
        if re.match(r"\[\d+/\d+\]", txt):
            self.norm_feitos += 1

    # -- cálculo --
    def _esperado(self, i):
        if i == 0:
            return self._med("backup")
        if i == 1:
            return (self.n_temp * self._med("org_por_arquivo")) if self.n_temp else self._med("org")
        if i == 2:
            n = self.n_norm if self.n_norm is not None else self._med("n_norm")
            return self._med("sync") + n * self._med("norm_por_arquivo")
        return self._med("rel")

    def restante(self, agora):
        if self.etapa is None:
            return sum(self._esperado(i) for i in range(len(ETAPAS)))
        total = 0.0
        for i in range(self.etapa, len(ETAPAS)):
            if i > self.etapa:
                total += self._esperado(i)
                continue
            decorrido = agora - self.inicio_etapa[i]
            if i == 2 and self.t_lista_norm and self.n_norm:
                feitos = self.norm_feitos
                if feitos:                                   # ritmo real desta execução
                    ritmo = (agora - self.t_lista_norm) / feitos
                else:
                    ritmo = self._med("norm_por_arquivo")
                total += max(ritmo * (self.n_norm - feitos), 0)
            else:
                total += max(self._esperado(i) - decorrido, 5)
        return total

    def salvar(self, agora):
        """Guarda as durações desta execução para melhorar as próximas previsões."""
        if self.etapa is not None and self.etapa not in self.fim_etapa:
            self.fim_etapa[self.etapa] = agora
        d = {i: self.fim_etapa[i] - self.inicio_etapa[i] for i in self.inicio_etapa if i in self.fim_etapa}
        reg = {"data": datetime.now().isoformat(timespec="seconds")}
        if 0 in d:
            reg["backup"] = round(d[0], 1)
        if 1 in d:
            reg["org"] = round(d[1], 1)
            if self.n_temp:
                reg["org_por_arquivo"] = round(d[1] / self.n_temp, 2)
        if 2 in d and self.t_lista_norm and self.n_norm and self.norm_feitos == self.n_norm:
            reg["sync"] = round(self.t_lista_norm - self.inicio_etapa[2], 1)
            reg["norm_por_arquivo"] = round((self.fim_etapa[2] - self.t_lista_norm) / self.n_norm, 2)
            reg["n_norm"] = self.n_norm
        if 3 in d:
            reg["rel"] = round(d[3], 1)
        if len(reg) <= 1:
            return
        try:
            ARQ_TEMPOS.parent.mkdir(parents=True, exist_ok=True)
            ARQ_TEMPOS.write_text(json.dumps((self.hist + [reg])[-10:], ensure_ascii=False, indent=1),
                                  encoding="utf-8")
        except Exception:
            pass


def _fmt_dur(seg):
    seg = int(round(seg))
    if seg < 60:
        return "menos de 1 min"
    h, m = divmod(round(seg / 60), 60)
    return f"~{h} h {m:02d} min" if h else f"~{m} min"


class Painel(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Atualização das importações · LATAM")
        self.geometry("980x640")
        self.minsize(760, 480)
        self.configure(bg=NAVY)
        self.proc = None
        self.fila = queue.Queue()
        self.inicio = None
        self.erros = 0
        self._montar()
        self.protocol("WM_DELETE_WINDOW", self._fechar)
        self.after(150, self._ler_fila)

    # ---------- layout ----------
    def _montar(self):
        topo = tk.Frame(self, bg=NAVY)
        topo.pack(fill="x", padx=22, pady=(18, 6))
        tk.Label(topo, text=os.environ.get("IMPORTACOES_ORG", "ANÁLISE DE IMPORTAÇÕES").upper(), fg=GOLD, bg=NAVY,
                 font=("Segoe UI", 9, "bold")).pack(anchor="w")
        tk.Label(topo, text="Atualização das importações — LATAM", fg=BRANCO, bg=NAVY,
                 font=("Segoe UI", 17)).pack(anchor="w", pady=(2, 0))
        tk.Label(topo, text=f"Pasta: {PASTA_BASE}", fg=CINZA, bg=NAVY,
                 font=("Segoe UI", 8)).pack(anchor="w", pady=(2, 0))

        passos = tk.Frame(self, bg=NAVY)
        passos.pack(fill="x", padx=22, pady=(8, 4))
        self.lbl_passos = []
        for _, rotulo in ETAPAS:
            lb = tk.Label(passos, text="○  " + rotulo, fg=CINZA, bg=NAVY2, anchor="w",
                          font=("Segoe UI", 10), padx=10, pady=7)
            lb.pack(side="left", fill="x", expand=True, padx=(0, 6))
            self.lbl_passos.append(lb)

        status = tk.Frame(self, bg=NAVY)
        status.pack(fill="x", padx=22, pady=(8, 4))
        self.lbl_status = tk.Label(status, text="Pronto para iniciar.", fg=BRANCO, bg=NAVY,
                                   font=("Segoe UI", 11, "bold"), anchor="w")
        self.lbl_status.pack(side="left")
        self.lbl_tempo = tk.Label(status, text="", fg=CINZA, bg=NAVY, font=("Segoe UI", 9))
        self.lbl_tempo.pack(side="right")
        self.lbl_prev = tk.Label(status, text="", fg=GOLD, bg=NAVY, font=("Segoe UI", 9, "bold"))
        self.lbl_prev.pack(side="right", padx=(0, 16))
        self.prev = None

        estilo = ttk.Style(self)
        estilo.theme_use("clam")
        estilo.configure("Ouro.Horizontal.TProgressbar", troughcolor=NAVY2, background=GOLD,
                         bordercolor=NAVY2, lightcolor=GOLD, darkcolor=GOLD)
        self.barra = ttk.Progressbar(self, mode="indeterminate", style="Ouro.Horizontal.TProgressbar")
        self.barra.pack(fill="x", padx=22, pady=(0, 8))

        caixa = tk.Frame(self, bg=NAVY2)
        caixa.pack(fill="both", expand=True, padx=22, pady=(0, 10))
        self.log = tk.Text(caixa, bg=NAVY2, fg="#dbe4f0", insertbackground=BRANCO, relief="flat",
                           font=("Consolas", 9), wrap="word", padx=12, pady=10, state="disabled")
        rolagem = ttk.Scrollbar(caixa, command=self.log.yview)
        self.log.configure(yscrollcommand=rolagem.set)
        rolagem.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        self.log.tag_configure("titulo", foreground=GOLD, font=("Consolas", 9, "bold"))
        self.log.tag_configure("ok", foreground=VERDE)
        self.log.tag_configure("erro", foreground=VERMELHO)
        self.log.tag_configure("aviso", foreground=AMARELO)
        self.log.tag_configure("info", foreground=CINZA)

        rodape = tk.Frame(self, bg=NAVY)
        rodape.pack(fill="x", padx=22, pady=(0, 16))
        self.btn_iniciar = tk.Button(rodape, text="▶  Iniciar atualização", command=self.iniciar,
                                     bg=GOLD, fg=NAVY, activebackground="#ffd24d", relief="flat",
                                     font=("Segoe UI", 10, "bold"), padx=16, pady=6, cursor="hand2")
        self.btn_iniciar.pack(side="left")
        self.btn_aux = tk.Button(rodape, text="Abrir pasta dos relatórios", command=self.abrir_aux,
                                 bg=NAVY2, fg=BRANCO, activebackground="#10305c", relief="flat",
                                 font=("Segoe UI", 10), padx=14, pady=6, cursor="hand2")
        self.btn_aux.pack(side="left", padx=10)
        self.btn_desfazer = tk.Button(rodape, text="↩  Desfazer última execução", command=self.desfazer,
                                      bg=NAVY2, fg=BRANCO, activebackground="#10305c", relief="flat",
                                      font=("Segoe UI", 10), padx=14, pady=6, cursor="hand2")
        self.btn_desfazer.pack(side="left")
        tk.Button(rodape, text="Logs", command=self.abrir_logs, bg=NAVY2, fg=BRANCO,
                  activebackground="#10305c", relief="flat", font=("Segoe UI", 10),
                  padx=14, pady=6, cursor="hand2").pack(side="left", padx=10)
        tk.Button(rodape, text="Fechar", command=self._fechar, bg=NAVY2, fg=BRANCO,
                  activebackground="#10305c", relief="flat", font=("Segoe UI", 10),
                  padx=14, pady=6, cursor="hand2").pack(side="right")

        self._escrever(f"Scripts: {PASTA_SCRIPTS}\n", "info")
        self._escrever(f"Python:  {python_para_rodar()}\n", "info")
        if not SCRIPT.exists():
            self._escrever(f"\n! rodar_organizadores.py não encontrado em {PASTA_SCRIPTS}\n", "erro")
            self.btn_iniciar.configure(state="disabled")

    # ---------- execução ----------
    def iniciar(self):
        """Roda o processo completo (rodar_organizadores.py)."""
        if self.proc:
            return
        for lb, (_, rot) in zip(self.lbl_passos, ETAPAS):
            lb.configure(text="○  " + rot, fg=CINZA)
        self.modo = "executar"
        self.prev = Previsao()
        self._rodar([[str(SCRIPT)]], "Executando…")

    def desfazer(self):
        """Desfaz a última execução e gera os relatórios de novo."""
        if self.proc:
            return
        try:
            sys.path.insert(0, str(PASTA_SCRIPTS))
            from backup_execucao import resumo_ultima_execucao
            info = resumo_ultima_execucao()
        except Exception as e:
            messagebox.showerror("Desfazer", f"Não foi possível ler o backup:\n{e}")
            return
        if not info:
            messagebox.showinfo("Desfazer", "Não há execução para desfazer.\n\n"
                                "Ou nenhuma execução foi feita com backup, ou a última já foi desfeita.")
            return
        quando = info["inicio"].replace("T", " às ")
        if not messagebox.askyesno(
                "Desfazer última execução",
                f"Execução de {quando}\nUsuário: {info['usuario']} ({info.get('computador', '')})\n\n"
                f"• {info['alterados']} arquivo(s) voltarão à versão anterior\n"
                f"• {info['criados']} arquivo(s) criado(s) por ela serão apagados\n\n"
                "Depois, os relatórios serão gerados de novo.\n\nDeseja desfazer?"):
            return
        for lb, (_, rot) in zip(self.lbl_passos, ETAPAS):
            lb.configure(text="○  " + rot, fg=CINZA)
        self.modo = "desfazer"
        self.prev = None
        self.lbl_prev.configure(text="")
        self._rodar([[str(PASTA_SCRIPTS / "backup_execucao.py"), "--desfazer"],
                     ("=============== Gerando relatórios (pipeline_normalizacao.py) ===============",
                      [str(PASTA_SCRIPTS / "pipeline_normalizacao.py")])],
                    "Desfazendo a última execução…")

    def _rodar(self, comandos, texto_status):
        self.erros = 0
        self.avisos = 0
        self._escrever(f"\n{'─' * 70}\nInício: {datetime.now():%d/%m/%Y %H:%M:%S}\n", "info")
        self.btn_iniciar.configure(state="disabled", text="Executando…")
        self.btn_desfazer.configure(state="disabled")
        self.lbl_status.configure(text=texto_status, fg=BRANCO)
        self.barra.configure(mode="indeterminate", value=0)
        self.barra.start(12)
        self.inicio = time.time()
        self._relogio()
        self.proc = True                                         # marca "ocupado" já
        threading.Thread(target=self._executar_sequencia, args=(comandos,), daemon=True).start()

    def _executar_sequencia(self, comandos):
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
        flags = 0x08000000 if os.name == "nt" else 0           # CREATE_NO_WINDOW: sem janela preta
        codigo = 0
        for args in comandos:
            if isinstance(args, tuple):                         # (cabeçalho para o log, comando)
                cabecalho, args = args
                self.fila.put("\n" + cabecalho + "\n")
            try:
                self.proc = subprocess.Popen(
                    [python_para_rodar(), "-u", *args], cwd=PASTA_BASE, env=env,
                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                    text=True, encoding="utf-8", errors="replace", creationflags=flags)
            except Exception as e:
                self.fila.put(f"! Não foi possível iniciar: {e}\n")
                codigo = -1
                break
            for linha in self.proc.stdout:
                self.fila.put(linha)
            codigo = self.proc.wait()
            if codigo != 0:
                break
        self.fila.put(("FIM", codigo))

    def _ler_fila(self):
        try:
            while True:
                item = self.fila.get_nowait()
                if isinstance(item, tuple):
                    self._terminou(item[1])
                else:
                    self._processar_linha(item)
        except queue.Empty:
            pass
        self.after(120, self._ler_fila)

    def _processar_linha(self, linha: str):
        txt = linha.strip()
        for i, (chave, rot) in enumerate(ETAPAS):
            if txt.startswith("=") and any(c in txt for c in chave):
                if self.prev:
                    self.prev.nova_etapa(i, time.time())
                for j, lb in enumerate(self.lbl_passos):
                    if j < i and lb.cget("fg") == GOLD:
                        lb.configure(text="✓  " + ETAPAS[j][1], fg=VERDE)
                self.lbl_passos[i].configure(text="●  " + rot, fg=GOLD)
                self.lbl_status.configure(text=rot)
        if self.prev:
            self.prev.linha(txt, time.time())
        baixo = txt.lower()
        sem_zeros = re.sub(r"'erros?': 0\b", "", baixo)          # "{'erro': 0}" não é erro
        grave = any(p in sem_zeros for p in ("erro", "traceback", "não gerados", "não instalado"))
        if txt.startswith("="):
            tag = "titulo"
        elif txt.startswith("!") and not grave:
            tag = "aviso"                                       # ex.: arquivo sem a coluna de modelo
            self.avisos += 1
        elif grave or "não encontrad" in sem_zeros:
            tag = "erro"
            self.erros += 1
        elif txt.startswith("!") or "em uso" in baixo or "aguardando" in baixo or "aviso" in baixo:
            tag = "aviso"
        elif any(p in baixo for p in ("criado", "atualizado", "acrescentada", "pdf salvo", "concluído", "concluída",
                                       "sincronização ok", "restaurado", "apagado (criado")):
            tag = "ok"
        else:
            tag = None
        self._escrever(linha, tag)

    def _terminou(self, codigo: int):
        self.barra.stop()
        self.proc = None
        if self.prev:
            self.prev.salvar(time.time())
            self.prev = None
        self.lbl_prev.configure(text="")
        dur = time.time() - self.inicio if self.inicio else 0
        self.inicio = None
        sucesso = codigo == 0                                   # o processo decide; avisos não são falha
        com_avisos = sucesso and (self.erros or getattr(self, "avisos", 0))
        self.barra.configure(mode="determinate", value=100 if sucesso else 0)
        for lb, (_, rot) in zip(self.lbl_passos, ETAPAS):
            if lb.cget("fg") == GOLD:
                lb.configure(text=("✓  " if sucesso else "✗  ") + rot, fg=VERDE if sucesso else VERMELHO)
        if sucesso and getattr(self, "modo", "") == "desfazer":
            self.lbl_status.configure(text="Última execução desfeita e relatórios gerados de novo.", fg=VERDE)
        elif com_avisos:
            self.lbl_status.configure(text=f"Concluído em {dur/60:.1f} min, com avisos (linhas em amarelo).", fg=AMARELO)
        elif sucesso:
            self.lbl_status.configure(text=f"Concluído com sucesso em {dur/60:.1f} min.", fg=VERDE)
        else:
            self.lbl_status.configure(text="Concluído com avisos/erros — veja as linhas em vermelho.", fg=VERMELHO)
        self._escrever(f"Fim: {datetime.now():%d/%m/%Y %H:%M:%S} (código {codigo})\n", "info")
        self.btn_iniciar.configure(state="normal", text="▶  Rodar de novo")
        self.btn_desfazer.configure(state="normal")

    def _relogio(self):
        if self.inicio:
            agora = time.time()
            s = int(agora - self.inicio)
            self.lbl_tempo.configure(text=f"Tempo: {s // 60:02d}:{s % 60:02d}")
            if self.prev:
                falta = self.prev.restante(agora)
                fim = datetime.fromtimestamp(agora + falta)
                extra = "" if self.prev.tem_historico() else " (estimativa inicial)"
                self.lbl_prev.configure(text=f"Previsão: {_fmt_dur(falta)} restante(s) · término ~{fim:%H:%M}{extra}")
                pct = 100 * s / max(s + falta, 1)
                if str(self.barra.cget("mode")) == "indeterminate":
                    self.barra.stop()
                    self.barra.configure(mode="determinate")
                self.barra.configure(value=max(float(self.barra.cget("value") or 0), min(pct, 99)))
            self.after(1000, self._relogio)

    # ---------- utilidades ----------
    def _escrever(self, texto, tag=None):
        self.log.configure(state="normal")
        self.log.insert("end", texto, tag or ())
        self.log.see("end")
        self.log.configure(state="disabled")

    def abrir_logs(self):
        self._abrir_pasta(PASTA_AUX / "logs")

    def abrir_aux(self):
        self._abrir_pasta(PASTA_AUX)

    def _abrir_pasta(self, pasta):
        pasta.mkdir(parents=True, exist_ok=True)
        if os.name == "nt":
            os.startfile(pasta)
        else:
            subprocess.Popen(["xdg-open", str(pasta)])

    def _fechar(self):
        if self.proc:
            if not messagebox.askyesno(
                    "Atualização em andamento",
                    "A atualização ainda está rodando.\n\nO que já foi gravado fica salvo e o backup "
                    "permite usar \"Desfazer última execução\" depois.\n\nDeseja interromper e fechar?"):
                return
            try:
                if hasattr(self.proc, "pid"):
                    if os.name == "nt":
                        subprocess.run(["taskkill", "/PID", str(self.proc.pid), "/T", "/F"],
                                       capture_output=True, creationflags=0x08000000)
                    else:
                        self.proc.kill()
            except Exception:
                pass
        self.destroy()


if __name__ == "__main__":
    Painel().mainloop()
