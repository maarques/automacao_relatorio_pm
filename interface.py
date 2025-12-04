import tkinter as tk
from tkinter import filedialog, messagebox
import os
import processamento

class AppRelatorio:
    def __init__(self, root):
        self.root = root
        self.configurar_janela()
        self.criar_widgets()

    def configurar_janela(self):
        self.root.title("Gerador de Relatórios Valeshop")
        self.root.geometry("600x220")
        self.root.resizable(False, False)

    def criar_widgets(self):
        # Container Principal
        frame = tk.Frame(self.root, padx=20, pady=20)
        frame.pack(expand=True, fill="both")

        # Rótulo
        lbl_instrucao = tk.Label(frame, text="Selecione o arquivo de Faturamento (.xlsm):", font=("Arial", 10))
        lbl_instrucao.pack(anchor="w", pady=(0, 5))

        # Área de Input
        frame_input = tk.Frame(frame)
        frame_input.pack(fill="x", pady=(0, 20))

        self.entry_caminho = tk.Entry(frame_input, font=("Arial", 10))
        self.entry_caminho.pack(side="left", fill="x", expand=True, padx=(0, 10))

        btn_buscar = tk.Button(frame_input, text="Buscar...", command=self.selecionar_arquivo)
        btn_buscar.pack(side="right")

        # Botão de Processar
        self.btn_processar = tk.Button(
            frame, 
            text="PROCESSAR RELATÓRIO", 
            font=("Arial", 12, "bold"), 
            bg="#4CAF50", 
            fg="white", 
            height=2,
            command=self.executar_processamento
        )
        self.btn_processar.pack(fill="x")

        # Rodapé
        lbl_footer = tk.Label(frame, text="O relatório será salvo na mesma pasta do arquivo original.", font=("Arial", 8), fg="gray")
        lbl_footer.pack(pady=(10, 0))

    def selecionar_arquivo(self):
        arquivo = filedialog.askopenfilename(
            title="Selecione a planilha",
            filetypes=[("Arquivos Excel", "*.xlsm *.xlsx")]
        )
        if arquivo:
            self.entry_caminho.delete(0, tk.END)
            self.entry_caminho.insert(0, arquivo)

    def executar_processamento(self):
        caminho_entrada = self.entry_caminho.get()
        
        if not caminho_entrada or not os.path.exists(caminho_entrada):
            messagebox.showwarning("Aviso", "Selecione um arquivo válido primeiro.")
            return

        # Feedback visual
        self.btn_processar.config(text="Processando...", state="disabled", bg="#8BC34A")
        self.root.update()

        try:
            # Chama a lógica de Leitura
            dfs, nome_aba, erro = processamento.ler_planilha(caminho_entrada)
            
            if erro:
                messagebox.showerror("Erro na Leitura", erro)
                self.resetar_botao()
                return

            if not dfs:
                messagebox.showinfo("Aviso", "Nenhum dado encontrado.")
                self.resetar_botao()
                return

            # Define onde salvar
            pasta = os.path.dirname(caminho_entrada)
            nome_orig = os.path.splitext(os.path.basename(caminho_entrada))[0]
            caminho_saida = os.path.join(pasta, f"RELATORIO_{nome_orig}.xlsx")

            # Chama a lógica de Escrita
            resultado = processamento.gerar_relatorio(dfs, nome_aba, caminho_saida)

            if resultado == "Sucesso":
                messagebox.showinfo("Sucesso", f"Relatório gerado!\nSalvo em:\n{caminho_saida}")
            else:
                messagebox.showerror("Erro ao Salvar", resultado)

        except Exception as e:
            messagebox.showerror("Erro Crítico", f"Ocorreu um erro inesperado:\n{e}")
        
        finally:
            self.resetar_botao()

    def resetar_botao(self):
        self.btn_processar.config(text="PROCESSAR RELATÓRIO", state="normal", bg="#4CAF50")
