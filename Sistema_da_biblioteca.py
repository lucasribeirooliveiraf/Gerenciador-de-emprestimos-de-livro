import openpyxl
from openpyxl.utils import column_index_from_string




from tkinter import *
from tkinter import ttk
from tkinter import messagebox
from tkinter import filedialog
from tkcalendar import DateEntry

import datetime
#Backend
aluno_selecionado = [" Nenhum",""]
livro_selecionado = [" Nenhum",""]
hoje = datetime.date.today()
from datetime import *

class Aluno:
    def __init__(self,nome,endereco,curso,ano,nascimento,livro):
        self.nome = nome
        self.endereco = endereco
        self.curso = curso
        self.ano = ano
        self.nascimento = nascimento
        self.livro = livro
    
    def dados_do_aluno(self):
        return[
            self.nome,
            self.endereco,
            self.curso,
            self.ano,
            self.nascimento,
            self.livro
            ]
    
class GerenciarAlunos:  
    @staticmethod
    def inserir_dados(info):
        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Dados_dos_alunos']
        #Encontrar ultima linha com dados na planilha
        ultima_linha = worksheet.max_row

        while all([
                worksheet.cell(row=ultima_linha, column=column_index_from_string('A')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('B')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('C')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('D')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('E')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('F')).value is None,]):
            ultima_linha -= 1

        #Adicionar nova linha no local da linha vazia
        linha = ultima_linha + 1

        #Define informações dos dados o aluno
        dados_do_aluno = info

        #Insere informações na planilha
        worksheet.cell(row=linha, column=column_index_from_string('A'),value= dados_do_aluno[0])
        worksheet.cell(row=linha, column=column_index_from_string('B'),value= dados_do_aluno[1])
        worksheet.cell(row=linha, column=column_index_from_string('C'),value= dados_do_aluno[2])
        worksheet.cell(row=linha, column=column_index_from_string('D'),value= dados_do_aluno[3])
        worksheet.cell(row=linha, column=column_index_from_string('E'),value= dados_do_aluno[4])
        worksheet.cell(row=linha, column=column_index_from_string('F'),value= dados_do_aluno[5])

        #Salvar e atualizar planilha
        workbook.save("dados.xlsx")
        workbook.close()

    @staticmethod
    def inserir_aluno():
        
        nome = e_nome.get()
        endereco = e_endereço.get()
        if endereco == "":
            endereco = "Não informado"
        curso = c_curso.get()
        ano = c_ano.get()
        nascimento = data_de_nascimento.get()
        livro = VerLivros.buscar_livro_pendente(nome)
        if livro == "":
            livro = "Nenhum livro"

        aluno = Aluno(nome,endereco,curso,ano,nascimento,livro)

        for item in (nome,endereco,curso,ano,nascimento,livro):
            if item == "":
                messagebox.showerror("Erro","Campos em branco!")
                return

        #Procurando por campos vazios
        
            
        #registrando valores
        GerenciarAlunos.inserir_dados(aluno.dados_do_aluno())

        e_nome.delete(0,END)
        e_endereço.delete(0,END)
        c_curso.delete(0,END)
        c_ano.delete(0,END)
        VerAlunos.mostrar_alunos()

    @staticmethod
    def atualizar_dados(i):
        
        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook["Dados_dos_alunos"]
        if i[0] != "":
            update_value = i[0]
            for row in worksheet.iter_rows():
                if row[0].value == update_value:
                    nome_antigo = row[0].value
                    nome_novo = e_nome.get()
                    row[0].value = e_nome.get()
                    row[1].value = e_endereço.get()
                    row[2].value = c_curso.get()
                    row[3].value = c_ano.get()
                    row[4].value = data_de_nascimento.get()
                    row[5].value = VerLivros.buscar_livro_pendente(row[0])
                    if row[5].value == "" or row[5].value == "nan":
                        row[5].value = "Nenhum"

                    for item in row:
                        if item.value == "":
                            messagebox.showerror("Erro","Campos em branco!")
                            return

                    worksheet_compras = workbook["Livros_pegos"]  
                    for r in worksheet_compras.iter_rows(min_row=2):
                        if r[0].value == nome_antigo:   
                            r[0].value = nome_novo

                    #Salvar mudanças
                    workbook.save("dados.xlsx")
                    workbook.close()
                    VerAlunos.mostrar_alunos()
                    messagebox.showinfo("Aluno(a) Atualizado","Informações do(a) aluno(a) alteradas com sucesso!")
                    break
        else:
            messagebox.showerror("Erro","Nenhum aluno foi selecionado!")
            return

    @staticmethod
    def deletar_dados(i):
        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Dados_dos_alunos']

        if i[0] == "":
            messagebox.showerror("Erro", "Nenhum aluno selecionado para remover.")
            return
        confirmar = messagebox.askyesno(
            "Confirmar exclusão",
            f"Tem certeza que deseja excluir o aluno '{i[0]}' do {i[3]} de {i[2]}?"
        )
        if not confirmar:
            return
        delete_value = i[0]
        
        for row in worksheet.iter_rows():
            if row[0].value == delete_value:
                worksheet.delete_rows(row[0].row)
            
                break
        
        #Salvar mudança
        workbook.save("dados.xlsx")
        workbook.close()
        VerAlunos.mostrar_alunos()        

class VerAlunos:
    @staticmethod
    def travar_campos_livros():
        #Travar os campos dos livros
        e_titulo.config(state="readonly")
        e_autor.config(state="readonly")
        c_situacao.config(state="disabled")
        dia_emprestimo.config(state="disabled")
        dia_devolucao.config(state="disabled")
        

        #Destravar os campos dos alunos
        e_nome.config(state="normal")
        e_endereço.config(state="normal")
        c_curso.config(state="normal")
        c_ano.config(state="normal")
        data_de_nascimento.config(state="normal")

    @staticmethod
    def ver_dados():
        
        def adicionar_na_lista(aluno):
            aluno[5] = VerLivros.buscar_livro_pendente(aluno[0])
            if search_data != "":
                if search_data in aluno[objetivo].lower():
                    lista.append(aluno)
                    
            else:
                lista.append(aluno)
            return lista

        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Dados_dos_alunos']
        lista = []
        
        search_data =  e_procurar_nome.get().strip().lower()
        filtro_ano = c_filtrar_ano.get()
        filtro_curso = c_filtrar_curso.get()

        objetivo = c_procurar.get()
        if objetivo == "Aluno":
            objetivo = int(0)
        else:
            objetivo = int(5)

        for row in worksheet.iter_rows(min_row=2,max_col=6):
             
            if filtro_ano != "Todos" and filtro_curso != "Todos": #Filtra por ano e curso
                if row[2].value == filtro_curso and row[3].value == filtro_ano:
                    aluno = [cell.value for cell in row]
                    adicionar_na_lista(aluno)
            elif filtro_ano == "Todos" and filtro_curso != "Todos": #Filtra por curso
                if row[2].value == filtro_curso:
                    aluno = [cell.value for cell in row]
                    adicionar_na_lista(aluno)
            elif filtro_ano != "Todos" and filtro_curso == "Todos": #Filtra por ano
                if row[3].value == filtro_ano:
                    aluno = [cell.value for cell in row]
                    adicionar_na_lista(aluno)
            else: #Não filtra
                aluno = [cell.value for cell in row]
                adicionar_na_lista(aluno)
            
            
               
        workbook.close()
        return lista

    @staticmethod
    def mostrar_alunos():
        VerAlunos.travar_campos_livros()
        
        botao_adicionar.config(command=GerenciarAlunos.inserir_aluno)
        botao_atualizar.config(command=lambda:GerenciarAlunos.atualizar_dados(aluno_selecionado))
        botao_remover.config(command=lambda:GerenciarAlunos.deletar_dados(aluno_selecionado))
        botao_livros.config(command=VerLivros.mostrar_Livros,text="Mostrar livros do aluno")
        #Tabela de alunos
        global tree_student
        list_header = ["Nome","Endereço", "Curso", "Ano","Data de Nascimento", "Livro pego"]

        #organizar lista de alunos
        
        student_list = VerAlunos.ver_dados()
        
        
        
        dados = sorted(student_list, key=lambda x: x[0])
        
        
        #ver todos alunos
        tree_student = ttk.Treeview(frameTabela, selectmode="extended", columns=list_header, show="headings")

        #Scrol vertical
        vertical_scrol = ttk.Scrollbar(frameTabela,orient="vertical",command=tree_student.yview)
        
        tree_student.configure(yscrollcommand= vertical_scrol.set)
        tree_student.grid(column=0,row=2, sticky= 'nsew')
        vertical_scrol.grid(column=1,row=2,sticky="ns")
        frameTabela.grid_columnconfigure(0, weight=12)
        
        for col in list_header:
            tree_student.heading(col,text=col.title(), anchor=NW)
            
            tree_student.column(col, width=70, anchor= "center")
        tree_student.column("Nome", width=100, anchor= NW)

        tree_student.column("Curso", width=15, anchor= "center")
        
        tree_student.column("Ano", width=15, anchor= "center")

        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Livros_pegos']

        for item in dados:
            pendencias = False
            for livro_pendente in worksheet.iter_rows(min_row=2, values_only=True):
                
                if livro_pendente[3] == "Pendente" and item[0] == livro_pendente[0]:

                    dia_pendencia = datetime.strptime(livro_pendente[4], "%d/%m/%Y").date()

                    if  hoje - timedelta(days=14) < dia_pendencia <= hoje - timedelta(days=7):
                        tree_student.insert('','end', values=item, tags="pendente")
                        pendencias = True
                        break
                    elif dia_pendencia <= hoje - timedelta(days=14):
                        pendencias = True

                        tree_student.insert('','end', values=item, tags="atrazado")
                        break
                else:
                    continue
            if pendencias == False:
                tree_student.insert('','end', values=item, tags="ok")
        
        tree_student.tag_configure("ok", background="white", foreground="black")
        tree_student.tag_configure("pendente", background="orange", foreground="black")
        tree_student.tag_configure("atrazado", background="tomato", foreground="white")

        tree_student.bind("<ButtonRelease-1>", on_select)

class Livro:
    def __init__(self,aluno,titulo,autor,situacao,emprestimo,devolucao):
        self.aluno = aluno
        self.titulo = titulo
        self.autor = autor
        self.situacao = situacao
        self.emprestimo= emprestimo
        self.devolucao = devolucao

    
    def dados_do_livro(self):
        return[
            self.aluno,
            self.titulo,
            self.autor,
            self.situacao,
            self.emprestimo,
            self.devolucao,
            ]

class GerenciarLivros:  
    @staticmethod
    def inserir_dados(info):

        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Livros_pegos']
        #Encontrar ultima linha com dados na planilha
        ultima_linha = worksheet.max_row

        while all([worksheet.cell(row=ultima_linha, column=column_index_from_string('A')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('B')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('C')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('D')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('E')).value is None,
                worksheet.cell(row=ultima_linha, column=column_index_from_string('F')).value is None,]):
            ultima_linha -= 1

        #Adicionar nova linha no local da linha vazia
        linha = ultima_linha + 1

        #Define informações dos dados o aluno
        dados_do_aluno = info

        #Insere informações na planilha
        worksheet.cell(row=linha, column=column_index_from_string('A'),value= dados_do_aluno[0])
        worksheet.cell(row=linha, column=column_index_from_string('B'),value= dados_do_aluno[1])
        worksheet.cell(row=linha, column=column_index_from_string('C'),value= dados_do_aluno[2])
        worksheet.cell(row=linha, column=column_index_from_string('D'),value= dados_do_aluno[3])
        worksheet.cell(row=linha, column=column_index_from_string('E'),value= dados_do_aluno[4])
        worksheet.cell(row=linha, column=column_index_from_string('F'),value= dados_do_aluno[5])

        #Salvar e atualizar planilha
        workbook.save("dados.xlsx")
        if info[3] == "Renovado":
            info[3] = "Pendente"
            GerenciarLivros.inserir_dados(info)
        workbook.close()

    @staticmethod
    def inserir_livro():
        aluno = aluno_selecionado[0]
        titulo = e_titulo.get()
        autor = e_autor.get()
        situacao = c_situacao.get()
        dia_do_emprestimo = dia_emprestimo.get()
        if situacao == "Pendente":
            dia_da_devolucao = "-------------"

        else:
            dia_da_devolucao = dia_devolucao.get()

        

        livro = Livro(aluno,titulo,autor,situacao,dia_do_emprestimo,dia_da_devolucao)
        
        for item in (aluno,titulo,autor,situacao,dia_do_emprestimo,dia_da_devolucao):
            if item == "":
                messagebox.showerror("Erro","Campos em branco!")
                return

        #Procurando por campos vazios
        
            
        #registrando valores
        GerenciarLivros.inserir_dados(livro.dados_do_livro())
        
        e_titulo.delete(0,END)
        e_autor.delete(0,END)
        c_situacao.delete(0,END)
        dia_emprestimo.delete(0,END)
        dia_devolucao.delete(0,END)
        VerLivros.mostrar_Livros()

    @staticmethod
    def atualizar_dados(i):
        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook["Livros_pegos"]
        if i[1] != "":
            update_day = i[4]
            update_value = i[1]
            for row in worksheet.iter_rows():
                if row[1].value == update_value and row[4].value == update_day:
                    
                    row[1].value = e_titulo.get()
                    row[2].value = e_autor.get()
                    if row[2].value == "":
                        row[2].value = "Desconhecido"
                    row[3].value = c_situacao.get()
                    row[4].value = dia_emprestimo.get()
                    if c_situacao.get() != "Pendente":
                        row[5].value = dia_devolucao.get()

                    for item in row:
                        if item.value == "":
                            messagebox.showerror("Erro","Campos em branco!")
                            return
                    
                    #Salvar mudanças
                    workbook.save("dados.xlsx")
                    workbook.close()
                    VerLivros.mostrar_Livros()
                    messagebox.showinfo("Dados do Livro Atualizado","Informações do livro alteradas com sucesso!")
                    break
        else:
            messagebox.showerror("Erro","Nenhum aluno foi selecionado!")
            return

    @staticmethod
    def deletar_dados(i):
        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Livros_pegos']

        if i[0] == "":
            messagebox.showerror("Erro", "Nenhum livro selecionado para remover.")
            return
        confirmar = messagebox.askyesno(
            "Confirmar exclusão",
            f"Tem certeza que deseja excluir o registro do livro '{i[0]}' pego dia {i[4]}?"
        )
        if not confirmar:
            return
        delete_value = i[0]
        
        for row in worksheet.iter_rows():
            if row[0].value == delete_value:
                worksheet.delete_rows(row[0].row)
            
                break
        
        #Salvar mudança
        workbook.save("dados.xlsx")
        workbook.close()
        VerLivros.mostrar_Livros()

class VerLivros:
    @staticmethod
    def ver_dados_livros():
        
        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Livros_pegos']
        lista = []
        
        
        for row in worksheet.iter_rows(min_row=2,max_col=6):
            if str(row[0].value) == str(aluno_selecionado[0]):
                livro = [cell.value for cell in row]
                lista.append(livro)
               
        workbook.close()
        return lista
    
    @staticmethod
    def travar_campos_aluno():
        #Travar os campos dos alunos
        e_nome.config(state="readonly")
        e_endereço.config(state="readonly")
        c_curso.config(state="disabled")
        c_ano.config(state="disabled")
        data_de_nascimento.config(state="disabled")

        #Destravar os campos dos livros
        e_titulo.config(state="normal")
        e_autor.config(state="normal")
        c_situacao.config(state="normal")
        dia_emprestimo.config(state="normal")
        dia_devolucao.config(state="normal")


    @staticmethod
    def mostrar_Livros():
        if aluno_selecionado[0] == " Nenhum":
            messagebox.showerror("Erro","Nenhum aluno foi selecionado!")
            return
        
        VerLivros.travar_campos_aluno()

        botao_livros.config(command=VerAlunos.mostrar_alunos,text="Mostrar lista de alunos")
        botao_adicionar.config(command=GerenciarLivros.inserir_livro)
        botao_atualizar.config(command=lambda:GerenciarLivros.atualizar_dados(livro_selecionado))
        botao_remover.config(command=lambda:GerenciarLivros.deletar_dados(livro_selecionado))
        #Tabela de Livros
        global tree_student
        list_header = ["Aluno","Titulo", "Autor", "Situação","Data de Emprestimo", "Data de devolução"]

        #organizar lista de livros dos alunos
        
        student_list = VerLivros.ver_dados_livros()
        
        dados = student_list
        
        
        #ver todos livros dos alunos
        tree_student = ttk.Treeview(frameTabela, selectmode="extended", columns=list_header, show="headings")

        #Scrol vertical
        vertical_scrol = ttk.Scrollbar(frameTabela,orient="vertical",command=tree_student.yview)
        
        tree_student.configure(yscrollcommand= vertical_scrol.set)
        tree_student.grid(column=0,row=2, sticky= 'nsew')
        vertical_scrol.grid(column=1,row=2,sticky="ns")
        frameTabela.grid_columnconfigure(0, weight=12)

        for col in list_header:
            tree_student.heading(col,text=col.title(), anchor=NW)
            tree_student.column(col, width=100, anchor= "center")
        
        for item in dados:
            tree_student.insert('','end', values=item)
            
        tree_student.bind("<ButtonRelease-1>", on_book_select)

    @staticmethod
    def buscar_livro_pendente(nome_aluno):
        workbook = openpyxl.load_workbook("dados.xlsx")
        worksheet = workbook['Livros_pegos']
        ultimo_livro = None

        # Percorre TODAS as linhas procurando o último livro "Pendente" do aluno
        for row in worksheet.iter_rows(min_row=2, values_only=True):
            aluno_nome, titulo, autor, situacao, emprestimo, devolucao = row

            if aluno_nome == nome_aluno and situacao == "Pendente":
                ultimo_livro = titulo

        workbook.close()
        return ultimo_livro if ultimo_livro else "Nenhum livro"


def on_select(event):
    global aluno_selecionado
    item_id = tree_student.focus()
    if not item_id:
        aluno_selecionado = None
        l_aluno_selecionado.config(text="Aluno(a) selecionado(a): Nenhum")
        return
    else:
        valores = tree_student.item(item_id, 'values')
        aluno_selecionado = valores
        l_aluno_selecionado.config(text=f"Aluno(a) selecionado(a): {valores[0]}")

        e_nome.delete(0,END)
        e_endereço.delete(0,END)
        c_curso.delete(0,END)
        c_ano.delete(0,END)
        e_livro.config(state="normal")
        e_livro.delete(0,END)

        e_nome.insert(END,aluno_selecionado[0])
        e_endereço.insert(END,aluno_selecionado[1])
        c_curso.set(aluno_selecionado[2])
        c_ano.set(aluno_selecionado[3])
        data_de_nascimento.set_date(aluno_selecionado[4])
        e_livro.insert(END,VerLivros.buscar_livro_pendente(aluno_selecionado[0]))
        e_livro.config(state="readonly")

def on_book_select(event):
    global livro_selecionado
    item_id = tree_student.focus()
    if not item_id:
        livro_selecionado = None
        return
    else:
        valores = tree_student.item(item_id, 'values')
        livro_selecionado = valores

        e_titulo.delete(0,END)
        e_autor.delete(0,END)

        e_titulo.insert(END,livro_selecionado[1])
        e_autor.insert(END,livro_selecionado[2])
        c_situacao.set(livro_selecionado[3])
        dia_emprestimo.set_date(livro_selecionado[4])
        if c_situacao.get() != "Pendente":
            dia_devolucao.set_date(livro_selecionado[5])

def situacao_livro(event):
    if c_situacao.get() == "Renovado":
        l_devolvido_dia.place_forget()
        dia_devolucao.place_forget()
        l_renovado_dia.place(x=134,y=130)
        dia_devolucao.place(x=137, y=150)
    elif c_situacao.get() == "Devolvido":
        l_renovado_dia.place_forget()
        l_devolvido_dia.place(x=134,y=130)
        dia_devolucao.place(x=137, y=150)
    else:
        l_renovado_dia.place_forget()
        l_devolvido_dia.place_forget()
        dia_devolucao.place_forget()

#Fim do backend

#Frontend
janela = Tk()
janela.title("Sistema da Biblioteca")
janela.configure(background="#ffffff")
janela.iconbitmap("Livros_icone.ico")


largura_tela = janela.winfo_screenwidth()
altura_tela = janela.winfo_screenheight()

posicao_x = (largura_tela // 2) - (1305 // 2)
posicao_y = (altura_tela // 2) - (720 // 2)
janela.geometry("1305x680+%d+%d"%(posicao_x,posicao_y))
janela.resizable(False,False)

cor = "#99E8CC"
cor_escura = "#00454b"
fonte = ("Ivy 10 bold")
#Separando frames obs:Adicionar cores depois

frameCima = Frame(janela,width= 350, height=25, relief="raised",background=cor_escura)
frameCima.grid(row=0,column=0,pady=1, sticky=NSEW)

frameBaixo = Frame(janela,width= 490, height=303, relief="flat",background=cor_escura)
frameBaixo.grid(row=1,column=0, pady=1, padx=0, sticky=NSEW)
frameBaixo.grid_propagate(False)

frameDireita = Frame(janela,width= 500, height=303, relief="flat",background=cor)
frameDireita.grid(row=0,column=1, rowspan= 2,pady=0, padx=1, sticky=NSEW)

frameTabela = Frame(janela,width= 800, height=603, relief="flat")
frameTabela.grid(row=2,column=0, columnspan=2,pady=1, padx=1, sticky=NSEW)


frameProcurar = Frame(frameBaixo, width=300, height=175, relief=RAISED,background=cor_escura)
frameProcurar.grid(row=6,column=0,pady=0, padx=5, sticky=NSEW)

#Dividindo o frame da direira

frameDados_Alunos = Frame(frameDireita, width=400, height=450, relief="flat",background=cor)
frameDados_Alunos.grid(row=1,column=0,pady=0, padx=1, sticky=NSEW)

linha = Frame(frameDireita, width=1, height=450, relief="flat",background=cor_escura)
linha.grid(row=1,column=1,pady=0, padx=1, sticky=NSEW)


frameDados_Livros = Frame(frameDireita, width=400, height=450, relief="flat",background=cor)
frameDados_Livros.grid(row=1,column=2,pady=0, padx=5, sticky=NSEW)

#Cabeçalho

image_tk = PhotoImage(file="livros.png")
small_image_tk = image_tk.subsample(6, 6)


label_imagem = Label(frameCima, image=small_image_tk,background=cor_escura)
label_imagem.grid(column=0,row=0,padx=15)
l_logo = Label(frameCima, text="Sistema da Biblioteca", height=1, anchor=NW, font=('Brush Script MT', 32),pady=30,foreground="white",background=cor_escura)
l_logo.grid(column=1,row=0)

#Entrada de dados dos alunos -------
l_nome = Label(frameDados_Alunos, text="Nome Completo *", height=1, anchor=NW, font=fonte,background=cor)
l_nome.place(x=4,y=10)
e_nome = Entry(frameDados_Alunos, width=45, justify="left", relief="solid")
e_nome.place(x=7,y=40)

l_endereço = Label(frameDados_Alunos, text="Endereço *", height=1, anchor=NW, font=fonte,background=cor)
l_endereço.place(x=4,y=70)
e_endereço = Entry(frameDados_Alunos, width=45, justify="left", relief="solid")
e_endereço.place(x=7,y=100)

l_curso = Label(frameDados_Alunos, text="Curso *", height=1, anchor=NW, font=fonte,background=cor)
l_curso.place(x=4,y=130)
c_curso = ttk.Combobox(frameDados_Alunos,width=12, font=fonte, state="readonly")
c_curso['values'] = ("ADM", "Cont", "Enfer", "Infor", "Redes", "----")
c_curso.place(x=7, y=150)

l_ano = Label(frameDados_Alunos, text="Ano *", height=1, anchor=NW, font=fonte,background=cor)
l_ano.place(x=134, y=130)
c_ano = ttk.Combobox(frameDados_Alunos,width=12, font=fonte, state="readonly")
c_ano['values'] = ("1º ano", "2º ano", "3º ano", "Outro")
c_ano.place(x=137, y= 150) 

l_data_de_nascimento = Label(frameDados_Alunos, text="Data de Nascimento *", anchor=NW, font=("Ivy 10"),background=cor)
l_data_de_nascimento.place(x=4,y=180)
data_de_nascimento = DateEntry(frameDados_Alunos,width=10, justify="center", date_pattern='dd/mm/yyyy', locale="pt_Br")
data_de_nascimento.place(x=7,y=200)




#Entrada de dados dos livros -------
l_titulo = Label(frameDados_Livros, text="Titulo do Livro *", height=1, anchor=NW, font=fonte,background=cor)
l_titulo.place(x=4,y=10)
e_titulo = Entry(frameDados_Livros, width=45, justify="left", relief="solid", state="readonly")
e_titulo.place(x=7,y=40)

l_autor = Label(frameDados_Livros, text="Autor(a) *", height=1, anchor=NW, font=fonte,background=cor)
l_autor.place(x=4,y=70)
e_autor = Entry(frameDados_Livros, width=45, justify="left", relief="solid", state="readonly")
e_autor.place(x=7,y=100)

l_pego_dia = Label(frameDados_Livros, text="Livro pego dia *", height=1, anchor=NW, font=fonte,background=cor)
l_pego_dia.place(x=4,y=130)
dia_emprestimo = DateEntry(frameDados_Livros,width=10, justify="center", date_pattern='dd/mm/yyyy', locale="pt_Br", state="disabled")
dia_emprestimo.place(x=7, y=150)

l_devolvido_dia = Label(frameDados_Livros, text="Livro devolvido dia", height=1, anchor=NW, font=("Ivy 10"),background=cor)

l_renovado_dia = Label(frameDados_Livros, text="Livro renovado dia", height=1, anchor=NW, font=("Ivy 10"),background=cor)

dia_devolucao = DateEntry(frameDados_Livros,width=10, justify="center", date_pattern='dd/mm/yyyy', locale="pt_Br", state="disabled")


l_situacao = Label(frameDados_Livros, text="Situação *", height=1, anchor=NW, font=fonte,background=cor)
l_situacao.place(x=4,y=180)
c_situacao = ttk.Combobox(frameDados_Livros,width=12, font=fonte, state="disabled")
c_situacao['values'] = ("Pendente","Renovado","Devolvido")
c_situacao.bind("<<ComboboxSelected>>", situacao_livro)
c_situacao.place(x=7, y=200)

l_livro = Label(frameDados_Livros, text="No momento está com: ", height=1, anchor=NW, font=("Ivy 10"),background=cor)
l_livro.place(x=4,y=230)
e_livro = Entry(frameDados_Livros, width=45, justify="left", relief="solid",state="readonly")
e_livro.place(x=7,y=250)


#Linha topo
l_linha_topo = Label(frameProcurar, text="", width=1, height= 1, anchor=NW, font=fonte,background=cor_escura)
l_linha_topo.grid(row=0,column=1, padx= 5, sticky=NSEW)


#Botoes -----------

botao_adicionar = Button(frameProcurar, text="Adicionar", command= GerenciarAlunos.inserir_aluno, width=9, anchor=CENTER, overrelief= RIDGE, font=("Ivy 10"))
botao_adicionar.grid(row=1,column=1, padx= 5, pady=2, sticky=NSEW)


botao_atualizar = Button(frameProcurar, text="Atualizar", command=lambda:GerenciarAlunos.atualizar_dados(aluno_selecionado), width=9, anchor=CENTER, overrelief= RIDGE, font=("Ivy 10"))
botao_atualizar.grid(row=2,column=1, padx= 5, pady=2, sticky=NSEW)


botao_remover = Button(frameProcurar, command=lambda:GerenciarAlunos.deletar_dados(aluno_selecionado), text="Remover", width=9, anchor=CENTER, overrelief= RIDGE, font=("Ivy 10"))
botao_remover.grid(row=3,column=1, padx= 5, pady=2, sticky=NSEW)

#Linha separatoria
l_linha = Label(frameProcurar, text="", width=1, height= 2, anchor=NW, font=fonte,background=cor_escura)
l_linha.grid(row=4,column=1, padx= 5, sticky=NSEW)
#Procurar Aluno(a)

l_procurar_nome = Label(frameProcurar, text="Procurar aluno[Inserir nome]", height=1, anchor=NW, font=fonte,foreground=cor,background=cor_escura)
l_procurar_nome.grid(row=6,column=1, padx= 5, sticky=NSEW)
e_procurar_nome = Entry(frameProcurar, width=25, justify="left", relief="solid")
e_procurar_nome.grid(row=7,column=1, padx= 5, sticky=NSEW)

c_procurar = ttk.Combobox(frameProcurar,width=12, font=("Ivy 10"), state="readonly")
c_procurar['values'] =  ("Aluno","Livro")
c_procurar.set("Aluno")
c_procurar.grid(row=7,column=2, padx= 5, pady=5, sticky=NSEW)

c_filtrar_ano = ttk.Combobox(frameProcurar,width=12, font=("Ivy 10"), state="readonly")
c_filtrar_ano['values'] =  ("1º ano", "2º ano", "3º ano", "Todos")
c_filtrar_ano.set("Todos")
c_filtrar_ano.grid(row=8,column=1, padx= 5, pady=5, sticky=NSEW)

c_filtrar_curso = ttk.Combobox(frameProcurar,width=12, font=("Ivy 10"), state="readonly")
c_filtrar_curso['values'] =  ("ADM", "Cont", "Enfer", "Infor", "Redes","----", "Todos")
c_filtrar_curso.set("Todos")
c_filtrar_curso.grid(row=8,column=2, padx= 5, pady=5, sticky=NSEW)

botao_procurar = Button(frameProcurar, command=VerAlunos.mostrar_alunos, text="Procurar", width=9, anchor=CENTER, overrelief= RIDGE, font=("Ivy 10"))
botao_procurar.grid(row=8,column=3, padx= 5, sticky=NSEW)

l_aluno_selecionado = Label(frameProcurar,wraplength=290,text=("Aluno(a) selecionado(a):" + str(aluno_selecionado[0])), height=1, anchor=NW, font=fonte, foreground="white",background=cor_escura)
l_aluno_selecionado.grid(row=9,column=1, padx= 5, sticky=NSEW)

botao_livros = Button(frameProcurar, command=VerLivros.mostrar_Livros, text="Mostrar livros do aluno", width=9, anchor=CENTER, overrelief= RIDGE, font=("Ivy 10"))
botao_livros.grid(row=10,column=1, padx= 5, pady=2, sticky=NSEW)

VerAlunos.mostrar_alunos()
janela.mainloop()