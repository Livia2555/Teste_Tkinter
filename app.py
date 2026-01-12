import customtkinter as ctk 
from tkinter import *
from tkinter import messagebox
import openpyxl, xlrd
import pathlib  
from openpyxl import Workbook


# testando a aparencia padrao do sistema
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

# CHAMA TODAS AS FUNÇOES
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.layout_config()
        self.appearance()
        self.todosistema()

    def layout_config(self):
        self.title("sistema de gestãod e clientes")
        self.geometry("700x500")
        
    def appearance(self):
        self.lb_apm = ctk.CTkLabel(self, text="Tema", bg_color="transparent", text_color=["#000", "#fff"]).place(x=50,y=430)
        self.opt_apm = ctk.CTkOptionMenu(self, values=["Light", "Dark", "System"],command=self.change_apm).place(x=50,y=460)

    def todosistema(self):
        frame = ctk.CTkFrame(self,width=700, height=50, corner_radius=0, bg_color="teal", fg_color="teal").place(x=0, y=10)
        title =ctk.CTkLabel(frame, text="Sistema de gestao de clientes", font=("Century Gothics bold",24), text_color="#fff").place(x=190, y=10)

        span =ctk.CTkLabel(self, text="por favor preencher todos os dados", font=("Century Gothics bold",16), text_color=["#000", "#fff"]).place(x=50, y=70)


        ficheiro = pathlib.Path("Clientes.xlsx")

        if ficheiro.exists():
            pass
        else:
            ficheiro_excel = Workbook()      # ← substitui ficheiro.Workbook()
            folha = ficheiro_excel.active    # ← agora existe

            folha['A1'] = "Nome completo"
            folha['B1'] = "Contato"
            folha['C1'] = "Idade"
            folha['D1'] = "Gênero"
            folha['E1'] = "Endereço"
            folha['F1'] = "Observação"

            ficheiro_excel.save(ficheiro) 

        def subimit():
             
             #pegando os dados dos entrys
             name= name_value.get()
             contact= contact_value.get()
             age= age_value.get()
             gender=gender_combobox.get()
             address= address_value.get()
             obs= obs_entry.get(0.0, END)

             ficheiro= openpyxl.load_workbook('Clientes.xlsx')
             folha= ficheiro.active
             folha.cell(column=1,row=folha.max_row+1,value=name)
             folha.cell(column=2,row=folha.max_row+1,value=contact)
             folha.cell(column=3,row=folha.max_row+1,value=age)
             folha.cell(column=4,row=folha.max_row+1,value=gender)
             folha.cell(column=5,row=folha.max_row+1,value=address)
             folha.cell(column=6,row=folha.max_row+1,value=obs)

             ficheiro.save(r"Clientes.xlsx")
             messagebox.showinfo("sistema","dados salvos com sucesso!")

        def clear():
            name_value.set("")
            contact_value.set("")
            age_value.set("")
            address_value.set("")
            obs_entry.delete(0.0, END)

        #texts variables
        name_value =StringVar()
        contact_value=StringVar()
        age_value= StringVar()
        address_value= StringVar()
        


        #ENTRYS#
        name_entry =ctk.CTkEntry(self,width=350,textvariable=name_value, font=("Century Gothics",16),fg_color="transparent")

        contact_entry =ctk.CTkEntry(self,width=200,textvariable=contact_value,font=("Century Gothics",16),fg_color="transparent")

        age_entry =ctk.CTkEntry(self,width=150,textvariable=age_value, font=("Century Gothics",16),fg_color="transparent")

        address_entry =ctk.CTkEntry(self,width=250,textvariable=address_value, font=("Century Gothics",16),fg_color="transparent")

        #ComboBox#
        gender_combobox = ctk.CTkComboBox(self, values=["masculino", "feminino"],font=("Century Gothics bold",14),width=150)

        gender_combobox.set("masculino")

        #ENTRADA DE OBS#
        obs_entry = ctk.CTkTextbox(self, width=500, height=150, font=("arial",18),border_color="#aaa",border_width=2, fg_color="transparent")



        #LABELS DO PROJETO#
        lb_name= ctk.CTkLabel(self, text="nome completo",font=("Century Gothics bold",16), text_color=["#000", "#fff"])

        lb_contact= ctk.CTkLabel(self, text="seu contato", font=("Century Gothics bold",16), text_color=["#000", "#fff"])

        lb_age=ctk.CTkLabel(self, text="sua idade", font=("Century Gothics bold",16), text_color=["#000", "#fff"])

        lb_gander = ctk.CTkLabel(self, text="seu genero", font=("Century Gothics bold",16), text_color=["#000", "#fff"])

        lb_address = ctk.CTkLabel(self, text="seu endereço", font=("Century Gothics bold",16), text_color=["#000", "#fff"])

        lb_obs= ctk.CTkLabel(self, text="observações", font=("Century Gothics bold",16), text_color=["#000", "#fff"])

        btn_subimit = ctk.CTkButton(self, text="Salvar dados".upper(), command=subimit, fg_color="#151", hover_color="#131").place(x=300 , y=420)

        btn_subimit = ctk.CTkButton(self, text="Limpar campos".upper(), command=clear, fg_color="#151", hover_color="#131").place(x=500 , y=420)


        #posicionando os elementos na janela 
        lb_name.place(x=50,y=120)
        name_entry.place(x=59,y=150)

        lb_contact.place(x=450,y=120)
        contact_entry.place(x=450,y=150)

        lb_age.place(x=300,y=190)
        age_entry.place(x=300,y=220)

        lb_address.place(x=500,y=190)
        address_entry.place(x=500,y=220)

        lb_gander.place(x=50,y=190)
        gender_combobox.place(x=50,y=220)

        lb_obs.place(x=50,y=260)
        obs_entry.place(x=190,y=260)

        



    def change_apm(self, nova_aparencia):
        ctk.set_appearance_mode(nova_aparencia)




if __name__=="__main__":
    app = App()
    app.mainloop()