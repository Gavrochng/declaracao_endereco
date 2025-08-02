from flask import Flask, render_template, request, send_file
from docx import Document
import io
import datetime
import re

app = Flask(__name__)

def sanitizar_nome_para_arquivo(nome: str) -> str:
    if not nome:
        return "locador"
    # Remove acentos simples e caracteres não alfanuméricos (exceto _ e -)
    nome = nome.strip()
    # Substitui espaços por underscore
    nome = nome.replace(" ", "_")
    # Remove tudo que não for letra, número, underscore ou hífen
    nome = re.sub(r"[^\w\-]", "", nome)
    return nome or "locador"

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/gerar', methods=['POST'])
def gerar():
    # Função para substituir campos nos parágrafos mantendo formatação,
    # mesmo se o placeholder estiver dividido em vários runs.
    def substituir_campos(paragrafos, campos):
        for paragrafo in paragrafos:
            original = ''.join(run.text for run in paragrafo.runs)
            modificado = original
            for chave, valor in campos.items():
                if chave in modificado:
                    modificado = modificado.replace(chave, valor if valor is not None else '')

            if modificado != original:
                # Apaga todos os runs e insere um único com o texto final
                for run in paragrafo.runs:
                    run.text = ''
                if paragrafo.runs:
                    paragrafo.runs[0].text = modificado
                else:
                    paragrafo.add_run(modificado)

    # --- coleta de dados do formulário ---
    nome = request.form.get('nome')
    cpf = request.form.get('cpf')

    nome2 = request.form.get('nome2')
    cpf2 = request.form.get('cpf2')
    rua2 = request.form.get('rua2')
    numero2 = request.form.get('numero2')
    bairro2 = request.form.get('bairro2')
    cidade2 = request.form.get('cidade2')

    cidadeassinatura = request.form.get('cidadeassinatura')
    dataassinatura = request.form.get('dataassinatura')
    nomeassinatura = request.form.get('nomeassinatura')

    campos = {
        '{{nome}}': nome,
        '{{cpf}}': cpf,

        '{{nome2}}': nome2,
        '{{cpf2}}': cpf2,
        '{{rua2}}': rua2,
        '{{numero2}}': numero2,
        '{{bairro2}}': bairro2,
        '{{cidade2}}': cidade2,

        '{{cidadeassinatura}}': cidadeassinatura,
        '{{dataassinatura}}': dataassinatura,
        '{{nomeassinatura}}': nomeassinatura,
    }

    # Abre o modelo
    doc = Document('declaracaodeenderecosimples.docx')

    # Substitui nos parágrafos principais
    substituir_campos(doc.paragraphs, campos)

    # Substitui dentro das tabelas
    for tabela in doc.tables:
        for linha in tabela.rows:
            for celula in linha.cells:
                substituir_campos(celula.paragraphs, campos)

    # Substitui em cabeçalhos e rodapés (se houver)
    for section in doc.sections:
        substituir_campos(section.header.paragraphs, campos)
        substituir_campos(section.footer.paragraphs, campos)

    # Gera o arquivo em memória
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    # Monta nome com sanitização do nome do locador
    nome_sanitizado = (nome)
    filename = f'CONTRATO DE LOCAÇÃO DE IMÓVEL PARA FINS RESIDENCIAIS sem Fiador - {nome_sanitizado}.docx'

    return send_file(buffer, as_attachment=True, download_name=filename)

if __name__ == '__main__':
    app.run(debug=True)
