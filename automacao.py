from docx import Document

document = Document()

document.add_heading('Caso de Teste', 0)

document.add_heading('1. Introdução', level=1)
document.add_paragraph('Este documento detalha os casos de teste para validação do sistema.')

document.add_heading('2. Escopo', level=1)
document.add_paragraph('Inclui testes funcionais.')

document.add_heading('3. Casos de Teste', level=1)

# Dados exatamente como na imagem
gravacoes = [
    ("CT01", "Acesso à página inicial", "Aplicação Flask em execução",
     "Acessar a rota / via navegador", "Nenhuma",
     "Página carregada com sucesso (status 200)", "Aprovado", "Beatriz Almeida"),

    ("CT02", "Saudação ao chatbot", "Sistema carregado",
     "1. Acessar página 2. Digitar mensagem 3. Enviar", "oi",
     "Olá! Bem-vindo à escola. Como posso ajudar?", "Aprovado", "Beatriz Almeida"),

    ("CT03", "Consulta sobre matrícula", "Sistema carregado",
     "1. Acessar página 2. Digitar pergunta 3. Enviar", "como faço a matrícula",
     "Retornar instruções sobre matrícula", "Aprovado", "Beatriz Almeida"),

    ("CT04", "Consulta de notas", "Sistema carregado",
     "1. Acessar página 2. Digitar pergunta 3. Enviar", "como ver minhas notas",
     "Retornar informações sobre consulta de notas", "Aprovado", "Beatriz Almeida"),

    ("CT05", "Mensagem vazia", "Sistema carregado",
     "1. Acessar página 2. Enviar", "(vazio)",
     "Digite uma pergunta", "Aprovado", "Beatriz Almeida"),

    ("CT06", "Mensagem desconhecida", "Sistema carregado",
     "1. Acessar página 2. Digitar mensagem 3. Enviar", "teste",
     "Desculpe, não entendi sua dúvida.", "Aprovado", "Beatriz Almeida"),
]

# Criando tabela
table = document.add_table(rows=1, cols=8)
hdr_cells = table.rows[0].cells

hdr_cells[0].text = 'ID'
hdr_cells[1].text = 'Cenário'
hdr_cells[2].text = 'Pré-condição'
hdr_cells[3].text = 'Passos'
hdr_cells[4].text = 'Entrada'
hdr_cells[5].text = 'Resultado Esperado'
hdr_cells[6].text = 'Status'
hdr_cells[7].text = 'Autor do teste'

# Preenchendo tabela corretamente
for id, cenario, pre_condicao, passos, entrada, resultado, status, autor in gravacoes:
    row_cells = table.add_row().cells
    row_cells[0].text = id
    row_cells[1].text = cenario
    row_cells[2].text = pre_condicao
    row_cells[3].text = passos
    row_cells[4].text = entrada
    row_cells[5].text = resultado
    row_cells[6].text = status
    row_cells[7].text = autor

document.save('casos_de_teste.docx')