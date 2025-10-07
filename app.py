import os
from flask import Flask, request, jsonify, render_template, send_file
from datetime import datetime, timedelta
from supabase import create_client
from dotenv import load_dotenv
from openpyxl import Workbook
from io import BytesIO
from werkzeug.utils import secure_filename
import mimetypes

load_dotenv()

SUPABASE_URL = os.getenv("SUPABASE_URL")
SUPABASE_KEY = os.getenv("SUPABASE_KEY")
FLASK_SECRET_KEY = os.getenv("FLASK_SECRET_KEY")

if not SUPABASE_URL or not SUPABASE_KEY:
    raise ValueError("❌ SUPABASE_URL e SUPABASE_KEY são obrigatórios!")
if not FLASK_SECRET_KEY:
    raise ValueError("❌ FLASK_SECRET_KEY é obrigatório!")

supabase = create_client(SUPABASE_URL.strip(), SUPABASE_KEY.strip())
app = Flask(__name__)
app.secret_key = FLASK_SECRET_KEY

def formatar_data_para_exibicao(data_iso):
    if not data_iso:
        return ""
    try:
        return datetime.strptime(data_iso, '%Y-%m-%d').strftime('%d/%m/%Y')
    except (ValueError, TypeError):
        return "Data inválida"

@app.route('/')
def dashboard():
    return render_template('dashboard.html')

@app.route('/cadastro', methods=['GET'])
def cadastro():
    servico_id = request.args.get('editar')
    servico = None
    if servico_id:
        try:
            resposta = supabase.table('servicos').select('*').eq('id', int(servico_id)).execute()
            if resposta.data:  # ✅ CORRIGIDO: .data adicionado
                servico = resposta.data[0]
                servico['data'] = formatar_data_para_exibicao(servico.get('data'))
                servico['data_vencimento'] = formatar_data_para_exibicao(servico.get('data_vencimento'))
                servico['data_vencimento_comissao'] = formatar_data_para_exibicao(servico.get('data_vencimento_comissao'))
        except Exception as e:
            print("Erro ao carregar serviço:", e)
    return render_template('cadastro.html', servico=servico)

@app.route('/listagem')
def listagem():
    return render_template('listagem.html')

@app.route('/visao-geral')
def visao_geral():
    return render_template('visao_geral.html')

@app.route('/servico/<int:servico_id>', methods=['GET'])
def obter_servico(servico_id):
    try:
        resposta = supabase.table('servicos').select('*').eq('id', servico_id).execute()
        if not resposta.data:  # ✅ Corrigido
            return jsonify({"erro": "Serviço não encontrado"}), 404
        return jsonify(resposta.data[0]), 200
    except Exception as e:
        print("Erro ao obter serviço:", str(e))
        return jsonify({"erro": "Erro ao carregar serviço"}), 500

@app.route('/listar', methods=['GET'])
def listar():
    try:
        resposta = supabase.table('servicos').select('*').order('id', desc=True).execute()
        servicos = resposta.data or []
        for servico in servicos:
            servico['data'] = formatar_data_para_exibicao(servico.get('data'))
            servico['data_vencimento'] = formatar_data_para_exibicao(servico.get('data_vencimento'))
            servico['data_vencimento_comissao'] = formatar_data_para_exibicao(servico.get('data_vencimento_comissao'))
        return jsonify(servicos), 200
    except Exception as e:
        print("Erro ao listar:", str(e))
        return jsonify({"erro": "Erro ao listar"}), 500

@app.route('/resumo', methods=['GET'])
def resumo():
    try:
        resposta = supabase.table('servicos').select('*').execute()
        servicos = resposta.data or []

        total = len(servicos)
        pago = pendente = em_analise = 0
        valor_pago = valor_pendente = valor_em_analise = 0.0
        forma_pagamento = {}
        comissoes_pagar = comissoes_pagas = 0.0
        margem_total = 0.0
        margem_detalhada = []

        for servico in servicos:
            status = servico['status']
            valor = float(servico['valor'])
            valor_pago_servico = float(servico.get('valor_pago', 0) or 0)

            if status == 'Pago':
                pago += 1
                valor_pago += valor
            elif status == 'Pendente':
                pendente += 1
                valor_pendente += (valor - valor_pago_servico)
            elif status == 'Em Análise':
                em_analise += 1
                valor_em_analise += valor

            forma = servico['forma_pagamento']
            forma_pagamento[forma] = forma_pagamento.get(forma, 0) + 1

            if servico.get('terceirizado'):
                valor_cobrado_terc = float(servico.get('valor_cobrado_terceirizada', 0))
                margem_valor = valor - valor_cobrado_terc
            else:
                margem_valor = valor

            margem_total += margem_valor

            cliente_curto = (servico['prestador'][:15] + '...') if len(servico['prestador']) > 15 else servico['prestador']
            servico_curto = (servico['tipo_servico'][:20] + '...') if len(servico['tipo_servico']) > 20 else servico['tipo_servico']
            margem_detalhada.append({
                'rotulo': f"{cliente_curto} - {servico_curto}",
                'margem': margem_valor
            })

            if servico.get('gera_comissao'):
                valor_comissao = float(servico.get('valor_comissao', 0))
                if servico.get('comissao_paga'):
                    comissoes_pagas += valor_comissao
                else:
                    comissoes_pagar += valor_comissao

        margem_detalhada.sort(key=lambda x: x['margem'])

        return jsonify({
            'total': total,
            'pago': pago,
            'pendente': pendente,
            'em_analise': em_analise,
            'valor_pago': valor_pago,
            'valor_pendente': valor_pendente,
            'valor_em_analise': valor_em_analise,
            'forma_pagamento': forma_pagamento,
            'margem_total': margem_total,
            'comissoes_pagar': comissoes_pagar,
            'comissoes_pagas': comissoes_pagas,
            'margem_detalhada': margem_detalhada
        }), 200

    except Exception as e:
        print("Erro no resumo:", str(e))
        return jsonify({"erro": "Erro ao gerar resumo"}), 500

@app.route('/salvar', methods=['POST'])
def salvar():
    try:
        data = request.get_json()
        if data is None:
            return jsonify({"mensagem": "❌ Dados inválidos."}), 400

        servico_id = data.get('id')
        campos_obrigatorios = ['data', 'prestador', 'empresas', 'tipo_servico', 'valor', 'data_vencimento', 'forma_pagamento']
        for campo in campos_obrigatorios:
            if not data.get(campo) or str(data.get(campo)).strip() == "":
                return jsonify({"mensagem": f"❌ Campo '{campo}' é obrigatório."}), 400

        def converter_data(data_str):
            if not data_str:
                return None
            try:
                return datetime.strptime(str(data_str).strip(), '%d/%m/%Y').strftime('%Y-%m-%d')
            except ValueError:
                raise ValueError("Formato de data inválido. Use DD/MM/AAAA.")

        def converter_valor(valor):
            if valor is None or valor == "":
                return 0.0
            try:
                if isinstance(valor, str):
                    valor = valor.replace('R$', '').replace('.', '').replace(' ', '')
                    valor = valor.replace(',', '.')
                return float(valor)
            except (ValueError, TypeError):
                return 0.0

        data_contrato = converter_data(data['data'])
        data_vencimento = converter_data(data['data_vencimento'])
        data_vencimento_comissao = converter_data(data.get('data_vencimento_comissao'))

        valor_servico = converter_valor(data.get('valor'))
        valor_pago = converter_valor(data.get('valor_pago'))
        valor_cobrado_terceirizada = converter_valor(data.get('valor_cobrado_terceirizada'))
        valor_pago_terceirizada = converter_valor(data.get('valor_pago_terceirizada'))
        valor_comissao = converter_valor(data.get('valor_comissao'))

        if valor_pago == 0:
            status = "Em Análise"
        elif valor_pago < valor_servico:
            status = "Pendente"
        else:
            status = "Pago"

        dados_para_salvar = {
            'data': data_contrato,
            'prestador': str(data['prestador']).strip(),
            'empresas': str(data['empresas']).strip(),
            'tipo_servico': str(data['tipo_servico']).strip(),
            'valor': valor_servico,
            'valor_pago': valor_pago,
            'data_vencimento': data_vencimento,
            'status': status,
            'forma_pagamento': str(data['forma_pagamento']).strip(),
            'observacao': str(data.get('observacao', '')).strip(),
            'comprovante_url': str(data.get('comprovante_url', '')).strip(),
            'terceirizado': bool(data.get('terceirizado', False)),
            'empresa_terceirizada': str(data.get('empresa_terceirizada', '')).strip(),
            'servico_terceirizado': str(data.get('servico_terceirizado', '')).strip(),
            'valor_cobrado_terceirizada': valor_cobrado_terceirizada,
            'valor_pago_terceirizada': valor_pago_terceirizada,
            'observacao_terceirizada': str(data.get('observacao_terceirizada', '')).strip(),
            'comprovante_terceirizada_url': str(data.get('comprovante_terceirizada_url', '')).strip(),
            'gera_comissao': bool(data.get('gera_comissao', False)),
            'valor_comissao': valor_comissao,
            'comissao_paga': bool(data.get('comissao_paga', False)),
            'data_vencimento_comissao': data_vencimento_comissao,
            'comprovante_comissao_url': str(data.get('comprovante_comissao_url', '')).strip(),
            'observacao_comissao': str(data.get('observacao_comissao', '')).strip()
        }

        if servico_id:
            supabase.table('servicos').update(dados_para_salvar).eq('id', servico_id).execute()
            mensagem = "✅ Serviço atualizado com sucesso!"
        else:
            supabase.table('servicos').insert(dados_para_salvar).execute()
            mensagem = "✅ Serviço salvo com sucesso!"

        return jsonify({"mensagem": mensagem}), 200

    except ValueError as ve:
        return jsonify({"mensagem": f"❌ {str(ve)}"}), 400
    except Exception as e:
        print("❌ ERRO EM /salvar:", str(e))
        return jsonify({"mensagem": "❌ Erro ao salvar."}), 500

@app.route('/lembretes', methods=['GET'])
def lembretes():
    try:
        hoje = datetime.now().date()
        data_limite = hoje + timedelta(days=3)
        resposta = supabase.table('servicos').select('*') \
            .gte('data_vencimento', hoje.isoformat()) \
            .lte('data_vencimento', data_limite.isoformat()) \
            .neq('status', 'Pago') \
            .order('data_vencimento', desc=False) \
            .execute()
        servicos = resposta.data or []
        for servico in servicos:
            servico['data_vencimento'] = formatar_data_para_exibicao(servico.get('data_vencimento'))
        return jsonify({'quantidade': len(servicos), 'servicos': servicos}), 200
    except Exception as e:
        print("Erro em /lembretes:", str(e))
        return jsonify({'quantidade': 0, 'servicos': []}), 500

@app.route('/lembretes-comissao', methods=['GET'])
def lembretes_comissao():
    try:
        hoje = datetime.now().date()
        data_limite = hoje + timedelta(days=3)
        resposta = supabase.table('servicos') \
            .select('*') \
            .eq('gera_comissao', True) \
            .eq('comissao_paga', False) \
            .not_.is_('data_vencimento_comissao', None) \
            .gte('data_vencimento_comissao', hoje.isoformat()) \
            .lte('data_vencimento_comissao', data_limite.isoformat()) \
            .order('data_vencimento_comissao', desc=False) \
            .execute()
        comissoes = resposta.data or []
        for comissao in comissoes:
            comissao['data_vencimento_comissao'] = formatar_data_para_exibicao(comissao.get('data_vencimento_comissao'))
        return jsonify({'quantidade': len(comissoes), 'comissoes': comissoes}), 200
    except Exception as e:
        print("Erro em /lembretes-comissao:", str(e))
        return jsonify({'quantidade': 0, 'comissoes': []}), 500

@app.route('/exportar', methods=['GET'])
def exportar():
    try:
        resposta = supabase.table('servicos').select('*').order('id', desc=True).execute()
        servicos = resposta.data or []

        wb = Workbook()
        ws = wb.active
        ws.title = "Serviços"

        cabecalhos = [
            "ID", "Data Contrato", "Prestador", "CNPJ/CPF", "Tipo Serviço", "Valor Serviço", 
            "Valor Pago", "Status", "Forma Pgto", "Observação", "Comprovante",
            "Terceirizado", "Empresa Terceirizada", "Serviço Terceirizado", 
            "Valor Cobrado Terceirizada", "Valor Pago Terceirizada", 
            "Observação Terceirizada", "Comprovante Terceirizada",
            "Gera Comissão", "Valor Comissão", "Comissão Paga", 
            "Data Vencimento Comissão", "Comprovante Comissão", "Observação Comissão"
        ]
        ws.append(cabecalhos)

        for servico in servicos:
            data_contrato = formatar_data_para_exibicao(servico.get('data'))
            data_vencimento = formatar_data_para_exibicao(servico.get('data_vencimento'))
            data_vencimento_comissao = formatar_data_para_exibicao(servico.get('data_vencimento_comissao'))

            linha = [
                servico['id'],
                data_contrato,
                servico['prestador'],
                servico['empresas'],
                servico['tipo_servico'],
                servico['valor'],
                servico['valor_pago'],
                servico['status'],
                servico['forma_pagamento'],
                servico.get('observacao', ''),
                servico.get('comprovante_url', ''),
                'Sim' if servico.get('terceirizado') else 'Não',
                servico.get('empresa_terceirizada', ''),
                servico.get('servico_terceirizado', ''),
                servico.get('valor_cobrado_terceirizada', 0),
                servico.get('valor_pago_terceirizada', 0),
                servico.get('observacao_terceirizada', ''),
                servico.get('comprovante_terceirizada_url', ''),
                'Sim' if servico.get('gera_comissao') else 'Não',
                servico.get('valor_comissao', 0),
                'Sim' if servico.get('comissao_paga') else 'Não',
                data_vencimento_comissao,
                servico.get('comprovante_comissao_url', ''),
                servico.get('observacao_comissao', '')
            ]
            ws.append(linha)

        output = BytesIO()
        wb.save(output)
        output.seek(0)

        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='servicos.xlsx'
        )

    except Exception as e:
        print("Erro na exportação:", str(e))
        return jsonify({"erro": "Erro ao exportar"}), 500

@app.route('/upload_comprovante', methods=['POST'])
def upload_comprovante():
    try:
        if 'file' not in request.files:
            return jsonify({"erro": "Nenhum arquivo enviado"}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({"erro": "Arquivo sem nome"}), 400

        filename = secure_filename(file.filename)
        mime_type, _ = mimetypes.guess_type(filename)
        ALLOWED_MIME = {'application/pdf', 'image/png', 'image/jpeg', 'image/gif'}
        
        if not mime_type or mime_type not in ALLOWED_MIME:
            return jsonify({"erro": "Tipo não permitido. Use PDF, PNG, JPG ou GIF."}), 400

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        unique_filename = f"{timestamp}_{filename}"
        file_bytes = file.read()

        supabase.storage.from_('comprovantes').upload(
            path=unique_filename,
            file=file_bytes,
            file_options={"content-type": mime_type}
        )

        public_url = supabase.storage.from_('comprovantes').get_public_url(unique_filename)
        return jsonify({"url": public_url}), 200

    except Exception as e:
        print("Erro no upload:", str(e))
        return jsonify({"erro": "Erro no upload."}), 500

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)