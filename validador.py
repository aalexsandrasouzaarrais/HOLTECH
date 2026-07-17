import pandas as pd
import re
import datetime
import unicodedata

def normalizar_coluna(txt):
    '''Remove acentos, espaços extras e converte para minúsculas e underscores.'''
    if pd.isna(txt): return ""
    txt_norm = unicodedata.normalize('NFKD', str(txt)).encode('ASCII', 'ignore').decode('utf-8')
    return re.sub(r'[^a-z0-9_]', '', txt_norm.lower().replace(' ', '_').replace('-', '_'))

def clean_doc_string(val, pad_len=None):
    '''Limpa CPF e CNPJ mantendo apenas números e preenche com zeros à esquerda se necessário.'''
    if pd.isna(val): return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    val_str = str(val).strip()
    if val_str.endswith('.0'):
        val_str = val_str[:-2]
    digits = re.sub(r'\D', '', val_str)
    if not digits: return ""
    if pad_len and len(digits) < pad_len:
        return digits.zfill(pad_len)
    return digits

def clean_matricula(val):
    '''Limpa a matrícula removendo qualquer caractere não numérico e zeros à esquerda.'''
    if pd.isna(val): return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    val_str = str(val).strip()
    if val_str.endswith('.0'):
        val_str = val_str[:-2]
    digits = re.sub(r'\D', '', val_str)
    return digits.lstrip('0')

def normalize_verba(val):
    '''Normaliza o código da verba removendo zeros à esquerda e decimais.'''
    if pd.isna(val): return ""
    if isinstance(val, float) and val.is_integer():
        val = int(val)
    val_str = str(val).strip()
    if val_str.endswith('.0'):
        val_str = val_str[:-2]
    val_str = val_str.lstrip('0')
    return val_str if val_str else "0"

def parse_date(val):
    '''
    Lê a data como string pura da planilha. 
    Se estiver no formato correto (BR ou ISO), converte para um objeto date real 
    para que o sistema consiga cruzar as informações sem dar erro.
    '''
    if pd.isna(val) or str(val).strip().lower() in ['none', 'nat', '']:
        return None
        
    val_str = str(val).strip()
    
    # Se o Pandas por acaso injetou horário (00:00:00), limpa
    if ' ' in val_str:
        val_str = val_str.split(' ')[0]
    if val_str.endswith('.0'):
        val_str = val_str[:-2]
        
    # Lista de formatos aceitos. O sistema tenta ler e, se der certo, CONVERTE!
    formats = [
        '%d/%m/%Y',  # 15/07/2026 (Padrão Brasil)
        '%Y-%m-%d',  # 2026-07-15 (Padrão ISO/Excel Texto)
        '%m/%d/%Y',  # Padrão Americano
        '%d-%m-%Y',  # 15-07-2026
        '%Y/%m/%d'   # 2026/07/15
    ]
    
    for fmt in formats:
        try:
            # Se encontrar o formato correto, converte e valida!
            return datetime.datetime.strptime(val_str, fmt).date()
        except ValueError:
            continue
            
    # Se passou por todos os formatos e não reconheceu, não é uma data válida
    return None

def validar_formato_data(val):
    '''
    Verifica se o sistema conseguiu converter a data com sucesso.
    Se a conversão funcionou, retorna True (Formato Correto).
    '''
    if pd.isna(val) or str(val).strip() == '' or str(val).strip().lower() in ['none', 'nat']:
        return True, None
        
    # Se a função parse_date conseguiu converter, significa que a data ESTÁ CORRETA
    if parse_date(val) is not None:
        return True, None
        
    return False, f"O valor '{val}' não está em um formato de data reconhecido (use o padrão DD/MM/AAAA)."

def validate_numeric_format(val, col_name):
    '''Valida se o valor possui uma estrutura numérica válida e trata decimais brasileros/americanos de forma segura.'''
    if pd.isna(val): return True, None, None
    if isinstance(val, (int, float)): return True, float(val), None
    val_str = str(val).strip()
    if ":" in val_str or ".." in val_str or re.search(r'[a-zA-Z]', val_str):
        return False, None, f"O campo {col_name} contém caracteres não numéricos inválidos: '{val_str}'."
    cleaned = val_str
    if ',' in val_str:
        parts = val_str.split(',')
        left = parts[0].replace('.', '')
        cleaned = left + '.' + parts[1]
    try:
        return True, float(cleaned), None
    except ValueError:
        return False, None, f"Formato numérico não reconhecido para o campo {col_name}."

def validate_integer(val, col_name):
    '''Valida se o campo é um número inteiro.'''
    if pd.isna(val): return True, None, None
    if isinstance(val, int) or (isinstance(val, float) and val.is_integer()): return True, int(val), None
    val_str = str(val).strip()
    if val_str.endswith('.0'): val_str = val_str[:-2]
    if not val_str.isdigit():
        return False, None, f"O campo {col_name} deve conter apenas números inteiros."
    return True, int(val_str), None

def validar_planilhas(file_holerite, file_depara, file_funcionarios):
    erros = []
    
    try:
        file_holerite.seek(0)
        # O dtype=str impede o Python de auto-converter e corromper os formatos das planilhas
        if file_holerite.name.endswith(('.xlsx', '.xls')):
            df_hol = pd.read_excel(file_holerite, dtype=str)
        else:
            df_hol = pd.read_csv(file_holerite, dtype=str)
            
        file_depara.seek(0)
        df_dep = pd.read_excel(file_depara, dtype=str) if file_depara.name.endswith(('.xlsx', '.xls')) else pd.read_csv(file_depara, dtype=str)
        
        file_funcionarios.seek(0)
        df_fun = pd.read_excel(file_funcionarios, dtype=str) if file_funcionarios.name.endswith(('.xlsx', '.xls')) else pd.read_csv(file_funcionarios, dtype=str)
    except Exception as e:
        return None, f"Erro crítico ao processar os arquivos. {str(e)}"

    map_hol_expected = {
        'cpf': 'CPF', 'cnpj_registro': 'CNPJ_REGISTRO', 'data_admissao': 'DATA_ADMISSAO',
        'matricula': 'MATRICULA', 'codigo_verba': 'CODIGO_VERBA', 'valor_verba': 'VALOR_VERBA',
        'descricao_verba': 'DESCRICAO_VERBA', 'quantidade_referencia': 'QUANTIDADE_REFERENCIA',
        'percentual_verba': 'PERCENTUAL_VERBA', 'tipo_folha': 'TIPO_FOLHA', 'mes': 'MES', 'ano': 'ANO',
        'data_pagamento': 'DATA_PAGAMENTO'
    }
    map_dep_expected = {'clie': 'Cod_Cliente', 'cod_wfp': 'Cod_WFP'}
    map_fun_expected = {
        'cnpj_principal': 'CNPJ Principal', 'numero_matricula': 'Número Matrícula',
        'nome': 'Nome', 'cpf': 'CPF', 'data_admissao': 'Data Admissão'
    }

    def resolver_colunas(df, map_esperado):
        norm_cols = {normalizar_coluna(c): c for c in df.columns}
        result = {}
        for k, v in map_esperado.items():
            for candidate in [k, v, v.replace('_', ''), v.replace(' ', '_')]:
                norm_cand = normalizar_coluna(candidate)
                if norm_cand in norm_cols:
                    result[k] = norm_cols[norm_cand]
                    break
        return result

    col_hol = resolver_colunas(df_hol, map_hol_expected)
    col_dep = resolver_colunas(df_dep, map_dep_expected)
    col_fun = resolver_colunas(df_fun, map_fun_expected)

    missing_hol = [v for k, v in map_hol_expected.items() if k not in col_hol and k in ['cpf', 'matricula', 'codigo_verba', 'valor_verba']]
    if missing_hol:
        return None, f"Erro Crítico: Colunas obrigatórias não encontradas no HOLERITE_SEM_CV: {', '.join(missing_hol)}."

    dict_depara = {}
    if 'clie' in col_dep and 'cod_wfp' in col_dep:
        for idx, row in df_dep.iterrows():
            c_clie = normalize_verba(row.get(col_dep['clie']))
            c_wfp = str(row.get(col_dep['cod_wfp'], '')).strip()
            if not c_clie or pd.isna(row.get(col_dep['clie'])): continue
            if c_clie not in dict_depara: dict_depara[c_clie] = []
            dict_depara[c_clie].append(c_wfp)

    dict_fun = {}
    if 'cpf' in col_fun:
        for idx, row in df_fun.iterrows():
            f_cpf = clean_doc_string(row.get(col_fun['cpf']), pad_len=11)
            if not f_cpf: continue
            reg = {
                'cnpj': clean_doc_string(row.get(col_fun.get('cnpj_principal', ''), ''), pad_len=14),
                'mat': clean_matricula(row.get(col_fun.get('numero_matricula', ''), '')),
                'dt_adm': parse_date(row.get(col_fun.get('data_admissao', ''), '')),
                'nome': str(row.get(col_fun.get('nome', ''), ''))
            }
            if f_cpf not in dict_fun: dict_fun[f_cpf] = []
            dict_fun[f_cpf].append(reg)

    for idx, row in df_hol.iterrows():
        linha_xls = idx + 2
        
        h_cpf_raw = row.get(col_hol.get('cpf', ''), '')
        h_cnpj_raw = row.get(col_hol.get('cnpj_registro', ''), '')
        h_mat_raw = row.get(col_hol.get('matricula', ''), '')
        h_dtadm_raw = row.get(col_hol.get('data_admissao', ''), '')
        h_dtpag_raw = row.get(col_hol.get('data_pagamento', ''), '')
        h_codverba_raw = row.get(col_hol.get('codigo_verba', ''), '')
        h_valor_raw = row.get(col_hol.get('valor_verba', ''), '')
        h_mes_raw = row.get(col_hol.get('mes', ''), '')
        h_ano_raw = row.get(col_hol.get('ano', ''), '')

        h_cpf_clean = clean_doc_string(h_cpf_raw, pad_len=11)
        h_nome_relatorio = dict_fun[h_cpf_clean][0].get('nome', '') if h_cpf_clean in dict_fun else "-"

        # REGRA 1: Validação de Células em Branco (Campos Obrigatórios)
        req_fields = {
            'CPF': h_cpf_raw, 'CNPJ_REGISTRO': h_cnpj_raw, 'DATA_ADMISSAO': h_dtadm_raw, 
            'MATRICULA': h_mat_raw, 'VALOR_VERBA': h_valor_raw, 'MES': h_mes_raw, 'ANO': h_ano_raw
        }
        for fname, fval in req_fields.items():
            if pd.isna(fval) or str(fval).strip() == '':
                erros.append({
                    "Planilha": "HOLERITE_SEM_CV", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "Dados nulos (NULL)", "Descrição": f"O campo obrigatório '{fname}' foi enviado em branco."
                })

        if pd.isna(h_codverba_raw) or str(h_codverba_raw).strip() == '':
            erros.append({
                "Planilha": "HOLERITE_SEM_CV", "Linha Excel": linha_xls,
                "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                "Tipo de Erro": "Código de verba em branco (NULL)", "Descrição": "O campo obrigatório 'CODIGO_VERBA' foi enviado em branco (NULL)."
            })

        # REGRA 2: Validação de Formato (Se não estiver em branco)
        # Formato Numérico do VALOR_VERBA (Aplicado e Protegido)
        if pd.notna(h_valor_raw) and str(h_valor_raw).strip() != '':
            ok, valor_float, err_msg = validate_numeric_format(h_valor_raw, 'VALOR_VERBA')
            if not ok:
                erros.append({
                    "Planilha": "HOLERITE_SEM_CV", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "Formato numérico inválido", "Descrição": err_msg
                })

        # Formato de CPFs
        if pd.notna(h_cpf_raw) and str(h_cpf_raw).strip() != '' and str(h_cpf_raw).strip().lower() != 'none':
            if not h_cpf_clean.isdigit() or len(h_cpf_clean) != 11:
                erros.append({
                    "Planilha": "HOLERITE_SEM_CV", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "Formatação das colunas (CPF)", "Descrição": f"O CPF '{h_cpf_raw}' possui tamanho ou dígitos inválidos."
                })

        # Formato de CNPJs
        h_cnpj_str_clean = str(h_cnpj_raw).strip().replace('.0', '')
        if h_cnpj_str_clean and h_cnpj_str_clean.lower() != 'none':
            if not h_cnpj_str_clean.isdigit():
                erros.append({
                    "Planilha": "HOLERITE_SEM_CV", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "Formatação das colunas (CNPJ)", "Descrição": f"O CNPJ '{h_cnpj_raw}' contém caracteres não numéricos."
                })
        h_cnpj_clean = clean_doc_string(h_cnpj_raw, pad_len=14)

        # Validação e Conversão Dinâmica de Datas (Corrigido!)
        h_dtadm_parsed = parse_date(h_dtadm_raw)
        for col_name, raw_date in [('DATA_ADMISSAO', h_dtadm_raw), ('DATA_PAGAMENTO', h_dtpag_raw)]:
            if pd.isna(raw_date) or str(raw_date).strip() == '': continue
            ok, err_msg = validar_formato_data(raw_date)
            if not ok:
                erros.append({
                    "Planilha": "HOLERITE_SEM_CV", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "Formatação das colunas (Data)", "Descrição": err_msg
                })

        # Formato dos Inteiros (Matrícula, Mês, Ano)
        for c_name, c_val in [('MATRICULA', h_mat_raw), ('MES', h_mes_raw), ('ANO', h_ano_raw)]:
            if pd.isna(c_val) or str(c_val).strip() == '': continue
            ok, _, err = validate_integer(c_val, c_name)
            if not ok:
                erros.append({
                    "Planilha": "HOLERITE_SEM_CV", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "Escrita fora do padrão", "Descrição": err
                })

        # REGRA 3: Batimento / Cruzamento entre Planilhas
        if h_codverba_raw and str(h_codverba_raw).strip() != '':
            h_codverba_norm = normalize_verba(h_codverba_raw)
            if h_codverba_norm not in dict_depara:
                erros.append({
                    "Planilha": "De-Para de Verbas", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": h_nome_relatorio, "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "Código de verba ausente", "Descrição": f"O código de verba '{h_codverba_raw}' não foi encontrado no De-Para."
                })

        if h_cpf_clean:
            if h_cpf_clean not in dict_fun:
                erros.append({
                    "Planilha": "Funcionarios", "Linha Excel": linha_xls,
                    "CPF": h_cpf_raw, "Nome": "-", "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                    "Tipo de Erro": "CPF não encontrado", "Descrição": f"O CPF '{h_cpf_raw}' não consta no relatório de funcionários."
                })
            else:
                candidatos = dict_fun[h_cpf_clean]
                h_mat_clean = clean_matricula(h_mat_raw)
                
                match_perfeito = False
                cadd_melhor = candidatos[0]
                max_score = -1
                diagnosticos = []

                for cand in candidatos:
                    score = 0
                    diag = []
                    is_cnpj_ok = (h_cnpj_clean == cand['cnpj'])
                    is_mat_ok = (h_mat_clean == cand['mat'])
                    is_dt_ok = (h_dtadm_parsed is not None and cand['dt_adm'] is not None and h_dtadm_parsed == cand['dt_adm'])
                    
                    if is_cnpj_ok: score += 1
                    else: diag.append(("CNPJ divergente", f"CNPJ Principal esperado: {cand['cnpj']} | Enviado: {h_cnpj_clean}"))
                    if is_mat_ok: score += 1
                    else: diag.append(("Matrícula divergente", f"Matrícula esperada: {cand['mat']} | Enviada: {h_mat_clean}"))
                    if is_dt_ok: score += 1
                    else: diag.append(("Data de admissão divergente", f"Data Admissão esperada: {cand['dt_adm']} | Enviada: {h_dtadm_parsed}"))
                    
                    if is_cnpj_ok and is_mat_ok and is_dt_ok:
                        match_perfeito = True
                        break
                    if score > max_score:
                        max_score = score
                        cadd_melhor = cand
                        diagnosticos = diag
                        
                if not match_perfeito:
                    ficha_registro_detected = False
                    for cand in candidatos:
                        is_cnpj_ok = (h_cnpj_clean == cand['cnpj'])
                        is_dt_ok = (h_dtadm_parsed is not None and cand['dt_adm'] is not None and h_dtadm_parsed == cand['dt_adm'])
                        is_mat_ok = (h_mat_clean == cand['mat'])
                        if is_cnpj_ok and is_dt_ok and not is_mat_ok:
                            erros.append({
                                "Planilha": "Funcionarios", "Linha Excel": linha_xls,
                                "CPF": h_cpf_raw, "Nome": cand['nome'], "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                                "Tipo de Erro": "Matrícula divergente (Possível Ficha de Registro)",
                                "Descrição": f"O CPF, CNPJ e Data de Admissão coincidem, mas a Matrícula não. Verifique se foi enviado o Num_Ficha_Registro no lugar de Num_Matricula."
                            })
                            ficha_registro_detected = True
                            break
                            
                    if not ficha_registro_detected:
                         for tipo_e, desc_e in diagnosticos:
                             erros.append({
                                 "Planilha": "Funcionarios", "Linha Excel": linha_xls,
                                 "CPF": h_cpf_raw, "Nome": cadd_melhor['nome'], "Matrícula": h_mat_raw, "Código de Verba": h_codverba_raw,
                                 "Tipo de Erro": tipo_e,
                                 "Descrição": desc_e
                             })

    return pd.DataFrame(erros) if erros else pd.DataFrame(), None