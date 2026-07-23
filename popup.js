// --- EXTENSÃO FULL CONSOLIDADA - AJUSTE DE LAYOUT PARCELAMENTO FIBRA ---

function inicializarExtracao() {
    let btnExtract = document.getElementById('btn-extract') || 
                     Array.from(document.querySelectorAll('button')).find(el => el.innerText.includes('EXTRAIR'));

    if (!btnExtract) {
        console.error("❌ ERRO CRÍTICO: Botão 'EXTRAIR' não foi encontrado no HTML do seu popup!");
        return;
    }

    btnExtract.addEventListener('click', async () => {
        console.log("⚡ Botão Extrair clicado. Iniciando varredura...");
        let [tab] = await chrome.tabs.query({ active: true, currentWindow: true });

        const statusMsg = document.getElementById('status-msg') || { textContent: '' };
        statusMsg.textContent = "⚡ Extraindo...";

        chrome.scripting.executeScript({
            target: { tabId: tab.id },
            function: scrapeVTMEData,
        }, async (results) => {
            if (results && results[0].result) {
                const data = results[0].result;
                console.log("📊 Dados brutos capturados do VTME:", data);
                
                if (Object.keys(data).length === 0 || (!data.nome_cliente && !data.cpf_cliente && !data.cnpj && !data.plano)) {
                    statusMsg.textContent = "❌ Erro: Não encontrei dados.";
                    console.warn("⚠️ A varredura rodou, mas voltou vazia. O script não achou os seletores do cliente.");
                    const outputEl = document.getElementById('mask-output') || document.querySelector('pre') || document.querySelector('.visualizacao');
                    if (outputEl) outputEl.textContent = "Nenhum dado pôde ser extraído da página atual do VTME. Certifique-se de estar na aba correta com os dados do cliente visíveis.";
                    return;
                }

                if (!data.cpf_cliente && !data.cnpj && data.nome_cliente) {
                    const numerosNoNome = data.nome_cliente.replace(/\D/g, '');
                    if (numerosNoNome.length >= 6) {
                        if (numerosNoNome.length > 11 || data.nome_cliente.toUpperCase().includes('LTDA') || data.nome_cliente.toUpperCase().includes('SA')) {
                            data.cnpj = numerosNoNome;
                        } else {
                            data.cpf_cliente = numerosNoNome;
                        }
                    }
                }

                if (data.cpf_cliente) data.cpf_cliente = formatCPFCNPJ(data.cpf_cliente);
                if (data.cnpj) data.cnpj = formatCPFCNPJ(data.cnpj);
                if (data.admin_cpf) data.admin_cpf = formatCPFCNPJ(data.admin_cpf);
                if (data.cnpj_cpf_rep) data.cnpj_cpf_rep = formatCPFCNPJ(data.cnpj_cpf_rep);
                
               function limparDataNascimento(str) {
    if (!str) return '';

    const match = String(str).match(/\d{2}\/\d{2}\/\d{4}/);

    if (match) {
        return match[0];
    }

    // Se não encontrou uma data válida, retorna vazio
    return '';
}

                function limparNomeMae(str) {
                    if (!str) return '';
                    return str
                        .replace(/Nome da Mãe:/i, '')
                        .replace(/Nome da Mae:/i, '')
                        .replace(/Mãe:/i, '')
                        .replace(/Mae:/i, '')
                        .replace(/Maãe:/i, '')
                        .replace(/^[:\s-]+/, '')
                        .trim();
                }

                if (data.data_nascimento) data.data_nascimento = limparDataNascimento(data.data_nascimento);
                if (data.cnpj_nasc_rep) data.cnpj_nasc_rep = limparDataNascimento(data.cnpj_nasc_rep);
                if (data.smb_nasc_rep) data.smb_nasc_rep = limparDataNascimento(data.smb_nasc_rep);
                if (data.nome_mae) data.nome_mae = limparNomeMae(data.nome_mae);
                if (data.cnpj_mae_rep) data.cnpj_mae_rep = limparNomeMae(data.cnpj_mae_rep);
                if (data.nome_mae_smb) data.nome_mae_smb = limparNomeMae(data.nome_mae_smb);
                
                const maskTypeEl = document.getElementById('mask-type') || document.querySelector('select');
                const maskType = maskTypeEl ? maskTypeEl.value : 'geral';
                console.log("🎯 Valor selecionado no seu SELECT do HTML:", maskType);

                const tipoNormalizado = String(maskType).toLowerCase().trim();
                if (tipoNormalizado.includes('fibra') || tipoNormalizado.includes('smb') || tipoNormalizado.includes('parcelamento')) {
                    statusMsg.textContent = "📊 Lendo planilha do Excel...";
                    try {
                        function excelDateToStr(val) {
                            if (!val) return '';
                            const num = parseFloat(String(val).replace(',', '.'));
                            if (!isNaN(num) && num > 40000 && num < 60000) {
                                const d = new Date(Math.round((num - 25569) * 86400 * 1000));
                                const dd = String(d.getUTCDate()).padStart(2, '0');
                                const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
                                const yyyy = d.getUTCFullYear();
                                return `${dd}/${mm}/${yyyy}`;
                            }
                            return String(val);
                        }

                        const localUrl = chrome.runtime.getURL('planilha.xlsx');
                        const arrayBuffer = await new Promise((resolve, reject) => {
                            const xhr = new XMLHttpRequest();
                            xhr.open('GET', localUrl, true);
                            xhr.responseType = 'arraybuffer';
                            xhr.onload = () => resolve(xhr.response);
                            xhr.onerror = () => reject(new Error('XHR falhou: ' + xhr.status));
                            xhr.send();
                        });

                        const workbook = XLSX.read(arrayBuffer, {type: 'array'});
                        
                        let documentoPrincipal = String(data.cnpj || data.cpf_cliente || '').replace(/\D/g, '');
                        let documentoRepresentante = String(data.admin_cpf || '').replace(/\D/g, '');
                        
                        let vencimentoStr = "";
                        let documentoEncontrado = false;

                        function buscarDocumentoNaColunaA(docAlvo) {
                            if (!docAlvo || docAlvo.length < 6) return null;
                            
                            for (const sheetName of workbook.SheetNames) {
                                const ws2 = workbook.Sheets[sheetName];
                                const sheetRows = XLSX.utils.sheet_to_json(ws2, {header: 1, raw: true});
                                
                                for (let i = 1; i < sheetRows.length; i++) {
                                    const row = sheetRows[i];
                                    if (!row || !row[0]) continue;

                                    const cellVal = String(row[0]).replace(/\D/g, '');
                                    if (!cellVal) continue;
                                    
                                    if (cellVal === docAlvo || cellVal.includes(docAlvo) || docAlvo.includes(cellVal)) {
                                        const dataVenc = excelDateToStr(row[6]); 
                                        const valorFatura = row[7] ? String(row[7]).replace('.', ',') : ''; 
                                        return dataVenc + (valorFatura ? '   =   R$  ' + valorFatura : '');
                                    }
                                }
                            }
                            return null;
                        }

                        if (documentoPrincipal) {
                            let resultado = buscarDocumentoNaColunaA(documentoPrincipal);
                            if (resultado !== null) {
                                vencimentoStr = resultado;
                                documentoEncontrado = true;
                            }
                        }

                        if (!documentoEncontrado && documentoRepresentante) {
                            console.log("🔍 Documento do titular não localizado na Coluna A. Tentando buscar pelo CPF do Representante Legal: " + documentoRepresentante);
                            let resultadoRep = buscarDocumentoNaColunaA(documentoRepresentante);
                            if (resultadoRep !== null) {
                                vencimentoStr = resultadoRep;
                                documentoEncontrado = true;
                            }
                        }

                        if (!documentoEncontrado) {
                            data.vencimento_planilha = "DOCUMENTO NÃO ENCONTRADO NA PLANILHA";
                        } else {
                            data.vencimento_planilha = vencimentoStr || "? (Colunas G/H vazias)";
                        }
                    } catch (e) {
                        console.error("❌ Erro ao processar a planilha local:", e);
                        data.vencimento_planilha = "ERRO AO LER PLANILHA: " + e.message;
                    }
                }

                const mask = generateMask(data, maskType);

                const outputEl = document.getElementById('mask-output') || document.querySelector('pre') || document.querySelector('.visualizacao');
                if (outputEl) outputEl.textContent = mask;
                statusMsg.textContent = "✅ Dados extraídos (Formatado)!";
            } else {
                statusMsg.textContent = "❌ Erro: Não encontrei dados.";
                console.error("❌ O script injetado retornou nulo ou indefinido.");
            }
        });
    });
}

function inicializarCopia() {
    let btnCopy = document.getElementById('btn-copy') || document.querySelector('.fa-copy')?.parentElement || document.querySelector('button:last-of-type');
    if (!btnCopy) return;

    btnCopy.addEventListener('click', () => {
        const outputEl = document.getElementById('mask-output') || document.querySelector('pre') || document.querySelector('.visualizacao');
        const text = outputEl ? outputEl.textContent : '';
        if (!text || text.includes('Aguardando')) return;

        navigator.clipboard.writeText(text);
        const originalContent = btnCopy.innerHTML;

        btnCopy.innerHTML = '<i class="fas fa-check"></i>';
        btnCopy.style.background = "var(--success, #28a745)";

        setTimeout(() => {
            btnCopy.innerHTML = originalContent;
            btnCopy.style.background = "";
        }, 2000);

        const statusMsg = document.getElementById('status-msg') || { textContent: '' };
        statusMsg.textContent = "📋 Máscara copiada!";

        setTimeout(() => {
            if (outputEl) outputEl.textContent = "Aguardando extração...";
            statusMsg.textContent = "Pronto para iniciar";
        }, 1000);
    });
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', () => {
        inicializarExtracao();
        inicializarCopia();
    });
} else {
    inicializarExtracao();
    inicializarCopia();
}

function formatCPFCNPJ(documento) {
    if (!documento) return '';
    const cleanDoc = String(documento).replace(/\D/g, '');
    
    if (cleanDoc.length === 11) {
        return cleanDoc.replace(/(\d{3})(\d{3})(\d{3})(\d{2})/, '$1.$2.$3-$4');
    } 
    else if (cleanDoc.length === 14) {
        return cleanDoc.replace(/(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})/, '$1.$2.$3/$4-$5');
    }
    else if (cleanDoc.length >= 6 && cleanDoc.length < 14) {
        return cleanDoc;
    }
    return documento;
}

function scrapeVTMEData() {
    const data = {};
    console.log("🔍 Iniciando varredura DOM direcionada pelos XPaths fornecidos...");

    function getElementByXPath(path) {
        try {
            return document.evaluate(path, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
        } catch (e) {
            console.error("Erro ao avaliar XPath: " + path, e);
            return null;
        }
    }

    function isValidPhoneNumber(str) {
        if (!str) return false;
        const clean = str.trim();
        if (clean.length < 8 || clean.length > 25) return false;
        const digitsOnly = clean.replace(/\D/g, '');
        if (digitsOnly.length < 8) return false;
        const blacklist = ['RUA', 'AVENIDA', 'BECO', 'TRAVESSA', 'Nº', 'CENTRO', 'BAIRRO', 'CEP', 'MANAUS', 'AM', 'BRASIL', 'ESQUINA', 'APARTAMENTO', 'APTO', 'BLOCO', 'CONDOMINIO', 'CUNHA MELO', 'BARCELOS'];
        const upper = clean.toUpperCase();
        for (const word of blacklist) {
            if (upper.includes(word)) return false;
        }
        return true;
    }

    function getValueAfterElement(el) {
        if (!el) return '';
        let val = '';
        if (el.nextSibling && el.nextSibling.nodeType === 3) { // Node.TEXT_NODE is 3
            val = el.nextSibling.textContent.replace(/[·•]/g, '').trim();
        }
        if (!val && el.nextElementSibling) {
            val = el.nextElementSibling.innerText.replace(/[·•]/g, '').trim();
        }
        if (!val && el.nextSibling) {
            val = el.nextSibling.textContent.replace(/[·•]/g, '').trim();
        }
        return val.replace(/^[:\s\-\·\•\s]+/, '').trim();
    }

    function isValidEmail(email) {
        if (!email) return false;
        const clean = email.trim();
        return clean.includes('@') && clean.includes('.') && !/abertura|cancelamento|mãe|contato|nascimento|consultor/i.test(clean);
    }

    // 1. EXTRAÇÃO DIRECIONADA E OBRIGATÓRIA DA DATA DE NASCIMENTO FORNECIDA
    try {
        const xpathNascimentoFornecido = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[2]/orb-card-row-v3[3]/div/div[2]/div/span";
        let nascEl = getElementByXPath(xpathNascimentoFornecido);
        if (nascEl) {
            data.data_nascimento = nascEl.innerText.trim();
        }
    } catch (e) {
        console.error("Erro ao coletar Data de Nascimento pelo XPath informado:", e);
    }

    // 1.1 EXTRAÇÃO DO NASCIMENTO DO RESPONSÁVEL EXCLUSIVO PARA SMB (PEDIDO-MODAL CARD 1 ROW 5 E CARD 3 ROW 4)
    try {
        const xpathSmbNasc1 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[2]/orb-card-row-v3[5]/div/div[2]/div/span";
        const xpathSmbNasc2 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[2]/orb-card-row-v3[5]/div/div[2]/div";
        const xpathSmbNasc3 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[3]/div/div/div/div/orb-card-row-v3[4]/div/div[2]/div";
        
        let smbNascEl = getElementByXPath(xpathSmbNasc1) || 
                         getElementByXPath(xpathSmbNasc2) || 
                         getElementByXPath(xpathSmbNasc3);
        if (smbNascEl) {
            data.smb_nasc_rep = smbNascEl.innerText.trim();
        }
    } catch (e) {
        console.error("Erro ao coletar Nascimento do Responsável para SMB:", e);
    }

    // 2. EXTRAÇÃO DIRECIONADA E OBRIGATÓRIA DO CPF FORNECIDO
    try {
        const xpathCpfFornecido = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[1]/orb-card-row-v3[2]/div/div[2]/div/orb-copy-value-v3/span/span[1]";
        let cpfEl = getElementByXPath(xpathCpfFornecido);
        if (cpfEl) {
            data.cpf_cliente = cpfEl.innerText.trim();
        }
    } catch (e) {
        console.error("Erro ao coletar CPF pelo XPath informado:", e);
    }

    // 2.1 EXTRAÇÃO DIRECIONADA E OBRIGATÓRIA DO VALOR DO PLANO
    try {
        const xpathValorPlano = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[2]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/span";
        let valorEl = getElementByXPath(xpathValorPlano);
        if (valorEl) {
            let textoValor = valorEl.innerText.trim();
            const match = textoValor.match(/(?:R\$\s*)?\d+[\.,]\d{2}/i);
            if (match) {
                let val = match[0].trim();
                if (!val.toUpperCase().startsWith("R$")) {
                    val = "R$ " + val;
                }
                data.valor_plano = val.replace(/R\$\s*/i, 'R$ ');
            } else {
                data.valor_plano = textoValor;
            }
        }
    } catch (e) {
        console.error("Erro ao coletar Valor do Plano pelo XPath informado:", e);
    }

    // 2.2 EXTRAÇÃO DIRECIONADA E OBRIGATÓRIA DO CONSULTOR E SUPERVISOR
    try {
        const xpathConsultor = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span";
        let consultorEl = getElementByXPath(xpathConsultor);
        if (consultorEl) {
            data.consultor = consultorEl.innerText.trim();
        }
    } catch (e) {
        console.error("Erro ao coletar Consultor pelo XPath informado:", e);
    }

    try {
        const xpathSupervisor = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/span";
        let supervisorEl = getElementByXPath(xpathSupervisor);
        if (supervisorEl) {
            data.supervisor = supervisorEl.innerText.trim();
        }
    } catch (e) {
        console.error("Erro ao coletar Supervisor pelo XPath informado:", e);
    }

    // 3. EXTRAÇÃO DO CAMPO "NOME DA MÃE" VIA XPATHS DO CONTÊINER 5 E 9
    try {
        // Tenta com a linha 2 (solicitação mais recente)
        const xpathMaeSpanRow2 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/span";
        const xpathMaeDivRow2 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div";
        
        // Tenta com a linha 4 (específica para cliente CPF)
        const xpathMaeSpanRow4 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[4]/div/div[2]/div/span";
        const xpathMaeDivRow4 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[4]/div/div[2]/div";

        // Tenta com a linha 5 (solicitação anterior)
        const xpathMaeSpanRow5 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[5]/div/div[2]/div/span";
        const xpathMaeDivRow5 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[5]/div/div[2]/div";
        
        // Tenta com a linha do contêiner 9 (solicitação para outras máscaras)
        const xpathMaeSpanRow9 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[9]/orb-card-v3/div/orb-card-row-v3/div/div[2]/div/span";
        const xpathMaeDivRow9 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[9]/orb-card-v3/div/orb-card-row-v3/div/div[2]/div";

        // Determina se o cliente é CPF (11 dígitos)
        let eCPF = false;
        if (data.cpf_cliente) {
            eCPF = true;
        } else if (data.cnpj) {
            eCPF = false;
        } else {
            try {
                const docTarget = document.querySelector('pedido-tim-fibra-visualizar cliente-card-v3 orb-card-row-v3 orb-copy-value-v3 span span.ng-binding') ||
                                  document.querySelector('cliente-card-v3 orb-card-row-v3[orb-icon="cpf"] span.ng-binding');
                if (docTarget) {
                    const limpo = docTarget.innerText.replace(/\D/g, '');
                    if (limpo.length === 11) eCPF = true;
                }
            } catch (err) {}
        }

        let maeEl = null;
        if (eCPF) {
            // Para cliente CPF, prioriza a linha 5 (retificado pelo usuário), depois 4, 2 e 9
            maeEl = getElementByXPath(xpathMaeSpanRow5) || 
                    getElementByXPath(xpathMaeDivRow5) ||
                    getElementByXPath(xpathMaeSpanRow4) || 
                    getElementByXPath(xpathMaeDivRow4) ||
                    getElementByXPath(xpathMaeSpanRow2) || 
                    getElementByXPath(xpathMaeDivRow2) || 
                    getElementByXPath(xpathMaeSpanRow9) ||
                    getElementByXPath(xpathMaeDivRow9);
        } else {
            // Caso contrário, prioriza a linha 5 (solicitado pelo usuário), depois 2 e 9
            maeEl = getElementByXPath(xpathMaeSpanRow5) || 
                    getElementByXPath(xpathMaeDivRow5) ||
                    getElementByXPath(xpathMaeSpanRow2) || 
                    getElementByXPath(xpathMaeDivRow2) || 
                    getElementByXPath(xpathMaeSpanRow9) ||
                    getElementByXPath(xpathMaeDivRow9) ||
                    getElementByXPath(xpathMaeSpanRow4) || 
                    getElementByXPath(xpathMaeDivRow4);
        }
                    
        if (maeEl) {
            let textoMae = maeEl.innerText.trim();
            if (textoMae.toUpperCase().includes("NOME DA MÃE")) {
                textoMae = textoMae.replace(/Nome da Mãe:/i, '').trim();
            }
            if (textoMae) data.nome_mae = textoMae;
        }
    } catch (e) {
        console.error("Erro ao extrair o Nome da Mãe pelo XPath dedicado:", e);
    }

    // 4. EXTRAÇÃO EXCLUSIVA E LIMPA DO E-MAIL DO CLIENTE (TAG <a> DO CONTÊINER 5)
    try {
        const xpathEmailLink = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/cliente-card-v3/orb-card-v3/div/div/div/orb-card-row-v3[4]/div/div[2]/div/a";
        const xpathEmailBackup = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/cliente-card-v3/orb-card-v3/div/div/div/orb-card-row-v3[3]/div/div[2]/div";
        
        let emailEl = getElementByXPath(xpathEmailLink);
        let extractedEmail = '';
        if (emailEl) {
            extractedEmail = emailEl.innerText.replace(/Email:/i, '').trim();
        } else {
            let backupEl = getElementByXPath(xpathEmailBackup);
            if (backupEl) {
                const linkInterno = backupEl.querySelector('a');
                let textoRaw = linkInterno ? linkInterno.innerText.trim() : backupEl.innerText.trim();
                extractedEmail = textoRaw.replace(/Email:/i, '').trim();
            }
        }
        if (isValidEmail(extractedEmail)) {
            data.email = extractedEmail;
        }
    } catch (e) {
        console.error("Erro ao extrair o e-mail do titular:", e);
    }

    // 5. EXTRAÇÃO DE CONTATOS DO CARD 7 E CARD 8
    try {
        // --- EXTRAÇÃO CARD 7 (TODAS AS MÁSCARAS MENOS PARCELAMENTO SMB) ---
        const xpathContato1Card7 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[1]";
        const xpathContato2Card7 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[2]";
        const xpathStrongContato1Card7 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/strong[1]";
        const xpathStrongContato2Card7 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/strong[2]";
        const xpathPaiDivCard7 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div";

        const c1Card7 = getElementByXPath(xpathContato1Card7);
        const c2Card7 = getElementByXPath(xpathContato2Card7);
        if (c1Card7) {
            const val = c1Card7.innerText.replace('·', '').trim();
            if (isValidPhoneNumber(val)) data.contato1_card7 = val;
        }
        if (c2Card7) {
            const val = c2Card7.innerText.replace('·', '').trim();
            if (isValidPhoneNumber(val)) data.contato2_card7 = val;
        }

        if (!data.contato1_card7 || !data.contato2_card7) {
            const strong1 = getElementByXPath(xpathStrongContato1Card7);
            const strong2 = getElementByXPath(xpathStrongContato2Card7);
            if (strong1 && !data.contato1_card7) {
                const val = getValueAfterElement(strong1);
                if (isValidPhoneNumber(val)) data.contato1_card7 = val;
            }
            if (strong2 && !data.contato2_card7) {
                const val = getValueAfterElement(strong2);
                if (isValidPhoneNumber(val)) data.contato2_card7 = val;
            }
        }

        if (!data.contato1_card7 || !data.contato2_card7) {
            const paiDivCard7 = getElementByXPath(xpathPaiDivCard7);
            if (paiDivCard7) {
                const bolds = paiDivCard7.querySelectorAll('strong');
                bolds.forEach(b => {
                    if (b.innerText.includes('Contato 1') && !data.contato1_card7) {
                        const val = getValueAfterElement(b);
                        if (isValidPhoneNumber(val)) data.contato1_card7 = val;
                    }
                    if (b.innerText.includes('Contato 2') && !data.contato2_card7) {
                        const val = getValueAfterElement(b);
                        if (isValidPhoneNumber(val)) data.contato2_card7 = val;
                    }
                });
                
                if (!data.contato1_card7 || !data.contato2_card7) {
                    const spans = paiDivCard7.querySelectorAll('span.ng-binding, span');
                    let telefonesList = Array.from(spans).map(s => s.innerText.replace('·', '').trim()).filter(txt => txt.length > 0 && !txt.includes('Contato') && isValidPhoneNumber(txt));
                    if (telefonesList[0] && !data.contato1_card7) data.contato1_card7 = telefonesList[0];
                    if (telefonesList[1] && !data.contato2_card7) data.contato2_card7 = telefonesList[1];
                }
            }
        }

        // --- EXTRAÇÃO CARD 8 (PARCELAMENTO SMB) ---
        const xpathContato1Card8 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[1]";
        const xpathContato2Card8 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/span[2]";
        const xpathStrongContato1Card8 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/strong[1]";
        const xpathStrongContato2Card8 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div/strong[2]";
        const xpathPaiDivCard8 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[1]/div/div[2]/div";

        const c1Card8 = getElementByXPath(xpathContato1Card8);
        const c2Card8 = getElementByXPath(xpathContato2Card8);
        if (c1Card8) {
            const val = c1Card8.innerText.replace('·', '').trim();
            if (isValidPhoneNumber(val)) data.contato1_card8 = val;
        }
        if (c2Card8) {
            const val = c2Card8.innerText.replace('·', '').trim();
            if (isValidPhoneNumber(val)) data.contato2_card8 = val;
        }

        if (!data.contato1_card8 || !data.contato2_card8) {
            const strong1 = getElementByXPath(xpathStrongContato1Card8);
            const strong2 = getElementByXPath(xpathStrongContato2Card8);
            if (strong1 && !data.contato1_card8) {
                const val = getValueAfterElement(strong1);
                if (isValidPhoneNumber(val)) data.contato1_card8 = val;
            }
            if (strong2 && !data.contato2_card8) {
                const val = getValueAfterElement(strong2);
                if (isValidPhoneNumber(val)) data.contato2_card8 = val;
            }
        }

        if (!data.contato1_card8 || !data.contato2_card8) {
            const paiDivCard8 = getElementByXPath(xpathPaiDivCard8);
            if (paiDivCard8) {
                const bolds = paiDivCard8.querySelectorAll('strong');
                bolds.forEach(b => {
                    if (b.innerText.includes('Contato 1') && !data.contato1_card8) {
                        const val = getValueAfterElement(b);
                        if (isValidPhoneNumber(val)) data.contato1_card8 = val;
                    }
                    if (b.innerText.includes('Contato 2') && !data.contato2_card8) {
                        const val = getValueAfterElement(b);
                        if (isValidPhoneNumber(val)) data.contato2_card8 = val;
                    }
                });

                if (!data.contato1_card8 || !data.contato2_card8) {
                    const spans = paiDivCard8.querySelectorAll('span.ng-binding, span');
                    let telefonesList = Array.from(spans).map(s => s.innerText.replace('·', '').trim()).filter(txt => txt.length > 0 && !txt.includes('Contato') && isValidPhoneNumber(txt));
                    if (telefonesList[0] && !data.contato1_card8) data.contato1_card8 = telefonesList[0];
                    if (telefonesList[1] && !data.contato2_card8) data.contato2_card8 = telefonesList[1];
                }
            }
        }

        // Mantém vtme_contato1/2 como fallback genérico para outras lógicas
        data.vtme_contato1 = data.contato1_card7 || data.contato1_card8 || '';
        data.vtme_contato2 = data.contato2_card7 || data.contato2_card8 || '';

        // Mapeamento do E-mail do Representante Legal
        const xpathCnpjEmailRep = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div";
        const cnpjEmailRepEl = getElementByXPath(xpathCnpjEmailRep);
        if (cnpjEmailRepEl) {
            const linkEmail = cnpjEmailRepEl.querySelector('a');
            const val = linkEmail ? linkEmail.innerText.replace(/Email:/i, '').trim() : cnpjEmailRepEl.innerText.replace(/Email:/i, '').trim();
            if (isValidEmail(val)) data.cnpj_email_rep = val;
        }

        // Mapeamento do Nome do Representante Legal
        const xpathCnpjNomeRep = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[7]/orb-card-v3/div/orb-card-row-v3[3]/div/div[2]/div";
        const cnpjNomeRepEl = getElementByXPath(xpathCnpjNomeRep);
        if (cnpjNomeRepEl) {
            const spanNome = cnpjNomeRepEl.querySelector('span.ng-binding');
            data.cnpj_nome_rep = spanNome ? spanNome.innerText.trim() : cnpjNomeRepEl.innerText.trim();
        }

        // --- NOVOS XPATHS EXCLUSIVOS PARA REPRESENTANTE LEGAL EM CNPJ (CARD 6/8) ---
        const xpathCnpjNomeRepNovo = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[1]/div/div[2]/div/div/strong";
        let cnpjNomeRepElNovo = getElementByXPath(xpathCnpjNomeRepNovo);
        if (cnpjNomeRepElNovo) {
            data.cnpj_nome_rep = cnpjNomeRepElNovo.innerText.trim();
        }

        const xpathCnpjMaeRep = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[8]/div/div[2]/div/span";
        let cnpjMaeRepEl = getElementByXPath(xpathCnpjMaeRep);
        let textoMaeRep = '';
        if (cnpjMaeRepEl) {
            const temp = cnpjMaeRepEl.innerText.trim().replace(/Nome da Mãe:/i, '').replace(/Mãe:/i, '').trim();
            if (isValidMotherName(temp)) {
                textoMaeRep = temp;
            }
        }

        const card6Xpath = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3";
        const card6El = getElementByXPath(card6Xpath);

        // Se falhar ou estiver vazio, busca de forma abrangente no Card 6 (representante legal) ou no documento inteiro
        if (!textoMaeRep) {
            const searchContainer = card6El || document;
            const candidateElements = searchContainer.querySelectorAll('span, div, orb-card-row-v3');
            for (const el of candidateElements) {
                const txt = el.innerText || el.textContent || '';
                const match = txt.match(/\b(?:Mãe|Nome da Mãe):\s*([A-Za-zÀ-ÖØ-öø-ÿ\s]+)/i);
                if (match) {
                    const nomePossivel = match[1].trim();
                    if (isValidMotherName(nomePossivel)) {
                        textoMaeRep = nomePossivel;
                        break;
                    }
                }
            }
        }

        // Verifica se é um contrato CNPJ de fato para aplicar os overrides
        let eCNPJ = false;
        try {
            const docTarget = document.querySelector('pedido-tim-fibra-visualizar cliente-card-v3 orb-card-row-v3 orb-copy-value-v3 span span.ng-binding') ||
                              document.querySelector('cliente-card-v3 orb-card-row-v3[orb-icon="cpf"] span.ng-binding') ||
                              document.querySelector('cliente-card-v3 orb-copy-value-v3 span span.ng-binding') ||
                              document.querySelector('cliente-card-v3 orb-copy-value-v3 span span.ng-binding');
            if (docTarget) {
                const limpo = docTarget.innerText.replace(/\D/g, '');
                if (limpo.length > 11 && limpo !== '22249845000158') {
                    eCNPJ = true;
                }
            }
        } catch (err) {}

        if (eCNPJ) {
            if (textoMaeRep && textoMaeRep !== 'Não consta no VTME') {
                textoMaeRep = textoMaeRep.replace(/Nome da Mãe:/i, '').replace(/Mãe:/i, '').trim();
                data.cnpj_mae_rep = textoMaeRep;
                data.nome_mae = textoMaeRep;
            } else {
                data.cnpj_mae_rep = 'Não consta no VTME';
                data.nome_mae = 'Não consta no VTME';
            }
        } else if (textoMaeRep) {
            textoMaeRep = textoMaeRep.replace(/Nome da Mãe:/i, '').replace(/Mãe:/i, '').trim();
            data.cnpj_mae_rep = textoMaeRep;
        }

        // Nome da Mãe específico para SMB
        const xpathMaeSmb1 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[5]/orb-card-v3/div/orb-card-row-v3[5]/div/div[2]/div/span";
        const xpathMaeSmb2 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[9]/orb-card-v3/div/orb-card-row-v3/div/div[2]/div/span";
        let maeSmbEl = getElementByXPath(xpathMaeSmb1) || getElementByXPath(xpathMaeSmb2);
        if (maeSmbEl) {
            let textoMaeSmb = maeSmbEl.innerText.trim();
            if (textoMaeSmb.toUpperCase().includes("NOME DA MÃE")) {
                textoMaeSmb = textoMaeSmb.replace(/Nome da Mãe:/i, '').trim();
            }
            data.nome_mae_smb = textoMaeSmb;
        }

        const xpathCnpjCpfRep = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[2]/div/div[2]/div/orb-copy-value-v3/span/span[1]";
        let cnpjCpfRepEl = getElementByXPath(xpathCnpjCpfRep);
        if (cnpjCpfRepEl) {
            data.cnpj_cpf_rep = cnpjCpfRepEl.innerText.trim();
        }

        const xpathCnpjNascRep = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[4]/div/div[2]/div/span";
        let cnpjNascRepEl = getElementByXPath(xpathCnpjNascRep);
        if (cnpjNascRepEl) {
            data.cnpj_nasc_rep = cnpjNascRepEl.innerText.trim();
        }

        const xpathCnpjEmailRep1 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[6]/orb-card-v3/div/div/orb-card-row-v3[7]/div/div[2]/div/orb-copy-value-v3/span/span[1]";
        const xpathCnpjEmailRep2 = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[8]/orb-card-v3/div/orb-card-row-v3[2]/div/div[2]/div/orb-copy-value-v3/span/span[1]";
        let cnpjEmailRepElNovo = getElementByXPath(xpathCnpjEmailRep1) || getElementByXPath(xpathCnpjEmailRep2);
        if (cnpjEmailRepElNovo) {
            const val = cnpjEmailRepElNovo.innerText.replace(/Email:/i, '').trim();
            if (isValidEmail(val)) data.cnpj_email_rep = val;
        }
    } catch (e) {
        console.error("Erro na extração dos XPaths do bloco corporativo [6/7/8]:", e);
    }

    // 6. EXTRAÇÃO VIA XPATHS DO COMPONENTE DE PESSOAS GENERALISTA (MANTIDO PARA OUTROS FLUXOS/SMB)
    try {
        const xpathEmail = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[2]/orb-card-row-v3[1]/div/div[2]/div";
        const emailEl = getElementByXPath(xpathEmail);
        if (emailEl) {
            const val = emailEl.innerText.replace(/Email:/i, '').trim();
            if (isValidEmail(val)) data.admin_email = val;
        }

        const xpathTelefone = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[2]/orb-card-row-v3[2]/div/div[2]/div";
        const telEl = getElementByXPath(xpathTelefone);
        if (telEl && !data.vtme_contato1) {
            const strongsInternos = telEl.querySelectorAll('strong');
            if (strongsInternos.length > 0) {
                strongsInternos.forEach(si => {
                    if (si.innerText.includes('Contato 1')) {
                        const val = getValueAfterElement(si);
                        if (isValidPhoneNumber(val)) data.vtme_contato1 = val;
                    }
                    if (si.innerText.includes('Contato 2')) {
                        const val = getValueAfterElement(si);
                        if (isValidPhoneNumber(val)) data.vtme_contato2 = val;
                    }
                });
            } else {
                const spans = telEl.querySelectorAll('span.ng-binding');
                if (spans.length > 0) {
                    let telefonesList = Array.from(spans).map(s => s.innerText.replace('·', '').trim()).filter(txt => txt.length > 0 && isValidPhoneNumber(txt));
                    if (telefonesList[0]) data.vtme_contato1 = telefonesList[0];
                    if (telefonesList[1]) data.vtme_contato2 = telefonesList[1];
                } else {
                    const val = telEl.innerText.trim();
                    if (isValidPhoneNumber(val)) data.vtme_contato1 = val;
                }
            }
        }

        const xpathNome = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[1]/orb-card-row-v3[1]/div/div[2]/div";
        const nomeEl = getElementByXPath(xpathNome);
        if (nomeEl) data.admin_nome = nomeEl.innerText.trim();

        // Backup do CPF do admin caso a rota principal falhe
        if (!data.cpf_cliente) {
            const xpathCpfBackup = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[7]/pedido-visualizar-pessoas/div/orb-card-v3[1]/div/div/div/div[1]/orb-card-row-v3[2]/div/div[2]/div/orb-copy-value-v3/span";
            const cpfElBackup = getElementByXPath(xpathCpfBackup);
            if (cpfElBackup) {
                const bindingSpan = cpfElBackup.querySelector('span.ng-binding');
                data.cpf_cliente = bindingSpan ? bindingSpan.innerText.trim() : cpfElBackup.innerText.trim();
            }
        }
    } catch (e) {
        console.error("Erro na extração de dados alternativos do Representante:", e);
    }

    // EXTRAÇÃO EXCLUSIVA DO NOME FANTASIA (CARD 4)
    try {
        const xpathNomeFantasiaPedido = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-modal/div[2]/pedido-visualizar/div/div/div[4]/cliente-card-v3/orb-card-v3/div/div/div/orb-card-row-v3[1]/div/div[2]/div/span";
        const xpathNomeFantasiaFibra = "/html/body/div[1]/div/orb-modal-v3/div/div[2]/div/div/orb-dynamic-component/pedido-tim-fibra-modal/div[2]/pedido-tim-fibra-visualizar/div/div/div[4]/cliente-card-v3/orb-card-v3/div/div/div/orb-card-row-v3[1]/div/div[2]/div/span";
        
        let fantEl = getElementByXPath(xpathNomeFantasiaPedido) || getElementByXPath(xpathNomeFantasiaFibra);
        if (fantEl) {
            let textoFantasia = fantEl.innerText.trim();
            if (textoFantasia.toUpperCase().includes("NOME FANTASIA")) {
                textoFantasia = textoFantasia.replace(/Nome Fantasia:/i, '').trim();
            }
            data.nome_fantasia = textoFantasia;
        }
    } catch (e) {
        console.error("Erro ao extrair o Nome Fantasia:", e);
    }

    // 7. EXTRAÇÃO AUXILIAR CASO OS CAMPOS SE VALIDEM EM DEMAIS ABAS
    try {
        const clienteCard = document.querySelector("cliente-card-v3");
        if (clienteCard) {
            const nome = clienteCard.querySelector(".cv-title");
            if (nome && !data.nome_cliente) data.nome_cliente = nome.innerText.trim();

            if (!data.cnpj && !data.cpf_cliente) {
                const cpf = clienteCard.querySelector('orb-card-row-v3[orb-icon="cpf"] span.ng-binding');
                if (cpf) {
                    const valorDocumento = cpf.innerText.trim();
                    if (valorDocumento.replace(/\D/g, '').length > 11) data.cnpj = valorDocumento;
                    else data.cpf_cliente = valorDocumento;
                }
            }

            if (!data.vtme_contato1) {
                const telefone = clienteCard.querySelector('orb-card-row-v3[orb-icon="telefone"] span.ng-binding');
                if (telefone) {
                    const val = telefone.innerText.trim();
                    if (isValidPhoneNumber(val)) data.vtme_contato1 = val;
                }
            }

            const enderecoEl = clienteCard.querySelector('orb-card-row-v3[orb-icon="endereco"] [ng-transclude]') ||
                               clienteCard.querySelector('orb-card-row-v3[orb-icon="endereco"] .ng-scope') ||
                               clienteCard.querySelector('orb-card-row-v3[orb-icon="endereco"] .ng-binding') ||
                               clienteCard.querySelector('orb-card-row-v3[orb-icon="endereco"]');
            if (enderecoEl) {
                let text = enderecoEl.innerText.trim();
                text = text.replace(/^Endereço:\s*/i, '').trim();
                data.endereco = text;
                const cityUfMatch = text.match(/([^,]+)\s*\/\s*([A-Z]{2})/);
                if (cityUfMatch && !data.uf) {
                    data.uf = cityUfMatch[2].trim().toUpperCase();
                }
            }
        }
    } catch(e) {}

    // 8. CAPTURA DO DOCUMENTO NO TOPO DO VTME (CASO NENHUM SEJA ENCONTRADO)
    if (!data.cnpj && !data.cpf_cliente) {
        try {
            const cnpjModalTarget = document.querySelector('pedido-tim-fibra-visualizar cliente-card-v3 orb-card-row-v3 orb-copy-value-v3 span span.ng-binding');
            if (cnpjModalTarget) {
                const docTexto = cnpjModalTarget.innerText.trim();
                const apenasNumeros = docTexto.replace(/\D/g, '');
                if (apenasNumeros.length > 11) data.cnpj = docTexto;
                else if (apenasNumeros.length === 11) data.cpf_cliente = docTexto;
            }
        } catch (e) {}
    }

    // 9. VARREDURA COMPLEMENTAR DE LABELS EM TODA A TELA (FALLBACK SEGURO)
    try {
        const containers = document.querySelectorAll('div[ng-transclude], div.ng-scope, table, md-card, div, tr, td');
        containers.forEach(container => {
            const strongs = container.querySelectorAll('strong, b, label');
            strongs.forEach(strong => {
                // Ignora cabeçalhos de tabela
                if (strong.closest('th') || strong.closest('thead')) return;
                const labelText = strong.innerText.replace(':', '').trim().toUpperCase();
                let value = getValueAfterElement(strong);
                if (!value) return;

                if ((labelText === 'CLIENTE' || labelText === 'RAZÃO SOCIAL' || labelText === 'NOME/RAZÃO SOCIAL' || labelText === 'NOME' || labelText === 'EMPRESA') && !data.nome_cliente) data.nome_cliente = value;
                if (!data.cnpj && !data.cpf_cliente) {
                    if (labelText === 'CPF' || labelText === 'CPF/CNPJ' || labelText === 'CNPJ') {
                        const limpo = value.replace(/\D/g, '');
                        if (limpo.length > 11) data.cnpj = value;
                        else if (limpo.length === 11) data.cpf_cliente = value;
                    }
                }
                if (labelText === 'NOME FANTASIA') data.nome_fantasia = value;
                if ((labelText === 'MAE' || labelText === 'MÃE' || labelText === 'MAÃE' || labelText === 'NOME DA MÃE' || labelText === 'NOME DA MAE') && !data.nome_mae) data.nome_mae = value;
                if ((labelText === 'DATA DE NASCIMENTO' || labelText === 'NASCIMENTO' || labelText === 'NASC' || labelText === 'DATA DE NASC.') && !data.data_nascimento) data.data_nascimento = value;
                if (labelText === 'PLANO' || labelText === 'PLANO CONTRATADO') data.plano = value;
                if ((labelText === 'VALOR' || labelText === 'VALOR DO PLANO' || labelText === 'MENSALIDADE' || labelText === 'VALOR PLANO') && !data.valor_plano) {
                    const match = value.match(/(?:R\$\s*)?\d+[\.,]\d{2}/i);
                    if (match) {
                        let val = match[0].trim();
                        if (!val.toUpperCase().startsWith("R$")) {
                            val = "R$ " + val;
                        }
                        data.valor_plano = val.replace(/R\$\s*/i, 'R$ ');
                    } else {
                        data.valor_plano = value;
                    }
                }
                if (labelText === 'VENCIMENTO' || labelText === 'DATA DE VENCIMENTO') data.data_vencimento = value;
                if (labelText === 'PROTOCOLO') data.protocolo = value;
                if (labelText === 'EMAIL' || labelText === 'E-MAIL') {
                    const val = value.replace(/Email:/i, '').trim();
                    if (!data.email && isValidEmail(val)) data.email = val;
                }
                if ((labelText === 'CONSULTOR' || labelText === 'CONSULTOR(A)' || labelText === 'VENDEDOR') && !data.consultor) data.consultor = value;
                if ((labelText === 'SUPERVISOR' || labelText === 'SUPERVISOR(A)' || labelText === 'LIDER') && !data.supervisor) data.supervisor = value;
                if ((labelText === 'CONTATO 1' || labelText === 'CONTATO1') && !data.vtme_contato1) {
                    if (isValidPhoneNumber(value)) {
                        data.vtme_contato1 = value;
                        if (!data.contato1_card7) data.contato1_card7 = value;
                    }
                }
                if ((labelText === 'CONTATO 2' || labelText === 'CONTATO2') && !data.vtme_contato2) {
                    if (isValidPhoneNumber(value)) {
                        data.vtme_contato2 = value;
                        if (!data.contato2_card7) data.contato2_card7 = value;
                    }
                }
                if ((labelText.includes('QUANTIDADE DE ACESSO') || labelText.includes('QUANTIDADE DE ACESSOS') || labelText.includes('QTDE ACESSOS') || labelText.includes('ACESSO') || labelText.includes('ACESSOS')) && !data.quantidade_acesso) {
                    data.quantidade_acesso = value;
                }
                if ((labelText.includes('DATA DA ATIVAÇÃO') || labelText.includes('DATA DE ATIVAÇÃO') || labelText.includes('DATA ATIVAÇÃO') || labelText.includes('DATA ATIVACAO') || labelText.includes('ATIVADO EM') || labelText.includes('ATIVAÇÃO') || labelText.includes('ATIVACAO')) && !data.data_ativacao) {
                    data.data_ativacao = value;
                }
                if ((labelText.includes('FILIAL') || labelText === 'FILIAL') && !data.filial) {
                    data.filial = value;
                }
            });
        });
    } catch(e) {}

    const divs = document.querySelectorAll('.ng-binding');
    divs.forEach(div => {
        const label = div.querySelector('label') || div.querySelector('b');
        if (!label) return;
        const labelText = label.innerText.replace(':', '').trim();
        const value = div.innerText.replace(label.innerText, '').replace(/^[:\s-]+/, '').trim();

        if ((labelText === 'Endereço' || labelText === 'Logradouro') && value && !data.endereco) {
            const parts = value.split(/Ponto de referência:/i);
            const enderecoGeral = parts[0].trim();
            data.endereco = enderecoGeral;
            const cityUfMatch = enderecoGeral.match(/([^,]+)\s*\/\s*([A-Z]{2})/);
            if (cityUfMatch) data.uf = cityUfMatch[2].trim();
        }
        const labelTextUpper = labelText.toUpperCase();
        if ((labelTextUpper.includes('QUANTIDADE DE ACESSO') || labelTextUpper.includes('QUANTIDADE DE ACESSOS') || labelTextUpper.includes('QTDE ACESSOS') || labelTextUpper.includes('ACESSO') || labelTextUpper.includes('ACESSOS')) && value && !data.quantidade_acesso) {
            data.quantidade_acesso = value;
        }
        if ((labelTextUpper.includes('DATA DA ATIVAÇÃO') || labelTextUpper.includes('DATA DE ATIVAÇÃO') || labelTextUpper.includes('DATA ATIVAÇÃO') || labelTextUpper.includes('DATA ATIVACAO') || labelTextUpper.includes('ATIVADO EM') || labelTextUpper.includes('ATIVAÇÃO') || labelTextUpper.includes('ATIVACAO')) && value && !data.data_ativacao) {
            data.data_ativacao = value;
        }
        if ((labelTextUpper.includes('FILIAL') || labelTextUpper === 'FILIAL') && value && !data.filial) {
            data.filial = value;
        }
    });

    // Scanner adicional para tabelas tr/td (para casos como Quantidade de Acesso e Data da Ativação do Pedido em td)
    try {
        const rows = document.querySelectorAll('tr, div.row, div.layout-row');
        rows.forEach(row => {
            if (row.closest('thead') || row.closest('th')) return;
            const tds = row.querySelectorAll('td, th');
            if (tds.length >= 2) {
                for (let i = 0; i < tds.length - 1; i++) {
                    const labelText = tds[i].innerText.replace(':', '').trim().toUpperCase();
                    const value = tds[i+1].innerText.trim();
                    if (!value) continue;

                    if ((labelText.includes('QUANTIDADE DE ACESSO') || labelText.includes('QUANTIDADE DE ACESSOS') || labelText.includes('QTDE ACESSOS') || labelText.includes('ACESSO') || labelText.includes('ACESSOS')) && !data.quantidade_acesso) {
                        data.quantidade_acesso = value;
                    }
                    if ((labelText.includes('DATA DA ATIVAÇÃO') || labelText.includes('DATA DE ATIVAÇÃO') || labelText.includes('DATA ATIVAÇÃO') || labelText.includes('DATA ATIVACAO') || labelText.includes('ATIVADO EM') || labelText.includes('ATIVAÇÃO') || labelText.includes('ATIVACAO')) && !data.data_ativacao) {
                        data.data_ativacao = value;
                    }
                }
            }
        });
    } catch (e) {
        console.error("Erro no scanner de tr/td:", e);
    }

    // Scanner específico para a linha de produtos (linhaPedido.produtos)
    try {
        const trs = document.querySelectorAll('tr');
        for (const tr of trs) {
            const tds = tr.querySelectorAll('td');
            if (tds.length >= 4) {
                let cellPhone = '';
                let cellContrato = '';
                let cellDate = '';
                let cellIccid = '';
                let cellPortabilidade = '';
                let cellStatus = '';
                
                tds.forEach(td => {
                    const txt = td.innerText.trim();
                    const clean = txt.replace(/\D/g, '');
                    
                    // 1. Data de Ativação
                    if (/^\d{2}\/\d{2}\/\d{4}$/.test(txt)) {
                        cellDate = txt;
                    }
                    // 2. ICCID (ou '--')
                    else if ((clean.length >= 19 && clean.length <= 22 && clean.startsWith('89')) || txt === '--') {
                        cellIccid = txt;
                    }
                    // 3. Telefone/Acesso GSM
                    else if (clean.length === 11) {
                        cellPhone = txt;
                    }
                    // 4. Contrato / Pedido (geralmente 5 a 9 dígitos)
                    else if (/^\d{5,9}$/.test(clean)) {
                        cellContrato = txt;
                    }
                    
                    // 5. Portabilidade
                    if (td.querySelector('orb-tag-v3[orb-value*="Portabilidade"], orb-tag-v3[title*="Sim"], orb-tag-v3[title*="Não"]') || /Sim|Não/i.test(txt)) {
                        const portMatch = txt.match(/Sim|Não/i);
                        if (portMatch) {
                            cellPortabilidade = portMatch[0].trim();
                        }
                    }
                    
                    // 6. Status
                    if (txt.includes('ATIVO') || txt.includes('CANCELADO') || txt.includes('SUSPENSO') || txt.includes('Processamento')) {
                        const statusMatch = txt.match(/ATIVO|CANCELADO|SUSPENSO|Em Processamento/i);
                        if (statusMatch) {
                            cellStatus = statusMatch[0].trim().toUpperCase();
                        }
                    }
                });
                
                // Se a linha tem o padrão de um produto com telefone e data de ativação (o ICCID pode ser '--' ou um número)
                if (cellPhone && cellDate) {
                    data.quantidade_acesso = cellPhone;
                    data.contrato = cellContrato;
                    data.data_ativacao = cellDate;
                    data.iccid = cellIccid;
                    data.portabilidade = cellPortabilidade;
                    data.status = cellStatus;
                    break;
                }
            }
        }
    } catch (e) {
        console.error("Erro ao escanear linha de produto:", e);
    }

    const pageText = document.body.innerText;
    if (!data.cnpj) {
        const cnpjMatch = pageText.match(/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/) || pageText.match(/\b\d{14}\b/);
        if (cnpjMatch) data.cnpj = cnpjMatch[0];
    }

    if (!data.uf) {
        const ufMatch = pageText.match(/[\/\-]\s*([A-Z]{2})\s*$/m) || pageText.match(/[\/\-]\s*([A-Z]{2})\b/);
        if (ufMatch) data.uf = ufMatch[1].toUpperCase().trim();
    }

    // --- POS-PROCESSAMENTO E VALIDACAO CPF VS CNPJ ---
    let cpfIdentificado = null;
    let cnpjIdentificado = null;
    const parceiroCNPJLimpo = '22249845000158';

    try {
        const docTarget = document.querySelector('pedido-tim-fibra-visualizar cliente-card-v3 orb-card-row-v3 orb-copy-value-v3 span span.ng-binding') ||
                          document.querySelector('cliente-card-v3 orb-card-row-v3[orb-icon="cpf"] span.ng-binding') ||
                          document.querySelector('cliente-card-v3 orb-card-row-v3 orb-copy-value-v3 span span.ng-binding') ||
                          document.querySelector('cliente-card-v3 orb-copy-value-v3 span span.ng-binding');
        if (docTarget) {
            const limpo = docTarget.innerText.replace(/\D/g, '');
            if (limpo.length === 11) {
                cpfIdentificado = docTarget.innerText.trim();
            } else if (limpo.length === 14) {
                cnpjIdentificado = docTarget.innerText.trim();
            }
        }

        // Scanner alternativo robusto de botões de cópia (para capturar CNPJ/CPF fora do local padrão)
        if (!cnpjIdentificado) {
            const copyElements = document.querySelectorAll('[ng-click*="copyToClipboard"], orb-copy-value-v3');
            for (const el of copyElements) {
                const parent = el.parentElement;
                const bindingSpan = el.querySelector('span.ng-binding') || (parent ? parent.querySelector('span.ng-binding') : null);
                if (bindingSpan) {
                    const txt = bindingSpan.innerText.trim();
                    const limpo = txt.replace(/\D/g, '');
                    if (limpo.length === 14 && limpo !== parceiroCNPJLimpo) {
                        cnpjIdentificado = txt;
                        break;
                    } else if (limpo.length === 11 && !cpfIdentificado) {
                        cpfIdentificado = txt;
                    }
                }
            }
        }
    } catch (e) {
        console.error("Erro ao identificar documento principal no pos-processamento:", e);
    }

    // Se o CNPJ extraído for o CNPJ do parceiro/vendedor, limpa-o de data.cnpj
    if (data.cnpj) {
        const cnpjLimpo = data.cnpj.replace(/\D/g, '');
        if (cnpjLimpo === parceiroCNPJLimpo) {
            data.cnpj = '';
        }
    }

    // Determina se o cliente principal é CPF (se CNPJ foi identificado, obrigatoriamente é cliente CNPJ)
    const eClienteCPF = !cnpjIdentificado && (cpfIdentificado || (data.cpf_cliente && !data.cnpj));

    if (eClienteCPF) {
        // Cliente CPF: CNPJ deve ficar totalmente vazio
        data.cnpj = '';
        if (cpfIdentificado) {
            data.cpf_cliente = cpfIdentificado;
        }
    } else {
        // Cliente CNPJ: preencher tanto CNPJ quanto CPF (do representante)
        if (cnpjIdentificado) {
            data.cnpj = cnpjIdentificado;
        }
        
        // Garante que o CPF do representante esteja preenchido se o cliente for CNPJ
        const cpfRep = data.cnpj_cpf_rep || data.cpf_cliente || data.admin_cpf || '';
        if (cpfRep) {
            const cpfRepLimpo = cpfRep.replace(/\D/g, '');
            if (cpfRepLimpo.length === 11) {
                data.cnpj_cpf_rep = cpfRep;
                data.cpf_cliente = cpfRep;
            }
        }
    }

    // --- VALIDACAO DO NOME DA MAE ---
    function isValidMotherName(name) {
        if (!name) return false;
        const clean = name.trim();
        if (clean.length < 3 || clean.length > 70) return false;
        if (/\d/.test(clean)) return false;
        
        const blacklist = [
            'PORTABILIDADE', 'FIXO', 'MOVEL', 'CHIP', 'DADOS', 'BANCARIOS', 
            'CONFIRMAR', 'SOLICITAR', 'CANCELAR', 'CANCELAMENTO', 'OBSERVAÇÃO', 
            'OBSERVACOES', 'ATENÇÃO', 'ATENCAO', 'ALERT', 'ALERTA', 'CLIENTE',
            'SUPORTE', 'VISITA', 'TÉCNICA', 'TECNICA', 'BKO', 'CHECK', 'TIM',
            'CONSULTOR', 'SUPERVISOR', 'VENDEDOR', 'ABERTURA', 'CONTRATO', 
            'GERENTE', 'ASSINATURA', 'LIDER', 'USER', 'USUARIO', 'USUÁRIO',
            'PAI', 'PADRASTO', 'MADRASTA', 'IRMAO', 'IRMÃO', 'IRMA', 'IRMÃ',
            'FILHO', 'FILHA', 'AVO', 'AVÓ', 'AVÔ'
        ];
        const upper = clean.toUpperCase();
        for (const word of blacklist) {
            if (upper.includes(word)) return false;
        }
        return true;
    }

    if (data.nome_mae && data.nome_mae !== 'Não consta no VTME' && !isValidMotherName(data.nome_mae)) {
        data.nome_mae = '';
    }
    if (data.cnpj_mae_rep && data.cnpj_mae_rep !== 'Não consta no VTME' && !isValidMotherName(data.cnpj_mae_rep)) {
        data.cnpj_mae_rep = '';
    }

    if (data.consultor) {
        data.consultor = data.consultor.replace(/[·•]/g, '').trim();
        if (data.consultor.toLowerCase() === 'wmbsilva') {
            data.consultor = '';
        }
    }
    if (data.supervisor) {
        data.supervisor = data.supervisor.replace(/[·•]/g, '').trim();
        if (data.supervisor.toLowerCase() === 'wmbsilva') {
            data.supervisor = '';
        }
    }

    // Extração automática do valor do plano a partir do nome do plano (caso o valor_plano não tenha sido detectado)
    if (data.plano && !data.valor_plano) {
        const priceMatch = data.plano.match(/(\d+[\.,]\d{2})\s*$/) || data.plano.match(/(\d+[\.,]\d{2})/);
        if (priceMatch) {
            data.valor_plano = "R$ " + priceMatch[1].trim();
        }
    }

    try {
        const teamMembers = [];
        const els = document.querySelectorAll('div.ng-scope, div.ng-binding, span.ng-binding, span.ng-scope, div[ng-if*="getIsLoading()"]');
        els.forEach(el => {
            const txt = el.innerText.trim();
            if (txt.includes('·') || txt.includes('•')) {
                const cleanTxt = txt.replace(/\s+/g, ' ').trim();
                const parts = cleanTxt.split(/[·•]/);
                if (parts.length === 2) {
                    const name = parts[0].trim();
                    const user = parts[1].trim();
                    if (name.length > 2 && user.length > 2 && user.length < 25 && !/contato|telefone|email|endereço/i.test(name)) {
                        const formatted = `${name} · ${user}`;
                        if (!teamMembers.includes(formatted)) {
                            teamMembers.push(formatted);
                        }
                    }
                }
            }
        });
        data.equipe_lista = teamMembers;
    } catch (e) {
        console.error("Erro ao extrair lista da equipe:", e);
    }

    return data;
}

function generateMask(data, type) {
    const n = "\n";
    const t = String(type).toLowerCase().trim();
    console.log(`🛠️ Processando saída das máscaras com os campos exatos do VTME.`);

    function obterCampo(val, nomeCampo) {
        if (val && String(val).trim() !== '') {
            return String(val).trim();
        }
        const siglas = ['CPF', 'CNPJ', 'UF', 'ATC', 'BKO', 'GMAIL', 'EMAIL', 'E-MAIL'];
        if (siglas.includes(nomeCampo.toUpperCase())) {
            return `${nomeCampo.toUpperCase()} não consta no VTME`;
        }
        const nomeMin = nomeCampo.charAt(0).toLowerCase() + nomeCampo.slice(1);
        return `${nomeMin} não consta no VTME`;
    }

    // Escolhe os contatos corretos com base no tipo da máscara e tipo de cliente (CPF vs CNPJ)
    let c1 = '';
    let c2 = '';
    const eCNPJ = !!data.cnpj;
    if (t.includes('smb') || eCNPJ) {
        c1 = data.contato1_card8 || data.vtme_contato1 || '';
        c2 = data.contato2_card8 || data.vtme_contato2 || '';
    } else {
        c1 = data.contato1_card7 || data.vtme_contato1 || '';
        c2 = data.contato2_card7 || data.vtme_contato2 || '';
    }
    const mae = data.nome_mae || '';
    const emailLimpo = data.email || data.admin_email || '';
    const nascimento = data.cnpj_nasc_rep || data.smb_nasc_rep || data.data_nascimento || '';
    const cpfFormatado = data.cpf_cliente ? formatCPFCNPJ(data.cpf_cliente) : '';

    if (t === 'geral') {
        return 'GERAL' + n + n +
            'NOME DO CLIENTE: ' + obterCampo(data.nome_cliente, 'Nome do cliente') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'DATA DE NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'ENDEREÇO COMPLETO : ' + obterCampo(data.endereco, 'Endereço') + n +
            'EMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'PLANO: ' + obterCampo(data.plano, 'Plano') + n +
            'VALOR DO PLANO: ' + obterCampo(data.valor_plano, 'Valor do plano') + n +
            'DATA DE VENCIMENTO: ' + obterCampo(data.data_vencimento, 'Data de vencimento') + n + n +
            '⚠️PROBLEMA DO CLIENTE: ' + n +
            '⚠️PROTOCOLO: ' + n +
            '⚠️RESOLUÇÃO DO PROBLEMA: ';
    }

    if ((t.includes('fibra') || t.includes('parcelamento')) && !t.includes('smb')) {
        if (data.cnpj) {
            return '*PARCELAMENTO FIBRA*' + n +
                'Vencimento Fatura: ' + obterCampo(data.vencimento_planilha, 'Vencimento fatura') + n +
                'CNPJ: ' + obterCampo(formatCPFCNPJ(data.cnpj), 'CNPJ') + n +
                'Nome: ' + obterCampo(data.nome_cliente, 'Nome') + n +
                'Endereço: ' + obterCampo(data.endereco, 'Endereço') + n +
                'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
                'Contato 2: ' + obterCampo(c2, 'Contato 2') + n + n +
                'Representante Legal:' + n +
                'Nome: ' + obterCampo(data.cnpj_nome_rep || data.admin_nome, 'Nome') + n +
                'Nome da Mãe: ' + obterCampo(data.cnpj_mae_rep || mae, 'Nome da mãe') + n +
                'Cpf: ' + obterCampo(data.cnpj_cpf_rep ? formatCPFCNPJ(data.cnpj_cpf_rep) : cpfFormatado, 'CPF') + n +
                'Email: ' + obterCampo(data.cnpj_email_rep || emailLimpo, 'Email') + n +
                'Data de Nascimento: ' + obterCampo(data.cnpj_nasc_rep || nascimento, 'Data de nascimento');
        } else {
            return '*PARCELAMENTO FIBRA*' + n +
                'Vencimento Fatura: ' + obterCampo(data.vencimento_planilha, 'Vencimento fatura') + n +
                'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
                'Nome: ' + obterCampo(data.nome_cliente, 'Nome') + n +
                'Endereço: ' + obterCampo(data.endereco, 'Endereço') + n +
                'Data de Nascimento: ' + obterCampo(nascimento, 'Data de nascimento') + n +
                'Nome da Mãe: ' + obterCampo(mae, 'Nome da mãe') + n +
                'Email: ' + obterCampo(emailLimpo, 'Email') + n +
                'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
                'Contato 2: ' + obterCampo(c2, 'Contato 2');
        }
    }

 if (t.includes('smb')) {

    // Telefone sempre vazio
    const telefones = '';

    // CNPJ sem formatação
    const cnpjSMB = (data.cnpj || '').replace(/\D/g, '');

    // CPF sem formatação
    const cpfSMB = (data.cnpj_cpf_rep || data.cpf_cliente || '').replace(/\D/g, '');

    // Data de nascimento somente se existir uma data válida
    let nascimentoSMB = data.smb_nasc_rep || data.cnpj_nasc_rep || nascimento || '';

    if (!/\d{2}\/\d{2}\/\d{4}/.test(nascimentoSMB)) {
        nascimentoSMB = '';
    }

    return '*PARCELAMENTO SMB*' + n +
        'Telefone: ' + telefones + n +
        'Vencimento Fatura(s): ' + obterCampo(data.vencimento_planilha, 'Vencimento fatura') + n +
        'CNPJ: ' + cnpjSMB + n +
        'Cliente: ' + obterCampo(data.nome_cliente, 'Cliente') + n +
        'Nome Fantasia: ' + obterCampo(data.nome_fantasia, 'Nome fantasia') + n +
        'Endereço: ' + obterCampo(data.endereco, 'Endereço') + n + n +
        '*Responsável*' + n +
        'Nome: ' + obterCampo(data.cnpj_nome_rep || data.admin_nome, 'Nome') + n +
        'CPF: ' + cpfSMB + n +
        'Email: ' + obterCampo(data.cnpj_email_rep || emailLimpo, 'Email') + n +
        'Data de Nascimento: ' + nascimentoSMB;
}

    if (t.includes('suporte')) {
        return '#### SUPORTE TÉCNICO ####' + n + n +
            'Nome do Cliente: ' + obterCampo(data.nome_cliente, 'Nome do cliente') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'Nome da Mãe: ' + obterCampo(mae, 'Nome da mãe') + n +
            'Data de Nascimento: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'Endereço Completo: ' + obterCampo(data.endereco, 'Endereço') + n +
            'E-mail: ' + obterCampo(emailLimpo, 'E-mail') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'Plano Contratado: ' + obterCampo(data.plano, 'Plano') + n +
            'Valor do Plano: ' + obterCampo(data.valor_plano, 'Valor do plano') + n +
            'Data de Vencimento: ' + obterCampo(data.data_vencimento, 'Data de vencimento') + n + n +
            '⚠️ O cliente informa que :' + n +
            'Protocolo: ' + n +
            'ATC: ' + n +
            'Atendimento via Chat SIM:❌   NÃO: ' + n +
            '⚠️Visita Técnica Agendada para o dia ' + n + n + n +
            'ENVIAR  PARA  O CLIENTE  ⤵️' + n + n +
            'Realizei algumas configurações no seu modem. Por gentileza verifique se o sinal já normalizou?' + n +
            'Também agendei uma visita técnica para o dia ' + n + n +
            'Observação:  Caso  queira  reagendar  entre em contato com  a central 10341';
    }

    if (t.includes('titularidade')) {
        return '##### TROCA DE TITULARIDADE #######' + n + n +
            'NOME DO CLIENTE TITULAR ATUAL DO PLANO: ' + obterCampo(data.nome_cliente, 'Nome do titular') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'DATA DE NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'ENDEREÇO COMPLETO : ' + obterCampo(data.endereco, 'Endereço') + n +
            'EMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n + n + n +
            '  NOVO TITULAR' + n + n +
            'NOME DO NOVO TITULAR: ' + n +
            'CPF: ' + n +
            'NOME DA MAE: ' + n +
            'DATA DE NASCIMENTO: ' + n +
            'ENDEREÇO COMPLETO: ' + n +
            'EMAIL: ' + n +
            'Contato 1: ' + n +
            'Contato 2: ';
    }

    if (t.includes('movel') && !t.includes('desconto') && !t.includes('bonificacao')) {
        return '#########   PORTABILIDADE MÓVEL   #########' + n + n +
            'CONSULTOR(A): ' + obterCampo(data.consultor, 'Consultor') + n +
            'TITULAR DA LINHA: ' + obterCampo(data.nome_cliente, 'Titular da linha') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'DATA DE NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'NÚMERO PARA PORTAR: ?' + n +
            'OPERADORA DOADORA: ?' + n +
            'PLANO: ?' + n +
            'GMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'ENDEREÇO: ' + obterCampo(data.endereco, 'Endereço') + n + n +
            'OBSERVAÇÃO:';
    }

    if (t.includes('fixo')) {
        return '########   PORTABILIDADE FIXO   ########' + n + n +
            'CONSULTOR(A): ' + obterCampo(data.consultor, 'Consultor') + n +
            'TITULAR DA LINHA: ' + obterCampo(data.nome_cliente, 'Titular da linha') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'DATA DE NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'NÚMERO PARA PORTAR: ?' + n +
            'OPERADORA DOADORA: ?' + n +
            'PLANO: ?' + n +
            'GMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'ENDEREÇO: ' + obterCampo(data.endereco, 'Endereço') + n;
    }

    if (t.includes('operacao')) {
        return '=====>    CANCELAMENTO " OPERAÇÃO " <=======' + n + n +
            'OPERADORA PARA CANCELAMENTO: ' + n +
            'SUPERVISOR (A) : ' + obterCampo(data.supervisor, 'Supervisor') + n +
            'NOME DO CLIENTE: ' + obterCampo(data.nome_cliente, 'Nome do cliente') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'EMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'DATA DE NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'ENDEREÇO COMPLETO: ' + obterCampo(data.endereco, 'Endereço') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'FIXO : ' + n +
            'FORMA DE PAGAMENTO : ' + n +
            'BANCO: ' + n +
            'AGÊNCIA: ' + n +
            'CONTA: ' + n +
            'QUEIMA: ' + n +
            'NÚMERO DO CONTRATO: ' + n +
            'CANCELAR WITH MULTA?  SIM (     )      NÃO (  )       ' + n +
            'SE SIM POR FAVOR EXPECIFICAR O VALOR MÁXIMO: R$' + n +
            'UMA FATURA DO CLIENTE:' + n +
            'VENDA REVERSÃO DE CRIVO : SIM OU NAO ?' + n +
            'ANTIGO TITULAR:' + n +
            'NOVO TITULAR:';
    }

    if (t.includes('churn')) {
        return '######## CANCELAMENTO " CHURN " ########' + n + n +
            'OPERADORA PARA CANCELAMENTO: ?' + n +
            'SUPERVISOR (A) : ' + obterCampo(data.supervisor, 'Supervisor') + n +
            'NOME : ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'NASC: ' + obterCampo(nascimento, 'Nascimento') + n +
            'MÃE : ' + obterCampo(mae, 'Nome da mãe') + n +
            'Endereço : ' + obterCampo(data.endereco, 'Endereço') + n +
            'EMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n;
    }

    if (t.includes('cancelamento')) {
        return '########  VERIFICAR SE CANCELAMENTO FOI SOLICITADO  ########' + n + n +
            'OPERADORA: ?' + n +
            'NOME DO CLIENTE: ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'UF: ' + obterCampo(data.uf, 'UF') + n + n +
            'Verifica se esse cancelamento foi solicitado por gentileza.' + n +
            'OBSERVAÇÃO: ';
    }

    if (t.includes('fatura')) {
        return '######## MASCARA PARA FATURAS ########' + n + n +
            'NOME: ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'NASC: ' + obterCampo(nascimento, 'Nascimento') + n +
            'UF  : ' + obterCampo(data.uf, 'UF') + n +
            'EMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n + n + n +
            'Por gentileza consegui  esta fatura pois  não  esta disponivel no  Tim Negocia e nem no chat. ';
    }

    if (t.includes('desconto') && !t.includes('movel')) {
        return '########   MASCARA PARA DESCONTO   ########' + n + n +
            'NOME: ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'DATA NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'E-MAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'VENCIMENTO: ' + obterCampo(data.data_vencimento, 'Vencimento') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'ENDEREÇO: ' + obterCampo(data.endereco, 'Endereço') + n +
            'PLANO CONTRATADO: ' + obterCampo(data.plano, 'Plano') + n + n +
            'SOLICITAÇÃO: ';
    }

    if (t.includes('check') || t.includes('bko')) {
        return '########  MASCARA   CHECK   (  BKO )   ########' + n + n +
            'NOME: ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'SOLICITANTE: ?' + n +
            'CONSULTOR(A): ' + obterCampo(data.consultor, 'Consultor') + n +
            'SUPERVISOR: ' + obterCampo(data.supervisor, 'Supervisor') + n +
            'AGENDAMENTO: ?' + n +
            'UF: ' + obterCampo(data.uf, 'UF') + n + n + n +
            'OBS: VERIFICAR INFO DO VTME.';
    }

    if (t.includes('reagendamento')) {
        return '########  MASCARA PARA REAGENDAMENTO  ########' + n + n +
            'NOME: ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'DATA NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'E-MAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'VENCIMENTO: ' + obterCampo(data.data_vencimento, 'Vencimento') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'ENDEREÇO: ' + obterCampo(data.endereco, 'Endereço') + n +
            'PLANO CONTRATADO: ' + obterCampo(data.plano, 'Plano') + n + n +
            'REAGENDAR PARA: (Data e Horário) ';
    }

    if (t.includes('bonificacao')) {
        return '######   BONIFICAÇÃO MÓVEL   #######' + n + n +
            'NOME DO TITULAR: ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'DATA DE NASC: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'ENDEREÇO COMPLETO : ' + obterCampo(data.endereco, 'Endereço') + n +
            'EMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'NÚMERO PARA BONIFICAÇÃO: ?' + n +
            'PLANO MÓVEL: ?';
    }

    if (t.includes('desconto') && t.includes('movel')) {
        return '########    DESCONTO    PARA  O MÔVEL        ########' + n + n +
            'NOME: ' + obterCampo(data.nome_cliente, 'Nome') + n +
            'CPF: ' + obterCampo(cpfFormatado, 'CPF') + n +
            'CNPJ: ' + obterCampo(data.cnpj, 'CNPJ') + n +
            'DATA NASCIMENTO: ' + obterCampo(nascimento, 'Data de nascimento') + n +
            'NOME DA MÃE: ' + obterCampo(mae, 'Nome da mãe') + n +
            'VENCIMENTO: ' + obterCampo(data.data_vencimento, 'Vencimento') + n +
            'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
            'Contato 2: ' + obterCampo(c2, 'Contato 2') + n +
            'VALOR PLANO ATUAL: ' + obterCampo(data.valor_plano, 'Valor do plano') + n +
            'VALOR DO DESCONTO: ? ' + n +
            'ENDEREÇO: ' + obterCampo(data.endereco, 'Endereço') + n +
            'PLANO CONTRATADO: ' + obterCampo(data.plano, 'Plano') + n + n +
            'SOLICITAÇÃO: ';
    }

    if (t.includes('cobranca') || t.includes('adimplencia')) {
        let nomeLimpo = obterCampo(data.nome_cliente, 'Nome');
        let cpfExtraido = '';

        // Se o nome terminar com um CPF (11 dígitos seguidos)
        const matchCpf = nomeLimpo.match(/\b\d{11}\b$/);
        if (matchCpf) {
            cpfExtraido = matchCpf[0];
            nomeLimpo = nomeLimpo.replace(/\b\d{11}\b$/, '').trim();
        } else {
            cpfExtraido = data.cpf_cliente ? String(data.cpf_cliente).replace(/\D/g, '') : '';
        }

        // Se a equipe lista existir, removemos a extensão ' · usuario' de cada um dos membros
        let equipeStr = '';
        if (data.equipe_lista && data.equipe_lista.length > 0) {
            const equipeNomes = data.equipe_lista.map(membro => {
                const parts = membro.split(/[·•]/);
                return parts[0].trim();
            });
            equipeStr = equipeNomes.join(n) + n;
        } else {
            equipeStr = 'ROMULO DA SILVA SOUSA' + n +
                        'WENDELL URQUIZA MEIRA' + n;
        }

        return '##########  SETOR  DE COBRANÇA / ADIMPLÊNCIA  ##########' + n + n +
            'NOME: ' + nomeLimpo + n +
            'CPF: ' + cpfExtraido + n +
            'CNPJ:' + (data.cnpj ? formatCPFCNPJ(data.cnpj) : '') + n +
            'CONTATO 1:' + (c1 ? String(c1).trim() : '') + n +
            'CONTATO 2:' + (c2 ? String(c2).trim() : '') + n +
            'EMAIL: ' + obterCampo(emailLimpo, 'Email') + n +
            'ENDEREÇO: ' + obterCampo(data.endereco, 'Endereço') + n + n +
            '* LISTA DE ACESSO.' + n + n +
            'QUANTIDADE DE ACESSO (GSM): ' + (data.quantidade_acesso ? String(data.quantidade_acesso).trim() : '') + n +
            'CONTRATO: ' + (data.contrato ? String(data.contrato).trim() : '') + n +
            'DATA DA ATIVAÇÃO DO PEDIDO: ' + (data.data_ativacao ? String(data.data_ativacao).trim() : '') + n +
            'ICCID: ' + (data.iccid ? String(data.iccid).trim() : '') + n +
            'PORTABILIDADE: ' + (data.portabilidade ? String(data.portabilidade).trim() : '') + n +
            'STATUS: ' + (data.status ? String(data.status).trim() : '') + n + n +
            'EQUIPE:' + n +
            equipeStr +
            'FILIAL: ' + (data.filial ? String(data.filial).trim() : 'AEX TELECOM - RECIFE') + n + n +
            'Cliente desconhece as cobranças e relata que nunca solicitou portabilidade ou serviços TIM.';
    }

    console.warn(`⚠️ Nenhuma máscara mapeada coincidiu com "${t}". Caindo no layout genérico.`);
    return 'MÁSCARA' + n +
        'Nome: ' + obterCampo(data.nome_cliente, 'Nome') + n +
        'Contato 1: ' + obterCampo(c1, 'Contato 1') + n +
        'Contato 2: ' + obterCampo(c2, 'Contato 2');
}