<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>SG-Agro - Relatórios Periódicos e Gráficos</title>
    
    <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.0/dist/css/bootstrap.min.css" rel="stylesheet">
    
    <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/file-saver@2.0.5/dist/FileSaver.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>

    <style>
        body { background-color: #f4f7f6; color: #333; }
        .navbar { background-color: #2c5e3b !important; }
        .card-header { background-color: #3a7d44; color: white; }
        .btn-success { background-color: #2c5e3b; border: none; }
        .btn-success:hover { background-color: #1e4228; }
        #loginArea { max-width: 400px; margin: 100px auto; }
        #painelPrincipal { display: none; }
        .chart-container { position: relative; height: 220px; width: 100%; }
    </style>
</head>
<body>

    <div id="loginArea" class="card shadow">
        <div class="card-header text-center">
            <h4 class="mb-0">🔐 Acesso ao SG-Agro</h4>
        </div>
        <div class="card-body">
            <p class="text-muted small text-center">Selecione o seu perfil profissional para entrar:</p>
            <div class="mb-3">
                <label class="form-label">Usuário / Nível de Acesso</label>
                <select id="selectPerfil" class="form-select">
                    <option value="Gestor">João Silva (Gestor)</option>
                    <option value="Coordenador">Maria Santos (Coordenador)</option>
                    <option value="Supervisor">Carlos Oliveira (Supervisor)</option>
                    <option value="Técnico">Pedro Souza (Técnico)</option>
                    <option value="Promotor">Ana Costa (Promotor)</option>
                </select>
            </div>
            <button onclick="fazerLogin()" class="btn btn-success w-100">Entrar no Sistema</button>
        </div>
    </div>

    <div id="painelPrincipal">
        <nav class="navbar navbar-dark mb-4">
            <div class="container-fluid d-flex justify-content-between">
                <span class="navbar-brand mb-0 h1">🌱 SG-Agro — Painel Analítico</span>
                <div class="text-white small">
                    Perfil: <strong id="usuarioLogado" class="badge bg-light text-dark mx-1"></strong>
                    <button onclick="fazerLogout()" class="btn btn-sm btn-danger ms-2 py-0">Sair</button>
                </div>
            </div>
        </nav>

        <div class="container-fluid px-4 mb-5">
            <div class="row">
                <div class="col-xl-4 col-lg-5 mb-4">
                    <div class="card shadow mb-4">
                        <div class="card-header"><h5 class="mb-0">Formulário de Cadastro</h5></div>
                        <div class="card-body">
                            <form id="agroForm">
                                <h6 class="text-success border-bottom pb-1">1. Dados Básicos & Localização</h6>
                                <div class="mb-2">
                                    <label class="form-label mb-0 small">Nome do Beneficiário</label>
                                    <input type="text" id="nome" class="form-control form-control-sm" required>
                                </div>
                                <div class="row mb-3">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Comunidade/Distrito</label>
                                        <input type="text" id="localizacao" class="form-control form-control-sm" required>
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Data do Cadastro</label>
                                        <input type="date" id="dataCadastro" class="form-control form-control-sm" required>
                                    </div>
                                </div>

                                <h6 class="text-success border-bottom pb-1">2. Recursos Recebidos</h6>
                                <div class="row mb-3">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Ferramentas</label>
                                        <input type="text" id="ferramentas" class="form-control form-control-sm" placeholder="Ex: Enxada">
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Insumos</label>
                                        <input type="text" id="insumos" class="form-control form-control-sm" placeholder="Ex: Sementes">
                                    </div>
                                </div>

                                <h6 class="text-success border-bottom pb-1">3. Levantamento Agropecuário</h6>
                                <div class="row mb-2">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Área de Produção (Ha)</label>
                                        <input type="number" id="area" step="0.1" class="form-control form-control-sm" required>
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Cultura Principal</label>
                                        <input type="text" id="cultura" class="form-control form-control-sm" required placeholder="Ex: Milho">
                                    </div>
                                </div>
                                <div class="row mb-3">
                                    <div class="col">
                                        <label class="form-label mb-0 small">Tipo de Animal</label>
                                        <input type="text" id="tipoAnimal" class="form-control form-control-sm" placeholder="Ex: Bovinos">
                                    </div>
                                    <div class="col">
                                        <label class="form-label mb-0 small">Quantidade</label>
                                        <input type="number" id="qtdAnimal" class="form-control form-control-sm" value="0">
                                    </div>
                                </div>

                                <button type="submit" class="btn btn-success w-100">➕ Adicionar Beneficiário</button>
                            </form>
                        </div>
                    </div>
                </div>

                <div class="col-xl-8 col-lg-7">
                    
                    <div class="card shadow mb-4">
                        <div class="card-header bg-secondary text-white d-flex justify-content-between align-items-center">
                            <h5 class="mb-0">📊 Filtros de Relatório Periódico</h5>
                            <span class="badge bg-light text-dark" id="totalFiltrados">Exibindo: 0</span>
                        </div>
                        <div class="card-body bg-light">
                            <div class="row align-items-end g-2">
                                <div class="col-md-5">
                                    <label class="form-label small mb-1 font-weight-bold">Período do Relatório</label>
                                    <select id="filtroPeriodo" class="form-select form-select-sm" onchange="filtrarDados()">
                                        <option value="todos">Ver Tudo (Histórico Completo)</option>
                                        <option value="diario">Diário (Cadastrados Hoje)</option>
                                        <option value="semanal">Semanal (Últimos 7 dias)</option>
                                        <option value="mensal">Mensal (Últimos 30 dias)</option>
                                        <option value="anual">Anual (Ano Corrente)</option>
                                    </select>
                                </div>
                                <div class="col-md-7 text-md-end">
                                    <div id="blocoExportacao" class="d-flex gap-2 justify-content-md-end flex-wrap">
                                        <button onclick="exportarExcel()" class="btn btn-success btn-sm">Excel</button>
                                        <button onclick="exportarWord()" class="btn btn-primary btn-sm">Word</button>
                                        <button onclick="exportarPPT()" class="btn btn-danger btn-sm">PowerPoint</button>
                                    </div>
                                </div>
                            </div>
                        </div>
                    </div>

                    <div class="row mb-4">
                        <div class="col-md-6 mb-3 mb-md-0">
                            <div class="card shadow h-100">
                                <div class="card-body text-center">
                                    <h6 class="card-title text-muted">Área de Cultivo por Produtor (Hectares)</h6>
                                    <div class="chart-container">
                                        <canvas id="graficoAreas"></canvas>
                                    </div>
                                </div>
                            </div>
                        </div>
                        <div class="col-md-6">
                            <div class="card shadow h-100">
                                <div class="card-body text-center">
                                    <h6 class="card-title text-muted">Distribuição de Culturas (%)</h6>
                                    <div class="chart-container">
                                        <canvas id="graficoCulturas"></canvas>
                                    </div>
                                </div>
                            </div>
                        </div>
                    </div>

                    <div class="card shadow">
                        <div class="card-body p-0">
                            <div class="table-responsive">
                                <table class="table table-striped table-hover align-middle small mb-0">
                                    <thead class="table-dark">
                                        <tr>
                                            <th>Nome / Registro</th>
                                            <th>Data</th>
                                            <th>Localização</th>
                                            <th>Área / Cultura</th>
                                            <th>Animais</th>
                                            <th id="thAcoes">Ações</th>
                                        </tr>
                                    </thead>
                                    <tbody id="tabelaBeneficiarios">
                                        </tbody>
                                </table>
                            </div>
                        </div>
                    </div>

                </div>
            </div>
        </div>
    </div>

    <script>
        let beneficiarios = [];
        let dadosFiltrados = [];
        let perfilAtual = "";
        
        // Instâncias Globais dos Gráficos para Atualização Dinâmica
        let chartAreas = null;
        let chartCulturas = null;

        // Define a data atual padrão no formulário ao carregar
        document.getElementById('dataCadastro').value = new Date().toISOString().split('T')[0];

        function fazerLogin() {
            perfilAtual = document.getElementById('selectPerfil').value;
            document.getElementById('usuarioLogado').innerText = perfilAtual;
            document.getElementById('loginArea').style.display = 'none';
            document.getElementById('painelPrincipal').style.display = 'block';

            configurarPermissoesInterface();
            filtrarDados();
        }

        function fazerLogout() {
            perfilAtual = "";
            document.getElementById('loginArea').style.display = 'block';
            document.getElementById('painelPrincipal').style.display = 'none';
        }

        function configurarPermissoesInterface() {
            const blocoExportacao = document.getElementById('blocoExportacao');
            const thAcoes = document.getElementById('thAcoes');

            if (perfilAtual === "Técnico" || perfilAtual === "Promotor") {
                blocoExportacao.style.setProperty('display', 'none', 'important');
            } else {
                blocoExportacao.style.setProperty('display', 'flex', 'important');
            }

            thAcoes.style.display = (perfilAtual === "Gestor" || perfilAtual === "Coordenador") ? '' : 'none';
        }

        // ADICIONAR REGISTRO
        document.getElementById('agroForm').addEventListener('submit', function(e) {
            e.preventDefault();
            
            const beneficiario = {
                id: Date.now(),
                nome: document.getElementById('nome').value,
                data: document.getElementById('dataCadastro').value, // Data customizável ou do dia
                localizacao: document.getElementById('localizacao').value,
                ferramentas: document.getElementById('ferramentas').value || 'Nenhuma',
                insumos: document.getElementById('insumos').value || 'Nenhum',
                area: parseFloat(document.getElementById('area').value),
                cultura: document.getElementById('cultura').value,
                tipoAnimal: document.getElementById('tipoAnimal').value || 'Nenhum',
                qtdAnimal: parseInt(document.getElementById('qtdAnimal').value) || 0,
                cadastradoPor: perfilAtual
            };

            beneficiarios.push(beneficiario);
            this.reset();
            document.getElementById('dataCadastro').value = new Date().toISOString().split('T')[0];
            
            filtrarDados();
            alert("Beneficiário cadastrado com sucesso!");
        });

        // FILTRAGEM PERIÓDICA DE DADOS
        function filtrarDados() {
            const filtro = document.getElementById('filtroPeriodo').value;
            const hoje = new Date();
            hoje.setHours(0,0,0,0);

            dadosFiltrados = beneficiarios.filter(b => {
                const dataB = new Date(b.data + 'T00:00:00');
                const diferencaTempo = hoje - dataB;
                const diferencaDias = Math.ceil(diferencaTempo / (1000 * 60 * 60 * 24));

                if (filtro === "diario") {
                    return dataB.toDateString() === new Date().toDateString();
                } else if (filtro === "semanal") {
                    return diferencaDias <= 7 && diferencaDias >= 0;
                } else if (filtro === "mensal") {
                    return diferencaDias <= 30 && diferencaDias >= 0;
                } else if (filtro === "anual") {
                    return dataB.getFullYear() === hoje.getFullYear();
                }
                return true; // "todos"
            });

            document.getElementById('totalFiltrados').innerText = `Exibindo: ${dadosFiltrados.length}`;
            atualizarTabela();
            renderizarGraficos();
        }

        function atualizarTabela() {
            const tbody = document.getElementById('tabelaBeneficiarios');
            tbody.innerHTML = '';
            const podeApagar = (perfilAtual === "Gestor" || perfilAtual === "Coordenador");

            dadosFiltrados.forEach(b => {
                const tr = document.createElement('tr');
                let dataFormatada = b.data.split('-').reverse().join('/');
                let tdAcao = podeApagar ? `<td><button class="btn btn-danger btn-sm py-0 px-2" onclick="removerBeneficiario(${b.id})">Deletar</button></td>` : '';
                
                tr.innerHTML = `
                    <td><strong>${b.nome}</strong><br><small class="text-muted">Por: ${b.cadastradoPor}</small></td>
                    <td>${dataFormatada}</td>
                    <td>${b.localizacao}</td>
                    <td>${b.area} Ha (${b.cultura})</td>
                    <td>${b.qtdAnimal} - ${b.tipoAnimal}</td>
                    ${tdAcao}
                `;
                tbody.appendChild(tr);
            });
        }

        function removerBeneficiario(id) {
            if (confirm("Tem certeza que deseja apagar este registro?")) {
                beneficiarios = beneficiarios.filter(b => b.id !== id);
                filtrarDados();
            }
        }

        // ================= ATUALIZAÇÃO DOS GRÁFICOS (CHART.JS) =================
        function renderizarGraficos() {
            const ctxAreas = document.getElementById('graficoAreas').getContext('2d');
            const ctxCulturas = document.getElementById('graficoCulturas').getContext('2d');

            // Destruir instâncias antigas para evitar sobreposição visual
            if (chartAreas) chartAreas.destroy();
            if (chartCulturas) chartCulturas.destroy();

            // Dados Gráfico 1: Área por Produtor
            const labelsProdutores = dadosFiltrados.map(b => b.nome);
            const valoresAreas = dadosFiltrados.map(b => b.area);

            chartAreas = new Chart(ctxAreas, {
                type: 'bar',
                data: {
                    labels: labelsProdutores.length ? labelsProdutores : ["Sem dados"],
                    datasets: [{
                        label: 'Hectares (Ha)',
                        data: valoresAreas.length ? valoresAreas : [0],
                        backgroundColor: '#3a7d44'
                    }]
                },
                options: { responsive: true, maintainAspectRatio: false }
            });

            // Dados Gráfico 2: Agrupamento por tipo de cultura
            const contagemCulturas = {};
            dadosFiltrados.forEach(b => {
                contagemCulturas[b.cultura] = (contagemCulturas[b.cultura] || 0) + 1;
            });

            chartCulturas = new Chart(ctxCulturas, {
                type: 'doughnut',
                data: {
                    labels: Object.keys(contagemCulturas).length ? Object.keys(contagemCulturas) : ["Sem dados"],
                    datasets: [{
                        data: Object.values(contagemCulturas).length ? Object.values(contagemCulturas) : [1],
                        backgroundColor: ['#2c5e3b', '#a3b899', '#4f772d', '#90a955', '#31572c']
                    }]
                },
                options: { responsive: true, maintainAspectRatio: false }
            });
        }

        // ================= EXPORTAÇÕES (LEVA EM CONTA APENAS O PERÍODO FILTRADO) =================
        function verificarPermissaoExportar() {
            return (perfilAtual === "Gestor" || perfilAtual === "Coordenador" || perfilAtual === "Supervisor");
        }

        function exportarExcel() {
            if(!verificarPermissaoExportar() || dadosFiltrados.length === 0) return alert("Ação não permitida ou sem dados.");
            
            const filtroNome = document.getElementById('filtroPeriodo').value.toUpperCase();
            const dados = dadosFiltrados.map(b => ({
                "Data Cadastro": b.data, "Nome": b.nome, "Localização": b.localizacao,
                "Área (Ha)": b.area, "Cultura": b.cultura, "Animais": b.qtdAnimal, "Tipo": b.tipoAnimal
            }));
            
            const ws = XLSX.utils.json_to_sheet(dados);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Relatório");
            XLSX.writeFile(wb, `Relatorio_${filtroNome}.xlsx`);
        }

        function exportarWord() {
            if(!verificarPermissaoExportar() || dadosFiltrados.length === 0) return alert("Ação não permitida.");
            
            const filtroNome = document.getElementById('filtroPeriodo').value.toUpperCase();
            const { Document, Packer, Paragraph, TextRun } = docx;

            const corpoDocumento = [
                new Paragraph({ children: [new TextRun({ text: `RELATÓRIO PERIÓDICO AGROPECUÁRIO (${filtroNome})`, bold: true, size: 24 })], spacing: { after: 200 } })
            ];

            dadosFiltrados.forEach(b => {
                corpoDocumento.push(new Paragraph({
                    children: [
                        new TextRun({ text: `• Beneficiário: ${b.nome} `, bold: true }),
                        new TextRun(`| Data: ${b.data} | Área: ${b.area} Ha | Cultura: ${b.cultura} | Animais: ${b.qtdAnimal} (${b.tipoAnimal})`)
                    ],
                    spacing: { after: 100 }
                }));
            });

            const doc = new Document({ sections: [{ children: corpoDocumento }] });
            Packer.toBlob(doc).then(blob => saveAs(blob, `Relatorio_${filtroNome}.docx`));
        }

        function exportarPPT() {
            if(!verificarPermissaoExportar() || dadosFiltrados.length === 0) return alert("Ação não permitida.");
            
            const filtroNome = document.getElementById('filtroPeriodo').value.toUpperCase();
            let pptx = new PptxGenJS();
            
            let slideCapa = pptx.addSlide();
            slideCapa.background = { fill: "2C5E3B" };
            slideCapa.addText(`Relatório Consolidado: ${filtroNome}`, { x: 0.5, y: 1.8, fontSize: 28, color: "FFFFFF", bold: true });
            slideCapa.addText(`Total de produtores avaliados no período: ${dadosFiltrados.length}`, { x: 0.5, y: 2.6, fontSize: 14, color: "E0E0E0" });

            dadosFiltrados.forEach(b => {
                let s = pptx.addSlide();
                s.addText(`Produtor: ${b.nome}`, { x: 0.5, y: 0.5, fontSize: 22, bold: true, color: "2C5E3B" });
                s.addText(`Ficha Técnica Cadastrada em: ${b.data}`, { x: 0.5, y: 1.0, fontSize: 12, color: "555555" });
                s.addText(`• Área de Atuação: ${b.area} Hectares\n• Cultura de Produção: ${b.cultura}\n• Efetivo Pecuário: ${b.qtdAnimal} unidades de ${b.tipoAnimal}\n• Insumos/Ferramentas: ${b.insumos} e ${b.ferramentas}`, { x: 0.5, y: 1.8, fontSize: 14, w: 8.5 });
            });

            pptx.writeFile({ fileName: `Apresentacao_${filtroNome}.pptx` });
        }
    </script>
</body>
</html>
