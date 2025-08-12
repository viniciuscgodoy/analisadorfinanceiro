# 💰 Analisador Financeiro Online

Um analisador financeiro completo que funciona inteiramente no navegador, permitindo upload de planilhas e visualização gráfica de dados financeiros.

## 🚀 Funcionalidades

### ✅ Upload de Planilhas
- Suporte para arquivos `.xlsx` e `.csv`
- Drag & drop ou seleção manual de arquivos
- Processamento completo no navegador (sem backend)

### 📊 Visualizações Interativas
- **Distribuição de Gastos por Grupo**: Gráfico de rosca mostrando categorias de despesas
- **Evolução Mensal do Saldo**: Gráfico de linha com receitas, despesas e saldo acumulado (com datas corrigidas)
- **Gastos por Instituição Financeira**: Gráfico de barras mostrando gastos por banco/instituição

### 🔍 Filtros Avançados
- Filtro por período (mês atual, passado, últimos 3 meses, personalizado)
- Filtro por grupo/categoria
- Filtro por tipo de pagamento
- Filtro por instituição financeira

### 📈 Resumo Financeiro
- Total de receitas
- Total de despesas
- Saldo atual
- Projeção de saldo futuro (próximos 6 meses)

### 🔮 Lançamentos Futuros
- Geração automática de parcelas futuras
- Visualização de compromissos dos próximos 12 meses
- Cálculo de projeções baseado em parcelas pendentes

## 📋 Estrutura da Planilha

A planilha deve conter as seguintes colunas:

| Coluna | Descrição | Exemplo |
|--------|-----------|---------|
| **DATA** | Data da compra/lançamento | 2025-05-10 |
| **ITEM** | Débito ou Crédito | DÉBITO |
| **TIPO DE PAGAMENTO** | Método de pagamento | C. CRÉDITO |
| **GRUPO** | Categoria da despesa | FIXAS |
| **DESCRIÇÃO** | Descrição do lançamento | CELULAR |
| **PARCELAS** | Número de parcelas | 3 |
| **PREÇO TOTAL** | Valor total | 30.00 |
| **INSTITUIÇÃO** | Banco/instituição | Nubank |

### 🔄 Lógica de Parcelas

- Compras parceladas (`PARCELAS` > 1) geram lançamentos futuros automáticos
- Cada parcela é distribuída mensalmente a partir da data original
- O valor de cada parcela é calculado como `PREÇO TOTAL ÷ PARCELAS`

## 🛠️ Tecnologias Utilizadas

- **HTML5**: Estrutura semântica e responsiva
- **CSS3**: Design moderno com gradientes e animações
- **JavaScript ES6+**: Lógica de processamento e interatividade
- **Chart.js**: Biblioteca para gráficos interativos
- **SheetJS**: Processamento de arquivos Excel/CSV no navegador

## 🚀 Como Usar

### 1. Preparar a Planilha
- Organize seus dados financeiros seguindo a estrutura descrita acima
- Salve como `.xlsx` ou `.csv`

### 2. Fazer Upload
- Abra o analisador no navegador
- Arraste e solte sua planilha na área de upload ou clique para selecionar
- Aguarde o processamento automático

### 3. Analisar os Dados
- Visualize o resumo financeiro nos cards superiores
- Explore os gráficos interativos
- Use os filtros para análises específicas
- Consulte os lançamentos futuros na tabela

## 📦 Implantação no GitHub Pages

### Passo 1: Criar Repositório
```bash
# Criar novo repositório no GitHub
# Fazer upload dos arquivos: index.html, style.css, script.js, README.md
```

### Passo 2: Ativar GitHub Pages
1. Vá para Settings > Pages no seu repositório
2. Selecione "Deploy from a branch"
3. Escolha "main" branch e "/ (root)"
4. Clique em "Save"

### Passo 3: Acessar a Aplicação
- A aplicação estará disponível em: `https://seu-usuario.github.io/nome-do-repositorio`
- Aguarde alguns minutos para a primeira implantação

## 🔧 Desenvolvimento Local

### Servidor Local
```bash
# Navegar para o diretório do projeto
cd analisador-financeiro

# Iniciar servidor HTTP simples
python3 -m http.server 8000

# Acessar no navegador
# http://localhost:8000
```

### Estrutura de Arquivos
```
analisador-financeiro/
├── index.html          # Página principal
├── style.css           # Estilos e responsividade
├── script.js           # Lógica JavaScript
├── README.md           # Documentação
└── ORGFIN.xlsx         # Planilha de exemplo
```

## 🎨 Características do Design

- **Responsivo**: Funciona em desktop, tablet e mobile
- **Moderno**: Gradientes, sombras e animações suaves
- **Intuitivo**: Interface clara com ícones e cores significativas
- **Acessível**: Cores contrastantes e navegação por teclado

## 🔒 Privacidade e Segurança

- **Processamento Local**: Todos os dados são processados no navegador
- **Sem Backend**: Nenhum dado é enviado para servidores externos
- **Sem Armazenamento**: Os dados não são salvos permanentemente
- **GitHub Pages**: Hospedagem segura e confiável

## 🐛 Solução de Problemas

### Arquivo não carrega
- Verifique se o formato é `.xlsx` ou `.csv`
- Confirme se as colunas seguem a estrutura esperada
- Teste com a planilha de exemplo incluída

### Gráficos não aparecem
- Verifique se há dados válidos na planilha
- Confirme se as datas estão em formato reconhecível
- Teste com diferentes filtros

### Layout quebrado
- Atualize a página (F5)
- Teste em navegador diferente
- Verifique se JavaScript está habilitado

## 📞 Suporte

Para dúvidas ou problemas:
1. Consulte este README
2. Verifique a planilha de exemplo
3. Teste com dados simplificados
4. Abra uma issue no repositório GitHub

---

**Desenvolvido para GitHub Pages** - Analisador Financeiro Online © 2025



## 🔧 Correções Implementadas (Versão 3.0)

### ✅ Problemas Resolvidos

#### 1. **Correção Definitiva de Datas**
- **Problema**: Datas apareciam como "dez. de 1969" devido a problemas de parsing
- **Solução**: Implementada validação robusta que detecta automaticamente o formato das datas do Excel
- **Resultado**: Datas agora aparecem corretamente como "Mai/2025", "Jun/2025", etc.

#### 2. **Lançamentos Futuros Completamente Funcionais**
- **Problema**: Tabela aparecia em branco e datas incorretas
- **Solução**: Corrigida a lógica de geração de parcelas futuras com incremento mensal correto
- **Resultado**: Parcelas futuras são exibidas corretamente com datas precisas

#### 3. **Nova Aba de Compilado Mensal**
- **Problema**: Solicitação de agrupamento mensal dos lançamentos futuros
- **Solução**: Criada nova aba "Compilado Mensal" com resumo por mês
- **Resultado**: Visualização clara dos gastos futuros agrupados por mês com detalhes

#### 4. **Substituição do Gráfico de Tipo de Pagamento**
- **Problema**: Gráfico incluía salários (créditos) distorcendo a análise
- **Solução**: Substituído por "Gastos por Instituição Financeira" que mostra apenas débitos
- **Resultado**: Análise mais relevante focada em onde o dinheiro está sendo gasto

### 🆕 Novas Funcionalidades

#### **Sistema de Abas nos Lançamentos Futuros**
- **Lançamentos Individuais**: Lista detalhada de cada parcela futura
- **Compilado Mensal**: Resumo agrupado por mês com totais e detalhes

#### **Melhor Tratamento de Datas**
- Suporte automático para datas do Excel (formato datetime)
- Validação robusta para diferentes formatos de data
- Incremento mensal preciso para parcelas futuras

### 🧪 Testes Realizados

- ✅ Upload e processamento de planilhas com datas reais
- ✅ Geração de gráficos com datas corretas (Mai/2025, Jun/2025, Jul/2025)
- ✅ Lançamentos futuros exibindo parcelas com datas precisas
- ✅ Nova aba de compilado mensal funcionando perfeitamente
- ✅ Filtros funcionando adequadamente
- ✅ Cálculos de saldo e projeções corretos
- ✅ Responsividade em diferentes tamanhos de tela

---

