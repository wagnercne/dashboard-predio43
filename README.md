# 📊 Dashboard de Consumo Elétrico - Prédio 43

Sistema automatizado para gestão e análise de consumo elétrico em condomínio residencial, desenvolvido em Python com Excel como interface.

© 2025 WM Soluções em TI - Todos os direitos reservados

## 🏢 Sobre o Sistema

Este dashboard foi desenvolvido pela **WM Soluções em TI** para facilitar o controle de custos de energia elétrica em prédios residenciais, permitindo:

- ✅ Controle automatizado de 6 apartamentos + administração
- ✅ Cálculos automáticos de TUSD, TE e taxas adicionais
- ✅ Dashboard visual estilo Power BI
- ✅ KPIs em tempo real
- ✅ Análise comparativa entre apartamentos

## 🎯 Funcionalidades

### 📊 Dashboard Interativo (Principal)
- **KPIs Principais**: Total geral e maior consumidor
- **Tabela de Consumo**: Visualização por apartamento
- **Breakdown de Custos**: Análise detalhada dos componentes
- **Design Moderno**: Layout inspirado em Power BI
- **Atualização Automática**: Dados em tempo real

### 📋 Planilha Resumo (Controle)
- Valores fixos de tarifa elétrica (TUSD, TE)
- Taxas adicionais (bandeira, juros, multa, etc.)
- Controle automático do consumo total
- Cálculo automático da administração (7ª unidade)

### 🏠 Planilhas de Apartamentos (Apt1-Apt6)
- Entrada simples do consumo em kWh
- Cálculo automático do valor total
- Rateio proporcional dos custos fixos

### ℹ️ Sobre (Protegida)
- Informações da empresa WM Soluções em TI
- Contatos do desenvolvedor Wagner Bomfim
- Instruções detalhadas de uso
- **🔒 Proteção contra modificações** (Senha: WMSolucoes2025)

## 🛠️ Tecnologias Utilizadas

- **Python 3.x**
- **openpyxl** - Manipulação de arquivos Excel
- **Microsoft Excel** - Interface do usuário

## 🚀 Como Usar

1. **Instale Dependências**: 
   ```bash
   pip install -r requirements.txt
   ```

2. **Gere o Excel**:
   ```bash
   python generate_bill.py
   ```

3. **Configure os Valores Base**: 
   - Acesse a aba "📋 Resumo" 
   - Insira as tarifas TUSD, TE e taxas adicionais

4. **Insira Consumo**: 
   - Em cada aba "Apt1" a "Apt6"
   - Informe apenas o kWh consumido

5. **Visualize Resultados**: 
   - Acompanhe automaticamente no "📊 Dashboard"
   - Analise KPIs e comparações

## 💡 Sistema de Cálculo

### Divisão de Custos
- **6 Apartamentos + 1 Administração = 7 unidades**
- **Custos fixos divididos igualmente por 7**
- **Custos variáveis proporcionais ao consumo**

### Administração Automática
- **kWh Administração** = Total kWh - Soma kWh Apartamentos
- **Valor Administração** = (kWh Admin × Tarifas) + (Custos Fixos ÷ 7)

## 🎨 Design

- **Cores Corporativas**: 
  - Primária: #ED3C41 (Vermelho WM)
  - Secundária: #3E4095 (Azul WM)
- **Layout Responsivo**: Adaptado para diferentes visualizações
- **Visual Profissional**: Inspirado em dashboards de Power BI
- **Tipografia**: Calibri para máxima legibilidade

## 📁 Estrutura do Projeto

```
PREDIO 43/
├── generate_bill.py          # Script principal
├── requirements.txt          # Dependências
├── .gitignore               # Arquivos ignorados
├── README.md                # Documentação
└── consumo_predio43_final.xlsx  # Arquivo gerado
```

## 🔒 Segurança

- ✅ Aba "Sobre" protegida contra modificações
- ✅ Senha de proteção: `WMSolucoes2025`
- ✅ Fórmulas protegidas contra alteração acidental
- ✅ Informações da empresa seguras

## 📞 Suporte Técnico

**WM Soluções em TI**
- 👨‍💻 **Desenvolvedor**: Wagner Bomfim
- 📱 **WhatsApp**: (19) 98181-8832
- 📧 **Email**: wagner@wmsolucoesemti.com.br

## 📝 Versão & Status

- **Versão**: 1.0 Final
- **Data**: Outubro 2025
- **Status**: ✅ Projeto Concluído
- **Última Atualização**: Proteção da aba "Sobre" implementada

## 🎯 Próximas Funcionalidades (Opcionais)

- 📈 Gráficos de tendência histórica
- 🚨 Alertas visuais para consumo alto
- 📊 Dashboards individuais por apartamento
- 🔄 Integração com APIs de energia
- 💾 Exportação de relatórios PDF

---

**© 2025 WM Soluções em TI - Todos os direitos reservados**

*Sistema desenvolvido com foco em simplicidade, eficiência e design profissional para gestão de energia elétrica em condomínios.*
