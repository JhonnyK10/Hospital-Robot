# RPA - Hospital Robot

Este robô automatiza o processo de download, processamento e envio de faturas por email.

## 📋 Funcionamento do Robô

### Fluxo Principal:

1. **Login no Outlook** - Acessa automaticamente o email corporativo
2. **Download de Anexos** - Busca emails não lidos com assunto específico e baixa planilhas de pendência
3. **Processamento de Dados** - Extrai dados da planilha e agrupa por hospital
4. **Geração de PDFs** - Cria faturas individuais em PDF para cada hospital
5. **Envio de Emails** - Envia cada PDF para os emails correspondentes do hospital
6. **Relatório Final** - Gera e envia relatório com status de todos os envios

## 🛠️ Pré-requisitos para Testar

### 1. Arquivos Necessários

Coloque estes arquivos na pasta `assets/`:

- `infos do robo.xlsx` - Configurações do robô
- `planilha de pendencia de faturamento.xlsx` - Dados a serem processados
- `Relação de e-mails TESTE.xlsx` - Lista de emails dos hospitais

### 2. Estrutura de Pastas

```
B102/
├── assets/
│   ├── infos do robo.xlsx
│   ├── planilha de pendencia de faturamento.xlsx
│   └── Relação de e-mails TESTE.xlsx
├── downloads/ (criada automaticamente)
├── faturas_pdf/ (criada automaticamente)
└── rpa.py
```

## ⚙️ Configuração

### 1. Arquivo `infos do robo.xlsx`

Preencha com estas informações:

| Coluna A                     | Coluna B                                |
| ---------------------------- | --------------------------------------- |
| assunto do email             | Assunto do email que contém a planilha |
| caminho para faturas         | Pasta onde salvar os PDFs               |
| email de relatorio           | Email para receber relatórios          |
| caminho dos emails hospitais | Caminho da planilha de emails           |
| email_user                   | Email para login no Outlook             |
| email_pass                   | Senha do email                          |

### 2. Arquivo `Relação de e-mails TESTE.xlsx`

Estruture com estas colunas:

| Hospital       | Email              | Cc 1                 | Cc 2            |
| -------------- | ------------------ | -------------------- | --------------- |
| Hospital Alpha | alpha@hospital.com | financeiro@alpha.com | admin@alpha.com |
| Hospital Beta  | beta@hospital.com  | cobranca@beta.com    |                 |

### 3. Arquivo `planilha de pendencia de faturamento.xlsx`

**📋 ESTRUTURA OBRIGATÓRIA:**

| Coluna A         | Coluna B                              | Coluna C              | Coluna D           | Coluna E           | Coluna F                |
| ---------------- | ------------------------------------- | --------------------- | ------------------ | ------------------ | ----------------------- |
| **Codigo** | **Nome do cliente faturamento** | **Plano saude** | **Cirurgia** | **Paciente** | **Valor liquido** |
| 1                | HOSPITAL NOME1                        | PLANO DE SAUDE 1      | 2025-03-10         | NOME 1             | R$ 8.800                |
| 2                | HOSPITAL NOME2                        | PLANO DE SAUDE 2      | 13/06/2025         | NOME 2             | R$ 800                  |

**📌 Observações Importantes:**

- **Coluna B (Nome do cliente faturamento)**: É a coluna mais importante - o robô agrupa os dados por este campo
- **Formato de datas**: Aceita tanto `2025-03-10` quanto `13/06/2025`
- **Valores monetários**: Formato `R$ 8.800` ou `R$ 1.200,50`
- **Cabeçalhos**: Devem ser exatamente como mostrado acima

## 📧 Processo de Envio da Planilha

### **⚠️ ETAPA CRÍTICA:**

Para o robô funcionar, você **DEVE enviar por email** a planilha `planilha de pendencia de faturamento.xlsx`:

1. **Destinatário**: O mesmo email configurado em `email_user` no `infos do robo.xlsx`
2. **Assunto**: **Exatamente igual** ao configurado em `assunto do email` no `infos do robo.xlsx`
3. **Anexo**: A planilha `planilha de pendencia de faturamento.xlsx` com os dados
4. **Status do Email**: Deve estar **NÃO LIDO** na caixa de entrada

### **Exemplo de Email:**

```
Para: robot.faturamento@empresa.com
Assunto: Pendência de Faturamento
Anexo: planilha de pendencia de faturamento.xlsx
Corpo: (pode estar vazio ou com qualquer texto)
```

## 🧪 Como Testar o Robô

### 1. Preparação do Ambiente

```bash
# Instale as dependências
pip install -r requirements.txt

# Verifique se todos os arquivos estão no lugar
python rpa.py
```

### 2. Teste Passo a Passo

**Passo 1 - Configuração:**

- Verifique se `infos do robo.xlsx` está preenchido corretamente
- Confirme que as pastas de destino existem
- Teste o login manual no Outlook Web

**Passo 2 - Envio da Planilha:**

- Envie um email para a conta do robô com:
  - **Assunto**: Exatamente igual ao configurado em "assunto do email"
  - **Anexo**: A planilha `planilha de pendencia de faturamento.xlsx`
  - **Status**: Não lido

**Passo 3 - Execução:**

```bash
python rpa.py
```

**Passo 4 - Monitoramento:**

- Observe os logs no console
- Verifique a pasta `downloads/` para o arquivo baixado
- Confira a pasta `faturas_pdf/` para os PDFs gerados
- Aguarde o email de relatório final

## 🔍 O que Observar Durante o Teste

### Comportamentos Esperados:

- ✅ Navegador abre automaticamente
- ✅ Login no Outlook realizado
- ✅ Email com anexo é encontrado e marcado como lido
- ✅ Planilha é baixada para `downloads/`
- ✅ PDFs são gerados em `faturas_pdf/` (um para cada hospital)
- ✅ Emails são enviados para os hospitais
- ✅ PDFs são excluídos após envio
- ✅ Relatório é enviado para o email configurado

### Possíveis Problemas:

- ❌ Credenciais incorretas no Excel de configuração
- ❌ Email não encontrado (verificar assunto exato)
- ❌ Planilha de emails com formato incorreto
- ❌ Planilha de pendência com estrutura incorreta
- ❌ Problemas de permissão nas pastas
- ❌ Timeout durante o processo

## 📊 Resultados do Teste

Após a execução, verifique:

1. **Console**: Logs detalhados de cada etapa
2. **Pasta faturas_pdf**: PDFs gerados para cada hospital
3. **Email de relatório**: Status de todos os envios
4. **Caixa de saída**: Emails enviados para os hospitais
5. **Email original**: Deve estar marcado como "LIDO"

## 🚨 Solução de Problemas Comuns

### Erro de Login:

- Verifique `email_user` e `email_pass` no Excel
- Teste o login manualmente no Outlook Web

### Email Não Encontrado:

- Confirme o assunto **EXATAMENTE IGUAL** no `infos do robo.xlsx`
- Verifique se o email está na caixa de entrada e **NÃO LIDO**
- Confirme que o anexo é uma planilha Excel

### Problemas com PDFs:

- Verifique permissões de escrita na pasta `faturas_pdf`
- Confirme que a planilha tem dados válidos na **coluna B**
- Valide a estrutura da planilha de pendência

### Erros de Envio de Email:

- Valide os emails na planilha `Relação de e-mails TESTE.xlsx`
- Verifique conexão com internet

## 📝 Notas Importantes

- O robô **marca emails como lidos** após processamento
- PDFs são **excluídos automaticamente** após envio
- Em caso de erro, o processo **continua** com os próximos hospitais
- Um **relatório detalhado** é sempre gerado ao final
- Pastas `downloads` e `faturas_pdf` são **limpas** no início de cada execução
- **A planilha DEVE ser enviada por email** - não funciona com arquivo local

---

**Pronto para testar!** Execute `python rpa.py` e monitore o processo pelo console.
