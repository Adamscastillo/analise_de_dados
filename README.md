# Data Processor – Consolidação de Planilhas Educacionais

Este projeto contém uma classe Python (`Processor`) responsável por ler, tratar, integrar e exportar dados provenientes de múltiplas planilhas Excel utilizadas em sistemas educacionais. O código organiza informações de alunos, responsáveis, funcionários, empresas, matrículas e financeiro, realizando cruzamentos completos e gerando arquivos consolidados prontos para análise.

---

## Funcionalidades Principais

### Processamento de Alunos e Responsáveis

* Integra dados de Alunos.xlsx, AlunosResponsaveis.xlsx e Responsaveis.xlsx.
* Identifica e classifica automaticamente pai e mãe.
* Relaciona situação do aluno, empresas vinculadas, e-mails, bairro, cidade e estado.
* Gera o arquivo final alunos_responsaveis.xlsx.

### Funcionários e Professores

* Consolida dados de Funcionarios, Usuarios e GruposUsuarios.
* Integra cargo, bairro, cidade e status.
* Exporta para professores_equipe.xlsx.

### Empresas, Clientes e Fornecedores

* Cruza empresas com tabela de relacionamentos.
* Classifica automaticamente cada empresa como Cliente, Fornecedor, Ambos ou Outro.
* Gera empresas_clientes_fornecedores.xlsx.

### Matrículas

* Relaciona alunos, turmas e cursos.
* Corrige datas e identifica vínculos ativos.
* Gera matriculas.xlsx.

### Financeiro

* Integra parcelas, contas a receber, contratos, turmas, cursos e alunos.
* Classifica forma de pagamento.
* Gera financeiro.xlsx.

---

## Como funciona

* Todas as planilhas são carregadas automaticamente a partir do diretório base informado.
* Cada módulo utiliza pandas para realizar merges, limpeza, normalização e enriquecimento dos dados.
* Ao final, cada etapa gera seu arquivo Excel consolidado correspondente.

---

## Execução Completa

```python
if __name__ == "__main__":
    base = r"caminho"
    moriah = Processor(base)
    moriah.executar_tudo()
```

---

## Dependências

* Python 3.x
* pandas
* openpyxl

