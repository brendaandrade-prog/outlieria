# Guia de migração do Outlieria para uma conta pessoal

**Projeto:** Outlieria  
**Objetivo:** transferir, no futuro, o código, a interface, o banco de dados, os arquivos originais, as integrações e a publicação para uma conta pessoal controlada pela proprietária do projeto.  
**Elaborado em:** 2026  
**Responsável pelo projeto:** Brenda Andrade

---

## 1. Resumo executivo

Sim, é possível migrar o Outlieria para uma conta pessoal. A migração não deve ser tratada como uma simples cópia da interface, porque o sistema é composto por quatro partes conectadas:

1. **Código e testes:** repositório GitHub `brendaandrade-prog/outlieria`.
2. **Aplicação publicada:** Streamlit Community Cloud ou outra hospedagem configurada para executar `streamlit_app.py`.
3. **Banco de dados:** Supabase/PostgreSQL, com metadados das análises, pontos e resultados.
4. **Arquivos binários:** Google Drive, usado para Excel original, SHP/ZIP, reanálises e arquivos consolidados.

Além disso, há cinco credenciais que conectam a aplicação aos serviços externos:

```text
SUPABASE_URL
SUPABASE_SERVICE_ROLE_KEY
GOOGLE_CLIENT_ID
GOOGLE_CLIENT_SECRET
GOOGLE_REFRESH_TOKEN
```

Essas credenciais nunca devem ser colocadas no GitHub, em planilhas ou neste documento. Elas devem ser recriadas ou cadastradas nas Secrets da nova aplicação.

A migração mais segura é feita em duas fases:

- **Fase A — preparação e cópia de segurança:** preservar tudo na conta atual e produzir inventário, exportações e cópias verificáveis.
- **Fase B — migração e validação:** transferir ou recriar serviços, apontar a aplicação para os novos serviços, testar e só depois encerrar a configuração antiga.

Não se deve apagar o projeto antigo antes de a nova instalação passar por todos os testes.

---

## 2. Arquitetura atual do Outlieria

### 2.1 Código e interface

O arquivo principal da aplicação é:

```text
streamlit_app.py
```

Os principais arquivos de suporte são:

```text
cloud_storage.py       # Integração Supabase + Google Drive
supabase_schema.sql    # Estrutura das tabelas do banco
GOOGLE_SUPABASE_SETUP.md
requirements.txt
README.md
tests/test_outlieria.py
```

A aplicação pode funcionar somente em sessão quando as Secrets externas não estão configuradas. Para persistência entre sessões e usuários, ela precisa do Supabase e do Google Drive configurados.

### 2.2 Supabase

O banco possui quatro tabelas principais:

- `analyses`: resumo de cada análise, cliente, fazenda, ano, raio, contagens, hash e pasta do Drive.
- `analysis_files`: vínculos entre uma análise e os arquivos armazenados no Drive.
- `analysis_points`: pontos geográficos, coordenadas, campo, profundidade e município/estado.
- `analysis_results`: valores dos elementos, estatísticas, LOF, regressão, classificação e status final.

As tabelas filhas usam `analysis_id` e possuem exclusão em cascata. A tabela `analysis_results` também referencia `analysis_points` por `point_id_ref`.

O schema oficial está em:

```text
supabase_schema.sql
```

### 2.3 Google Drive

A aplicação organiza os arquivos gerenciados desta forma:

```text
Outlieria/
├── 01_Fontes_Originais/
└── 02_Reanalises_Individuais/
```

Os tipos de arquivo registrados em `analysis_files` são:

- `excel_original`
- `shp`
- `reanálise_2026`
- `médias_consolidadas`

A tabela armazena o `drive_file_id` e o link de visualização. Esses IDs são importantes: se os arquivos forem copiados para outra conta, os IDs normalmente mudarão e os registros do banco precisarão ser atualizados.

### 2.4 Publicação

A aplicação é publicada a partir do repositório GitHub. A configuração atual usa `streamlit_app.py` como arquivo principal e as Secrets do Streamlit para as credenciais externas.

---

## 3. Decisão inicial: transferir serviços ou criar serviços novos

Antes de começar, escolher uma das estratégias abaixo.

### Estratégia recomendada: nova conta/projeto com migração controlada

Criar ou utilizar recursos sob controle da conta pessoal:

- repositório pessoal ou organização pessoal no GitHub;
- novo projeto Supabase, se o projeto atual não puder ser transferido;
- pasta ou conta Google Drive pessoal;
- nova aplicação Streamlit associada ao repositório pessoal;
- novo cliente OAuth do Google e novo refresh token.

**Vantagens:** propriedade clara, menor dependência da conta antiga e possibilidade de revisar as permissões.  
**Cuidados:** exige exportar/importar o banco e atualizar os IDs dos arquivos do Drive.

### Estratégia alternativa: transferência dos serviços existentes

Quando a plataforma permitir, transferir propriedade ou organização do:

- repositório GitHub;
- projeto Supabase;
- aplicação de hospedagem;
- pasta/arquivos do Google Drive.

**Vantagens:** pode preservar IDs, URLs, configurações e vínculos.  
**Cuidados:** a transferência pode manter credenciais, membros, faturamento ou permissões da conta antiga. Mesmo após uma transferência, recomenda-se rotacionar as chaves e gerar novo OAuth.

### Regra de segurança

Não encerrar, excluir ou revogar a conta antiga até que:

- todas as análises apareçam na nova aplicação;
- os arquivos possam ser baixados;
- os filtros de cliente e fazenda funcionem;
- o mapa e os gráficos sejam carregados;
- uma análise de teste seja processada e persistida;
- o reenvio da mesma fonte atualize o registro correto;
- a exclusão de uma análise de teste funcione corretamente.

---

## 4. Fase A — inventário antes da migração

Criar um inventário datado antes de alterar qualquer serviço.

### 4.1 Inventário do código

Registrar:

- URL do repositório atual;
- branch de produção, atualmente `main`;
- último commit publicado;
- arquivo principal, atualmente `streamlit_app.py`;
- versão do Python usada na hospedagem;
- conteúdo de `requirements.txt`;
- domínio ou URL da aplicação publicada;
- configuração de Secrets sem incluir os valores.

Comandos úteis:

```bash
git remote -v
git branch --show-current
git log -1 --oneline
python --version
```

Nunca executar comandos que imprimam os valores das Secrets em um relatório ou em um log compartilhado.

### 4.2 Inventário do Supabase

No projeto atual, registrar somente informações não secretas:

- nome e região do projeto;
- URL pública do projeto;
- quantidade de registros em cada tabela;
- quantidade de análises distintas;
- clientes e fazendas existentes;
- maior e menor `updated_at`;
- presença de análises antigas sem resultados detalhados;
- existência de políticas RLS e extensões.

Guardar também uma cópia do schema atual, usando o arquivo versionado:

```text
supabase_schema.sql
```

### 4.3 Inventário do Google Drive

Registrar:

- nome da pasta raiz `Outlieria`;
- IDs das pastas, se disponíveis;
- quantidade de arquivos em `01_Fontes_Originais`;
- quantidade de arquivos em `02_Reanalises_Individuais`;
- quantidade de arquivos por tipo;
- tamanho total aproximado;
- conta Google proprietária ou autorizada;
- quais arquivos são essenciais para reprocessamento.

O inventário deve permitir comparar a origem com o destino sem expor tokens ou segredos.

### 4.4 Criar uma tabela de controle da migração

Pode ser uma planilha local, fora do repositório, com as colunas:

```text
analysis_id_antigo
client_name
farm_name
analysis_year
source_hash
point_count
outlier_count
attention_count
arquivo_excel
arquivo_shp
arquivo_reanalise
id_drive_antigo
id_drive_novo
analysis_id_novo
status_migracao
observacoes
```

Não colocar essa planilha no GitHub se ela contiver links privados, IDs sensíveis ou dados de clientes.

---

## 5. Fase A — cópias de segurança

### 5.1 Código

No computador local, clonar ou atualizar o repositório:

```bash
git clone https://github.com/brendaandrade-prog/outlieria.git
cd outlieria
git checkout main
git pull origin main
```

Criar uma cópia adicional do diretório e, se possível, uma cópia do repositório em uma conta pessoal ou organização sob controle da Brenda.

### 5.2 Banco

A cópia de segurança deve incluir pelo menos as quatro tabelas:

```text
analyses
analysis_files
analysis_points
analysis_results
```

Há duas formas principais:

#### Opção A — backup nativo do Supabase

1. Abrir o painel do projeto atual.
2. Verificar se o plano possui backups disponíveis.
3. Criar ou baixar um backup antes da migração.
4. Registrar a data e o nome do backup.
5. Não excluir o projeto de origem.

#### Opção B — exportação lógica

Usar as ferramentas oficiais do Supabase/PostgreSQL para exportar schema e dados. O comando exato depende da disponibilidade da conexão direta e das credenciais do projeto.

A exportação deve conter:

- schema e extensões necessárias;
- dados das tabelas;
- UUIDs originais, se a estratégia for preservar os IDs;
- relacionamentos e referências;
- índices;
- políticas RLS, quando aplicável.

Não armazenar senha, string de conexão ou chave `service_role` no repositório. Guardar o dump em local privado e criptografado.

### 5.3 Google Drive

Baixar ou copiar para armazenamento privado:

- todos os Excel originais;
- todos os SHP/ZIP e arquivos associados (`.shp`, `.shx`, `.dbf`, `.prj`, quando separados);
- todas as reanálises;
- todos os arquivos consolidados que ainda sejam necessários.

Não confiar somente nos links do banco. Um link pode continuar existindo enquanto o arquivo não está mais acessível pela nova credencial.

Preservar os nomes originais e manter uma relação entre cada arquivo antigo e seu equivalente novo.

### 5.4 Secrets

Não exportar o valor das Secrets para um arquivo. Criar uma lista de nomes:

```text
SUPABASE_URL
SUPABASE_SERVICE_ROLE_KEY
GOOGLE_CLIENT_ID
GOOGLE_CLIENT_SECRET
GOOGLE_REFRESH_TOKEN
```

Os valores serão recriados ou copiados manualmente, de forma segura, somente no destino.

---

## 6. Fase B — preparar o destino

### 6.1 GitHub

Escolher uma das alternativas:

#### Transferir o repositório

1. Confirmar que a conta pessoal possui acesso administrativo.
2. Usar a função de transferência do GitHub, se disponível.
3. Confirmar que o repositório, issues, histórico e branch `main` continuam presentes.
4. Atualizar o remote local se a URL mudar.

#### Criar um novo repositório pessoal

1. Criar um novo repositório privado ou público conforme a necessidade.
2. Copiar o histórico Git, preferencialmente mantendo todos os commits:

```bash
git clone --mirror https://github.com/brendaandrade-prog/outlieria.git
cd outlieria.git
git push --mirror https://github.com/CONTA-PESSOAL/outlieria.git
```

3. Clonar o novo repositório para uma pasta de trabalho.
4. Confirmar que `main`, tags e histórico estão presentes.
5. Nunca incluir `.streamlit/secrets.toml`, tokens, dumps ou arquivos de clientes no repositório.

### 6.2 Novo Supabase, se necessário

1. Criar o projeto pessoal no Supabase.
2. Escolher uma região adequada e registrar a região.
3. Abrir o SQL Editor.
4. Executar o conteúdo de `supabase_schema.sql`.
5. Confirmar a criação das quatro tabelas.
6. Confirmar índices, chaves estrangeiras e RLS.
7. Importar os dados do backup respeitando a ordem:

```text
analyses
analysis_points
analysis_results
analysis_files
```

A ordem de `analysis_files` pode variar, mas os registros precisam apontar para análises que já existam. Se novos UUIDs forem gerados, montar um mapa entre `analysis_id` antigo e novo e atualizar todas as tabelas filhas.

Se for possível preservar os UUIDs de `analyses` e `analysis_points`, a migração dos relacionamentos será mais simples. Ainda assim, validar a importação por contagem e por amostragem.

### 6.3 Transferir o Supabase atual, se possível

Se houver uma função oficial para transferir o projeto:

1. Confirmar que a conta pessoal foi adicionada como membro.
2. Verificar quem será o proprietário e quem continuará com acesso.
3. Confirmar efeitos sobre cobrança, faturamento, membros, chaves e integrações.
4. Fazer backup antes da transferência.
5. Após a transferência, gerar novas chaves de API quando possível.
6. Atualizar a aplicação com a nova URL/chave.
7. Testar antes de remover o acesso antigo.

Mesmo numa transferência direta, não assumir que as credenciais antigas continuarão adequadas.

---

## 7. Fase B — migrar os arquivos do Google Drive

### 7.1 Cenário 1: manter a mesma conta Google

Se a conta Google atual continuará sob controle pessoal:

1. Garantir que a pasta `Outlieria` não será excluída.
2. Verificar se a nova aplicação terá autorização para acessar os arquivos.
3. Recriar o cliente OAuth se a propriedade do projeto Google Cloud também mudar.
4. Manter os mesmos `drive_file_id` sempre que possível.
5. Validar o download de um Excel e de um SHP pela nova aplicação.

### 7.2 Cenário 2: migrar para uma nova conta Google

1. Criar ou escolher a conta Google pessoal.
2. Criar uma pasta raiz pessoal chamada `Outlieria`.
3. Criar as subpastas:

```text
01_Fontes_Originais
02_Reanalises_Individuais
```

4. Copiar os arquivos preservando os nomes.
5. Criar uma tabela de correspondência `drive_file_id_antigo` → `drive_file_id_novo`.
6. Atualizar `analysis_files.drive_file_id` para cada registro.
7. Atualizar `analysis_files.drive_web_url`.
8. Atualizar `analyses.drive_folder_id` para o ID da nova pasta raiz, se a aplicação passar a usar a nova pasta.
9. Verificar que cada análise possui pelo menos o Excel original e o SHP/ZIP quando esses arquivos existiam na origem.

Não basta apenas compartilhar os arquivos com a nova conta: a aplicação usa os IDs registrados no banco e precisa de uma credencial com permissão real para baixar os arquivos.

### 7.3 OAuth do Google

Para a conta pessoal:

1. Criar ou selecionar um projeto no Google Cloud.
2. Ativar a Google Drive API.
3. Criar credenciais OAuth adequadas.
4. Gerar um novo refresh token usando o fluxo do projeto:

```bash
python gerar_token_google.py
```

5. Autorizar a conta Google pessoal.
6. Guardar o refresh token somente no gerenciador de Secrets.
7. Não colocar `client_secret.json` no GitHub.
8. Confirmar que o OAuth usa o escopo esperado pelo aplicativo:

```text
https://www.googleapis.com/auth/drive.file
```

Atenção: o escopo `drive.file` é voltado aos arquivos criados ou gerenciados pelo aplicativo. Se os arquivos foram criados manualmente por outra conta e não são acessíveis pelo novo token, será necessário transferi-los, recriá-los ou utilizar um fluxo de permissões compatível.

---

## 8. Fase B — configurar a nova aplicação

### 8.1 Streamlit Community Cloud

1. Entrar com a conta pessoal.
2. Criar uma nova aplicação ou atualizar a aplicação transferida.
3. Selecionar o repositório correto.
4. Selecionar a branch `main`.
5. Definir `streamlit_app.py` como arquivo principal.
6. Configurar o ambiente Python conforme `requirements.txt`.
7. Abrir **Settings → Secrets**.
8. Inserir as cinco Secrets da nova instalação:

```toml
SUPABASE_URL = "https://NOVO-PROJETO.supabase.co"
SUPABASE_SERVICE_ROLE_KEY = "nova-chave-service-role"
GOOGLE_CLIENT_ID = "novo-client-id.apps.googleusercontent.com"
GOOGLE_CLIENT_SECRET = "novo-client-secret"
GOOGLE_REFRESH_TOKEN = "novo-refresh-token"
```

9. Salvar e reiniciar a aplicação.
10. Confirmar nos logs apenas se a aplicação iniciou sem erro; nunca imprimir valores das Secrets.

### 8.2 Se a aplicação continuar no projeto antigo

Se a hospedagem não puder ser transferida imediatamente:

1. Manter o código no repositório pessoal.
2. Reconfigurar a aplicação antiga para apontar para o repositório novo, se a plataforma permitir.
3. Atualizar as Secrets na aplicação antiga.
4. Testar a nova versão.
5. Só depois criar uma nova aplicação, se necessário.

Registrar claramente qual URL é de produção para evitar que duas aplicações recebam dados diferentes.

---

## 9. Validação funcional obrigatória

A migração só deve ser considerada concluída após executar todos os testes abaixo.

### 9.1 Fontes

- Abrir a aba **Fontes**.
- Confirmar que as análises antigas aparecem.
- Confirmar nomes de produtor/cliente e fazenda.
- Confirmar nomes dos arquivos.
- Confirmar status de processamento.
- Confirmar data/ano exibido.
- Clicar em **Baixar planilha** em uma análise antiga.
- Confirmar que o arquivo baixado abre corretamente.
- Confirmar que o SHP/ZIP pode ser recuperado quando necessário.

### 9.2 Visão 2026

- Abrir a aba **Visão 2026**.
- Confirmar que clientes e fazendas aparecem nos filtros.
- Selecionar uma combinação conhecida.
- Confirmar que os resultados persistidos aparecem.
- Confirmar que o gráfico mostra os pontos e valores.
- Confirmar que o mapa satélite Esri carrega.
- Confirmar que limite SHP e pontos estão alinhados.
- Testar zoom, arraste e tooltips.
- Confirmar que o rodapé mostra `Brenda Andrade` e somente o ano.

### 9.3 Reprocessamento

Usar uma cópia de teste de um Excel e SHP já existentes:

1. Enviar os mesmos arquivos.
2. Clicar em **Pronto**.
3. Confirmar que o registro lógico existente foi atualizado, sem criar duplicata indevida.
4. Confirmar que os resultados e arquivos persistidos foram substituídos corretamente.
5. Confirmar que o `source_hash` corresponde aos arquivos enviados.

### 9.4 Exclusão

Executar primeiro com uma análise de teste:

1. Clicar em **Excluir arquivos**.
2. Confirmar que os arquivos do Drive de teste foram removidos ou marcados conforme o fluxo configurado.
3. Confirmar que o registro de `analyses` foi removido.
4. Confirmar que `analysis_files`, `analysis_points` e `analysis_results` foram removidos por cascata.
5. Não testar exclusão em uma análise de produção sem uma cópia de segurança.

### 9.5 Testes técnicos

No repositório migrado:

```bash
python -m py_compile streamlit_app.py cloud_storage.py tests/test_outlieria.py
python -m unittest discover -s tests -p 'test_*.py' -v
git diff --check
```

Também verificar que nenhuma credencial foi versionada:

```bash
git status --short
git grep -n -E 'service_role|refresh_token|client_secret|AIza|SUPABASE_SERVICE_ROLE_KEY' -- ':!GOOGLE_SUPABASE_SETUP.md'
```

O último comando deve ser interpretado com cuidado: nomes de variáveis são esperados; valores reais de credenciais não são permitidos.

---

## 10. Comparação de integridade entre origem e destino

Antes de desativar a origem, comparar:

- quantidade de registros em `analyses`;
- quantidade de registros em `analysis_files`;
- quantidade de registros em `analysis_points`;
- quantidade de registros em `analysis_results`;
- quantidade de clientes;
- quantidade de fazendas;
- soma de `point_count`;
- soma de `outlier_count`;
- soma de `attention_count`;
- lista de `source_hash`;
- existência dos arquivos Excel e SHP principais;
- amostra de valores de elementos e coordenadas.

Para cada análise selecionada, comparar pelo menos:

```text
client_name
farm_name
analysis_year
radius_m
source_hash
point_count
outlier_count
attention_count
arquivo_excel
arquivo_shp
```

Diferenças precisam ser explicadas. Uma diferença não deve ser ignorada apenas porque a interface abriu.

---

## 11. Plano de rollback

Manter a aplicação e os serviços antigos disponíveis durante o período de validação.

Se a nova instalação apresentar problemas:

1. interromper novos uploads na aplicação nova;
2. manter a aplicação antiga em funcionamento;
3. conferir qual banco recebeu os últimos dados;
4. corrigir as Secrets ou os vínculos do Drive;
5. restaurar o banco a partir do backup se houver alteração incorreta;
6. repetir a migração somente depois de identificar a causa;
7. não copiar dados de volta em massa sem preservar `source_hash` e relacionamentos.

A aplicação antiga deve ser tratada como fonte de referência até o aceite final da migração.

---

## 12. Pós-migração e encerramento da conta antiga

Somente após a validação completa:

1. alterar senhas e revogar tokens que não serão mais usados;
2. remover membros que não precisam mais de acesso;
3. rotacionar `SUPABASE_SERVICE_ROLE_KEY` se houver suspeita de exposição;
4. revogar o OAuth antigo do Google;
5. atualizar a documentação com as novas URLs e responsáveis;
6. manter o backup do banco e a cópia dos arquivos por um período definido;
7. registrar a data oficial de corte;
8. colocar a aplicação antiga em modo desativado antes de excluí-la;
9. excluir recursos antigos somente depois do prazo de retenção decidido pela proprietária.

Não revogar a credencial antiga antes de comprovar que a nova aplicação consegue recuperar os arquivos originais.

---

## 13. Checklist resumido de execução

### Preparação

- [ ] Definir a conta pessoal de destino.
- [ ] Confirmar acesso ao GitHub, Supabase, Google Cloud, Google Drive e Streamlit.
- [ ] Registrar a URL atual da aplicação.
- [ ] Registrar o último commit de produção.
- [ ] Fazer inventário das análises e arquivos.
- [ ] Criar backup do banco.
- [ ] Criar cópia privada dos arquivos do Drive.
- [ ] Confirmar que nenhum segredo está no repositório.

### Destino

- [ ] Transferir ou criar o repositório pessoal.
- [ ] Transferir ou criar o projeto Supabase.
- [ ] Executar `supabase_schema.sql` quando houver novo banco.
- [ ] Importar os dados e validar relacionamentos.
- [ ] Transferir/copiar os arquivos do Drive.
- [ ] Atualizar IDs de arquivos no banco quando necessário.
- [ ] Criar OAuth pessoal do Google.
- [ ] Gerar novo refresh token.
- [ ] Criar/configurar a aplicação Streamlit.
- [ ] Cadastrar as cinco Secrets.

### Aceite

- [ ] Fontes antigas carregam.
- [ ] Downloads funcionam.
- [ ] Filtros de cliente e fazenda funcionam.
- [ ] Gráficos e mapa funcionam.
- [ ] Reenvio atualiza sem duplicar.
- [ ] Exclusão funciona em análise de teste.
- [ ] Contagens, hashes e amostras conferem.
- [ ] Testes automatizados passam.
- [ ] Usuários sabem qual é a nova URL oficial.
- [ ] O projeto antigo foi mantido até o aceite final.

---

## 14. Decisão recomendada para o futuro

Quando a migração for realmente necessária, a abordagem mais segura será:

1. preservar o repositório Git completo;
2. manter o Supabase atual ativo durante toda a preparação;
3. exportar o banco e os arquivos antes de criar o destino;
4. criar um novo projeto pessoal somente se a transferência direta não for possível;
5. recriar as credenciais Google e Supabase;
6. atualizar os vínculos `analysis_files` quando os IDs do Drive mudarem;
7. executar a validação funcional completa;
8. fazer o corte somente após comparar contagens, hashes e amostras;
9. manter backup e rollback disponíveis.

A parte mais sensível da migração não é a interface: é preservar a relação entre cada análise, seus pontos, seus resultados e os arquivos originais no Google Drive. Essa relação deve ser conferida antes de considerar a transferência concluída.
