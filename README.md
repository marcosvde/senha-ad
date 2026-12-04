# Senha AD

Monitora o vencimento da senha de contas do Active Directory em estações **Full Entra ID** (fora do domínio) e permite trocá-la com a senha atual, via `runas /netonly`, sem privilégio administrativo.

- Painel de contas com validade colorida, cofre de senhas criptografado (DPAPI + senha mestra opcional), etiquetas, busca e miniatura.
- Avisos por marcos de dias, ícone único na bandeja, início junto com o Windows.
- Usa o RSAT quando existe (e oferece instalá-lo); sem ele, acesso nativo do .NET ao AD.
- **Atualização automática** pelas Releases deste repositório, sempre com as notas do que mudou.

## Instalar

1. Baixe o `.zip` da [última versão](../../releases/latest).
2. Extraia e dê duplo clique em **Instalar.cmd**.

A partir daí o Senha AD verifica sozinho, pelo ícone da bandeja, se há versão nova (a cada 15 min por padrão) e avisa com uma notificação do Windows; um clique mostra as novidades e as opções de atualizar. No painel, o ícone de seta para baixo permite procurar na hora, instalar ou aplicar um `.zip` manualmente.

## Publicar uma versão nova

1. Escreva as notas da versão em `$NotasVersao`, no `AD-SenhaMonitor.ps1` (são obrigatórias: os usuários as veem antes de atualizar).
2. Faça o commit.
3. Na aba **Actions** > **Publicar versão** > **Run workflow**, informe a versão (ex.: `3.14.0`). Também funciona enviando uma tag `v3.14.0`.

O workflow roda num Windows do GitHub e:

| Etapa | O que faz |
|---|---|
| Validar código | sintaxe dos scripts, UTF-8 com BOM, compilação do C#, ícones, notas da versão, ausência de dados internos |
| Gerar pacote | `Gerar-Pacote.ps1` com a versão e o canal embutido; cria o `.zip` (SHA-256 por arquivo) e o `ultima.json` |
| Testar atualização | simula uma máquina antiga: encontra a versão, baixa, confere SHA-256, recusa pacote adulterado |
| Criar release | publica `.zip` + `ultima.json` como *latest* |
| Testar o canal publicado | repete o teste baixando de `releases/latest/download/ultima.json`, como as máquinas fazem |

Canal usado pelas máquinas:

```
https://github.com/<conta>/senha-ad/releases/latest/download/ultima.json
```

## Segurança

- O pacote só é aceito se o SHA-256 do `.zip` e de cada arquivo conferir com o publicado e se for de versão mais nova que a instalada.
- Quem pode escrever neste repositório pode distribuir código para todas as máquinas: use 2FA e restrinja quem tem acesso de escrita.
- O código não contém domínio, conta ou senha: tudo é cadastrado pelo painel em cada máquina e fica no perfil do usuário.
