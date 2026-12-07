<#
.SYNOPSIS
    Painel, monitor e renovação de senha de contas Active Directory em estação Full Entra ID.

.DESCRIPTION
    - Painel inicial (Hub): cadastro de usuários/domínios, escolha de quais contas monitorar e tabela
      com a validade restante de cada senha (barra verde -> vermelha).
    - Cada conta monitorada roda em sua própria sessão "runas /netonly" (a estação não está no domínio).
    - Lê PasswordLastSet direto no AD (Get-ADUser); nenhum arquivo de controle manual.
    - Avisos em marcos de dias (padrão: 50, 40, 30, 20, 10 dias restantes) e diários nos últimos dias.
    - Ícones de atenção conforme a proximidade do vencimento (bandeja, pop-up e painel).
    - Troca com Set-ADAccountPassword -OldPassword/-NewPassword (SecureString), sem -Reset e sem admin.

.PARAMETER Modo
    Hub     : (padrão) painel de contas. É o que abre no duplo clique.
    Iniciar : abre o runas /netonly de cada conta marcada como "Monitorar" (atalho de inicialização).
    Monitor : avisos de UMA conta (-Conta), sem ícone próprio. Roda DENTRO da sessão runas /netonly.
    Bandeja : ícone único na bandeja, com o resumo de todas as contas (iniciado automaticamente).
    Trocar  : troca de senha da conta (-Conta), pelo monitor dela.
    Status  : status da conta (-Conta), pelo monitor dela.
    Config  : configuração das notificações (vale para todas as contas).
    Sair    : encerra o monitor da conta (-Conta) ou de todas.
    Instalar: instalador gráfico (Instalar.cmd). -Silencioso aplica direto (usado pelo botão Atualizar e pela
              atualização automática); -RetomarInicio sobe os monitores ao terminar (atualização no logon).
    Desinstalar: remove o programa (também pelo "Aplicativos instalados" do Windows).
#>
[CmdletBinding()]
param(
    [ValidateSet('Hub','Iniciar','Monitor','Bandeja','Trocar','Status','Config','Sair','Instalar','Desinstalar')]
    [string]$Modo = 'Hub',
    [string]$Conta = '',
    [ValidateSet('', 'Status', 'Trocar')]
    [string]$Acao = '',
    [switch]$Silencioso,
    [switch]$Reabrir,
    [switch]$RetomarInicio,  # usado pela atualização na inicialização: depois de instalar, sobe os monitores
    [switch]$PedirSenha      # Iniciar: ignora a senha guardada e pede na janela própria (senha recusada pelo AD)
)

$VersaoApp = '3.20.0'

# Notas de versão (mais recente primeiro). Toda versão nova acrescenta a sua entrada aqui;
# o painel mostra as novidades sozinho na primeira abertura depois de uma atualização.
$NotasVersao = [ordered]@{
    '3.20.0' = @(
        'Correção: o botão fechar (×) das telas de Configurações e de notificações era discreto demais; agora destaca em vermelho ao passar o mouse, igual ao fechar do painel principal, com área de clique maior.',
        'Correção: ícone e nome da barra lateral de Configurações ficavam colados; agora têm um espaçamento fixo entre si.',
        'Correção: margem apertada entre o texto de prévia e os botões em Notificações (e na janela de notificações aberta pela bandeja).',
        'Novo: a aba Etiquetas agora permite cadastrar uma etiqueta nova (nome + cor de uma paleta pronta ou uma cor personalizada) sem precisar aplicá-la a uma conta primeiro; a lista de etiquetas existentes mostra quantas contas usam cada uma e oferece "Remover" para as que ainda não têm nenhuma.'
    )
    '3.19.0' = @(
        'Melhoria: remap completo da tela de Configurações. As categorias que só mostravam um resumo e um botão "Abrir" (Notificações, Atualizações automáticas, Proteção do cofre, Colunas da tabela, RSAT) agora têm o conteúdo de verdade direto na aba, sem abrir nenhuma janela à parte — igual já acontecia em Sons, Etiquetas e Ferramentas.',
        'Correção: margens que cortavam o conteúdo quando a lista de uma categoria ficava alta o bastante para precisar rolar.',
        'Melhoria: "Colunas da tabela" virou uma lista de interruptores dentro da aba (era um menu de clique direito).',
        'Correção: botão fechar (X) agora cobre todas as categorias de Configurações, já que nenhuma delas abre mais uma janela separada sem ele.'
    )
    '3.18.0' = @(
        'Melhoria: o desfoque da senha escondida voltou a ser os pontinhos de antes (a versão anterior não agradou).',
        'Melhoria: a faixa de status do rodapé (com o resumo e um ponto colorido por conta) saiu — era informação demais para pouca utilidade. No lugar, uma barra de progresso grande, do tamanho da janela, mostra o andamento de cada ação em tempo real (com percentual escrito logo abaixo). Como o monitor roda num processo isolado por conta, sem um sinal exato de cada etapa concluída, o percentual é uma estimativa por tempo — como o indicador de várias transferências do Windows — não um acompanhamento exato do processo.',
        'Novo: as cores das etiquetas agora podem ser escolhidas (clique na cor, no menu da coluna Etiqueta ou em Configurações > Etiquetas).',
        'Melhoria: o menu de Configurações foi reescrito para ficar parecido com o do Teams — categorias numa barra lateral e o conteúdo ao lado, na mesma janela. "Sons" e "Etiquetas" ganharam conteúdo próprio ali mesmo; as demais categorias (Notificações, Atualizações, Proteção do cofre, Colunas, RSAT) continuam abrindo as telas já existentes, só que a partir dessa barra lateral.',
        'Novo: categoria "Sons" em Configurações (antes só existia escondida dentro de Notificações).',
        'Novo: categoria "Ferramentas" em Configurações, com as mesmas ações do menu ⋯ "Mais" (cofre, backup, filtro de etiqueta, pacote manual, novidades, diagnóstico). O menu ⋯ continua existindo do jeito que estava.',
        'Melhoria: o botão de excluir conta (que só aparecia ao passar o mouse na linha) agora desliza e aparece aos poucos, em vez de pipocar de uma hora para outra; os demais ícones de ação (play, pausa, renovar) também reagem ao mouse com uma transição suave em vez de uma troca instantânea.'
    )
    '3.17.0' = @(
        'Novo: kit de recuperação da senha mestra. Ao criar (ou trocar) a senha mestra, um código de recuperação é mostrado uma única vez — guarde-o. Esquecendo a senha, "Esqueci a senha mestra" (em Proteção do cofre) usa esse código para recuperar o acesso e definir uma senha nova, sem perder as senhas já guardadas. Importante: isso resolve esquecimento na mesma máquina; para trocar de computador, continue usando Exportar/Importar backup (as senhas também ficam protegidas pelo Windows da máquina atual).',
        'Correção: colocar o programa em modo miniatura não bloqueava o cofre como minimizar de verdade ou Win+L já faziam — agora bloqueia também.',
        'Melhoria: a senha escondida na lista agora aparece com um efeito de desfoque no lugar dos pontinhos.',
        'Melhoria: o botão de excluir conta ficava sempre visível na coluna Ações; agora só aparece ao passar o mouse na linha.',
        'Melhoria: os ícones de ação (play, pausa, sino, etc.) reagem ao passar o mouse; um som minimalista opcional pode acompanhar os cliques (desligado por padrão — ligue em Notificações).',
        'Melhoria: o botão "Etiquetas" saiu da barra de busca (não fazia mais sentido ali); o filtro por etiqueta continua no menu ⋯.',
        'Melhoria: o menu de Configurações (engrenagem) ganhou uma janela própria, com barra lateral de categorias em vez do menu em lista.',
        'Melhoria: faixa fixa no rodapé do painel mostra, em tempo real, um resumo e um ponto colorido por conta com a situação atual; fica parada quando nada muda.',
        'Novo: a lupa da busca agora guarda as últimas buscas e oferece filtros rápidos (com problema, em atenção, parados, sem etiqueta); também aceita "status:erro", "status:atencao", "status:ok", "status:parado" e "etiqueta:nome" digitados direto na busca.',
        'Melhoria: o pacote (.zip) baixado agora mostra só o "Instalar" na raiz, com o ícone do programa; os demais arquivos ficam numa subpasta.'
    )
    '3.16.0' = @(
        'Melhoria: na coluna Etiqueta, um clique mostra um menu para filtrar pela etiqueta da conta, trocar para outra já usada ou criar uma nova — sem precisar abrir a edição da conta.',
        'Correção: a janela de atualização disponível podia ficar com os botões sobrepostos ao texto de progresso/erro durante o download. Agora o rodapé se reorganiza sozinho conforme o texto acima dele muda de tamanho.',
        'Melhoria: a altura mínima do painel caiu de 580 para cerca de 300 — com poucas contas, dá para encolher a janela de verdade, sem sobrar espaço vazio preso por uma altura mínima alta.',
        'Correção: o status de validade podia ficar desatualizado por até um dia se a senha fosse trocada por outra pessoa/sistema fora do programa no meio desse intervalo. A consulta ao AD agora é configurada em minutos (padrão: 30, antes era 1 dia) e o monitor de fundo verifica a cada 5 min.',
        'Melhoria: os cartões da Central de notificações usam um único tom de fundo; lido/não lido se distinguem só pelo ponto colorido e pelo negrito — visual mais limpo, menos ruído.',
        'Correção: abrir a troca de senha podia travar a janela por alguns segundos (ou mais, em VPN lenta ou AD fora do ar) enquanto a política de senha do domínio era lida. Agora essa leitura roda em segundo plano, com um aro girando ao lado do texto, e a janela continua respondendo.',
        'Novo: no primeiro uso, o programa pede para escolher a proteção do cofre (senha mestra recomendada, ou só a proteção do Windows) em vez de nunca perguntar nada.',
        'Melhoria: a senha mestra passa a ficar "lembrada" entre uma abertura e outra do programa (até um número de horas configurável em Proteção do cofre, padrão 8h; 0 desliga isso), em vez de ser pedida sempre que o painel é aberto. Continua bloqueando na hora ao travar o Windows (Win+L) ou minimizar o programa.'
    )
    '3.15.0' = @(
        'Novo: "Conta Microsoft (Entra ID)" no menu ⋯. Mostra a conta Microsoft logada no Windows e como trocar a senha dela: se ela vem do AD e essa conta está no painel, a troca é feita por ela (Outlook e Teams acompanham em alguns minutos); senão, abre a página oficial da Microsoft para trocar ou redefinir a senha.',
        'Ao trocar a senha de uma conta do AD que também é a sua conta Microsoft, o aviso de sucesso lembra que a senha do Microsoft 365 muda junto.',
        'Novo tipo de conta: "Conta Microsoft (Entra ID, só nuvem)" no cadastro, ligado sozinho para domínios .onmicrosoft.com. Ela não usa o AD: o cadastro não pede nem confere a senha e não há monitor.',
        'Na linha da conta Microsoft, o escudo azul abre a ativação das funções do PIM no portal do Azure e o cadeado abre a troca de senha da Microsoft, sempre num navegador Edge separado só dessa conta (o login e o MFA ficam guardados nele, sem misturar com a conta principal). O botão direito tem "Abrir o navegador desta conta" e "Limpar o login guardado".'
    )
    '3.14.4' = @(
        'Correção: o monitor não iniciava ("O Windows recusou todas as formas de abrir a sessão de rede", erros 1348/1367) em estações com Credential Guard / Entra ID. Nessas máquinas o Windows só aceita a sessão só de rede com o usuário no formato usuario@dominio (UPN) e domínio nulo; essa forma agora é tentada primeiro e fica guardada para a conta.'
    )
    '3.14.3' = @(
        'Correção: o erro "A logon request contained an invalid logon type value" (1367) interrompia as tentativas na conta elcorp.group. Agora qualquer recusa passa para a próxima forma, e há duas formas novas: domínio nulo (exatamente como o runas /netonly /user:usuario faz) e domínio junto do usuário (dominio\usuario). A que funcionar fica guardada para a conta.',
        'Diagnóstico: o log registra cada forma tentada (usuário, domínio e código de erro), e a mensagem final lista todas as tentativas.'
    )
    '3.14.2' = @(
        'Correção: contas de alguns domínios (ex.: elcorp.group) não iniciavam o monitor, com o erro "The validation information class requested was invalid". Em estações Full Entra ID, quando o domínio da conta também é um domínio do tenant, o Windows mandava a credencial para o login de nuvem. Agora o programa tenta também a forma do runas /netonly sem domínio (e o nome curto do domínio), guarda a que funcionou e a usa direto nas próximas vezes.'
    )
    '3.14.1' = @(
        'Melhoria: topo do painel reorganizado como em outros aplicativos. A barra de título tem só o nome e, à direita, ícones discretos (sino, configurações e mais), separados dos botões da janela.',
        'Melhoria: "+ Nova conta" foi para o início da barra da lista, ao lado da busca (que ficou maior e mostra o que dá para buscar) e do filtro de etiquetas; o status das ações aparece no fim dessa barra.',
        'Melhoria: o ícone de atualização só aparece quando há versão nova ou baixada; nos outros casos, "Atualizações automáticas" fica na engrenagem.',
        'Melhoria: a engrenagem reúne tudo que se configura (avisos, atualizações, chave mestra do cofre, colunas, RSAT) e o ⋯ ficou com as ações ocasionais (cofre, backup, pacote .zip, novidades, diagnóstico). Os menus abrem alinhados à direita, embaixo do ícone.'
    )
    '3.14.0' = @(
        'Novo: o programa não abre mais o cmd/runas. A senha da conta é pedida numa janela própria, conferida no AD antes de iniciar, e o monitor sobe numa sessão só de rede (o mesmo que o runas /netonly faz), sem console.',
        'Novo: senhas guardadas no cofre são usadas para iniciar os monitores sozinhos, inclusive depois de cada atualização. Com chave mestra (Ferramentas > Proteção do cofre), ela é pedida uma única vez por sessão e desbloqueia todas as contas; no modo Windows, nem isso.',
        'Novo: se a senha guardada não for mais aceita pelo AD (trocada por outro meio), o programa avisa e pede a atual, sem insistir com a errada (evita bloquear a conta).',
        'Novo: faixa no rodapé do painel avisando, em tempo real, que há versão nova (o painel consulta o canal a cada 1 min), com o botão "Atualizar agora": baixa, confere e instala; o painel reabre com as novidades.',
        'Novo: sino de notificações no topo do painel, com contador. Reúne atualizações, erros, monitores parados ou pausados, contas adicionadas, alteradas e removidas, senhas trocadas, vencimentos próximos, bloqueios e falhas de rede. Clicar num item leva à conta ou à atualização.',
        'Melhoria: o ícone da bandeja verifica atualizações a cada 2 min por padrão (ajustável: 2 min, 15 min, 1 h, 6 h).'
    )
    '3.13.4' = @(
        'Melhoria: redimensionar o painel ficou suave. Durante o arraste, botões, busca, tabela e rodapé acompanham a borda pelo próprio Windows. A arrumação completa (textos e colunas) acontece quando o mouse para ou ao soltar a borda.',
        'Melhoria: a janela não recria mais o contorno arredondado a cada passo do mouse (era a maior causa dos engasgos). Os cantos ficam retos só enquanto a borda é arrastada.',
        'Melhoria: o painel pode ficar mais estreito: largura mínima de 540 para 440. As colunas fixas (Monitorar, Usuário, Validade e Ações) cabem nela, e a barra de validade encolhe o texto quando falta espaço.',
        'Melhoria: em janela estreita, o título encolhe com reticências em vez de passar por baixo dos botões; a coluna Senha não cria mais uma fonte nova a cada redesenho.'
    )
    '3.13.3' = @(
        'Novo: quando uma versão nova é publicada, aparece uma notificação do Windows "Senha AD X disponível" com o resumo da novidade. Um clique abre as notas completas e as opções de atualizar.',
        'Novo: se a versão não for instalada, a notificação lembra de novo a cada 24 h (versões puladas ou adiadas não incomodam). O menu do ícone da bandeja também mostra "Versão X disponível" em destaque.',
        'Melhoria: a verificação passou a ser a cada 15 min por padrão (antes 6 h), para o aviso chegar logo depois da publicação. A consulta é leve: só lê o arquivo ultima.json. Dá para mudar em Atualizações automáticas (15 min, 1 h, 6 h ou 24 h).'
    )
    '3.13.2' = @(
        'Correção: na janela de nova conta, as dicas dos campos, a opção "Começar a monitorar agora" e a descrição do topo apareciam empilhadas no canto superior esquerdo. Agora cada uma fica no seu lugar: a dica embaixo do campo e a opção de monitorar no fim do formulário.',
        'Correção: a prévia do runas não fica mais colada nos campos, e o título da seção não se sobrepõe mais à descrição.',
        'Correção: o mesmo ajuste vale para a dica do campo "Canal de atualização", em Atualizações automáticas.'
    )
    '3.13.1' = @(
        'Versão de teste do canal de atualização pelo GitHub: confirma que as máquinas na 3.13.0 encontram, baixam, conferem e instalam a versão nova sozinhas. Não há mudanças de funcionamento.'
    )
    '3.13.0' = @(
        'Novo: as versões passam a ser publicadas no GitHub (Releases). As máquinas usam o canal github.com/.../releases/latest/download/ultima.json já embutido na instalação.',
        'Novo: cada versão é gerada e testada automaticamente no GitHub Actions, num Windows de verdade: sintaxe dos scripts, compilação dos componentes visuais e teste completo da atualização (encontrar, baixar, conferir SHA-256, recusar pacote adulterado).',
        'Privacidade: o código não traz mais domínio nem conta padrão; a primeira conta é cadastrada pelo painel.',
        'Correção (achada pelo teste automático): a limpeza de downloads antigos podia apagar a atualização recém-baixada quando o Windows informa a pasta com nome curto (8.3).'
    )
    '3.12.0' = @(
        'Melhoria: a janela de nova conta cabe em qualquer tela. O cabeçalho e os botões Cancelar/Adicionar ficam sempre visíveis e só o meio rola quando falta altura.',
        'Melhoria: em telas estreitas os campos ficam em uma coluna e os botões dividem a largura; em telas baixas a descrição do topo é ocultada para sobrar espaço.',
        'Melhoria: ao salvar com erro, a janela rola até o campo com problema, e a mensagem de erro aparece no rodapé fixo.',
        'Novo: ícone de atualização (seta para baixo) no topo do painel, ao lado da engrenagem. Ele procura atualizações na hora, instala a versão já baixada (mostrando as novidades antes), aplica um pacote .zip manual e abre as configurações de atualização.',
        'Novo: um ponto no ícone avisa quando há novidade: azul = versão nova no canal; verde = versão baixada e pronta para instalar.'
    )
    '3.11.0' = @(
        'Novo: atualização automática. Cada máquina consulta um canal (pasta de rede, pasta do OneDrive/SharePoint sincronizada ou endereço https) onde o Gerar-Pacote.ps1 publica a versão nova.',
        'Novo: ao encontrar uma versão nova, o Senha AD mostra as notas do que mudou e deixa escolher: atualizar agora, na próxima inicialização do Windows, lembrar amanhã ou pular a versão.',
        'Novo: modo Automático, que baixa em segundo plano e instala na próxima inicialização, antes de os monitores subirem (sem pedir a senha do runas duas vezes). Também há o modo Desligado.',
        'Novo: ⋯ > Atualizações automáticas… para escolher o canal, o modo e a frequência (1, 6, 12 ou 24 h) e para verificar na hora. O ícone da bandeja ganhou o mesmo menu.',
        'Segurança: o pacote só é aceito se o SHA-256 do .zip e de cada arquivo conferir com o publicado, e se for de versão mais nova que a instalada. Um backup da versão anterior continua sendo guardado.',
        'Novo: depois de atualizar, a bandeja avisa e mostra as novidades com um clique.',
        'Correção: após uma atualização sem monitores ativos, o ícone da bandeja volta sozinho.'
    )
    '3.10.0' = @(
        'Novo: o painel verifica se o RSAT está instalado e, se não estiver, oferece instalá-lo na hora. O Windows pede permissão de administrador (UAC) e o andamento aparece numa janela com tempo decorrido. Dá para continuar em segundo plano, e o painel avisa ao terminar.',
        'Novo: em ⋯ aparece "Instalar o RSAT" quando ele falta, ou o modo de acesso ao AD em uso quando já está instalado. A pergunta automática pode ser desligada ("não perguntar de novo").',
        'Novo: "Nova conta" abre uma janela própria, com ícones em cada campo, exemplos dentro das caixas e validação enquanto você digita (espaços, domínio junto do login, conta repetida).',
        'Novo: digitar "usuario@dominio" ou "DOMINIO\usuario" no campo Usuário separa os dois sozinho.',
        'Novo: prévia de como a conexão será feita (runas /netonly /user:...), atalhos com as etiquetas existentes, olho para conferir a senha e opções avançadas (controlador e usuário do runas) recolhidas.',
        'Novo: opção "Começar a monitorar agora" já no cadastro.',
        'Melhoria: as janelas de abertura (cadastro inicial, novidades, RSAT) aparecem uma de cada vez, depois que o painel já está na tela.'
    )
    '3.9.1' = @(
        'Correção: erro "Cannot convert value 4294965974 to type System.Int32" ao fechar o painel quando a janela estava num monitor à esquerda ou acima do principal (coordenada negativa). A posição agora é gravada e lida sem estourar.',
        'Robustez: cada etapa do fechamento (posição, colunas, área de transferência, cofre) registra falhas no log em vez de interromper o programa.'
    )
    '3.9.0' = @(
        'Correção: os ícones de Ações (play, pause, renovar, remover), as etiquetas, a coluna Senha e a barra de Validade voltaram a aparecer. Os valores chegavam "embrulhados" pelo PowerShell e as células desenhavam vazio.',
        'Correção: as colunas agora são escolhidas pela largura real da tabela. Ações e Situação não ficam mais cortadas para fora da janela; quando falta espaço, somem primeiro Última troca, Vencimento, Domínio, Etiqueta, Situação e Senha.',
        'Correção: menus do botão direito, do filtro, das ferramentas e da bandeja agora são escuros, com texto legível e marcação de item ativo.',
        'Correção: removidos os restos de pintura (bolinhas e bordas "fantasmas") que ficavam ao redimensionar.',
        'Desempenho: a tabela só reescreve as linhas que mudaram (antes apagava e recriava tudo a cada 3 s); colunas só mudam de visibilidade quando necessário; o contorno arredondado da janela só é recalculado quando o tamanho muda; redimensionamento limitado a 30 quadros/s.',
        'Robustez: erros de formatação de célula são registrados no log em vez de abrir caixas de erro.',
        'Novo: notas de versão dentro do programa (menu ⋯ > Novidades), exibidas automaticamente após cada atualização.'
    )
    '3.8.0' = @(
        'Ícones de ação encaixados na grade, desenhados em vetor e centralizados; o de renovar a senha virou um cadeado com seta circular.',
        'Gerador de senha forte e checklist ao vivo da política na janela de troca.',
        'Vencimento oficial do AD (msDS-UserPasswordExpiryTimeComputed), com aviso quando diverge da regra de dias.',
        'Detecção de conta bloqueada e de tentativas com senha errada.',
        'Busca (Ctrl+F), ordenação por coluna e etiquetas coloridas com filtro.'
    )
    '3.7.0' = @(
        'Ícones minimalistas: engrenagem para notificações, play para verificar, pause para parar e X para remover, em cada conta.',
        'Edição direta: clique no usuário ou no domínio para alterá-los.'
    )
    '3.6.0' = @(
        'Backup criptografado do cofre (exportar e importar).',
        'Registros (logs) com rotação e exportação de diagnóstico sem segredos.',
        'Proteção do cofre por senha mestra ou pelo Windows.'
    )
    '3.5.0' = @(
        'Coluna Senha com olho para revelar/ocultar e botão de copiar; a área de transferência é limpa após 30 s.',
        'Proteção contra captura de tela enquanto uma senha está visível.',
        'Modo miniatura (botão ao lado do minimizar) e redimensionamento mais fluido.'
    )
    '3.4.0' = @(
        'Colunas ajustáveis (largura, ordem e visibilidade).',
        'Um único ícone na bandeja para todas as contas.'
    )
    '3.3.0' = @(
        'Modo híbrido: usa o RSAT quando existe e, sem ele, o acesso nativo do .NET ao AD.',
        'Janela redimensionável, com layout que se adapta a telas diferentes.'
    )
    '3.2.0' = @(
        'Instalador gráfico (Instalar.cmd) e botão de atualizar a partir de um pacote .zip, com conferência SHA-256 dos arquivos.'
    )
    '3.1.0' = @(
        'Painel de contas: cadastro de usuários e domínios, tabela com barra de validade colorida (verde = sadia, vermelho = urgente).',
        'Consulta ao AD configurada em dias; verificação da política de senha antes da troca.'
    )
    '3.0.0' = @(
        'Primeira versão: lê PasswordLastSet direto do AD via runas /netonly, avisos por marcos de dias, ícones por urgência, troca de senha com a senha atual e a nova, início junto com o Windows.'
    )
}

# =============================== CONFIGURAÇÃO ===============================
# Conta criada automaticamente na primeira execução (opcional). Vazio = a primeira conta é cadastrada pelo painel.
# Ex.: @{ Usuario = 'nome.sobrenome'; Dominio = 'empresa.local'; Controlador = ''; RunasUsuario = 'nome.sobrenome' }
$ContaInicial = @{ Usuario = ''; Dominio = ''; Controlador = ''; RunasUsuario = '' }
$UsarSaveCred = $false
# Canal de atualização usado quando o usuário não configurou outro (pasta de rede, OneDrive/SharePoint
# sincronizado ou https://...). O Gerar-Pacote.ps1 -Canal grava aqui. Vazio = sem atualização automática.
$CanalAtualizacaoPadrao = ''    # $true = runas /savecred (pede a senha só na 1ª vez, se o Windows aceitar)
# Os avisos (marcos, cores, frequência) são configurados na janela "Configurar notificações".
# Tudo fica em HKCU:\Software\SenhaAD.
# ============================================================================

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.Security

$ChaveReg         = 'HKCU:\Software\SenhaAD'
$NomeAtalhoInicio = 'Senha AD - Monitor.lnk'

#region ============================ Componentes visuais (C#) ============================
$CodigoCs = @'
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Reflection;

namespace SenhaAD
{
    public static class Kit
    {
        [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
        [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr h);

        public static void DpiAware() { try { SetProcessDPIAware(); } catch { } }

        public static GraphicsPath Round(RectangleF r, float rad)
        {
            GraphicsPath p = new GraphicsPath();
            if (rad <= 0) { p.AddRectangle(r); return p; }
            float d = rad * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        [DllImport("user32.dll")] static extern bool SetWindowDisplayAffinity(IntPtr h, uint a);

        // Tira a janela de prints/gravações (WDA_EXCLUDEFROMCAPTURE; em Windows antigos, WDA_MONITOR = janela preta).
        public static void ProtegerCaptura(IntPtr h, bool ligar)
        {
            try
            {
                if (!ligar) { SetWindowDisplayAffinity(h, 0); return; }
                if (!SetWindowDisplayAffinity(h, 0x11)) SetWindowDisplayAffinity(h, 1);
            }
            catch { }
        }

        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] static extern bool RedrawWindow(IntPtr h, IntPtr r, IntPtr rgn, uint flags);

        // Liga/desliga a pintura (WM_SETREDRAW). Ao religar, redesenha a janela inteira de uma vez.
        public static void Pintura(Control c, bool ligar)
        {
            if (c == null || !c.IsHandleCreated) return;
            SendMessage(c.Handle, 0x000B, (IntPtr)(ligar ? 1 : 0), IntPtr.Zero);
            if (ligar) RedrawWindow(c.Handle, IntPtr.Zero, IntPtr.Zero, 0x0001 | 0x0004 | 0x0080 | 0x0100 | 0x0400);
        }

        // Valores vindos do PowerShell chegam embrulhados em PSObject; devolve o objeto .NET real.
        public static object Base(object v)
        {
            if (v == null) return null;
            Type t = v.GetType();
            if (t.FullName == "System.Management.Automation.PSObject")
            {
                PropertyInfo p = t.GetProperty("BaseObject");
                if (p != null) { try { return p.GetValue(v, null); } catch { return null; } }
            }
            return v;
        }

        // Texto de exemplo (cinza) dentro da caixa vazia: EM_SETCUEBANNER
        public static void Dica(TextBox t, string texto)
        {
            if (t == null) return;
            try { SendMessageTexto(t.Handle, 0x1501, (IntPtr)1, texto ?? ""); } catch { }
        }
        [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "SendMessageW")] static extern IntPtr SendMessageTexto(IntPtr h, int m, IntPtr w, string l);

        // Ícones de linha (traço uniforme) para campos e cabeçalhos de janela
        public static Bitmap IconeCampo(string tipo, int s, Color c)
        {
            Bitmap bmp = new Bitmap(s, s);
            using (Graphics g = Graphics.FromImage(bmp))
            using (Pen p = new Pen(c, Math.Max(1.5f, s * 0.085f)))
            using (SolidBrush b = new SolidBrush(c))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                p.StartCap = LineCap.Round; p.EndCap = LineCap.Round; p.LineJoin = LineJoin.Round;
                float m = s * 0.12f, w = s - 2 * m;
                switch (tipo)
                {
                    case "usuario":
                    case "novaconta":
                    {
                        float k = (tipo == "novaconta") ? 0.86f : 1f;
                        float cx = m + w * 0.5f * k;
                        g.DrawEllipse(p, cx - w * 0.19f * k, m + w * 0.02f, w * 0.38f * k, w * 0.38f * k);
                        g.DrawArc(p, cx - w * 0.38f * k, m + w * 0.50f, w * 0.76f * k, w * 0.80f, 200, 140);
                        if (tipo == "novaconta")
                        {
                            float px = m + w * 0.82f, py = m + w * 0.70f, r = w * 0.16f;
                            g.DrawLine(p, px - r, py, px + r, py);
                            g.DrawLine(p, px, py - r, px, py + r);
                        }
                        break;
                    }
                    case "dominio":
                        g.DrawEllipse(p, m, m, w, w);
                        g.DrawEllipse(p, m + w * 0.28f, m, w * 0.44f, w);
                        g.DrawLine(p, m + w * 0.04f, m + w * 0.5f, m + w * 0.96f, m + w * 0.5f);
                        break;
                    case "senha":
                    {
                        float r = w * 0.36f;
                        g.DrawEllipse(p, m, m + w * 0.32f, r, r);
                        float y = m + w * 0.32f + r / 2;
                        g.DrawLine(p, m + r, y, m + w, y);
                        g.DrawLine(p, m + w * 0.80f, y, m + w * 0.80f, y + w * 0.18f);
                        g.DrawLine(p, m + w * 0.62f, y, m + w * 0.62f, y + w * 0.14f);
                        break;
                    }
                    case "etiqueta":
                    {
                        PointF[] t = {
                            new PointF(m, m + w * 0.10f), new PointF(m + w * 0.52f, m + w * 0.10f), new PointF(m + w, m + w * 0.55f),
                            new PointF(m + w * 0.55f, m + w), new PointF(m, m + w * 0.50f) };
                        g.DrawPolygon(p, t);
                        g.FillEllipse(b, m + w * 0.17f, m + w * 0.25f, w * 0.16f, w * 0.16f);
                        break;
                    }
                    case "servidor":
                        using (GraphicsPath a = Round(new RectangleF(m, m + w * 0.04f, w, w * 0.40f), w * 0.08f)) g.DrawPath(p, a);
                        using (GraphicsPath a = Round(new RectangleF(m, m + w * 0.56f, w, w * 0.40f), w * 0.08f)) g.DrawPath(p, a);
                        g.FillEllipse(b, m + w * 0.16f, m + w * 0.19f, w * 0.11f, w * 0.11f);
                        g.FillEllipse(b, m + w * 0.16f, m + w * 0.71f, w * 0.11f, w * 0.11f);
                        break;
                    case "terminal":
                        using (GraphicsPath a = Round(new RectangleF(m, m + w * 0.08f, w, w * 0.84f), w * 0.10f)) g.DrawPath(p, a);
                        g.DrawLines(p, new PointF[] { new PointF(m + w * 0.20f, m + w * 0.34f), new PointF(m + w * 0.38f, m + w * 0.50f), new PointF(m + w * 0.20f, m + w * 0.66f) });
                        g.DrawLine(p, m + w * 0.48f, m + w * 0.68f, m + w * 0.78f, m + w * 0.68f);
                        break;
                    case "olho":
                    case "olhofechado":
                    {
                        float cy = m + w / 2, h = w * 0.62f;
                        using (GraphicsPath gp = new GraphicsPath())
                        {
                            gp.AddBezier(m, cy, m + w * 0.25f, cy - h / 1.15f, m + w * 0.75f, cy - h / 1.15f, m + w, cy);
                            gp.AddBezier(m + w, cy, m + w * 0.75f, cy + h / 1.15f, m + w * 0.25f, cy + h / 1.15f, m, cy);
                            g.DrawPath(p, gp);
                        }
                        float r = w * 0.17f;
                        g.FillEllipse(b, m + w / 2 - r, cy - r, 2 * r, 2 * r);
                        if (tipo == "olhofechado") g.DrawLine(p, m + w * 0.08f, m + w * 0.88f, m + w * 0.92f, m + w * 0.12f);
                        break;
                    }
                    case "atualizar":
                    {
                        // seta para baixo entrando numa bandeja (baixar/instalar atualização)
                        float cx = m + w / 2;
                        g.DrawLine(p, cx, m + w * 0.02f, cx, m + w * 0.62f);
                        g.DrawLines(p, new PointF[] { new PointF(cx - w * 0.24f, m + w * 0.40f), new PointF(cx, m + w * 0.64f), new PointF(cx + w * 0.24f, m + w * 0.40f) });
                        g.DrawLines(p, new PointF[] { new PointF(m + w * 0.02f, m + w * 0.66f), new PointF(m + w * 0.02f, m + w * 0.96f), new PointF(m + w * 0.98f, m + w * 0.96f), new PointF(m + w * 0.98f, m + w * 0.66f) });
                        break;
                    }
                    case "engrenagem":
                    {
                        float cx = m + w / 2, cy = m + w / 2;
                        using (Pen dente = new Pen(c, Math.Max(2f, w * 0.15f)))
                        {
                            dente.StartCap = LineCap.Flat; dente.EndCap = LineCap.Flat;
                            for (int i = 0; i < 8; i++)
                            {
                                double a = i * Math.PI / 4;
                                g.DrawLine(dente, cx + (float)Math.Cos(a) * w * 0.30f, cy + (float)Math.Sin(a) * w * 0.30f,
                                                  cx + (float)Math.Cos(a) * w * 0.48f, cy + (float)Math.Sin(a) * w * 0.48f);
                            }
                        }
                        g.DrawEllipse(p, cx - w * 0.31f, cy - w * 0.31f, w * 0.62f, w * 0.62f);
                        g.DrawEllipse(p, cx - w * 0.12f, cy - w * 0.12f, w * 0.24f, w * 0.24f);
                        break;
                    }
                    case "mais":
                    {
                        float r = Math.Max(1.6f, w * 0.10f), cy = m + w / 2;
                        for (int i = 0; i < 3; i++) g.FillEllipse(b, m + w * (0.14f + i * 0.36f) - r, cy - r, 2 * r, 2 * r);
                        break;
                    }
                    case "sino":
                    {
                        float cx = m + w / 2;
                        using (GraphicsPath gp = new GraphicsPath())
                        {
                            gp.AddBezier(m + w * 0.16f, m + w * 0.74f, m + w * 0.24f, m + w * 0.60f, m + w * 0.22f, m + w * 0.12f, cx, m + w * 0.12f);
                            gp.AddBezier(cx, m + w * 0.12f, m + w * 0.78f, m + w * 0.12f, m + w * 0.76f, m + w * 0.60f, m + w * 0.84f, m + w * 0.74f);
                            gp.AddLine(m + w * 0.84f, m + w * 0.74f, m + w * 0.16f, m + w * 0.74f);
                            g.DrawPath(p, gp);
                        }
                        g.DrawLine(p, cx, m, cx, m + w * 0.10f);
                        g.DrawArc(p, cx - w * 0.12f, m + w * 0.76f, w * 0.24f, w * 0.20f, 0, 180);
                        break;
                    }
                    case "som":
                    {
                        // alto-falante com duas ondas de som (sons minimalistas da interface)
                        float cy = m + w / 2;
                        PointF[] cone = {
                            new PointF(m + w * 0.06f, m + w * 0.36f), new PointF(m + w * 0.30f, m + w * 0.36f),
                            new PointF(m + w * 0.52f, m + w * 0.14f), new PointF(m + w * 0.52f, m + w * 0.86f),
                            new PointF(m + w * 0.30f, m + w * 0.64f), new PointF(m + w * 0.06f, m + w * 0.64f) };
                        g.DrawPolygon(p, cone);
                        g.DrawArc(p, m + w * 0.60f, cy - w * 0.16f, w * 0.20f, w * 0.32f, -55, 110);
                        g.DrawArc(p, m + w * 0.60f, cy - w * 0.30f, w * 0.38f, w * 0.60f, -55, 110);
                        break;
                    }
                    case "monitor":
                        g.DrawArc(p, m, m, w, w, 140, 260);
                        g.DrawLines(p, new PointF[] { new PointF(m + w * 0.5f, m + w * 0.22f), new PointF(m + w * 0.5f, m + w * 0.52f), new PointF(m + w * 0.70f, m + w * 0.66f) });
                        break;
                    case "ferramenta":
                    {
                        // caixa de ferramentas simples (RSAT)
                        using (GraphicsPath a = Round(new RectangleF(m, m + w * 0.30f, w, w * 0.62f), w * 0.08f)) g.DrawPath(p, a);
                        g.DrawLines(p, new PointF[] { new PointF(m + w * 0.32f, m + w * 0.30f), new PointF(m + w * 0.32f, m + w * 0.10f), new PointF(m + w * 0.68f, m + w * 0.10f), new PointF(m + w * 0.68f, m + w * 0.30f) });
                        g.DrawLine(p, m, m + w * 0.56f, m + w, m + w * 0.56f);
                        break;
                    }
                    default:
                        g.DrawEllipse(p, m, m, w, w);
                        break;
                }
            }
            return bmp;
        }

        // Buffer duplo em controles que não o expõem (ex.: DataGridView) - tira a cintilação ao redimensionar.
        public static void DuploBuffer(Control c)
        {
            PropertyInfo p = typeof(Control).GetProperty("DoubleBuffered", BindingFlags.NonPublic | BindingFlags.Instance);
            if (p != null) p.SetValue(c, true, null);
        }

        public static Icon ToIcon(Bitmap b)
        {
            IntPtr h = b.GetHicon();
            Icon i = (Icon)Icon.FromHandle(h).Clone();
            DestroyIcon(h);
            return i;
        }

        // 0 = em dia, 1 = aviso, 2 = atenção, 3 = urgente, 4 = expirada, 5 = indisponível/pausado
        public static Color NivelCor(int n)
        {
            switch (n)
            {
                case 0: return Color.FromArgb(46, 160, 67);
                case 1: return Color.FromArgb(59, 130, 246);
                case 2: return Color.FromArgb(245, 165, 36);
                case 3: return Color.FromArgb(229, 72, 77);
                case 4: return Color.FromArgb(198, 40, 40);
                default: return Color.FromArgb(138, 138, 138);
            }
        }

        static void Glyph(Graphics g, string t, RectangleF r, Color c, float escala)
        {
            using (GraphicsPath gp = new GraphicsPath())
            using (FontFamily ff = new FontFamily("Segoe UI"))
            using (SolidBrush b = new SolidBrush(c))
            {
                gp.AddString(t, ff, (int)FontStyle.Bold, r.Height * escala, PointF.Empty, StringFormat.GenericTypographic);
                RectangleF bb = gp.GetBounds();
                using (Matrix m = new Matrix())
                {
                    m.Translate(r.X + (r.Width - bb.Width) / 2 - bb.X, r.Y + (r.Height - bb.Height) / 2 - bb.Y);
                    gp.Transform(m);
                }
                g.FillPath(b, gp);
            }
        }

        public static Bitmap Simbolo(int nivel, int s)
        {
            Bitmap bmp = new Bitmap(s, s);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                float m = s * 0.04f;
                RectangleF r = new RectangleF(m, m, s - 2 * m, s - 2 * m);
                Color c = NivelCor(nivel);
                using (SolidBrush br = new SolidBrush(c))
                {
                    switch (nivel)
                    {
                        case 0:
                            g.FillEllipse(br, r);
                            using (Pen p = new Pen(Color.White, s * 0.11f))
                            {
                                p.StartCap = LineCap.Round; p.EndCap = LineCap.Round; p.LineJoin = LineJoin.Round;
                                g.DrawLines(p, new PointF[] {
                                    new PointF(s * 0.29f, s * 0.52f), new PointF(s * 0.44f, s * 0.67f), new PointF(s * 0.72f, s * 0.37f) });
                            }
                            break;
                        case 1:
                            g.FillEllipse(br, r);
                            Glyph(g, "i", r, Color.White, 0.62f);
                            break;
                        case 2:
                            PointF[] tri = { new PointF(s / 2f, s * 0.10f), new PointF(s * 0.93f, s * 0.86f), new PointF(s * 0.07f, s * 0.86f) };
                            g.FillPolygon(br, tri);
                            using (Pen p = new Pen(c, s * 0.10f)) { p.LineJoin = LineJoin.Round; g.DrawPolygon(p, tri); }
                            Glyph(g, "!", new RectangleF(0, s * 0.30f, s, s * 0.56f), Color.FromArgb(30, 30, 30), 0.95f);
                            break;
                        case 3:
                            g.FillEllipse(br, r);
                            Glyph(g, "!", r, Color.White, 0.66f);
                            break;
                        case 4:
                            PointF[] oct = new PointF[8];
                            for (int i = 0; i < 8; i++)
                            {
                                double a = Math.PI / 8 + i * Math.PI / 4;
                                oct[i] = new PointF(s / 2f + (float)Math.Cos(a) * r.Width / 2f, s / 2f + (float)Math.Sin(a) * r.Height / 2f);
                            }
                            g.FillPolygon(br, oct);
                            using (Pen p = new Pen(Color.White, s * 0.11f))
                            {
                                p.StartCap = LineCap.Round; p.EndCap = LineCap.Round;
                                g.DrawLine(p, s * 0.34f, s * 0.34f, s * 0.66f, s * 0.66f);
                                g.DrawLine(p, s * 0.66f, s * 0.34f, s * 0.34f, s * 0.66f);
                            }
                            break;
                        default:
                            g.FillEllipse(br, r);
                            Glyph(g, "?", r, Color.White, 0.62f);
                            break;
                    }
                }
            }
            return bmp;
        }
    }

    public class DarkForm : Form
    {
        public int Radius = 14;
        public Color Borda = Color.FromArgb(68, 68, 68);
        public bool Redimensionavel = false;   // bordas/cantos arrastáveis + maximizar
        public bool Composto = false;          // WS_EX_COMPOSITED: redimensionamento sem cintilação
        public int Grip = 8;                   // largura da borda de redimensionamento
        public int AlturaTitulo = 0;           // faixa superior que age como barra de título nativa

        [DllImport("user32.dll")] static extern bool ReleaseCapture();
        [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, int w, int l);

        public DarkForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            BackColor = Color.FromArgb(43, 43, 43);
            ForeColor = Color.White;
            DoubleBuffered = true;
            StartPosition = FormStartPosition.Manual;
            Font = new Font("Segoe UI", 9.75f);
            KeyPreview = true;
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.Style |= 0x00020000;                         // WS_MINIMIZEBOX (minimizar pela barra de tarefas)
                if (Redimensionavel) cp.Style |= 0x00010000;    // WS_MAXIMIZEBOX (duplo clique / Win+Seta)
                if (Composto) cp.ExStyle |= 0x02000000;         // WS_EX_COMPOSITED
                return cp;
            }
        }

        public bool Maximizada { get { return WindowState == FormWindowState.Maximized; } }
        // Durante o arraste da borda a janela fica sem cantos arredondados: recriar a região a cada
        // passo do mouse custava um redesenho completo e era a maior fonte de "engasgos". Volta ao soltar.
        bool emArraste, redimensionando; Size tamInicio;
        public bool Redimensionando { get { return redimensionando; } }
        int RaioAtual { get { return (Maximizada || redimensionando) ? 0 : Radius; } }

        protected override void OnResizeBegin(EventArgs e) { emArraste = true; tamInicio = Size; base.OnResizeBegin(e); }
        protected override void OnResizeEnd(EventArgs e)
        {
            emArraste = false;
            if (redimensionando) { redimensionando = false; ultimaRegiao = Size.Empty; OnResize(EventArgs.Empty); }
            base.OnResizeEnd(e);
        }

        // Maximizar sem cobrir a barra de tarefas, no monitor em que a janela está.
        public void AtualizarLimites()
        {
            if (!IsHandleCreated) return;
            Screen s = Screen.FromHandle(Handle);
            Rectangle wa = s.WorkingArea, b = s.Bounds;
            MaximizedBounds = new Rectangle(wa.X - b.X, wa.Y - b.Y, wa.Width, wa.Height);
        }

        public void AlternarMaximizar()
        {
            if (Maximizada) WindowState = FormWindowState.Normal;
            else { AtualizarLimites(); WindowState = FormWindowState.Maximized; }
        }

        protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); AtualizarLimites(); }
        protected override void OnLocationChanged(EventArgs e) { base.OnLocationChanged(e); if (Redimensionavel) AtualizarLimites(); }

        Size ultimaRegiao = Size.Empty; int ultimoRaio = -1;

        protected override void OnResize(EventArgs e)
        {
            if (emArraste && !redimensionando && Size != tamInicio) redimensionando = true;   // arrastar só para mover não conta
            base.OnResize(e);
            // 3.9: só recria a região arredondada quando o tamanho/raio realmente muda (antes: a cada evento de arraste)
            if (Size == ultimaRegiao && RaioAtual == ultimoRaio) return;
            ultimaRegiao = Size; ultimoRaio = RaioAtual;
            Region antiga = Region;
            if (RaioAtual <= 0) Region = null;
            else using (GraphicsPath p = Kit.Round(new RectangleF(0, 0, Width, Height), RaioAtual)) { Region = new Region(p); }
            if (antiga != null) antiga.Dispose();
            Invalidate(false);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (Pen pen = new Pen(Borda))
            {
                if (RaioAtual <= 0) { e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1); return; }
                using (GraphicsPath p = Kit.Round(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), RaioAtual)) { e.Graphics.DrawPath(pen, p); }
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x84)   // WM_NCHITTEST
            {
                base.WndProc(ref m);
                if (m.Result.ToInt64() == 1)   // HTCLIENT
                {
                    long lp = m.LParam.ToInt64();
                    Point p = PointToClient(new Point((short)(lp & 0xFFFF), (short)((lp >> 16) & 0xFFFF)));
                    if (Redimensionavel && !Maximizada)
                    {
                        int g = Grip;
                        bool l = p.X < g, r = p.X >= ClientSize.Width - g, t = p.Y < g, b = p.Y >= ClientSize.Height - g;
                        int ht = 0;
                        if (t && l) ht = 13; else if (t && r) ht = 14; else if (b && l) ht = 16; else if (b && r) ht = 17;
                        else if (l) ht = 10; else if (r) ht = 11; else if (t) ht = 12; else if (b) ht = 15;
                        if (ht != 0) { m.Result = (IntPtr)ht; return; }
                    }
                    if (AlturaTitulo > 0 && p.Y < AlturaTitulo) m.Result = (IntPtr)2;   // HTCAPTION: arrastar, duplo clique, Aero Snap
                }
                return;
            }
            base.WndProc(ref m);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left && !Maximizada) { ReleaseCapture(); SendMessage(Handle, 0xA1, 2, 0); }
        }
    }

    // Rótulo "transparente" ao mouse: clicar/arrastar nele age sobre a janela (barra de título).
    public class RotuloPassante : Label
    {
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x84) { m.Result = (IntPtr)(-1); return; }   // HTTRANSPARENT
            base.WndProc(ref m);
        }
    }

    public class IconePassante : PictureBox
    {
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x84) { m.Result = (IntPtr)(-1); return; }
            base.WndProc(ref m);
        }
    }

    public class RoundButton : Button
    {
        public Color Fill = Color.FromArgb(74, 74, 74);
        public Color FillHover = Color.FromArgb(92, 92, 92);
        public Color TextColor = Color.White;
        public int Radius = 8;
        protected bool Hover;   // 3.17.0: protegido para a IconButton dar um leve "pop" no ícone ao passar o mouse

        public RoundButton()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
            Font = new Font("Segoe UI", 9.75f, FontStyle.Bold);
        }

        public void Primario()
        {
            Fill = Color.FromArgb(240, 240, 240);
            FillHover = Color.White;
            TextColor = Color.FromArgb(26, 26, 26);
            Invalidate();
        }

        protected override bool ShowFocusCues { get { return false; } }
        protected override void OnMouseEnter(EventArgs e) { Hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { Hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            Color f = Enabled ? (Hover ? FillHover : Fill) : Color.FromArgb(60, 60, 60);
            using (GraphicsPath p = Kit.Round(new RectangleF(0, 0, Width - 1, Height - 1), Radius))
            using (SolidBrush b = new SolidBrush(f)) { g.FillPath(b, p); }
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, Enabled ? TextColor : Color.Gray, f,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }
    }

    // Inicia um processo com credenciais SÓ DE REDE (o mesmo que "runas /netonly"), sem console e sem admin.
    // A senha vai direto da janela do programa para o Windows (SecureString -> memória não gerenciada, zerada em seguida).
    public static class NetOnly
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        struct STARTUPINFO
        {
            public int cb; public string lpReserved; public string lpDesktop; public string lpTitle;
            public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
            public short wShowWindow, cbReserved2; public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
        }
        [StructLayout(LayoutKind.Sequential)]
        struct PROCESS_INFORMATION { public IntPtr hProcess, hThread; public int dwProcessId, dwThreadId; }

        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern bool CreateProcessWithLogonW(string usuario, string dominio, IntPtr senha, int logonFlags,
            string aplicativo, System.Text.StringBuilder linha, int criacao, IntPtr ambiente, string pasta,
            ref STARTUPINFO si, out PROCESS_INFORMATION pi);
        [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr h);

        public static int Iniciar(string usuario, string dominio, System.Security.SecureString senha, string aplicativo, string linhaComando, string pasta)
        {
            STARTUPINFO si = new STARTUPINFO();
            si.cb = Marshal.SizeOf(typeof(STARTUPINFO));
            si.dwFlags = 0x1;          // STARTF_USESHOWWINDOW
            si.wShowWindow = 0;        // SW_HIDE
            PROCESS_INFORMATION pi;
            IntPtr p = IntPtr.Zero;
            try
            {
                p = Marshal.SecureStringToGlobalAllocUnicode(senha);
                // LOGON_NETCREDENTIALS_ONLY = 2; CREATE_NEW_CONSOLE (0x10, mas oculto por SW_HIDE) | CREATE_UNICODE_ENVIRONMENT (0x400)
                bool ok = CreateProcessWithLogonW(usuario, dominio, p, 2, aplicativo, new System.Text.StringBuilder(linhaComando),
                    0x10 | 0x400, IntPtr.Zero, pasta, ref si, out pi);
                if (!ok) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                CloseHandle(pi.hThread); CloseHandle(pi.hProcess);
                return pi.dwProcessId;
            }
            finally { if (p != IntPtr.Zero) Marshal.ZeroFreeGlobalAllocUnicode(p); }
        }
    }

    // Botão do cabeçalho com ícone vetorial e um ponto de aviso (badge) no canto
    public class IconButton : RoundButton
    {
        public string Icone = "";
        public Color CorIcone = Color.FromArgb(225, 225, 225);
        public Color CorBadge = Color.Empty;     // vazio = sem aviso
        public string BadgeTexto = "";           // ex.: "3" (contador do sino)
        Bitmap cache; int cacheTam = -1; Color cacheCor;

        protected override void OnPaint(PaintEventArgs e)
        {
            string t = Text; Text = "";
            base.OnPaint(e);
            Text = t;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int s = (int)(Math.Min(Width, Height) * 0.52f);
            if (cache == null || cacheTam != s || cacheCor != CorIcone)
            {
                if (cache != null) cache.Dispose();
                cache = Kit.IconeCampo(Icone, s, CorIcone); cacheTam = s; cacheCor = CorIcone;
            }
            // 3.17.0: um leve "pop" no ícone ao passar o mouse — o hover fica interativo, não só a cor de fundo.
            int sd = Hover ? (int)(s * 1.14f) : s;
            g.DrawImage(cache, (Width - sd) / 2, (Height - sd) / 2, sd, sd);
            if (CorBadge != Color.Empty && !string.IsNullOrEmpty(BadgeTexto))
            {
                using (Font fb = new Font("Segoe UI", Math.Max(6.5f, Height * 0.2f), FontStyle.Bold, GraphicsUnit.Pixel))
                {
                    Size ts = TextRenderer.MeasureText(BadgeTexto, fb, Size.Empty, TextFormatFlags.NoPadding);
                    float bh = Math.Max(ts.Height + 2, Height * 0.38f), bw = Math.Max(bh, ts.Width + bh * 0.5f);
                    RectangleF rb = new RectangleF(Width - bw - 1, 1, bw, bh);
                    using (SolidBrush fundo = new SolidBrush(Parent != null ? Parent.BackColor : BackColor))
                    using (GraphicsPath borda = Kit.Round(new RectangleF(rb.X - 1.5f, rb.Y - 1.5f, rb.Width + 3, rb.Height + 3), (bh + 3) / 2)) g.FillPath(fundo, borda);
                    using (SolidBrush b = new SolidBrush(CorBadge))
                    using (GraphicsPath gp = Kit.Round(rb, bh / 2)) g.FillPath(b, gp);
                    TextRenderer.DrawText(g, BadgeTexto, fb, Rectangle.Round(rb), Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                }
            }
            else if (CorBadge != Color.Empty)
            {
                float r = Math.Max(4f, Height * 0.13f);
                float x = Width - r * 2 - Height * 0.12f, y = Height * 0.12f;
                using (SolidBrush fb = new SolidBrush(Parent != null ? Parent.BackColor : BackColor)) g.FillEllipse(fb, x - 2, y - 2, r * 2 + 4, r * 2 + 4);
                using (SolidBrush b = new SolidBrush(CorBadge)) g.FillEllipse(b, x, y, r * 2, r * 2);
            }
        }

        protected override void Dispose(bool disposing) { if (disposing && cache != null) cache.Dispose(); base.Dispose(disposing); }
    }

    // 3.16.0: aro girando — avisa que algo está carregando (ex.: política de senha do AD) sem travar a janela.
    public class Spinner : Control
    {
        public float Angulo = 0f;
        public Color Cor = Color.FromArgb(150, 150, 150);
        public Spinner() { DoubleBuffered = true; SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint, true); TabStop = false; }
        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
            float s = Math.Min(Width, Height) - 4, esp = Math.Max(2f, s * 0.14f);
            RectangleF r = new RectangleF((Width - s) / 2f, (Height - s) / 2f, s, s);
            using (Pen pFundo = new Pen(Color.FromArgb(50, Cor), esp)) g.DrawEllipse(pFundo, r);
            using (Pen p = new Pen(Cor, esp)) { p.StartCap = LineCap.Round; p.EndCap = LineCap.Round; g.DrawArc(p, r, Angulo, 100); }
        }
    }

    public class RoundPanel : Panel
    {
        public Color Fill = Color.FromArgb(58, 58, 58);
        public Color Borda = Color.Empty;
        public int Radius = 8;

        public RoundPanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            using (GraphicsPath p = Kit.Round(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), Radius))
            {
                using (SolidBrush b = new SolidBrush(Fill)) { g.FillPath(b, p); }
                if (Borda != Color.Empty) using (Pen pen = new Pen(Borda)) { g.DrawPath(pen, p); }
            }
        }
    }

    public class Toggle : CheckBox
    {
        public Toggle()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Cursor = Cursors.Hand;
            ForeColor = Color.FromArgb(200, 200, 200);
            Font = new Font("Segoe UI", 9.75f);
            AutoSize = false;
        }

        protected override bool ShowFocusCues { get { return false; } }
        protected override void OnCheckedChanged(EventArgs e) { base.OnCheckedChanged(e); Invalidate(); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : BackColor);
            int h = (int)(Height * 0.62); if (h < 14) h = 14;
            int w = (int)(h * 1.8);
            int y = (Height - h) / 2;
            using (GraphicsPath p = Kit.Round(new RectangleF(0.5f, y + 0.5f, w - 1, h - 1), (h - 1) / 2f))
            using (SolidBrush b = new SolidBrush(Checked ? Color.FromArgb(240, 240, 240) : Color.FromArgb(74, 74, 74)))
            { g.FillPath(b, p); }
            float k = h - 6;
            float kx = Checked ? w - k - 3 : 3;
            using (SolidBrush b = new SolidBrush(Checked ? Color.FromArgb(43, 43, 43) : Color.FromArgb(170, 170, 170)))
            { g.FillEllipse(b, kx, y + 3, k, k); }
            Rectangle tr = new Rectangle(w + 10, 0, Width - w - 10, Height);
            TextRenderer.DrawText(g, Text, Font, tr, ForeColor, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
        }
    }
    public class Progresso
    {
        public double Pct = -1;
        public string Texto = "";
        public Color Cor = Color.Gray;
        public override string ToString() { return Texto; }
    }

    public static class Cores
    {
        static Color Lerp(Color a, Color b, double t)
        {
            t = Math.Max(0, Math.Min(1, t));
            return Color.FromArgb((int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));
        }

        // Verde (sadio) -> âmbar (atenção) -> vermelho (urgente), conforme a fração de validade restante.
        public static Color Progresso(double pct, double pAtencao, double pUrgente)
        {
            Color verde = Kit.NivelCor(0), ambar = Kit.NivelCor(2), verm = Kit.NivelCor(3);
            if (pct < 0) return Color.FromArgb(110, 110, 110);
            if (pct <= pUrgente) return verm;
            if (pct <= pAtencao) return Lerp(verm, ambar, (pct - pUrgente) / Math.Max(0.0001, pAtencao - pUrgente));
            double faixa = Math.Max(0.0001, Math.Min(1.0, pAtencao + 0.35) - pAtencao);
            return Lerp(ambar, verde, (pct - pAtencao) / faixa);
        }
    }

    public class ProgressCell : DataGridViewTextBoxCell
    {
        protected override void Paint(Graphics g, Rectangle clipBounds, Rectangle cellBounds, int rowIndex,
            DataGridViewElementStates cellState, object value, object formattedValue, string errorText,
            DataGridViewCellStyle cellStyle, DataGridViewAdvancedBorderStyle advancedBorderStyle, DataGridViewPaintParts paintParts)
        {
            base.Paint(g, clipBounds, cellBounds, rowIndex, cellState, value, "", errorText, cellStyle, advancedBorderStyle,
                paintParts & ~DataGridViewPaintParts.ContentForeground);
            Progresso p = Kit.Base(value) as Progresso;
            if (p == null) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int pad = 10;
            int util = Math.Max(0, cellBounds.Width - 2 * pad - 8);
            int txtW = Math.Min((int)(cellBounds.Height * 2.7), (int)(util * 0.62));   // coluna estreita: texto encolhe (com reticências)
            int barW = Math.Max(20, util - txtW);
            int barH = Math.Max(6, cellBounds.Height / 5);
            RectangleF track = new RectangleF(cellBounds.X + pad, cellBounds.Y + (cellBounds.Height - barH) / 2f, barW, barH);
            using (GraphicsPath gp = Kit.Round(track, barH / 2f))
            using (SolidBrush b = new SolidBrush(Color.FromArgb(78, 78, 78))) { g.FillPath(b, gp); }
            if (p.Pct > 0)
            {
                RectangleF fill = new RectangleF(track.X, track.Y, (float)Math.Max(barH, barW * Math.Min(1.0, p.Pct)), barH);
                using (GraphicsPath gp = Kit.Round(fill, barH / 2f))
                using (SolidBrush b = new SolidBrush(p.Cor)) { g.FillPath(b, gp); }
            }
            Rectangle tr = new Rectangle((int)track.Right + 8, cellBounds.Y, txtW, cellBounds.Height);
            Color fc = (cellState & DataGridViewElementStates.Selected) != 0 ? cellStyle.SelectionForeColor : cellStyle.ForeColor;
            TextRenderer.DrawText(g, p.Texto, cellStyle.Font, tr, fc, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
        }
    }

    public class ProgressColumn : DataGridViewColumn
    {
        public ProgressColumn() : base(new ProgressCell()) { }
    }

    public class ToggleCell : DataGridViewCheckBoxCell
    {
        protected override void Paint(Graphics g, Rectangle clipBounds, Rectangle cellBounds, int rowIndex,
            DataGridViewElementStates cellState, object value, object formattedValue, string errorText,
            DataGridViewCellStyle cellStyle, DataGridViewAdvancedBorderStyle advancedBorderStyle, DataGridViewPaintParts paintParts)
        {
            base.Paint(g, clipBounds, cellBounds, rowIndex, cellState, value, formattedValue, errorText, cellStyle, advancedBorderStyle,
                paintParts & ~(DataGridViewPaintParts.ContentForeground | DataGridViewPaintParts.ContentBackground | DataGridViewPaintParts.Focus));
            object bv = Kit.Base(value); bool on = (bv is bool) && (bool)bv;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int h = Math.Max(14, (int)(cellBounds.Height * 0.42));
            int w = (int)(h * 1.8);
            float x = cellBounds.X + (cellBounds.Width - w) / 2f;
            float y = cellBounds.Y + (cellBounds.Height - h) / 2f;
            using (GraphicsPath p = Kit.Round(new RectangleF(x, y, w, h), h / 2f))
            using (SolidBrush b = new SolidBrush(on ? Color.FromArgb(240, 240, 240) : Color.FromArgb(80, 80, 80))) { g.FillPath(b, p); }
            float k = h - 6;
            using (SolidBrush b = new SolidBrush(on ? Color.FromArgb(43, 43, 43) : Color.FromArgb(170, 170, 170)))
            { g.FillEllipse(b, on ? x + w - k - 3 : x + 3, y + 3, k, k); }
        }
    }

    public class ToggleColumn : DataGridViewCheckBoxColumn
    {
        public ToggleColumn() { CellTemplate = new ToggleCell(); }
    }
    // Criptografia do cofre e do backup: PBKDF2-SHA256 -> AES-256-CBC + HMAC-SHA256 (encrypt-then-MAC)
    public static class Cripto
    {
        public static byte[] Aleatorio(int n)
        {
            byte[] b = new byte[n];
            using (System.Security.Cryptography.RandomNumberGenerator r = System.Security.Cryptography.RandomNumberGenerator.Create()) { r.GetBytes(b); }
            return b;
        }

        public static byte[] Derivar(string senha, byte[] sal, int iteracoes)
        {
            using (System.Security.Cryptography.Rfc2898DeriveBytes k = new System.Security.Cryptography.Rfc2898DeriveBytes(
                senha, sal, iteracoes, System.Security.Cryptography.HashAlgorithmName.SHA256))
            { return k.GetBytes(64); }   // 32 bytes AES + 32 bytes HMAC
        }

        static byte[] Parte(byte[] chave, int ini) { byte[] p = new byte[32]; Buffer.BlockCopy(chave, ini, p, 0, 32); return p; }

        static bool Igual(byte[] a, byte[] b)
        {
            if (a.Length != b.Length) return false;
            int d = 0;
            for (int i = 0; i < a.Length; i++) d |= a[i] ^ b[i];
            return d == 0;
        }

        public static string Selar(byte[] chave, byte[] dados)
        {
            byte[] kc = Parte(chave, 0), km = Parte(chave, 32), iv = Aleatorio(16), ct;
            using (System.Security.Cryptography.AesCryptoServiceProvider aes = new System.Security.Cryptography.AesCryptoServiceProvider())
            {
                aes.KeySize = 256; aes.Key = kc; aes.IV = iv;
                aes.Mode = System.Security.Cryptography.CipherMode.CBC; aes.Padding = System.Security.Cryptography.PaddingMode.PKCS7;
                using (System.Security.Cryptography.ICryptoTransform t = aes.CreateEncryptor()) { ct = t.TransformFinalBlock(dados, 0, dados.Length); }
            }
            byte[] corpo = new byte[16 + ct.Length];
            Buffer.BlockCopy(iv, 0, corpo, 0, 16); Buffer.BlockCopy(ct, 0, corpo, 16, ct.Length);
            byte[] mac;
            using (System.Security.Cryptography.HMACSHA256 h = new System.Security.Cryptography.HMACSHA256(km)) { mac = h.ComputeHash(corpo); }
            byte[] tudo = new byte[corpo.Length + 32];
            Buffer.BlockCopy(corpo, 0, tudo, 0, corpo.Length); Buffer.BlockCopy(mac, 0, tudo, corpo.Length, 32);
            Array.Clear(kc, 0, 32); Array.Clear(km, 0, 32);
            return Convert.ToBase64String(tudo);
        }

        public static byte[] Abrir(byte[] chave, string selado)
        {
            byte[] tudo = Convert.FromBase64String(selado);
            if (tudo.Length < 16 + 16 + 32) throw new System.Security.Cryptography.CryptographicException("Dados inválidos.");
            byte[] km = Parte(chave, 32), kc = Parte(chave, 0);
            int nCorpo = tudo.Length - 32;
            byte[] corpo = new byte[nCorpo], mac = new byte[32], calc;
            Buffer.BlockCopy(tudo, 0, corpo, 0, nCorpo); Buffer.BlockCopy(tudo, nCorpo, mac, 0, 32);
            using (System.Security.Cryptography.HMACSHA256 h = new System.Security.Cryptography.HMACSHA256(km)) { calc = h.ComputeHash(corpo); }
            if (!Igual(mac, calc)) { Array.Clear(kc, 0, 32); Array.Clear(km, 0, 32); throw new System.Security.Cryptography.CryptographicException("Senha incorreta ou dados alterados."); }
            byte[] iv = new byte[16]; Buffer.BlockCopy(corpo, 0, iv, 0, 16);
            using (System.Security.Cryptography.AesCryptoServiceProvider aes = new System.Security.Cryptography.AesCryptoServiceProvider())
            {
                aes.KeySize = 256; aes.Key = kc; aes.IV = iv;
                aes.Mode = System.Security.Cryptography.CipherMode.CBC; aes.Padding = System.Security.Cryptography.PaddingMode.PKCS7;
                using (System.Security.Cryptography.ICryptoTransform t = aes.CreateDecryptor())
                {
                    byte[] r = t.TransformFinalBlock(corpo, 16, nCorpo - 16);
                    Array.Clear(kc, 0, 32); Array.Clear(km, 0, 32);
                    return r;
                }
            }
        }
    }

    public class Acoes
    {
        public bool Ativo;
        public bool Microsoft;   // conta Microsoft (Entra ID): 1 = escudo (ativar funções PIM), 2 = vazio
        public override string ToString() { return ""; }
    }

    // Ícones de ação por linha, desenhados em vetor (mesmo tamanho e espessura), centralizados na célula:
    // 1 = play (verificar/iniciar), 2 = pause (parar), 3 = cadeado com seta circular (renovar senha), 4 = x (remover)
    public class AcoesCell : DataGridViewTextBoxCell
    {
        public static int Slot = 30;
        public static int HoverLinha = -1, HoverZona = 0;

        // 3.18.0: animação suave da grade (desliza/aparece aos poucos) em vez de troca instantânea — reveal do
        // X por linha (0 escondido .. 1 visível) e "pop" de cada ícone ao passar o mouse (0 normal .. 1 em foco).
        // O timer de animação do PowerShell chama Avancar a cada quadro, só enquanto algo estiver em movimento;
        // parado, a grade fica exatamente como está, sem redesenhar à toa.
        static System.Collections.Generic.Dictionary<int, float> _revelar = new System.Collections.Generic.Dictionary<int, float>();
        static System.Collections.Generic.Dictionary<long, float> _popIcone = new System.Collections.Generic.Dictionary<long, float>();

        static long ChaveIcone(int linha, int zona) { return (long)linha * 10 + zona; }

        public static float Revelar(int linha)
        {
            float v;
            return _revelar.TryGetValue(linha, out v) ? v : 0f;
        }

        public static float Pop(int linha, int zona)
        {
            float v;
            return _popIcone.TryGetValue(ChaveIcone(linha, zona), out v) ? v : 0f;
        }

        static float Aproximar(float v, float alvo, float passo)
        {
            if (v < alvo) { v += passo; if (v > alvo) v = alvo; }
            else if (v > alvo) { v -= passo; if (v < alvo) v = alvo; }
            return v;
        }

        // avança um passo as animações em direção ao hover atual; devolve true se algo ainda está em movimento
        public static bool Avancar(float passo)
        {
            bool emMovimento = false;
            var linhas = new System.Collections.Generic.List<int>(_revelar.Keys);
            if (HoverLinha >= 0 && !_revelar.ContainsKey(HoverLinha)) linhas.Add(HoverLinha);
            foreach (int l in linhas)
            {
                float alvo = (l == HoverLinha) ? 1f : 0f;
                float v;
                if (!_revelar.TryGetValue(l, out v)) v = 0f;
                v = Aproximar(v, alvo, passo);
                if (v <= 0f && alvo == 0f) _revelar.Remove(l);
                else { _revelar[l] = v; emMovimento = true; }
            }
            long chaveAtual = (HoverLinha >= 0 && HoverZona > 0) ? ChaveIcone(HoverLinha, HoverZona) : -1;
            var icones = new System.Collections.Generic.List<long>(_popIcone.Keys);
            if (chaveAtual >= 0 && !_popIcone.ContainsKey(chaveAtual)) icones.Add(chaveAtual);
            foreach (long k in icones)
            {
                float alvo = (k == chaveAtual) ? 1f : 0f;
                float v;
                if (!_popIcone.TryGetValue(k, out v)) v = 0f;
                v = Aproximar(v, alvo, passo);
                if (v <= 0f && alvo == 0f) _popIcone.Remove(k);
                else { _popIcone[k] = v; emMovimento = true; }
            }
            return emMovimento;
        }

        static Color Misturar(Color a, Color b, float t)
        {
            if (t <= 0f) return a;
            if (t >= 1f) return b;
            int r = (int)(a.R + (b.R - a.R) * t), gg = (int)(a.G + (b.G - a.G) * t);
            int bb = (int)(a.B + (b.B - a.B) * t), al = (int)(a.A + (b.A - a.A) * t);
            return Color.FromArgb(al, r, gg, bb);
        }

        public static int Largura() { return 4 * Slot + 12; }

        public static int Zona(int x, int largura)
        {
            int ini = (largura - 4 * Slot) / 2;
            if (x < ini) return 0;
            int z = (x - ini) / Slot + 1;
            return (z >= 1 && z <= 4) ? z : 0;
        }

        static void Play(Graphics g, RectangleF r, Color c)
        {
            float s = r.Width;
            PointF[] t = { new PointF(r.X + s * 0.30f, r.Y + s * 0.20f), new PointF(r.X + s * 0.30f, r.Y + s * 0.80f), new PointF(r.X + s * 0.82f, r.Y + s * 0.50f) };
            using (SolidBrush b = new SolidBrush(c)) g.FillPolygon(b, t);
            using (Pen p = new Pen(c, s * 0.08f)) { p.LineJoin = LineJoin.Round; g.DrawPolygon(p, t); }
        }

        static void Pause(Graphics g, RectangleF r, Color c)
        {
            float s = r.Width, w = s * 0.17f, h = s * 0.58f, y = r.Y + (s - h) / 2;
            using (SolidBrush b = new SolidBrush(c))
            {
                using (GraphicsPath a = Kit.Round(new RectangleF(r.X + s * 0.27f, y, w, h), w * 0.35f)) g.FillPath(b, a);
                using (GraphicsPath a = Kit.Round(new RectangleF(r.X + s * 0.56f, y, w, h), w * 0.35f)) g.FillPath(b, a);
            }
        }

        static void Renovar(Graphics g, RectangleF r, Color c, Color fundo)
        {
            float s = r.Width;
            // seta circular em volta
            using (Pen p = new Pen(c, s * 0.085f))
            {
                p.StartCap = LineCap.Round; p.EndCap = LineCap.Round;
                RectangleF arco = new RectangleF(r.X + s * 0.06f, r.Y + s * 0.06f, s * 0.88f, s * 0.88f);
                g.DrawArc(p, arco, -60, 290);
                // ponta da seta no fim do arco
                double a = (-60 + 290) * Math.PI / 180.0;
                float cx = arco.X + arco.Width / 2, cy = arco.Y + arco.Height / 2, rad = arco.Width / 2;
                PointF ponta = new PointF(cx + (float)(Math.Cos(a) * rad), cy + (float)(Math.Sin(a) * rad));
                PointF[] seta = {
                    new PointF(ponta.X + s * 0.17f, ponta.Y - s * 0.02f),
                    new PointF(ponta.X - s * 0.02f, ponta.Y - s * 0.17f),
                    new PointF(ponta.X - s * 0.03f, ponta.Y + s * 0.10f) };
                using (SolidBrush b = new SolidBrush(c)) g.FillPolygon(b, seta);
            }
            // cadeado no centro
            float bw = s * 0.36f, bh = s * 0.27f, bx = r.X + (s - bw) / 2, by = r.Y + s * 0.50f;
            using (Pen p = new Pen(c, s * 0.07f))
            {
                RectangleF alca = new RectangleF(bx + bw * 0.2f, by - bh * 0.75f, bw * 0.6f, bh * 1.3f);
                g.DrawArc(p, alca, 180, 180);
            }
            using (SolidBrush b = new SolidBrush(c))
            using (GraphicsPath corpo = Kit.Round(new RectangleF(bx, by, bw, bh), s * 0.04f)) g.FillPath(b, corpo);
            using (SolidBrush f = new SolidBrush(fundo)) g.FillEllipse(f, bx + bw / 2 - s * 0.03f, by + bh * 0.35f, s * 0.06f, s * 0.06f);
        }

        static void Escudo(Graphics g, RectangleF r, Color c, Color fundo)
        {
            float s = r.Width;
            using (GraphicsPath p = new GraphicsPath())
            {
                p.AddLine(r.X + s * 0.50f, r.Y + s * 0.08f, r.X + s * 0.86f, r.Y + s * 0.22f);
                p.AddBezier(r.X + s * 0.86f, r.Y + s * 0.22f, r.X + s * 0.86f, r.Y + s * 0.62f, r.X + s * 0.70f, r.Y + s * 0.80f, r.X + s * 0.50f, r.Y + s * 0.94f);
                p.AddBezier(r.X + s * 0.50f, r.Y + s * 0.94f, r.X + s * 0.30f, r.Y + s * 0.80f, r.X + s * 0.14f, r.Y + s * 0.62f, r.X + s * 0.14f, r.Y + s * 0.22f);
                p.CloseFigure();
                using (SolidBrush b = new SolidBrush(c)) g.FillPath(b, p);
            }
            // raio (ativação) recortado no escudo
            PointF[] raio = {
                new PointF(r.X + s * 0.55f, r.Y + s * 0.22f), new PointF(r.X + s * 0.34f, r.Y + s * 0.55f),
                new PointF(r.X + s * 0.49f, r.Y + s * 0.55f), new PointF(r.X + s * 0.44f, r.Y + s * 0.80f),
                new PointF(r.X + s * 0.66f, r.Y + s * 0.45f), new PointF(r.X + s * 0.51f, r.Y + s * 0.45f) };
            using (SolidBrush f = new SolidBrush(fundo)) g.FillPolygon(f, raio);
        }

        static void Xis(Graphics g, RectangleF r, Color c)
        {
            float s = r.Width;
            using (Pen p = new Pen(c, s * 0.09f))
            {
                p.StartCap = LineCap.Round; p.EndCap = LineCap.Round;
                g.DrawLine(p, r.X + s * 0.28f, r.Y + s * 0.28f, r.X + s * 0.72f, r.Y + s * 0.72f);
                g.DrawLine(p, r.X + s * 0.72f, r.Y + s * 0.28f, r.X + s * 0.28f, r.Y + s * 0.72f);
            }
        }

        protected override void Paint(Graphics g, Rectangle clipBounds, Rectangle cellBounds, int rowIndex,
            DataGridViewElementStates cellState, object value, object formattedValue, string errorText,
            DataGridViewCellStyle cellStyle, DataGridViewAdvancedBorderStyle advancedBorderStyle, DataGridViewPaintParts paintParts)
        {
            base.Paint(g, clipBounds, cellBounds, rowIndex, cellState, value, "", errorText, cellStyle, advancedBorderStyle,
                paintParts & ~DataGridViewPaintParts.ContentForeground);
            Acoes a = Kit.Base(value) as Acoes;
            if (a == null) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            bool sel = (cellState & DataGridViewElementStates.Selected) != 0;
            Color fundoCel = sel ? cellStyle.SelectionBackColor : cellStyle.BackColor;
            int ini = cellBounds.X + (cellBounds.Width - 4 * Slot) / 2;
            int lado = Math.Min(Slot - 4, cellBounds.Height - 8);
            float icone = lado * 0.62f;
            for (int i = 0; i < 4; i++)
            {
                if (a.Microsoft && i == 1) continue;   // conta Microsoft não tem monitor: sem botão de pausa
                // 3.18.0: excluir desliza e aparece aos poucos (em vez de pipocar) conforme o mouse passa na linha
                float revela = (i == 3) ? Revelar(rowIndex) : 1f;
                if (i == 3 && revela <= 0.001f) continue;   // ainda escondido: nada a desenhar
                float desloc = (i == 3) ? (1f - revela) * Slot * 0.45f : 0f;
                RectangleF alvo = new RectangleF(ini + i * Slot + (Slot - lado) / 2f + desloc, cellBounds.Y + (cellBounds.Height - lado) / 2f, lado, lado);
                float pop = Pop(rowIndex, i + 1);   // 0 normal .. 1 em foco: cor e fundo transicionam em vez de trocar de uma vez
                bool inativo = (i == 1 && !a.Ativo);
                Color c = inativo ? Color.FromArgb(95, 95, 95) : Color.FromArgb(185, 185, 185);
                Color fundo = fundoCel;
                if (pop > 0.001f && !inativo)
                {
                    Color alvoFundo = (i == 3) ? Color.FromArgb(196, 43, 28) : Color.FromArgb(82, 82, 82);
                    fundo = Misturar(fundoCel, alvoFundo, pop);
                    c = Misturar(c, Color.White, pop);
                }
                else if (i == 0 && a.Microsoft) c = Color.FromArgb(96, 165, 250);   // escudo azul: ativar funções (PIM)
                else if (i == 0 && a.Ativo) c = Color.FromArgb(110, 210, 130);   // play verde quando o monitor está ativo
                if (i == 3 && revela < 1f)
                {
                    fundo = Color.FromArgb((int)(fundo.A * revela), fundo.R, fundo.G, fundo.B);
                    c = Color.FromArgb((int)(c.A * revela), c.R, c.G, c.B);
                }
                if (pop > 0.001f && !inativo)
                    using (SolidBrush b = new SolidBrush(fundo)) g.FillEllipse(b, alvo);
                float ladoIcone = icone * (1f + 0.12f * pop);   // ícone "pop": cresce um pouco no hover
                RectangleF r = new RectangleF(alvo.X + (lado - ladoIcone) / 2f, alvo.Y + (lado - ladoIcone) / 2f, ladoIcone, ladoIcone);
                switch (i)
                {
                    case 0: if (a.Microsoft) Escudo(g, r, c, fundo); else Play(g, r, c); break;
                    case 1: Pause(g, r, c); break;
                    case 2: Renovar(g, r, c, fundo); break;
                    default: Xis(g, r, c); break;
                }
            }
        }
    }

    public class AcoesColumn : DataGridViewColumn
    {
        public AcoesColumn() : base(new AcoesCell()) { }
    }

    public class Etiqueta
    {
        public string Texto = "";
        public Color Cor = Color.Gray;
        public override string ToString() { return Texto; }
    }

    // Etiqueta como "pílula" colorida discreta
    public class EtiquetaCell : DataGridViewTextBoxCell
    {
        protected override void Paint(Graphics g, Rectangle clipBounds, Rectangle cellBounds, int rowIndex,
            DataGridViewElementStates cellState, object value, object formattedValue, string errorText,
            DataGridViewCellStyle cellStyle, DataGridViewAdvancedBorderStyle advancedBorderStyle, DataGridViewPaintParts paintParts)
        {
            base.Paint(g, clipBounds, cellBounds, rowIndex, cellState, value, "", errorText, cellStyle, advancedBorderStyle,
                paintParts & ~DataGridViewPaintParts.ContentForeground);
            Etiqueta e = Kit.Base(value) as Etiqueta;
            if (e == null || string.IsNullOrEmpty(e.Texto)) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Size t = TextRenderer.MeasureText(e.Texto, cellStyle.Font, Size.Empty, TextFormatFlags.NoPadding);
            int h = Math.Min(cellBounds.Height - 12, t.Height + 6);
            int w = Math.Min(cellBounds.Width - 16, t.Width + 18);
            RectangleF r = new RectangleF(cellBounds.X + 8, cellBounds.Y + (cellBounds.Height - h) / 2f, w, h);
            using (GraphicsPath p = Kit.Round(r, h / 2f))
            using (SolidBrush b = new SolidBrush(Color.FromArgb(70, e.Cor)))
            using (Pen pen = new Pen(Color.FromArgb(150, e.Cor))) { g.FillPath(b, p); g.DrawPath(pen, p); }
            float cx = r.X + 9, cy = r.Y + h / 2f;
            using (SolidBrush b = new SolidBrush(e.Cor)) g.FillEllipse(b, cx - 3, cy - 3, 6, 6);
            Rectangle tr = new Rectangle((int)r.X + 15, (int)r.Y, (int)r.Width - 18, (int)r.Height);
            TextRenderer.DrawText(g, e.Texto, cellStyle.Font, tr, Color.FromArgb(225, 225, 225), TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
        }
    }

    public class EtiquetaColumn : DataGridViewColumn
    {
        public EtiquetaColumn() : base(new EtiquetaCell()) { }
    }

    public class Segredo
    {
        public bool Tem;
        public bool Revelado;
        public string Texto = "";
        public override string ToString() { return Tem ? "••••••••" : ""; }
    }

    public class SenhaCell : DataGridViewTextBoxCell
    {
        public static int Botao = 26;
        static Font mono;

        // 0 = texto, 1 = copiar, 2 = olho (revelar/ocultar)
        public static int Zona(int x, int largura)
        {
            if (x >= largura - Botao - 4) return 2;
            if (x >= largura - 2 * Botao - 6) return 1;
            return 0;
        }

        static void Olho(Graphics g, float cx, float cy, float w, Color c, bool riscado)
        {
            float h = w * 0.62f;
            using (Pen p = new Pen(c, Math.Max(1.4f, w * 0.09f)))
            using (GraphicsPath gp = new GraphicsPath())
            {
                p.LineJoin = LineJoin.Round; p.StartCap = LineCap.Round; p.EndCap = LineCap.Round;
                gp.AddBezier(cx - w / 2, cy, cx - w / 4, cy - h / 1.15f, cx + w / 4, cy - h / 1.15f, cx + w / 2, cy);
                gp.AddBezier(cx + w / 2, cy, cx + w / 4, cy + h / 1.15f, cx - w / 4, cy + h / 1.15f, cx - w / 2, cy);
                g.DrawPath(p, gp);
                float r = w * 0.17f;
                using (SolidBrush b = new SolidBrush(c)) { g.FillEllipse(b, cx - r, cy - r, 2 * r, 2 * r); }
                if (riscado) g.DrawLine(p, cx - w / 2 + 1, cy + h / 2 + 1, cx + w / 2 - 1, cy - h / 2 - 1);
            }
        }

        static void Copiar(Graphics g, float cx, float cy, float w, Color c)
        {
            float s = w * 0.5f, o = w * 0.16f;
            using (Pen p = new Pen(c, Math.Max(1.3f, w * 0.08f)))
            {
                using (GraphicsPath a = Kit.Round(new RectangleF(cx - s / 2 - o / 2, cy - s / 2 - o / 2, s, s), s * 0.18f)) { g.DrawPath(p, a); }
                using (GraphicsPath b = Kit.Round(new RectangleF(cx - s / 2 + o / 2, cy - s / 2 + o / 2, s, s), s * 0.18f))
                using (SolidBrush fundo = new SolidBrush(Color.FromArgb(52, 52, 52))) { g.FillPath(fundo, b); g.DrawPath(p, b); }
            }
        }

        protected override void Paint(Graphics g, Rectangle clipBounds, Rectangle cellBounds, int rowIndex,
            DataGridViewElementStates cellState, object value, object formattedValue, string errorText,
            DataGridViewCellStyle cellStyle, DataGridViewAdvancedBorderStyle advancedBorderStyle, DataGridViewPaintParts paintParts)
        {
            base.Paint(g, clipBounds, cellBounds, rowIndex, cellState, value, "", errorText, cellStyle, advancedBorderStyle,
                paintParts & ~DataGridViewPaintParts.ContentForeground);
            Segredo s = Kit.Base(value) as Segredo;
            if (s == null) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            bool sel = (cellState & DataGridViewElementStates.Selected) != 0;
            Color fc = sel ? cellStyle.SelectionForeColor : cellStyle.ForeColor;
            Color ic = Color.FromArgb(175, 175, 175);
            int areaIcones = s.Tem ? 2 * Botao + 10 : 0;
            Rectangle tr = new Rectangle(cellBounds.X + 8, cellBounds.Y, Math.Max(10, cellBounds.Width - 12 - areaIcones), cellBounds.Height);
            if (!s.Tem)
            {
                TextRenderer.DrawText(g, "não guardada", cellStyle.Font, tr, Color.FromArgb(120, 120, 120), TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
                return;
            }
            if (s.Revelado)
            {
                float tam = cellStyle.Font.Size + 0.5f;
                if (mono == null || mono.Size != tam) { if (mono != null) mono.Dispose(); mono = new Font("Consolas", tam); }   // não cria fonte a cada pintura
                TextRenderer.DrawText(g, s.Texto, mono, tr, Color.White, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            }
            else
            {
                TextRenderer.DrawText(g, "••••••••", cellStyle.Font, tr, fc, TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
            }
            float cy = cellBounds.Y + cellBounds.Height / 2f;
            float xOlho = cellBounds.Right - 4 - Botao / 2f;
            float xCopiar = xOlho - Botao - 2;
            Olho(g, xOlho, cy, Botao * 0.72f, s.Revelado ? Color.White : ic, s.Revelado);
            Copiar(g, xCopiar, cy, Botao * 0.8f, ic);
        }
    }

    public class SenhaColumn : DataGridViewColumn
    {
        public SenhaColumn() : base(new SenhaCell()) { }
    }

    // Menus escuros (contexto, submenus e bandeja) - antes eram brancos com texto claro = "quebrados".
    public class CoresMenu : ProfessionalColorTable
    {
        static Color F = Color.FromArgb(40, 40, 40), Borda = Color.FromArgb(70, 70, 70), Hover = Color.FromArgb(62, 62, 62);
        public override Color ToolStripDropDownBackground { get { return F; } }
        public override Color ImageMarginGradientBegin { get { return F; } }
        public override Color ImageMarginGradientMiddle { get { return F; } }
        public override Color ImageMarginGradientEnd { get { return F; } }
        public override Color MenuBorder { get { return Borda; } }
        public override Color MenuItemBorder { get { return Hover; } }
        public override Color MenuItemSelected { get { return Hover; } }
        public override Color MenuItemSelectedGradientBegin { get { return Hover; } }
        public override Color MenuItemSelectedGradientEnd { get { return Hover; } }
        public override Color MenuItemPressedGradientBegin { get { return Hover; } }
        public override Color MenuItemPressedGradientEnd { get { return Hover; } }
        public override Color SeparatorDark { get { return Borda; } }
        public override Color SeparatorLight { get { return F; } }
        public override Color CheckBackground { get { return Color.FromArgb(55, 55, 55); } }
        public override Color CheckSelectedBackground { get { return Color.FromArgb(70, 70, 70); } }
        public override Color CheckPressedBackground { get { return Color.FromArgb(70, 70, 70); } }
    }

    public class MenuEscuro : ToolStripProfessionalRenderer
    {
        public MenuEscuro() : base(new CoresMenu()) { RoundedEdges = false; }

        protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e)
        {
            e.TextColor = e.Item.Enabled ? Color.FromArgb(232, 232, 232) : Color.FromArgb(120, 120, 120);
            base.OnRenderItemText(e);
        }

        protected override void OnRenderArrow(ToolStripArrowRenderEventArgs e)
        {
            e.ArrowColor = Color.FromArgb(200, 200, 200);
            base.OnRenderArrow(e);
        }

        protected override void OnRenderItemCheck(ToolStripItemImageRenderEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle r = e.ImageRectangle;
            int t = Math.Min(r.Width, r.Height);
            float cx = r.X + r.Width / 2f, cy = r.Y + r.Height / 2f, s = t * 0.8f;
            using (Pen p = new Pen(Color.FromArgb(110, 210, 130), Math.Max(1.6f, t * 0.13f)))
            {
                p.StartCap = LineCap.Round; p.EndCap = LineCap.Round; p.LineJoin = LineJoin.Round;
                g.DrawLines(p, new PointF[] {
                    new PointF(cx - s * 0.38f, cy + s * 0.02f), new PointF(cx - s * 0.10f, cy + s * 0.30f), new PointF(cx + s * 0.40f, cy - s * 0.28f) });
            }
        }

        protected override void OnRenderSeparator(ToolStripSeparatorRenderEventArgs e)
        {
            Rectangle r = e.Item.ContentRectangle;
            int y = r.Y + r.Height / 2;
            using (Pen p = new Pen(Color.FromArgb(66, 66, 66))) e.Graphics.DrawLine(p, r.X + 6, y, r.Right - 6, y);
        }
    }
}
'@

if (-not ('SenhaAD.Kit' -as [type])) {
    Add-Type -TypeDefinition $CodigoCs -ReferencedAssemblies System.Windows.Forms, System.Drawing, System.Core -Language CSharp
}
[SenhaAD.Kit]::DpiAware()
try { [System.Windows.Forms.ToolStripManager]::Renderer = New-Object SenhaAD.MenuEscuro } catch { }
[System.Windows.Forms.Application]::EnableVisualStyles()
try { [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false) } catch { }
try { [System.Windows.Forms.Application]::SetUnhandledExceptionMode([System.Windows.Forms.UnhandledExceptionMode]::CatchException) } catch { }
[System.Windows.Forms.Application]::add_ThreadException({
    param($origem, $evento)
    Write-Log ('Erro não tratado na interface: ' + $evento.Exception.ToString()) 'ERRO'
    try { [void](Show-Confirmacao 'Senha AD: erro inesperado' "$($evento.Exception.Message)`r`n`r`nOs detalhes foram registrados. Use Ferramentas > Exportar diagnóstico para enviá-los." 3 'OK' -SemCancelar) } catch { }
})

$g0 = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
$script:Escala = $g0.DpiX / 96.0
$g0.Dispose()
function D([double]$v) { [int][math]::Round($v * $script:Escala) }

$Cor = @{
    Fundo  = [System.Drawing.Color]::FromArgb(43, 43, 43)
    Cartao = [System.Drawing.Color]::FromArgb(52, 52, 52)
    Titulo = [System.Drawing.Color]::White
    Texto  = [System.Drawing.Color]::FromArgb(200, 200, 200)
    Suave  = [System.Drawing.Color]::FromArgb(150, 150, 150)
    Campo  = [System.Drawing.Color]::FromArgb(58, 58, 58)
    CampoH = [System.Drawing.Color]::FromArgb(78, 78, 78)
    CampoSelecionado = [System.Drawing.Color]::FromArgb(60, 90, 130)
    Linha  = [System.Drawing.Color]::FromArgb(66, 66, 66)
    Foco   = [System.Drawing.Color]::FromArgb(140, 140, 140)
    Erro   = [System.Drawing.Color]::FromArgb(255, 120, 120)
    Ok     = [System.Drawing.Color]::FromArgb(110, 210, 130)
    Alerta = [System.Drawing.Color]::FromArgb(245, 165, 36)
}
#endregion

#region ============================ Contas (HKCU) ============================
function Get-IdConta([string]$Usuario, [string]$Dominio) {
    ('{0}@{1}' -f $Usuario.Trim(), $Dominio.Trim()).ToLower() -replace '[^a-z0-9._@-]', '_'
}

function Get-Prefixo([string]$Id) { 'Local\SenhaAD-' + ($Id -replace '[^\w]', '_') }

function Get-Contas {
    $base = Join-Path $ChaveReg 'Contas'
    if (-not (Test-Path $base)) { return @() }
    $lista = foreach ($k in Get-ChildItem $base) {
        $p = Get-ItemProperty $k.PSPath
        [ordered]@{
            Id           = $k.PSChildName
            Usuario      = [string]$p.Usuario
            Dominio      = [string]$p.Dominio
            Tipo         = $(if ([string]$p.Tipo -eq 'Microsoft') { 'Microsoft' } else { 'AD' })   # 3.15.0: Microsoft = Entra ID só nuvem
            Controlador  = [string]$p.Controlador
            RunasUsuario = [string]$p.RunasUsuario
            Monitorar    = [bool][int]$p.Monitorar
            PwdLastSet   = [string]$p.PwdLastSet
            ConsultadoEm = $(if ($p.ConsultadoEm) { [datetime]::FromBinary([int64]$p.ConsultadoEm) } else { $null })
            Situacao     = [string]$p.Situacao
            Servidor     = [string]$p.Servidor
            SenhaCifrada = [string]$p.SenhaCifrada
            SenhaPendente = [string]$p.SenhaPendente
            Etiqueta     = [string]$p.Etiqueta
            ExpiraAD     = [string]$p.ExpiraAD
            Bloqueada    = [bool][int]$p.Bloqueada
            Tentativas   = [int]$p.Tentativas
            UltimaTentativa = $(if ($p.UltimaTentativa) { [datetime]::FromBinary([int64]$p.UltimaTentativa) } else { $null })
        }
    }
    return @($lista | Sort-Object { $_.Usuario }, { $_.Dominio })
}

function Get-Conta([string]$Id) { Get-Contas | Where-Object { $_.Id -eq $Id } | Select-Object -First 1 }

function Save-Conta($C) {
    $k = Join-Path (Join-Path $ChaveReg 'Contas') $C.Id
    if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null }
    Set-ItemProperty $k -Name Usuario -Value $C.Usuario
    Set-ItemProperty $k -Name Dominio -Value $C.Dominio
    Set-ItemProperty $k -Name Controlador -Value ([string]$C.Controlador)
    Set-ItemProperty $k -Name RunasUsuario -Value ([string]$C.RunasUsuario)
    if ($C.Tipo) { Set-ItemProperty $k -Name Tipo -Value ([string]$C.Tipo) }   # sem Tipo no objeto: mantém o que já estava
    if ($C.Tipo -eq 'Microsoft') { $C.Monitorar = $false }                     # conta Microsoft não tem monitor do AD
    Set-ItemProperty $k -Name Monitorar -Value ([int][bool]$C.Monitorar) -Type DWord
    Set-ItemProperty $k -Name Etiqueta -Value ([string]$C.Etiqueta)
}

function Remove-Conta([string]$Id) {
    $k = Join-Path (Join-Path $ChaveReg 'Contas') $Id
    if (Test-Path $k) { Remove-Item $k -Recurse -Force }
}

function Initialize-Contas {
    if (@(Get-Contas).Count -eq 0 -and $ContaInicial.Usuario -and $ContaInicial.Dominio) {
        $c = [ordered]@{ Id = (Get-IdConta $ContaInicial.Usuario $ContaInicial.Dominio); Monitorar = $true }
        foreach ($k in $ContaInicial.Keys) { $c[$k] = $ContaInicial[$k] }
        Save-Conta $c
    }
}

function Get-ContaPadrao {
    # -Conta informado, senão a primeira marcada para monitorar, senão a primeira cadastrada.
    Initialize-Contas
    $todas = @(Get-Contas)
    if ($Conta) { return $todas | Where-Object { $_.Id -eq $Conta } | Select-Object -First 1 }
    $m = $todas | Where-Object { $_.Monitorar } | Select-Object -First 1
    if ($m) { return $m } else { return $todas | Select-Object -First 1 }
}

function Set-ContaAtual($C) {
    $script:Config    = $C
    $script:Alvo      = if ($C.Controlador) { $C.Controlador } else { $C.Dominio }
    $script:NomeConta = '{0} ({1})' -f $C.Usuario, $C.Dominio
    $script:Prefixo   = Get-Prefixo $C.Id
    $script:NomeMutex = "$($script:Prefixo)-Monitor"
    $script:ChaveConta = Join-Path (Join-Path $ChaveReg 'Contas') $C.Id
}

function Save-StatusConta([string]$Situacao, $Info = $null) {
    # Último resultado da consulta ao AD, para o painel exibir (não é controle manual: vem sempre do AD).
    if (-not (Test-Path $script:ChaveConta)) { return }
    Set-ItemProperty $script:ChaveConta -Name Situacao -Value $Situacao
    if ($Info) {
        Set-ItemProperty $script:ChaveConta -Name PwdLastSet -Value $Info.Chave
        Set-ItemProperty $script:ChaveConta -Name Servidor -Value $Info.Servidor
        Set-ItemProperty $script:ChaveConta -Name ConsultadoEm -Value ([string]$Info.ConsultadoEm.ToBinary())
        Set-ItemProperty $script:ChaveConta -Name ExpiraAD -Value ([string]$Info.ExpiraAD)
        Set-ItemProperty $script:ChaveConta -Name Bloqueada -Value ([int][bool]$Info.Bloqueada) -Type DWord
        Set-ItemProperty $script:ChaveConta -Name Tentativas -Value ([int]$Info.Tentativas) -Type DWord
        Set-ItemProperty $script:ChaveConta -Name UltimaTentativa -Value $(if ($Info.UltimaTentativa) { [string]$Info.UltimaTentativa.ToBinary() } else { '' })
    }
    [void](Send-SinalBandeja 'Atualizar')   # o ícone único da bandeja se atualiza na hora
}
#endregion

#region ============================ Preferências e estado dos avisos ============================
$PrefPadrao = [ordered]@{
    ValidadeDias      = 60   # validade da senha
    IntervaloDias     = 10   # aviso a cada N dias: 50, 40, 30, 20, 10 dias restantes
    DiarioUltimosDias = 3    # aviso diário nos últimos N dias (0 = desativado)
    AtencaoDias       = 20   # ícone âmbar a partir de N dias restantes
    UrgenteDias       = 5    # ícone vermelho a partir de N dias restantes
    AdiarHoras        = 4    # "Lembrar mais tarde"
    ConsultaMinutos   = 30   # 3.16.0: frequência de consulta ao AD (minutos; era em dias — ficava horas desatualizado)
    Som               = 1    # tocar som nos avisos
    UsarVencimentoAD  = 0    # 1 = usa o vencimento calculado pelo próprio AD (msDS-UserPasswordExpiryTimeComputed)
    SomInterface      = 0    # 3.17.0: som minimalista ao clicar em play/pause/renovar/excluir/revelar (desligado por padrão)
}

function Get-Preferencias {
    $p = [ordered]@{}
    foreach ($k in $PrefPadrao.Keys) { $p[$k] = [int]$PrefPadrao[$k] }
    $chave = Join-Path $ChaveReg 'Notificacoes'
    if (Test-Path $chave) {
        $lido = Get-ItemProperty $chave
        foreach ($k in $PrefPadrao.Keys) { if ($null -ne $lido.$k) { $p[$k] = [int]$lido.$k } }
    }
    return $p
}

function Save-Preferencias($Pref) {
    $chave = Join-Path $ChaveReg 'Notificacoes'
    if (-not (Test-Path $chave)) { New-Item $chave -Force | Out-Null }
    foreach ($k in $PrefPadrao.Keys) { Set-ItemProperty $chave -Name $k -Value ([int]$Pref[$k]) -Type DWord }
}

# 3.17.0: memória de buscas recentes (últimas 10), para o menu da lupa.
function Get-HistoricoBusca {
    $chave = Join-Path $ChaveReg 'Busca'
    if (-not (Test-Path $chave)) { return @() }
    $v = (Get-ItemProperty $chave -ErrorAction SilentlyContinue).Historico
    if (-not $v) { return @() }
    return @($v)
}

function Add-HistoricoBusca([string]$Termo) {
    $Termo = $Termo.Trim()
    if (-not $Termo -or $Termo.Length -lt 2) { return }
    $chave = Join-Path $ChaveReg 'Busca'
    if (-not (Test-Path $chave)) { New-Item $chave -Force | Out-Null }
    $h = @(Get-HistoricoBusca | Where-Object { $_ -and $_ -ne $Termo })
    $h = @($Termo) + $h
    if ($h.Count -gt 10) { $h = $h[0..9] }
    Set-ItemProperty $chave -Name 'Historico' -Value ([string[]]$h) -Type MultiString
}

function Clear-HistoricoBusca {
    $chave = Join-Path $ChaveReg 'Busca'
    Remove-Item $chave -Recurse -Force -ErrorAction SilentlyContinue
}

# Estado dos avisos por conta (qual marco já foi visto/adiado), amarrado ao pwdLastSet lido do AD:
# se a senha mudar por qualquer meio, o estado é zerado automaticamente.
function Get-Estado {
    $chave = Join-Path $script:ChaveConta 'Estado'
    $e = @{ Senha = ''; Marco = $null; AdiadoAte = [datetime]::MinValue; AdiadoMarco = $null }
    if (Test-Path $chave) {
        $l = Get-ItemProperty $chave
        if ($l.Senha) { $e.Senha = [string]$l.Senha }
        if ("$($l.Marco)" -ne '') { $e.Marco = [int]$l.Marco }
        if ($l.AdiadoAte) { $e.AdiadoAte = [datetime]::FromBinary([int64]$l.AdiadoAte) }
        if ("$($l.AdiadoMarco)" -ne '') { $e.AdiadoMarco = [int]$l.AdiadoMarco }
    }
    return $e
}

function Save-Estado($Estado) {
    $chave = Join-Path $script:ChaveConta 'Estado'
    if (-not (Test-Path $chave)) { New-Item $chave -Force | Out-Null }
    Set-ItemProperty $chave -Name Senha -Value ([string]$Estado.Senha)
    Set-ItemProperty $chave -Name Marco -Value $(if ($null -ne $Estado.Marco) { [string]$Estado.Marco } else { '' })
    Set-ItemProperty $chave -Name AdiadoAte -Value ([string]$Estado.AdiadoAte.ToBinary())
    Set-ItemProperty $chave -Name AdiadoMarco -Value $(if ($null -ne $Estado.AdiadoMarco) { [string]$Estado.AdiadoMarco } else { '' })
}

function Get-Marcos($Pref) {
    # "De N em N dias": validade 60 e intervalo 10 => 50, 40, 30, 20, 10
    $lista = @()
    if ($Pref.IntervaloDias -gt 0) {
        for ($d = $Pref.ValidadeDias - $Pref.IntervaloDias; $d -gt 0; $d -= $Pref.IntervaloDias) { $lista += $d }
    }
    return $lista
}

function Get-MarcoAtual([int]$Dias, [bool]$Expirada, $Pref) {
    if ($Expirada -or ($Pref.DiarioUltimosDias -gt 0 -and $Dias -le $Pref.DiarioUltimosDias)) { return $Dias }   # diário
    return (Get-Marcos $Pref | Where-Object { $Dias -le $_ } | Sort-Object | Select-Object -First 1)
}

function Get-ProximosAvisos([int]$Dias, $Pref) {
    $todos = @(Get-Marcos $Pref)
    if ($Pref.DiarioUltimosDias -gt 0) { $todos += 1..$Pref.DiarioUltimosDias }
    @($todos | Where-Object { $_ -lt $Dias } | Sort-Object -Descending -Unique)
}

function Get-Nivel([int]$Dias, [bool]$Expirada, $Pref) {
    if ($Expirada) { return 4 }                              # octógono vermelho
    if ($Dias -le $Pref.UrgenteDias) { return 3 }            # círculo vermelho "!"
    if ($Dias -le $Pref.AtencaoDias) { return 2 }            # triângulo âmbar
    $primeiro = @(Get-Marcos $Pref) + @($Pref.DiarioUltimosDias) | Measure-Object -Maximum
    if ($Dias -le $primeiro.Maximum) { return 1 }            # círculo azul "i"
    return 0                                                 # verde
}

function Get-CalculoSenha([int64]$Bruto, $Pref, [int64]$ExpiraAD = 0) {
    $agora = Get-Date
    $validade = [math]::Max(1, $Pref.ValidadeDias)
    if ($Bruto -eq 0) { $ultima = $null; $expira = $agora.AddSeconds(-1) }
    else {
        $ultima = [DateTime]::FromFileTime($Bruto); $expira = $ultima.AddDays($Pref.ValidadeDias)
        if ($Pref.UsarVencimentoAD -and $ExpiraAD -gt 0 -and $ExpiraAD -lt [int64]::MaxValue) {
            $expira = [DateTime]::FromFileTime($ExpiraAD)
            $validade = [math]::Max(1, ($expira - $ultima).TotalDays)
        }
    }
    $resta = $expira - $agora
    $expirada = $resta.TotalSeconds -le 0
    $dias = [int][math]::Floor($resta.TotalDays)
    @{
        UltimaTroca = $ultima; Expira = $expira; Dias = $dias; Expirada = $expirada; Obrigatoria = ($Bruto -eq 0)
        Nivel = Get-Nivel $dias $expirada $Pref
        Pct   = [math]::Max(0.0, [math]::Min(1.0, $resta.TotalDays / $validade))
    }
}
#endregion

#region ============================ Active Directory (RSAT ou .NET nativo) ============================
# Modo híbrido:
#   RSAT   -> Get-ADUser / Set-ADAccountPassword -OldPassword -NewPassword (método validado manualmente)
#   Nativo -> System.DirectoryServices (LDAP) e AccountManagement.ChangePassword (já vêm no Windows)
# Nos dois casos: sessão runas /netonly, troca com a senha atual, sem -Reset e sem privilégio administrativo.
$script:ModoAD = 'Nativo'

function Import-ModuloAD {
    Add-Type -AssemblyName System.DirectoryServices, System.DirectoryServices.AccountManagement
    $env:ADPS_LoadDefaultDrive = 0   # evita a tentativa de montar o drive AD: (a estação não está no domínio)
    try {
        Import-Module ActiveDirectory -ErrorAction Stop -WarningAction SilentlyContinue
        $script:ModoAD = 'RSAT'
    } catch {
        $script:ModoAD = 'Nativo'
    }
    return $script:ModoAD
}

function Get-DescricaoModoAD {
    if ($script:ModoAD -eq 'RSAT') { 'RSAT (Get-ADUser / Set-ADAccountPassword)' } else { '.NET nativo (LDAP), sem RSAT' }
}

function ConvertTo-Seguro([string]$Texto) {
    $s = New-Object System.Security.SecureString
    foreach ($ch in $Texto.ToCharArray()) { $s.AppendChar($ch) }
    $s.MakeReadOnly()
    return $s
}

function ConvertTo-LdapSeguro([string]$t) {
    $t -replace '\\', '\5c' -replace '\*', '\2a' -replace '\(', '\28' -replace '\)', '\29' -replace "`0", '\00'
}

function Get-EntradaAD([string]$Servidor, $Credencial = $null) {
    $auth = [System.DirectoryServices.AuthenticationTypes]::Secure -bor
            [System.DirectoryServices.AuthenticationTypes]::Sealing -bor
            [System.DirectoryServices.AuthenticationTypes]::Signing
    $u = $null; $s = $null   # $null (não "") = credenciais da sessão runas /netonly
    if ($Credencial) { $u = $Credencial.UserName; $s = $Credencial.GetNetworkCredential().Password }
    return [System.DirectoryServices.DirectoryEntry]::new("LDAP://$Servidor", $u, $s, $auth)
}

function Find-UsuarioNativo([string]$Servidor, $Credencial, [string[]]$Propriedades) {
    $raiz = Get-EntradaAD $Servidor $Credencial
    try {
        $busca = [System.DirectoryServices.DirectorySearcher]::new($raiz)
        $busca.Filter = '(&(objectCategory=person)(objectClass=user)(sAMAccountName={0}))' -f (ConvertTo-LdapSeguro $Config.Usuario)
        foreach ($p in $Propriedades) { [void]$busca.PropertiesToLoad.Add($p) }
        $r = $busca.FindOne()
        if (-not $r) { throw "Usuário '$($Config.Usuario)' não encontrado no AD ($Servidor)." }
        return $r
    } finally { $raiz.Dispose() }
}

function Get-InfoSenha {
    <# Lê no AD: PasswordLastSet, vencimento oficial, bloqueio e tentativas inválidas. Sem -Credencial usa a sessão runas /netonly. #>
    param($Credencial = $null, [string]$Servidor = $Alvo)
    $expAD = [int64]0; $bloq = $false; $tent = 0; $ultTent = $null; $nome = ''
    if ($script:ModoAD -eq 'RSAT') {
        $p = @{
            Identity = $Config.Usuario; Server = $Servidor; ErrorAction = 'Stop'
            Properties = 'pwdLastSet', 'PasswordNeverExpires', 'DistinguishedName', 'msDS-UserPasswordExpiryTimeComputed', 'LockedOut', 'badPwdCount', 'badPasswordTime', 'DisplayName'
        }
        if ($Credencial) { $p.Credential = $Credencial }
        $u = Get-ADUser @p
        $bruto = [int64]$u.pwdLastSet; $nunca = [bool]$u.PasswordNeverExpires; $dn = [string]$u.DistinguishedName
        if ($null -ne $u.'msDS-UserPasswordExpiryTimeComputed') { $expAD = [int64]$u.'msDS-UserPasswordExpiryTimeComputed' }
        $bloq = [bool]$u.LockedOut
        $tent = [int]$u.badPwdCount
        if ([int64]$u.badPasswordTime -gt 0) { $ultTent = [DateTime]::FromFileTime([int64]$u.badPasswordTime) }
        $nome = [string]$u.DisplayName
    } else {
        try {
            $r = Find-UsuarioNativo $Servidor $Credencial @('pwdLastSet', 'userAccountControl', 'distinguishedName', 'msDS-UserPasswordExpiryTimeComputed',
                                                           'msDS-User-Account-Control-Computed', 'lockoutTime', 'badPwdCount', 'badPasswordTime', 'displayName')
        } catch {
            # se o DC recusar algum atributo calculado, lê só o essencial (o monitor não pode parar por isso)
            if ((Get-TipoErro $_.Exception) -in 'Credencial', 'Bloqueada', 'Expirada', 'Config') { throw }
            Write-Log ('Leitura estendida recusada; usando atributos básicos: ' + (Format-ErroLog $_)) 'AVISO'
            $r = Find-UsuarioNativo $Servidor $Credencial @('pwdLastSet', 'userAccountControl', 'distinguishedName', 'lockoutTime', 'badPwdCount', 'badPasswordTime', 'displayName')
        }
        $v = { param($n) if ($r.Properties[$n].Count) { $r.Properties[$n][0] } else { $null } }
        $bruto = [int64](& $v 'pwdlastset')
        $nunca = [bool]([int](& $v 'useraccountcontrol') -band 0x10000)
        $dn = [string](& $v 'distinguishedname')
        $x = & $v 'msds-userpasswordexpirytimecomputed'; if ($null -ne $x) { $expAD = [int64]$x }
        $uacc = & $v 'msds-user-account-control-computed'
        if ($null -ne $uacc) { $bloq = [bool]([int]$uacc -band 0x10) }
        else { $lt = & $v 'lockouttime'; $bloq = ($null -ne $lt -and [int64]$lt -gt 0) }
        $tent = [int](& $v 'badpwdcount')
        $bt = & $v 'badpasswordtime'; if ($null -ne $bt -and [int64]$bt -gt 0) { $ultTent = [DateTime]::FromFileTime([int64]$bt) }
        $nome = [string](& $v 'displayname')
    }
    $calc = Get-CalculoSenha $bruto $script:Pref $expAD
    [pscustomobject]@{
        UltimaTroca = $calc.UltimaTroca; Chave = [string]$bruto; Expira = $calc.Expira
        DiasRestantes = $calc.Dias; Expirada = $calc.Expirada; TrocaObrigatoria = $calc.Obrigatoria
        NuncaExpira = $nunca; Nivel = $calc.Nivel; Pct = $calc.Pct
        DN = $dn; Servidor = $Servidor; ConsultadoEm = (Get-Date)
        ExpiraAD = $expAD; Bloqueada = $bloq; Tentativas = $tent; UltimaTentativa = $ultTent; NomeExibicao = $nome
    }
}

function Update-InfoCalculo($Info) {
    # Recalcula dias/nível com a data e as preferências atuais, sem consultar o AD.
    $calc = Get-CalculoSenha ([int64]$Info.Chave) $script:Pref ([int64]$Info.ExpiraAD)
    $Info.Expira = $calc.Expira; $Info.DiasRestantes = $calc.Dias; $Info.Expirada = $calc.Expirada
    $Info.Nivel = $calc.Nivel; $Info.Pct = $calc.Pct
}

function Get-CodigosErro($Excecao) {
    $tipos = @(); $codigos = @(); $msgs = @()
    $e = $Excecao
    while ($e) {
        $tipos   += $e.GetType().Name
        $codigos += ('{0:X8}' -f $e.HResult)
        if ($e -is [System.ComponentModel.Win32Exception]) { $codigos += ('W{0}' -f $e.NativeErrorCode) }
        if ($e.PSObject.Properties['ErrorCode'] -and $e.ErrorCode -is [int]) { $codigos += ('{0:X8}' -f $e.ErrorCode) }
        $msgs    += $e.Message
        if ($e.PSObject.Properties['ExtendedErrorMessage'] -and $e.ExtendedErrorMessage) { $msgs += $e.ExtendedErrorMessage }
        $e = $e.InnerException
    }
    [pscustomobject]@{ Tipos = $tipos; Codigos = $codigos; Mensagem = ($msgs -join ' | ') }
}

function Get-TipoErro($Excecao) {
    $x = Get-CodigosErro $Excecao
    if (($x.Codigos -match '^(W1330|W1907|80070532|80070773)$') -or $x.Mensagem -match '(?i)expired|expirou|expirada|data (532|773)') { return 'Expirada' }
    if (($x.Codigos -match '^(W1909|80070775)$') -or $x.Mensagem -match 'data 775') { return 'Bloqueada' }
    if ($x.Tipos -contains 'AuthenticationException' -or $x.Tipos -contains 'InvalidCredentialException' -or ($x.Codigos -match '^(W1326|8007052E)$')) { return 'Credencial' }
    if ($x.Tipos -contains 'ADIdentityNotFoundException' -or $x.Mensagem -match 'não encontrado no AD') { return 'Config' }
    return 'Rede'
}

function Get-PoliticaSenha([string]$Servidor) {
    # Política que vale para a conta: específica (PSO) se legível; senão a padrão do domínio.
    if ($script:ModoAD -eq 'RSAT') {
        $pol = $null; $especifica = $false
        try { $pol = Get-ADUserResultantPasswordPolicy -Identity $Config.Usuario -Server $Servidor -ErrorAction Stop; $especifica = [bool]$pol } catch { }
        if (-not $pol) { try { $pol = Get-ADDefaultDomainPasswordPolicy -Server $Servidor -ErrorAction Stop } catch { } }
        if (-not $pol) { return $null }
        return [pscustomobject]@{
            IdadeMinima = $pol.MinPasswordAge; Tamanho = $pol.MinPasswordLength; Historico = $pol.PasswordHistoryCount
            Complexidade = [bool]$pol.ComplexityEnabled; Especifica = $especifica
        }
    }
    # Nativo: atributos do objeto do domínio (legíveis por qualquer usuário autenticado)
    try {
        $raiz = Get-EntradaAD $Servidor
        try {
            $busca = [System.DirectoryServices.DirectorySearcher]::new($raiz, '(objectClass=*)', [string[]]@('minPwdAge', 'minPwdLength', 'pwdHistoryLength', 'pwdProperties'), [System.DirectoryServices.SearchScope]::Base)
            $r = $busca.FindOne()
        } finally { $raiz.Dispose() }
        if (-not $r) { return $null }
        $val = { param($n) if ($r.Properties[$n].Count) { $r.Properties[$n][0] } else { 0 } }
        return [pscustomobject]@{
            IdadeMinima = [TimeSpan]::FromTicks([math]::Abs([int64](& $val 'minpwdage')))
            Tamanho = [int](& $val 'minpwdlength'); Historico = [int](& $val 'pwdhistorylength')
            Complexidade = [bool]([int](& $val 'pwdproperties') -band 1); Especifica = $false
        }
    } catch { return $null }
}

function Format-Politica($Pol) {
    if (-not $Pol) { return '' }
    $idade = if ($Pol.IdadeMinima.TotalHours -ge 24) { Format-Dias ([int]$Pol.IdadeMinima.TotalDays) } else { "$([int]$Pol.IdadeMinima.TotalHours) h" }
    $origem = if ($Pol.Especifica) { 'política específica da conta' } else { 'política padrão do domínio; pode existir uma política específica não visível para a conta' }
    "Regras ($origem): mínimo de $($Pol.Tamanho) caracteres; não repetir as últimas $($Pol.Historico) senhas; " +
    $(if ($Pol.Complexidade) { 'complexidade exigida (3 de: maiúsculas, minúsculas, números, símbolos; sem o login ou partes do nome); ' } else { '' }) +
    "idade mínima de $idade entre trocas."
}

function Find-Controlador {
    # Fixa um DC para trocar e confirmar no mesmo servidor (evita atraso de replicação).
    if ($Config.Controlador) { return $Config.Controlador }
    try {
        if ($script:ModoAD -eq 'RSAT') {
            $dc = [string]((Get-ADDomainController -Discover -DomainName $Config.Dominio -Service ADWS -ErrorAction Stop).HostName | Select-Object -First 1)
        } else {
            $ctx = New-Object System.DirectoryServices.ActiveDirectory.DirectoryContext('Domain', $Config.Dominio)
            $dc = [System.DirectoryServices.ActiveDirectory.DomainController]::FindOne($ctx).Name
        }
        if ($dc) { return $dc }
    } catch { }
    return $Alvo
}

function Get-UltimaTrocaAD([string]$Servidor) {
    try {
        if ($script:ModoAD -eq 'RSAT') { return (Get-ADUser $Config.Usuario -Server $Servidor -Properties PasswordLastSet -ErrorAction Stop).PasswordLastSet }
        $r = Find-UsuarioNativo $Servidor $null @('pwdLastSet')
        $b = [int64]$r.Properties['pwdlastset'][0]
        if ($b -gt 0) { return [DateTime]::FromFileTime($b) }
    } catch { }
    return $null
}

function Start-ConsultaPoliticaAD {
    <#
      3.16.0: Find-Controlador + Get-PoliticaSenha + Get-UltimaTrocaAD rodavam direto no add_Shown da janela de
      troca — em VPN lenta ou AD fora do ar, a janela TRAVAVA (sem repintar) até cada consulta terminar ou
      estourar o timeout do .NET (bem mais que alguns segundos). Agora rodam num runspace à parte (igual à busca
      de atualização): a janela mostra o aro girando e continua respondendo; nada de senha cruza esse runspace.
    #>
    $nomes = 'Find-Controlador', 'Get-PoliticaSenha', 'Get-UltimaTrocaAD', 'Get-EntradaAD', 'Find-UsuarioNativo', 'ConvertTo-LdapSeguro'
    $defs = [ordered]@{}
    foreach ($n in $nomes) { $defs[$n] = (Get-Command $n -CommandType Function).Definition }
    $ps = [powershell]::Create()
    [void]$ps.AddScript({
        param($Defs, $ConfigObj, $ModoADVal, $AlvoVal)
        Add-Type -AssemblyName System.DirectoryServices, System.DirectoryServices.AccountManagement
        foreach ($k in $Defs.Keys) { Set-Item -Path "Function:\$k" -Value ([scriptblock]::Create($Defs[$k])) -Force }
        $Config = $ConfigObj; $script:ModoAD = $ModoADVal; $Alvo = $AlvoVal
        $dc = Find-Controlador
        $pol = Get-PoliticaSenha $dc
        $ult = Get-UltimaTrocaAD $dc
        return @{ Ok = $true; Dc = $dc; Politica = $pol; Ultima = $ult }
    }).AddArgument($defs).AddArgument($Config).AddArgument($script:ModoAD).AddArgument($Alvo)
    return @{ PS = $ps; Handle = $ps.BeginInvoke(); Inicio = Get-Date }
}

function Receive-ConsultaPoliticaAD($Busca) {
    # $null enquanto não termina; depois, @{ Ok; Dc; Politica; Ultima } ou @{ Ok = $false; Erro }
    if (-not $Busca) { return @{ Ok = $false; Erro = 'Nenhuma consulta em andamento.' } }
    if (-not $Busca.Handle.IsCompleted) {
        if (((Get-Date) - $Busca.Inicio).TotalSeconds -lt 25) { return $null }
        try { $Busca.PS.Stop() } catch { }
        $Busca.PS.Dispose()
        return @{ Ok = $false; Erro = 'Tempo esgotado ao consultar o AD.' }
    }
    try { $r = @($Busca.PS.EndInvoke($Busca.Handle))[0] } catch { $r = @{ Ok = $false; Erro = $_.Exception.Message } }
    finally { $Busca.PS.Dispose() }
    if (-not $r) { $r = @{ Ok = $false; Erro = 'Resposta vazia.' } }
    return $r
}

function Invoke-TrocaNativa([string]$Servidor, [System.Security.SecureString]$Atual, [System.Security.SecureString]$Nova) {
    # AccountManagement: troca com a senha atual (IADsUser.ChangePassword), sem -Reset e sem admin.
    $ctx = New-Object System.DirectoryServices.AccountManagement.PrincipalContext([System.DirectoryServices.AccountManagement.ContextType]::Domain, $Servidor)
    try {
        $up = [System.DirectoryServices.AccountManagement.UserPrincipal]::FindByIdentity($ctx, [System.DirectoryServices.AccountManagement.IdentityType]::SamAccountName, $Config.Usuario)
        if (-not $up) { throw "Usuário '$($Config.Usuario)' não encontrado no AD ($Servidor)." }
        # a API exige texto: a senha só existe em claro durante esta chamada
        $up.ChangePassword((New-Object System.Net.NetworkCredential('', $Atual)).Password, (New-Object System.Net.NetworkCredential('', $Nova)).Password)
        $up.Dispose()
    } finally { $ctx.Dispose() }
}

function Invoke-TrocaSenha {
    <# Troca com a senha atual (sem -Reset, sem admin): Set-ADAccountPassword (RSAT) ou AccountManagement (nativo). #>
    param([System.Security.SecureString]$Atual, [System.Security.SecureString]$Nova, [int]$TamanhoNova)

    $dc = Find-Controlador
    Write-Log "Troca de senha solicitada. Modo: $(Get-DescricaoModoAD). Controlador: $dc"
    $falha = { param($m) Write-Log "Troca de senha não realizada: $m" 'AVISO'; [pscustomobject]@{ Sucesso = $false; Servidor = $dc; Mensagem = $m } }

    # Diagnóstico antes da troca: idade mínima e tamanho (o AD devolve o mesmo erro genérico para tudo).
    $pol = Get-PoliticaSenha $dc
    if ($pol) {
        $ult = Get-UltimaTrocaAD $dc
        if ($ult -and $pol.IdadeMinima.TotalSeconds -gt 0) {
            $libera = $ult + $pol.IdadeMinima
            if ((Get-Date) -lt $libera) {
                return (& $falha ("A senha foi trocada em $($ult.ToString("dd/MM/yyyy 'às' HH:mm")) e a política exige um intervalo mínimo entre trocas. " +
                                  "Você poderá trocar a partir de $($libera.ToString("dd/MM/yyyy 'às' HH:mm")).`r`n(Um reset feito pelo suporte não tem essa restrição.)"))
            }
        }
        if ($pol.Tamanho -gt 0 -and $TamanhoNova -lt $pol.Tamanho) {
            return (& $falha "A nova senha tem $TamanhoNova caracteres; o mínimo exigido é $($pol.Tamanho).")
        }
    }

    try {
        if ($script:ModoAD -eq 'RSAT') {
            Set-ADAccountPassword -Identity $Config.Usuario -Server $dc -OldPassword $Atual -NewPassword $Nova -ErrorAction Stop
        } else {
            Invoke-TrocaNativa $dc $Atual $Nova
        }
        Write-Log "Troca de senha concluída no AD ($dc)."
        Add-Notificacao 'senha' "Senha de $($Config.Usuario) alterada" "Trocada no AD ($dc)." 0 "conta:$($Config.Id)"
        return [pscustomobject]@{ Sucesso = $true; Servidor = $dc; Mensagem = 'OK' }
    } catch {
        $ex = $_.Exception
        Write-Log ('Troca de senha recusada pelo AD: ' + (Format-ErroLog $_)) 'AVISO'
        $x = Get-CodigosErro $ex
        $politica = "O AD recusou a nova senha. O motivo mais provável é o histórico (senha já usada) ou uma regra de complexidade. $(Format-Politica $pol)"
        $msg = if ($x.Tipos -contains 'ADInvalidPasswordException' -or ($x.Codigos -match '^(80070056|W86)$')) {
                   'A senha atual está incorreta.'
               } elseif ($x.Tipos -contains 'ADPasswordComplexityException' -or ($x.Codigos -match '^(800708C5|8007052D|W2245|W1325)$') -or $x.Tipos -contains 'PasswordException') {
                   $politica
               } elseif ($x.Tipos -contains 'UnauthorizedAccessException' -or ($x.Codigos -match '^(80070005|W5)$')) {
                   'Acesso negado: a conta não tem permissão para trocar a própria senha agora.'
               } elseif ($x.Tipos -contains 'ADServerDownException' -or ($x.Codigos -match '^(8007203A|8007054B|80005000)$')) {
                   "Não foi possível contatar o AD ($dc). Verifique a VPN/rede."
               } else {
                   switch (Get-TipoErro $ex) {
                       'Expirada'   { 'A senha já expirou: sem privilégio administrativo não é possível alterá-la por aqui. Procure o suporte de TI.' }
                       'Bloqueada'  { 'A conta está bloqueada. Procure o suporte de TI.' }
                       'Credencial' { 'A sessão de rede não está autenticada (senha incorreta ou já alterada). Use "Reautenticar monitor".' }
                       default      { "Falha ao alterar a senha: $($ex.Message)" }
                   }
               }
        return (& $falha $msg)
    }
}

function Test-NovaSenha([System.Security.SecureString]$Nova, [string]$Servidor) {
    # Confirma no AD autenticando com a nova senha (como o teste manual com um novo runas /netonly).
    foreach ($nome in "$($Config.Dominio)\$($Config.Usuario)", "$($Config.Usuario)@$($Config.Dominio)") {
        try {
            $cred = New-Object System.Management.Automation.PSCredential($nome, $Nova)
            return Get-InfoSenha -Credencial $cred -Servidor $Servidor
        } catch { }
    }
    return $null
}
#endregion

#region ============================ Auto-execução / runas / atalhos ============================
function Get-AutoComando([string]$ModoAlvo, [string]$Extra = '') {
    $proc = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    if ($PSCommandPath -and ($proc -match '(?i)(powershell|powershell_ise|pwsh)\.exe$')) {
        $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        return @{ Arquivo = $ps; Args = ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -Modo {1} {2}' -f $PSCommandPath, $ModoAlvo, $Extra).Trim() }
    }
    return @{ Arquivo = $proc; Args = ('-Modo {0} {1}' -f $ModoAlvo, $Extra).Trim() }   # EXE gerado pelo ps2exe
}

function Test-MonitorAtivo([string]$Id) {
    $m = $null
    if ([System.Threading.Mutex]::TryOpenExisting("$(Get-Prefixo $Id)-Monitor", [ref]$m)) { $m.Dispose(); return $true }
    return $false
}

function Send-Sinal([string]$Id, [string]$Nome) {
    $ev = $null
    if ([System.Threading.EventWaitHandle]::TryOpenExisting("$(Get-Prefixo $Id)-$Nome", [ref]$ev)) { [void]$ev.Set(); $ev.Dispose(); return $true }
    return $false
}

function Start-ViaRunas($C, [string]$AcaoInicial = '', [switch]$Esperar, [switch]$PedirSenha) {
    # 3.14: sem runas.exe nem console. Mantém o nome para os chamadores antigos.
    return (Start-MonitorConta $C $AcaoInicial -PedirSenha:$PedirSenha)
}

function Get-CaminhoAtalhoInicio { Join-Path ([Environment]::GetFolderPath('Startup')) $NomeAtalhoInicio }

function Set-InicioAutomatico([bool]$Ativo) {
    $lnkPath = Get-CaminhoAtalhoInicio
    if (-not $Ativo) { if (Test-Path $lnkPath) { Remove-Item $lnkPath -Force }; return }
    $cmd = Get-AutoComando 'Iniciar'
    $wsh = New-Object -ComObject WScript.Shell
    $lnk = $wsh.CreateShortcut($lnkPath)
    $lnk.TargetPath = $cmd.Arquivo
    $lnk.Arguments = $cmd.Args
    $lnk.WindowStyle = 7
    $lnk.Description = 'Inicia o monitor de senha AD (runas /netonly) no logon'
    $base = if ($PSCommandPath) { Split-Path $PSCommandPath } else { Split-Path $cmd.Arquivo }
    $ico = Join-Path $base 'SenhaAD.ico'
    if (Test-Path $ico) { $lnk.IconLocation = "$ico,0" }
    $lnk.WorkingDirectory = $base
    $lnk.Save()
}
#endregion

#region ============================ Helpers de UI ============================
function Format-Dias([int]$d) { if ([math]::Abs($d) -eq 1) { "$d dia" } else { "$d dias" } }
function Format-Minutos([int]$m) {
    if ($m -lt 60) { return "$m min" }
    $h = [math]::Floor($m / 60.0); $r = $m % 60
    $txtH = if ($h -eq 1) { '1 hora' } else { "$h horas" }
    if ($r -eq 0) { return $txtH } else { return "$txtH $r min" }
}

$script:CacheMedidas = @{}
function Set-TextoRotulo($Rotulo, [string]$Texto, [int]$Larg) {
    # medição de texto em cache: durante o redimensionamento a mesma largura/texto não é medida duas vezes
    if ($Rotulo.Text -ne $Texto) { $Rotulo.Text = $Texto }
    $chave = '{0}|{1}|{2}|{3}|{4}' -f $Larg, $Rotulo.Font.Name, $Rotulo.Font.Size, [int]$Rotulo.Font.Style, $Texto
    $alt = $script:CacheMedidas[$chave]
    if ($null -eq $alt) {
        $flags = [System.Windows.Forms.TextFormatFlags]::WordBreak -bor [System.Windows.Forms.TextFormatFlags]::TextBoxControl
        $alt = [System.Windows.Forms.TextRenderer]::MeasureText($Texto, $Rotulo.Font, (New-Object System.Drawing.Size($Larg, 0)), $flags).Height + 2
        if ($script:CacheMedidas.Count -gt 800) { $script:CacheMedidas.Clear() }
        $script:CacheMedidas[$chave] = $alt
    }
    if ($Rotulo.Width -ne $Larg -or $Rotulo.Height -ne $alt) { $Rotulo.Size = New-Object System.Drawing.Size($Larg, $alt) }
}

function New-Rotulo([string]$Texto, [int]$X, [int]$Y, [int]$Larg, [float]$Tam = 9.75, [string]$Estilo = 'Regular', $CorTexto = $Cor.Texto) {
    $l = New-Object System.Windows.Forms.Label
    $l.Font = New-Object System.Drawing.Font('Segoe UI', $Tam, [System.Drawing.FontStyle]$Estilo)
    $l.ForeColor = $CorTexto
    $l.BackColor = [System.Drawing.Color]::Transparent
    $l.Location = New-Object System.Drawing.Point($X, $Y)
    Set-TextoRotulo $l $Texto $Larg
    return $l
}

function New-Botao([string]$Texto, [int]$X, [int]$Y, [int]$Larg, [switch]$Primario) {
    $b = New-Object SenhaAD.RoundButton
    $b.Text = $Texto
    $b.Radius = D 8
    $b.Location = New-Object System.Drawing.Point($X, $Y)
    $b.Size = New-Object System.Drawing.Size($Larg, (D 34))
    if ($Primario) { $b.Primario() }
    return $b
}

function New-Icone([int]$Nivel, [int]$X, [int]$Y, [int]$Tam = 28) {
    $pb = New-Object System.Windows.Forms.PictureBox
    $pb.Size = New-Object System.Drawing.Size((D $Tam), (D $Tam))
    $pb.Location = New-Object System.Drawing.Point($X, $Y)
    $pb.SizeMode = 'Zoom'; $pb.BackColor = [System.Drawing.Color]::Transparent
    $pb.Image = [SenhaAD.Kit]::Simbolo($Nivel, (D ($Tam * 2)))
    return $pb
}

function New-Fechar([int]$W, [int]$P) {
    # 3.20.0: destaca em vermelho ao passar o mouse (igual ao fechar do Hub) — o "×" solto de antes passava despercebido.
    $tam = D 26
    $x = New-Object System.Windows.Forms.Label
    $x.Size = New-Object System.Drawing.Size($tam, $tam)
    $x.Location = New-Object System.Drawing.Point(($W - $P - $tam + (D 2)), ($P - (D 6)))
    $x.TextAlign = 'MiddleCenter'
    $x.Text = [string][char]0x00D7
    $x.Font = New-Object System.Drawing.Font('Segoe UI', 12)
    $x.ForeColor = $Cor.Suave; $x.BackColor = [System.Drawing.Color]::Transparent
    $x.Cursor = [System.Windows.Forms.Cursors]::Hand
    $x.add_MouseEnter({ $this.BackColor = [System.Drawing.Color]::FromArgb(196, 43, 28); $this.ForeColor = [System.Drawing.Color]::White })
    $x.add_MouseLeave({ $this.BackColor = [System.Drawing.Color]::Transparent; $this.ForeColor = $Cor.Suave })
    $x.add_Click({ $this.FindForm().Close() })
    return $x
}

function New-Campo([string]$Rotulo, [int]$X, [int]$Y, [int]$Larg, $Form, [switch]$Senha, [string]$Valor = '') {
    $l = New-Rotulo $Rotulo $X $Y $Larg 9 'Regular' $Cor.Texto
    $Form.Controls.Add($l)
    $pn = New-Object SenhaAD.RoundPanel
    $pn.Radius = D 8; $pn.Fill = $Cor.Campo
    $pn.Location = New-Object System.Drawing.Point($X, ($l.Bottom + (D 4)))
    $pn.Size = New-Object System.Drawing.Size($Larg, (D 36))
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.BorderStyle = 'None'; $tb.BackColor = $Cor.Campo; $tb.ForeColor = $Cor.Titulo
    $tb.Font = New-Object System.Drawing.Font('Segoe UI', 10.5)
    $tb.UseSystemPasswordChar = [bool]$Senha
    $tb.Text = $Valor
    $tb.Width = $Larg - (D 24)
    $tb.Location = New-Object System.Drawing.Point((D 12), [int](((D 36) - $tb.PreferredHeight) / 2))
    $tb.add_Enter({ $this.Parent.Borda = $Cor.Foco; $this.Parent.Invalidate() })
    $tb.add_Leave({ $this.Parent.Borda = [System.Drawing.Color]::Empty; $this.Parent.Invalidate() })
    $pn.Controls.Add($tb)
    $Form.Controls.Add($pn)
    return @{ Caixa = $tb; Fim = $pn.Bottom; Rotulo = $l; Painel = $pn }
}

function Play-Som([int]$Nivel) {
    if (-not $script:Pref.Som) { return }
    switch ($Nivel) {
        { $_ -ge 3 } { [System.Media.SystemSounds]::Hand.Play(); break }
        2            { [System.Media.SystemSounds]::Exclamation.Play(); break }
        default      { [System.Media.SystemSounds]::Asterisk.Play() }
    }
}

function Set-Centro($Form) {
    # Centraliza no monitor onde está o mouse; em telas pequenas, encolhe e ativa a rolagem.
    $a = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $maxW = $a.Width - (D 24); $maxH = $a.Height - (D 24)
    if ($Form.Width -gt $maxW -or $Form.Height -gt $maxH) {
        $Form.AutoScroll = $true
        $Form.Width = [math]::Min($Form.Width, $maxW); $Form.Height = [math]::Min($Form.Height, $maxH)
    }
    $Form.Location = New-Object System.Drawing.Point(($a.Left + [int](($a.Width - $Form.Width) / 2)), ($a.Top + [int](($a.Height - $Form.Height) / 2)))
}
#endregion

#region ============================ Pop-up de aviso ============================
function Get-ConteudoAviso($Info) {
    $pref = $script:Pref
    $dt = { param($x) if ($x) { $x.ToString("dd/MM/yyyy 'às' HH:mm") } else { '—' } }
    $c = @{
        Nivel = $Info.Nivel; Primario = 'Autorizar renovação agora'; Acao = 'Trocar'
        Secundario = "Lembrar em $($pref.AdiarHoras) h"; AcaoSec = 'Adiar'
    }
    if ($Info.TrocaObrigatoria) {
        $c.Titulo = 'Troca de senha obrigatória'
        $c.Texto  = "O Active Directory marcou a conta $NomeConta para trocar a senha. Autorize a renovação para continuar usando os recursos da rede."
    } elseif ($Info.Expirada) {
        $c.Titulo = 'Senha expirada'
        $c.Texto  = "Pelo cálculo de $($pref.ValidadeDias) dias, a senha da conta $NomeConta venceu em $(& $dt $Info.Expira). Tente renovar agora; se não for possível, procure o suporte de TI."
        $c.Primario = 'Tentar renovar agora'
    } else {
        $quando = switch ($Info.DiasRestantes) {
            0       { "hoje, $($Info.Expira.ToString("'às' HH:mm"))" }
            1       { "amanhã, $($Info.Expira.ToString("'às' HH:mm"))" }
            default { "em $(Format-Dias $Info.DiasRestantes), no dia $(& $dt $Info.Expira)" }
        }
        $c.Titulo = switch ($Info.Nivel) {
            0 { 'Senha em dia' }
            1 { 'Renovação de senha' }
            2 { 'Atenção: senha perto do vencimento' }
            default { 'Urgente: senha vence em breve' }
        }
        if ($Info.Nivel -eq 0) {
            $c.Texto = "A senha da conta $NomeConta é válida por mais $(Format-Dias $Info.DiasRestantes) (até $(& $dt $Info.Expira)). Última troca registrada no Active Directory: $(& $dt $Info.UltimaTroca)."
            $c.Primario = 'Alterar senha mesmo assim'; $c.Secundario = 'Fechar'; $c.AcaoSec = 'Fechar'
        } else {
            $c.Texto = "A senha da conta $NomeConta expira $quando. Última troca registrada no Active Directory: $(& $dt $Info.UltimaTroca). Deseja autorizar a renovação agora?"
        }
    }
    $prox = Get-ProximosAvisos $Info.DiasRestantes $pref
    $linhas = @(
        "Última troca (PasswordLastSet): $(if ($Info.UltimaTroca) { $Info.UltimaTroca.ToString('dd/MM/yyyy HH:mm:ss') } else { 'troca obrigatória' })"
        "Vencimento calculado: $($Info.Expira.ToString('dd/MM/yyyy HH:mm:ss'))  ($($pref.ValidadeDias) dias)"
        "Próximos avisos: $(if ($prox.Count) { ($prox -join ', ') + ' dias restantes' } else { 'diários até a troca' })"
        "Controlador: $($Info.Servidor)  ·  consulta: $($Info.ConsultadoEm.ToString('dd/MM HH:mm'))"
        "Acesso ao AD: $(Get-DescricaoModoAD)"
    )
    if ($Info.NuncaExpira) { $linhas += 'Obs.: a conta tem "A senha nunca expira" marcado no AD.' }
    $e = [int64]$Info.ExpiraAD
    if ($e -gt 0 -and $e -lt [int64]::MaxValue) { $linhas += "Vencimento segundo o AD: $(([DateTime]::FromFileTime($e)).ToString('dd/MM/yyyy HH:mm'))$(if ($pref.UsarVencimentoAD) { ' (em uso)' })" }
    if ($Info.Tentativas -gt 0) { $linhas += "Tentativas com senha errada: $($Info.Tentativas)$(if ($Info.UltimaTentativa) { " (última $($Info.UltimaTentativa.ToString('dd/MM HH:mm')))" })" }
    if ($Info.Bloqueada) { $linhas += 'Conta BLOQUEADA no AD.' }
    $c.Detalhes = $linhas -join "`r`n"
    return $c
}

function Update-LayoutAviso {
    $pop = $script:Pop; $margem = D 20; $y = $pop.Corpo.Bottom
    if ($pop.Detalhes.Visible) { $pop.Detalhes.Top = $y + (D 10); $y = $pop.Detalhes.Bottom }
    $y += D 16
    foreach ($b in $pop.Botoes) { $b.Top = $y; $y += (D 34) + (D 8) }
    $pop.Form.Height = $y - (D 8) + $margem
    $area = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $pop.Form.Location = New-Object System.Drawing.Point(($area.Right - $pop.Form.Width - (D 16)), ($area.Bottom - $pop.Form.Height - (D 16)))
}

function Show-Aviso {
    <#
      Pop-up não-modal no canto inferior direito, no visual do modelo.
      $Conteudo.Marco/Chave (opcionais) ligam o pop-up ao controle de avisos:
        fechar (×/Esc/Fechar) = aviso visto; "Lembrar" = adia; "Autorizar" = abre a troca.
    #>
    param([hashtable]$Conteudo)

    if ($script:Pop -and $script:Pop.Form -and -not $script:Pop.Form.IsDisposed) {
        $script:Pop.Form.Tag.Resultado = 'Substituido'
        $script:Pop.Form.Close()
    }

    $W = D 400; $P = D 20; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 200
    $f.TopMost = $true; $f.ShowInTaskbar = $false; $f.Opacity = 0
    $f.Text = 'Senha AD'
    $f.Tag = @{ Marco = $Conteudo.Marco; Chave = $Conteudo.Chave; Resultado = 'Visto' }

    $ico = New-Icone $Conteudo.Nivel $P ($P - (D 2))
    $f.Controls.Add($ico)
    $tit = New-Rotulo $Conteudo.Titulo ($P + (D 38)) ($P + (D 1)) ($Larg - (D 62)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $f.Controls.Add((New-Fechar $W $P))

    # Corpo com o link "aqui", como no modelo: abre a configuração das notificações.
    $texto = $Conteudo.Texto + ' Você pode personalizar os avisos aqui.'
    $corpo = New-Object System.Windows.Forms.LinkLabel
    $corpo.Font = New-Object System.Drawing.Font('Segoe UI', 9.75)
    $corpo.ForeColor = $Cor.Texto; $corpo.BackColor = [System.Drawing.Color]::Transparent
    $corpo.Location = New-Object System.Drawing.Point($P, ([math]::Max($tit.Bottom, $ico.Bottom) + (D 12)))
    Set-TextoRotulo $corpo $texto $Larg
    $corpo.LinkArea = New-Object System.Windows.Forms.LinkArea(($texto.Length - 5), 4)
    $corpo.LinkColor = $Cor.Titulo; $corpo.ActiveLinkColor = $Cor.Titulo; $corpo.VisitedLinkColor = $Cor.Titulo
    $corpo.LinkBehavior = 'AlwaysUnderline'
    $corpo.add_LinkClicked({ $this.FindForm().Tag.Resultado = 'Config'; $this.FindForm().Close() })
    $f.Controls.Add($corpo)

    $det = New-Rotulo $Conteudo.Detalhes $P 0 $Larg 8.75 'Regular' $Cor.Suave
    $det.Visible = $false
    $f.Controls.Add($det)

    $b1 = New-Botao 'Ver detalhes' $P 0 $Larg
    $b1.add_Click({
        $script:Pop.Detalhes.Visible = -not $script:Pop.Detalhes.Visible
        $this.Text = if ($script:Pop.Detalhes.Visible) { 'Ocultar detalhes' } else { 'Ver detalhes' }
        Update-LayoutAviso
    })
    $b2 = New-Botao $Conteudo.Secundario $P 0 $Larg
    $b2.Tag = $Conteudo.AcaoSec
    $b2.add_Click({ $fm = $this.FindForm(); if ($this.Tag -eq 'Adiar') { $fm.Tag.Resultado = 'Adiar' }; $fm.Close() })
    $b3 = New-Botao $Conteudo.Primario $P 0 $Larg -Primario
    $b3.Tag = $Conteudo.Acao
    $b3.add_Click({ $fm = $this.FindForm(); $fm.Tag.Resultado = $this.Tag; $fm.Close() })
    $f.Controls.AddRange(@($b1, $b2, $b3))

    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_FormClosed({
        $t = $this.Tag
        if ($null -ne $t.Marco -and $t.Resultado -ne 'Substituido') { Write-Log "Aviso do marco $($t.Marco) fechado: $($t.Resultado)" }
        if ($null -ne $t.Marco -and $t.Resultado -ne 'Substituido') {
            $est = Get-Estado
            if ($est.Senha -eq $t.Chave) {
                if ($t.Resultado -eq 'Adiar') {
                    $est.AdiadoAte = (Get-Date).AddHours($script:Pref.AdiarHoras); $est.AdiadoMarco = $t.Marco
                } elseif ($t.Resultado -ne 'Trocar') {
                    $est.Marco = $t.Marco; $est.AdiadoMarco = $null
                }
                Save-Estado $est
            }
        }
        switch ($t.Resultado) {
            'Trocar'       { Invoke-FluxoTroca }
            'Reautenticar' { Restart-Monitor }
            'Config'       { Invoke-FluxoConfig }
        }
    })

    $script:Pop = @{ Form = $f; Corpo = $corpo; Detalhes = $det; Botoes = @($b1, $b2, $b3) }
    Update-LayoutAviso

    $fade = New-Object System.Windows.Forms.Timer
    $fade.Interval = 15
    $fade.add_Tick({
        $fm = $script:Pop.Form
        if (-not $fm -or $fm.IsDisposed) { $this.Stop(); $this.Dispose(); return }
        if ($fm.Opacity -lt 0.97) { $fm.Opacity += 0.08 } else { $fm.Opacity = 0.98; $this.Stop(); $this.Dispose() }
    })

    Play-Som $Conteudo.Nivel
    $f.Show()
    $f.Activate()
    $fade.Start()
}
#endregion

#region ============================ Janela de troca de senha ============================
function Get-TokensNome([string]$Nome) {
    # mesma regra do AD: o nome de exibição é quebrado em vírgula, ponto, hífen, sublinhado, espaço, # e tab; partes com 3+ letras
    if (-not $Nome) { return @() }
    @($Nome -split '[,\.\-_ #\t]' | Where-Object { $_.Length -ge 3 })
}

function Get-ChecagemSenha([string]$Nova, [string]$Conf, [string]$Atual, $Pol, [string]$Login, [string]$NomeExib) {
    $min = if ($Pol -and $Pol.Tamanho -gt 0) { [int]$Pol.Tamanho } else { 8 }
    $classes = 0
    if ($Nova -cmatch '[A-Z]') { $classes++ }
    if ($Nova -cmatch '[a-z]') { $classes++ }
    if ($Nova -match '[0-9]') { $classes++ }
    if ($Nova -match '[^A-Za-z0-9]') { $classes++ }
    $contem = $false
    if ($Nova) {
        if ($Login.Length -ge 3 -and $Nova.IndexOf($Login, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $contem = $true }
        foreach ($tk in Get-TokensNome $NomeExib) { if ($Nova.IndexOf($tk, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $contem = $true } }
    }
    $lista = @(@{ Texto = "Pelo menos $min caracteres ($($Nova.Length))"; Ok = ($Nova.Length -ge $min) })
    if (-not $Pol -or $Pol.Complexidade) { $lista += @{ Texto = '3 de 4 tipos: maiúsculas, minúsculas, números e símbolos'; Ok = ($classes -ge 3) } }
    $lista += @{ Texto = 'Não contém o login nem partes do nome'; Ok = ([bool]$Nova -and -not $contem) }
    $lista += @{ Texto = 'Diferente da senha atual'; Ok = ([bool]$Nova -and $Nova -cne $Atual) }
    $lista += @{ Texto = 'Confirmação confere'; Ok = ([bool]$Nova -and $Nova -ceq $Conf) }
    return $lista
}

function New-SenhaAleatoria([int]$Tamanho, [string[]]$Proibidos) {
    # gerador criptográfico; sem caracteres ambíguos (O 0 I l 1) nem aspas/espaços
    $grupos = @('ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnopqrstuvwxyz', '23456789', '!#$%&*+-=?@_')
    $todos = -join $grupos
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    $sorteio = {
        param([int]$Max)
        $b = New-Object byte[] 1
        do { $rng.GetBytes($b) } while ($b[0] -ge (256 - (256 % $Max)))
        [int]($b[0] % $Max)
    }
    try {
        for ($tent = 0; $tent -lt 100; $tent++) {
            $c = New-Object System.Collections.Generic.List[char]
            foreach ($gr in $grupos) { $c.Add($gr[(& $sorteio $gr.Length)]) }
            while ($c.Count -lt $Tamanho) { $c.Add($todos[(& $sorteio $todos.Length)]) }
            for ($i = $c.Count - 1; $i -gt 0; $i--) { $j = & $sorteio ($i + 1); $tmp = $c[$i]; $c[$i] = $c[$j]; $c[$j] = $tmp }
            $s = -join $c
            $ruim = $false
            foreach ($pr in $Proibidos) { if ($pr -and $pr.Length -ge 3 -and $s.IndexOf($pr, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $ruim = $true } }
            if (-not $ruim) { return $s }
        }
    } finally { $rng.Dispose() }
    return $s
}

function Get-NomeExibicao {
    if ($script:UltimaInfo -and $script:UltimaInfo.NomeExibicao) { return $script:UltimaInfo.NomeExibicao }
    try {
        if ($script:ModoAD -eq 'RSAT') { return [string](Get-ADUser $Config.Usuario -Server $Alvo -Properties DisplayName -ErrorAction Stop).DisplayName }
        $r = Find-UsuarioNativo $Alvo $null @('displayName')
        if ($r.Properties['displayname'].Count) { return [string]$r.Properties['displayname'][0] }
    } catch { }
    return ''
}

function Update-ChecklistTroca {
    $t = $script:Troca
    if (-not $t) { return }
    $itens = Get-ChecagemSenha $t.Nova.Text $t.Conf.Text $t.Atual.Text $t.Politica $Config.Usuario $t.NomeExib
    $todosOk = $true
    for ($i = 0; $i -lt $t.Linhas.Count; $i++) {
        $l = $t.Linhas[$i]
        if ($i -lt $itens.Count) {
            $it = $itens[$i]
            $l.Visible = $true
            $vazio = -not $t.Nova.Text
            $l.Text = [string]$(if ($vazio) { [char]0x2022 } elseif ($it.Ok) { [char]0x2713 } else { [char]0x2717 }) + '  ' + $it.Texto
            $l.ForeColor = if ($vazio) { $Cor.Suave } elseif ($it.Ok) { $Cor.Ok } else { $Cor.Erro }
            if (-not $it.Ok) { $todosOk = $false }
        } else { $l.Visible = $false }
    }
    $okBase = [bool]$t.Atual.Text -and $todosOk -and -not $t.Bloqueio
    if (-not $t.Sucesso) { $t.Ok.Enabled = $okBase }
}

function Show-TrocaSenha {
    <# Janela modal com gerador e checklist ao vivo da política. Retorna $true se a senha foi alterada. #>
    $W = D 440; $P = D 22; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 640
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = "Alterar senha - $NomeConta"
    try { $f.Icon = [SenhaAD.Kit]::ToIcon([SenhaAD.Kit]::Simbolo(1, 32)) } catch { }

    $nivelIco = if ($script:UltimaInfo) { $script:UltimaInfo.Nivel } else { 1 }
    $f.Controls.Add((New-Icone $nivelIco $P ($P - (D 2))))
    $tit = New-Rotulo 'Alterar senha' ($P + (D 38)) ($P + (D 1)) ($Larg - (D 62)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $f.Controls.Add((New-Fechar $W $P))
    $sub = New-Rotulo "Conta $NomeConta" $P ($tit.Bottom + (D 12)) $Larg 9 'Regular' $Cor.Suave
    $f.Controls.Add($sub)

    $c1 = New-Campo 'Senha atual' $P ($sub.Bottom + (D 14)) $Larg $f -Senha
    $c2 = New-Campo 'Nova senha' $P ($c1.Fim + (D 12)) $Larg $f -Senha
    $c3 = New-Campo 'Confirmar nova senha' $P ($c2.Fim + (D 12)) $Larg $f -Senha

    # Gerar / copiar / mostrar
    $y = $c3.Fim + (D 10)
    $bGerar = New-Botao 'Gerar senha forte' $P $y (D 160)
    $bCopiar = New-Botao 'Copiar' ($P + (D 168)) $y (D 86)
    $bCopiar.Enabled = $false
    $chk = New-Object SenhaAD.Toggle
    $chk.Text = 'Mostrar'; $chk.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $chk.Location = New-Object System.Drawing.Point(($P + (D 268)), ($y + (D 5))); $chk.Size = New-Object System.Drawing.Size(($Larg - (D 268)), (D 24))
    $f.Controls.AddRange(@($bGerar, $bCopiar, $chk))

    # Checklist da política (ao vivo)
    $y = $bGerar.Bottom + (D 12)
    $caixa = New-Object SenhaAD.RoundPanel
    $caixa.Radius = D 10; $caixa.Fill = $Cor.Cartao; $caixa.BackColor = $Cor.Cartao
    $caixa.Location = New-Object System.Drawing.Point($P, $y); $caixa.Width = $Larg
    $tituloRegras = New-Rotulo 'REGRAS DA SENHA' (D 12) (D 10) ($Larg - (D 24)) 8 'Bold' $Cor.Suave
    $tituloRegras.BackColor = $Cor.Cartao
    $caixa.Controls.Add($tituloRegras)
    $linhas = @()
    $yy = $tituloRegras.Bottom + (D 4)
    for ($i = 0; $i -lt 5; $i++) {
        $l = New-Rotulo ' ' (D 12) $yy ($Larg - (D 24)) 9 'Regular' $Cor.Suave
        $l.BackColor = $Cor.Cartao
        $caixa.Controls.Add($l); $linhas += $l
        $yy = $l.Bottom + (D 1)
    }
    $info = New-Rotulo 'Lendo a política de senha do domínio...' (D 12) ($yy + (D 4)) ($Larg - (D 24) - (D 20)) 8.5 'Regular' $Cor.Suave
    $info.BackColor = $Cor.Cartao
    $caixa.Controls.Add($info)
    # 3.16.0: aro girando enquanto a política é lida num runspace à parte — ver Start-ConsultaPoliticaAD.
    $spin = New-Object SenhaAD.Spinner
    $spin.Size = New-Object System.Drawing.Size((D 14), (D 14))
    $spin.Location = New-Object System.Drawing.Point(($Larg - (D 26)), ($info.Top + (D 1)))
    $spin.BackColor = $Cor.Cartao
    $spin.Cor = $Cor.Suave
    $spin.Visible = $true
    $caixa.Controls.Add($spin)
    $caixa.Height = $info.Bottom + (D 10)
    $f.Controls.Add($caixa)

    $status = New-Rotulo ' ' $P ($caixa.Bottom + (D 8)) $Larg 9 'Regular' $Cor.Erro
    $f.Controls.Add($status)

    $meia = [int](($Larg - (D 8)) / 2)
    $bCancelar = New-Botao 'Cancelar' $P 0 $meia
    $bOk = New-Botao 'Alterar senha' ($P + $meia + (D 8)) 0 $meia -Primario
    $bOk.Enabled = $false
    $f.Controls.AddRange(@($bCancelar, $bOk))

    $script:Troca = @{
        Form = $f; Atual = $c1.Caixa; Nova = $c2.Caixa; Conf = $c3.Caixa; Status = $status; Larg = $Larg; Ok = $bOk; Cancelar = $bCancelar
        Sucesso = $false; Margem = $P; Linhas = $linhas; Info = $info; Caixa = $caixa; Politica = $null; NomeExib = ''; Bloqueio = $false
        Gerar = $bGerar; Copiar = $bCopiar; Mostrar = $chk; Area = $null
        Spinner = $spin; Busca = $null; TimerPolitica = $null
    }
    $script:Troca.Posicionar = {
        $t = $script:Troca
        $t.Caixa.Height = $t.Info.Bottom + (D 10)
        $t.Status.Top = $t.Caixa.Bottom + (D 8)
        $y = $t.Status.Bottom + (D 10)
        $t.Ok.Top = $y; $t.Cancelar.Top = $y
        $t.Form.Height = $y + (D 34) + $t.Margem
        Set-Centro $t.Form
    }
    & $script:Troca.Posicionar
    Update-ChecklistTroca

    foreach ($tb in $c1.Caixa, $c2.Caixa, $c3.Caixa) { $tb.add_TextChanged({ Update-ChecklistTroca }) }
    $chk.add_CheckedChanged({
        foreach ($tb in $script:Troca.Atual, $script:Troca.Nova, $script:Troca.Conf) { $tb.UseSystemPasswordChar = -not $this.Checked }
    })
    $bGerar.add_Click({
        $t = $script:Troca
        $tam = [math]::Min(32, [math]::Max(16, $(if ($t.Politica) { $t.Politica.Tamanho + 4 } else { 16 })))
        $proib = @($Config.Usuario) + (Get-TokensNome $t.NomeExib)
        $s = New-SenhaAleatoria $tam $proib
        $t.Nova.Text = $s; $t.Conf.Text = $s; $s = $null
        $t.Mostrar.Checked = $true           # a senha gerada precisa ser vista/copiada por você
        $t.Copiar.Enabled = $true
        $t.Status.ForeColor = $Cor.Suave
        Set-TextoRotulo $t.Status 'Senha forte gerada. Copie ou anote antes de confirmar; se a conta tiver senha guardada no painel, ela também será atualizada.' $t.Larg
        & $t.Posicionar
        Write-Log 'Senha gerada na janela de troca (não registrada)'
    })
    $bCopiar.add_Click({
        $t = $script:Troca
        if (-not $t.Nova.Text) { return }
        [System.Windows.Forms.Clipboard]::SetText($t.Nova.Text)
        $t.Area = @{ Hash = (Get-HashTexto $t.Nova.Text); Ate = (Get-Date).AddSeconds(30) }
        $this.Text = 'Copiado ' + [char]0x2713
        $t.Status.ForeColor = $Cor.Ok
        Set-TextoRotulo $t.Status 'Nova senha copiada. A área de transferência será limpa em 30 segundos.' $t.Larg
        & $t.Posicionar
    })
    $tmLimpa = New-Object System.Windows.Forms.Timer
    $tmLimpa.Interval = 1000
    $tmLimpa.add_Tick({
        $t = $script:Troca
        if (-not $t -or -not $t.Area -or (Get-Date) -lt $t.Area.Ate) { return }
        try { if ([System.Windows.Forms.Clipboard]::ContainsText() -and (Get-HashTexto ([System.Windows.Forms.Clipboard]::GetText())) -eq $t.Area.Hash) { [System.Windows.Forms.Clipboard]::Clear() } } catch { }
        $t.Area = $null; $t.Copiar.Text = 'Copiar'
    })
    $tmLimpa.Start()

    $bCancelar.add_Click({ $this.FindForm().Close() })
    $bOk.add_Click({
        $t = $script:Troca
        Update-ChecklistTroca
        if (-not $t.Ok.Enabled) { return }
        $t.Ok.Enabled = $false; $t.Cancelar.Enabled = $false; $t.Gerar.Enabled = $false
        $t.Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $t.Status.ForeColor = $Cor.Suave; Set-TextoRotulo $t.Status 'Alterando a senha no Active Directory...' $t.Larg; & $t.Posicionar
        [System.Windows.Forms.Application]::DoEvents()

        # Senhas convertidas para SecureString antes de chegar ao cmdlet.
        $tam = $t.Nova.Text.Length
        $segAtual = ConvertTo-Seguro $t.Atual.Text
        $segNova  = ConvertTo-Seguro $t.Nova.Text
        $r = Invoke-TrocaSenha -Atual $segAtual -Nova $segNova -TamanhoNova $tam
        if ($r.Sucesso) {
            $t.Sucesso = $true
            $t.Atual.Text = ''; $t.Conf.Text = ''
            if (-not $t.Area) { $t.Nova.Text = '' }   # se foi copiada, deixa visível até fechar para você conferir
            Set-TextoRotulo $t.Status 'Senha alterada. Confirmando com a nova senha...' $t.Larg; & $t.Posicionar
            [System.Windows.Forms.Application]::DoEvents()
            $info = Test-NovaSenha -Nova $segNova -Servidor $r.Servidor
            Write-Log "Validação com a nova senha: $(if ($info) { 'OK' } else { 'sem resposta' })"
            $atualizouCofre = $false
            try {
                $atualizouCofre = Update-SenhaAposTroca $Config.Id (New-Object System.Net.NetworkCredential('', $segNova)).Password
            } catch { Write-Log ('Falha ao atualizar a senha guardada após a troca: ' + (Format-ErroLog $_)) 'ERRO' }
            if ($info) {
                $script:UltimaInfo = $info
                Save-StatusConta 'Trocada' $info
                $msg = "Senha alterada e validada no AD. Nova validade: $($info.Expira.ToString('dd/MM/yyyy HH:mm'))."
            } else {
                $msg = 'Senha alterada. A validação com a nova senha ainda não respondeu (replicação?); confira em instantes pelo Status.'
            }
            if ($atualizouCofre) { $msg += ' A senha guardada no painel também foi atualizada.' }
            if (Test-ContaVinculadaEntra $Config) { $msg += ' Esta conta também é a sua conta Microsoft: Outlook e Teams passam a usar a nova senha em alguns minutos.' }
            $t.Status.ForeColor = $Cor.Ok; Set-TextoRotulo $t.Status $msg $t.Larg
            $t.Ok.Visible = $false
            $t.Cancelar.Text = 'Fechar'; $t.Cancelar.Enabled = $true; $t.Cancelar.Left = $t.Ok.Left
            & $t.Posicionar
        } else {
            $t.Status.ForeColor = $Cor.Erro; Set-TextoRotulo $t.Status $r.Mensagem $t.Larg; & $t.Posicionar
            $t.Cancelar.Enabled = $true; $t.Gerar.Enabled = $true
            Update-ChecklistTroca
        }
        $segAtual.Dispose(); $segNova.Dispose()
        $t.Form.Cursor = [System.Windows.Forms.Cursors]::Default
    })

    $f.AcceptButton = $bOk
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({
        [SenhaAD.Kit]::ProtegerCaptura($this.Handle, $true); $this.Activate(); $script:Troca.Atual.Focus()
        # 3.16.0: política e nome de exibição lidos num runspace à parte — em VPN lenta ou AD fora do ar,
        # isso travava a janela inteira (Find-Controlador/Get-PoliticaSenha eram síncronos no add_Shown).
        # Agora a janela segue respondendo e o aro ao lado do texto mostra que a leitura está em andamento.
        $t = $script:Troca
        $t.NomeExib = Get-NomeExibicao
        $t.Busca = Start-ConsultaPoliticaAD
        $tmPol = New-Object System.Windows.Forms.Timer
        $tmPol.Interval = 120
        $tmPol.add_Tick({
            $t = $script:Troca
            if (-not $t -or -not $t.Spinner) { $this.Stop(); $this.Dispose(); return }
            $t.Spinner.Angulo = ($t.Spinner.Angulo + 30) % 360
            $t.Spinner.Invalidate()
            $r = Receive-ConsultaPoliticaAD $t.Busca
            if ($null -eq $r) { return }
            $this.Stop(); $this.Dispose(); $t.TimerPolitica = $null
            $t.Spinner.Visible = $false
            $txt = @()
            if ($r.Ok -and $r.Politica) {
                $t.Politica = $r.Politica
                $txt += "Histórico: não repetir as últimas $($t.Politica.Historico) senhas (o AD confere ao trocar)."
                if ($r.Ultima -and $t.Politica.IdadeMinima.TotalSeconds -gt 0) {
                    $libera = $r.Ultima + $t.Politica.IdadeMinima
                    if ((Get-Date) -lt $libera) { $t.Bloqueio = $true; $txt += "Idade mínima: só poderá trocar a partir de $($libera.ToString("dd/MM 'às' HH:mm"))." }
                }
                if (-not $t.Politica.Especifica) { $txt += 'Regras da política padrão do domínio.' }
            } else { $txt += 'Não foi possível ler a política do domínio; usando regras usuais (8+ caracteres e complexidade).' }
            $t.Info.ForeColor = if ($t.Bloqueio) { $Cor.Erro } else { $Cor.Suave }
            Set-TextoRotulo $t.Info ($txt -join ' ') ($t.Larg - (D 24) - (D 20))
            & $t.Posicionar
            Update-ChecklistTroca
        })
        $t.TimerPolitica = $tmPol
        $tmPol.Start()
    })
    [void]$f.ShowDialog()
    $tmLimpa.Stop(); $tmLimpa.Dispose()
    $t = $script:Troca
    if ($t.TimerPolitica) { $t.TimerPolitica.Stop(); $t.TimerPolitica.Dispose() }
    if ($t.Busca -and -not $t.Busca.Handle.IsCompleted) { try { $t.Busca.PS.Stop() } catch { }; try { $t.Busca.PS.Dispose() } catch { } }
    if ($t.Area) { try { if ((Get-HashTexto ([System.Windows.Forms.Clipboard]::GetText())) -eq $t.Area.Hash) { [System.Windows.Forms.Clipboard]::Clear() } } catch { } }
    $ok = $t.Sucesso
    $f.Dispose()
    $script:Troca = $null
    return $ok
}
#endregion

#region ============================ Janela de configuração das notificações ============================
function New-Passo([int]$Min, [int]$Max, [int]$Valor, [int]$X, [int]$Y) {
    $pn = New-Object SenhaAD.RoundPanel
    $pn.Radius = D 8; $pn.Fill = $Cor.Campo; $pn.BackColor = $Cor.Campo
    $pn.Location = New-Object System.Drawing.Point($X, $Y)
    $pn.Size = New-Object System.Drawing.Size((D 116), (D 32))

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = "$Valor"; $lbl.TextAlign = 'MiddleCenter'
    $lbl.Font = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $lbl.ForeColor = $Cor.Titulo; $lbl.BackColor = $Cor.Campo
    $lbl.Location = New-Object System.Drawing.Point((D 32), 0); $lbl.Size = New-Object System.Drawing.Size((D 52), (D 32))

    $pn.Tag = @{ Min = $Min; Max = $Max; Valor = $Valor; Rotulo = $lbl }
    foreach ($def in @(@{ T = [string][char]0x2212; X = 3; Passo = -1 }, @{ T = '+'; X = 87; Passo = 1 })) {
        $b = New-Object SenhaAD.RoundButton
        $b.Text = $def.T; $b.Radius = D 6
        $b.Fill = $Cor.Campo; $b.FillHover = $Cor.CampoH
        $b.Font = New-Object System.Drawing.Font('Segoe UI', 11, [System.Drawing.FontStyle]::Bold)
        $b.Location = New-Object System.Drawing.Point((D $def.X), (D 3)); $b.Size = New-Object System.Drawing.Size((D 26), (D 26))
        $b.Tag = $def.Passo
        $b.add_Click({
            $t = $this.Parent.Tag
            $novo = [math]::Min($t.Max, [math]::Max($t.Min, $t.Valor + $this.Tag))
            if ($novo -ne $t.Valor) { $t.Valor = $novo; $t.Rotulo.Text = "$novo"; Update-PreviaConfig }
        })
        $pn.Controls.Add($b)
    }
    $pn.Controls.Add($lbl)
    return $pn
}

function Set-Passo($Painel, [int]$Valor) { $Painel.Tag.Valor = $Valor; $Painel.Tag.Rotulo.Text = "$Valor" }

function Get-PrefDaTela {
    $cf = $script:Cfg
    $p = [ordered]@{}
    foreach ($k in $cf.Passos.Keys) { $p[$k] = [int]$cf.Passos[$k].Tag.Valor }
    $p.Som = [int]$cf.Som.Checked
    $p.UsarVencimentoAD = [int]$cf.VencAD.Checked
    $p.SomInterface = [int]$cf.SomInterface.Checked
    return $p
}

function Invoke-SomInterface {
    <# 3.17.0: feedback sonoro minimalista e opcional (desligado por padrão) ao interagir com play/pause/
       renovar/excluir/revelar senha. Usa o som do sistema, sem arquivo próprio. #>
    if (-not $script:Pref -or -not $script:Pref.SomInterface) { return }
    try { [System.Media.SystemSounds]::Asterisk.Play() } catch { }
}

function Update-PreviaConfig {
    $cf = $script:Cfg
    if (-not $cf) { return }
    $p = Get-PrefDaTela
    $marcos = @(Get-Marcos $p)
    $partes = @()
    if ($marcos.Count) { $partes += "com $(($marcos -join ', ')) dias restantes" }
    if ($p.DiarioUltimosDias -gt 0) { $partes += "diariamente nos últimos $(Format-Dias $p.DiarioUltimosDias)" }
    $txt = if ($partes.Count) { 'Você será avisado ' + ($partes -join ' e ') + '.' } else { 'Nenhum aviso automático configurado (apenas o ícone da bandeja).' }
    $txt += " O AD é consultado ao iniciar e a cada $(Format-Minutos $p.ConsultaMinutos)."
    $txt += " Ícone âmbar com $($p.AtencaoDias) dias ou menos; vermelho com $($p.UrgenteDias) ou menos."
    if ($p.UrgenteDias -gt $p.AtencaoDias) { $txt += ' (O limite vermelho deve ser menor ou igual ao âmbar.)' }
    if ($p.UsarVencimentoAD) { $txt += " Vencimento: o informado pelo AD; a regra de $($p.ValidadeDias) dias fica só como referência." }
    Set-TextoRotulo $cf.Previa $txt $cf.Larg
    & $cf.Posicionar
}

function Show-Configuracoes {
    $pref = Get-Preferencias
    $W = D 460; $P = D 22; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 600
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = 'Configurar notificações - Senha AD'
    try { $f.Icon = [SenhaAD.Kit]::ToIcon([SenhaAD.Kit]::Simbolo(1, 32)) } catch { }

    $f.Controls.Add((New-Icone 1 $P ($P - (D 2))))
    $tit = New-Rotulo 'Configurações de notificações' ($P + (D 38)) ($P + (D 1)) ($Larg - (D 62)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $f.Controls.Add((New-Fechar $W $P))
    $sub = New-Rotulo 'Defina quando e como os avisos de vencimento devem aparecer. Vale para todas as contas monitoradas.' $P ($tit.Bottom + (D 12)) $Larg 9.75 'Regular' $Cor.Texto
    $f.Controls.Add($sub)

    $y = $sub.Bottom + (D 6)
    $passos = [ordered]@{}
    $linhas = @(
        @{ Secao = 'Avisos' }
        @{ Chave = 'ValidadeDias';      Texto = 'Validade da senha (dias)';              Min = 1; Max = 365 }
        @{ Chave = 'IntervaloDias';     Texto = 'Avisar de quantos em quantos dias';     Min = 1; Max = 90 }
        @{ Chave = 'DiarioUltimosDias'; Texto = 'Aviso diário nos últimos (dias)';       Min = 0; Max = 30 }
        @{ Chave = 'AdiarHoras';        Texto = '"Lembrar mais tarde" adia por (horas)'; Min = 1; Max = 72 }
        @{ Secao = 'Ícones de atenção' }
        @{ Chave = 'AtencaoDias';       Texto = 'Âmbar a partir de (dias restantes)';    Min = 0; Max = 90; Nivel = 2 }
        @{ Chave = 'UrgenteDias';       Texto = 'Vermelho a partir de (dias restantes)'; Min = 0; Max = 30; Nivel = 3 }
        @{ Secao = 'Funcionamento' }
        @{ Chave = 'ConsultaMinutos';   Texto = 'Consultar o AD a cada (minutos)';       Min = 5; Max = 720 }
    )
    foreach ($ln in $linhas) {
        if ($ln.Secao) {
            $y += D 14
            $s = New-Rotulo $ln.Secao.ToUpper() $P $y $Larg 8.25 'Bold' $Cor.Suave
            $f.Controls.Add($s); $y = $s.Bottom + (D 4)
            continue
        }
        $xTexto = $P
        if ($ln.Nivel) { $f.Controls.Add((New-Icone $ln.Nivel $P ($y + (D 7)) 18)); $xTexto = $P + (D 26) }
        $rot = New-Rotulo $ln.Texto $xTexto ($y + (D 6)) ($Larg - (D 130) - ($xTexto - $P)) 9.75 'Regular' $Cor.Texto
        $f.Controls.Add($rot)
        $pas = New-Passo $ln.Min $ln.Max ([int]$pref[$ln.Chave]) ($W - $P - (D 116)) $y
        $f.Controls.Add($pas)
        $passos[$ln.Chave] = $pas
        $y += D 40
    }

    $som = New-Object SenhaAD.Toggle
    $som.Text = 'Tocar som nos avisos'; $som.Checked = [bool]$pref.Som
    $som.Location = New-Object System.Drawing.Point($P, $y); $som.Size = New-Object System.Drawing.Size($Larg, (D 28))
    $f.Controls.Add($som); $y += D 34
    $vencAD = New-Object SenhaAD.Toggle
    $vencAD.Text = 'Usar o vencimento informado pelo AD (quando disponível)'; $vencAD.Checked = [bool]$pref.UsarVencimentoAD
    $vencAD.Location = New-Object System.Drawing.Point($P, $y); $vencAD.Size = New-Object System.Drawing.Size($Larg, (D 28))
    $f.Controls.Add($vencAD); $y += D 34
    $somInterface = New-Object SenhaAD.Toggle
    $somInterface.Text = 'Sons minimalistas ao usar os ícones (play, pausar, excluir, revelar...)'; $somInterface.Checked = [bool]$pref.SomInterface
    $somInterface.Location = New-Object System.Drawing.Point($P, $y); $somInterface.Size = New-Object System.Drawing.Size($Larg, (D 28))
    $f.Controls.Add($somInterface); $y += D 34
    $inicio = New-Object SenhaAD.Toggle
    $inicio.Text = 'Iniciar com o Windows'; $inicio.Checked = Test-Path (Get-CaminhoAtalhoInicio)
    $inicio.Location = New-Object System.Drawing.Point($P, $y); $inicio.Size = New-Object System.Drawing.Size($Larg, (D 28))
    $f.Controls.Add($inicio); $y += D 40

    $previaPn = New-Object SenhaAD.RoundPanel
    $previaPn.Radius = D 10; $previaPn.Fill = $Cor.Cartao; $previaPn.BackColor = $Cor.Cartao
    $previaPn.Location = New-Object System.Drawing.Point($P, $y)
    $previaPn.Width = $Larg
    $previa = New-Rotulo ' ' (D 12) (D 10) ($Larg - (D 24)) 9 'Regular' $Cor.Texto
    $previa.BackColor = $Cor.Cartao
    $previaPn.Controls.Add($previa)
    $f.Controls.Add($previaPn)

    $meia = [int](($Larg - (D 8)) / 2)
    $bTestar = New-Botao 'Testar aviso' $P 0 $meia
    $bPadrao = New-Botao 'Restaurar padrão' ($P + $meia + (D 8)) 0 $meia
    $bCancelar = New-Botao 'Cancelar' $P 0 $meia
    $bSalvar = New-Botao 'Salvar' ($P + $meia + (D 8)) 0 $meia -Primario
    $f.Controls.AddRange(@($bTestar, $bPadrao, $bCancelar, $bSalvar))

    $script:Cfg = @{
        Form = $f; Passos = $passos; Som = $som; VencAD = $vencAD; SomInterface = $somInterface; Inicio = $inicio; Previa = $previa; PreviaPn = $previaPn
        Larg = $Larg - (D 24); Margem = $P; Botoes1 = @($bTestar, $bPadrao); Botoes2 = @($bCancelar, $bSalvar); Salvo = $false
    }
    $script:Cfg.Posicionar = {
        $cf = $script:Cfg
        $cf.PreviaPn.Height = $cf.Previa.Bottom + (D 14)
        $yb = $cf.PreviaPn.Bottom + (D 24)
        foreach ($b in $cf.Botoes1) { $b.Top = $yb }
        $yb += D 42
        foreach ($b in $cf.Botoes2) { $b.Top = $yb }
        $cf.Form.Height = $yb + (D 34) + $cf.Margem
        Set-Centro $cf.Form
    }
    $som.add_CheckedChanged({ Update-PreviaConfig })
    $vencAD.add_CheckedChanged({ Update-PreviaConfig })
    Update-PreviaConfig

    $bPadrao.add_Click({
        foreach ($k in $script:Cfg.Passos.Keys) { Set-Passo $script:Cfg.Passos[$k] ([int]$PrefPadrao[$k]) }
        $script:Cfg.Som.Checked = [bool]$PrefPadrao.Som
        $script:Cfg.VencAD.Checked = [bool]$PrefPadrao.UsarVencimentoAD
        $script:Cfg.SomInterface.Checked = [bool]$PrefPadrao.SomInterface
        Update-PreviaConfig
    })
    $bTestar.add_Click({
        $p = Get-PrefDaTela
        $antes = $script:Pref; $script:Pref = $p
        $antesNome = $script:NomeConta
        if (-not $script:NomeConta) { $script:NomeConta = 'conta.exemplo (dominio.local)' }
        $marcos = @(Get-Marcos $p)
        $d = if ($marcos.Count) { $marcos[0] } else { [math]::Max(1, $p.DiarioUltimosDias) }
        $agora = Get-Date
        $info = [pscustomobject]@{
            UltimaTroca = $agora.AddDays(-($p.ValidadeDias - $d)); Chave = ''; Expira = $agora.AddDays($d).AddHours(1)
            DiasRestantes = $d; Expirada = $false; TrocaObrigatoria = $false; NuncaExpira = $false
            Nivel = Get-Nivel $d $false $p; Pct = 0; DN = ''; Servidor = 'teste'; ConsultadoEm = $agora
        }
        $c = Get-ConteudoAviso $info
        $c.Titulo = "$($c.Titulo) (teste)"; $c.Acao = 'Fechar'; $c.AcaoSec = 'Fechar'
        Show-Aviso $c
        $script:Pref = $antes; $script:NomeConta = $antesNome
    })
    $bCancelar.add_Click({ $this.FindForm().Close() })
    $bSalvar.add_Click({
        $p = Get-PrefDaTela
        if ($p.UrgenteDias -gt $p.AtencaoDias) { $p.UrgenteDias = $p.AtencaoDias }
        if ($p.IntervaloDias -ge $p.ValidadeDias) { $p.IntervaloDias = [math]::Max(1, $p.ValidadeDias - 1) }
        Save-Preferencias $p
        try { Set-InicioAutomatico $script:Cfg.Inicio.Checked } catch { }
        $script:Cfg.Salvo = $true
        $this.FindForm().Close()
    })
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    [void]$f.ShowDialog()
    $salvo = $script:Cfg.Salvo
    $f.Dispose()
    $script:Cfg = $null
    if ($salvo) { foreach ($cc in Get-Contas) { [void](Send-Sinal $cc.Id 'Config') } }   # monitores recarregam
    return $salvo
}
#endregion

#region ============================ Busca, ordenação e etiquetas ============================
$PaletaEtiquetas = @(
    [System.Drawing.Color]::FromArgb(59, 130, 246), [System.Drawing.Color]::FromArgb(139, 92, 246), [System.Drawing.Color]::FromArgb(20, 184, 166),
    [System.Drawing.Color]::FromArgb(236, 72, 153), [System.Drawing.Color]::FromArgb(249, 115, 22), [System.Drawing.Color]::FromArgb(6, 182, 212),
    [System.Drawing.Color]::FromArgb(132, 204, 22), [System.Drawing.Color]::FromArgb(234, 179, 8)
)
$ColunasOrdenaveis = 'Usuario', 'Dominio', 'Etiqueta', 'UltimaTroca', 'Vencimento', 'Validade', 'Situacao'

function Get-CoresEtiquetasPersonalizadas {
    # 3.18.0: cores de etiqueta escolhidas manualmente (nome -> "#RRGGBB"), gravadas no registro.
    $chave = Join-Path $ChaveReg 'Etiquetas'
    $m = @{}
    if (Test-Path $chave) {
        $p = Get-ItemProperty $chave
        foreach ($prop in $p.PSObject.Properties) {
            if ($prop.Name -in 'PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider') { continue }
            $m[$prop.Name] = [string]$prop.Value
        }
    }
    return $m
}

function Set-CorEtiqueta([string]$Nome, [System.Drawing.Color]$Cor) {
    $chave = Join-Path $ChaveReg 'Etiquetas'
    if (-not (Test-Path $chave)) { New-Item $chave -Force | Out-Null }
    $hex = '#{0:X2}{1:X2}{2:X2}' -f $Cor.R, $Cor.G, $Cor.B
    Set-ItemProperty $chave -Name $Nome -Value $hex
}

function Clear-CorEtiqueta([string]$Nome) {
    $chave = Join-Path $ChaveReg 'Etiquetas'
    if (Test-Path $chave) { Remove-ItemProperty $chave -Name $Nome -ErrorAction SilentlyContinue }
}

function Get-CorEtiqueta([string]$Nome) {
    $pers = Get-CoresEtiquetasPersonalizadas
    if ($pers.ContainsKey($Nome)) {
        try { return [System.Drawing.ColorTranslator]::FromHtml($pers[$Nome]) } catch { }
    }
    $s = 0
    foreach ($ch in $Nome.ToLower().ToCharArray()) { $s += [int]$ch }
    return $PaletaEtiquetas[$s % $PaletaEtiquetas.Count]
}

function Show-EscolherCorEtiqueta([string]$Nome) {
    if (-not $Nome) { return }
    $d = New-Object System.Windows.Forms.ColorDialog
    $d.Color = Get-CorEtiqueta $Nome
    $d.FullOpen = $true
    if ($d.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    Set-CorEtiqueta $Nome $d.Color
    Set-MensagemHub "Cor da etiqueta ""$Nome"" atualizada." $Cor.Ok
    Update-TabelaHub -Forcar
}

function Get-Etiquetas {
    # 3.20.0: inclui também as etiquetas "cadastradas" em Configurações (com cor escolhida) mesmo sem nenhuma
    # conta usando ainda — antes só apareciam etiquetas já aplicadas a alguma conta.
    $usadas = @(Get-Contas | ForEach-Object { $_.Etiqueta } | Where-Object { $_ })
    $catalogo = @((Get-CoresEtiquetasPersonalizadas).Keys)
    @($usadas + $catalogo | Where-Object { $_ } | Sort-Object -Unique)
}

function Get-ContagemEtiqueta([string]$Nome) { @(Get-Contas | Where-Object { $_.Etiqueta -eq $Nome }).Count }

function Remove-EtiquetaCatalogo([string]$Nome) {
    # só "esquece" a etiqueta (tira a cor cadastrada) se nenhuma conta estiver usando-a de verdade
    if ((Get-ContagemEtiqueta $Nome) -gt 0) { return $false }
    Clear-CorEtiqueta $Nome
    return $true
}

function Set-EtiquetaConta([string]$Id, [string]$Etiqueta) {
    $c = Get-Conta $Id
    if (-not $c) { return }
    $c.Etiqueta = "$Etiqueta".Trim()
    Save-Conta $c
    Write-Log "Etiqueta de ${Id}: '$($c.Etiqueta)'"
    Set-MensagemHub $(if ($c.Etiqueta) { "Etiqueta ""$($c.Etiqueta)"" aplicada a $($c.Usuario)." } else { "Etiqueta removida de $($c.Usuario)." }) $Cor.Ok
    Update-TabelaHub -Forcar
}

function Show-EntradaTexto([string]$Titulo, [string]$Texto, [string]$Valor = '', [string]$Ok = 'Salvar') {
    $W = D 400; $P = D 22; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 240
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = $Titulo
    $f.Controls.Add((New-Icone 1 $P ($P - (D 2))))
    $tit = New-Rotulo $Titulo ($P + (D 38)) ($P + (D 1)) ($Larg - (D 38)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $txt = New-Rotulo $Texto $P ([math]::Max($tit.Bottom, $P + (D 28)) + (D 10)) $Larg 9.5 'Regular' $Cor.Texto
    $f.Controls.Add($txt)
    $c1 = New-Campo '' $P ($txt.Bottom + (D 4)) $Larg $f -Valor $Valor
    $meia = [int](($Larg - (D 8)) / 2)
    $y = $c1.Fim + (D 16)
    $bNao = New-Botao 'Cancelar' $P $y $meia
    $bSim = New-Botao $Ok ($P + $meia + (D 8)) $y $meia -Primario
    $f.Controls.AddRange(@($bNao, $bSim))
    $f.Height = $bSim.Bottom + $P
    Set-Centro $f
    $script:Entrada = @{ Caixa = $c1.Caixa; Resultado = $null }
    $bNao.add_Click({ $this.FindForm().Close() })
    $bSim.add_Click({ $script:Entrada.Resultado = $script:Entrada.Caixa.Text; $this.FindForm().Close() })
    $f.AcceptButton = $bSim
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate(); $script:Entrada.Caixa.Focus(); $script:Entrada.Caixa.SelectAll() })
    [void]$f.ShowDialog()
    $r = $script:Entrada.Resultado
    $f.Dispose(); $script:Entrada = $null
    return $r
}

function New-ImagemCor($Cor, [int]$Tam = 12) {
    $b = New-Object System.Drawing.Bitmap (D $Tam), (D $Tam)
    $g = [System.Drawing.Graphics]::FromImage($b)
    $g.SmoothingMode = 'AntiAlias'
    $br = New-Object System.Drawing.SolidBrush $Cor
    $g.FillEllipse($br, 1, 1, (D ($Tam - 2)), (D ($Tam - 2)))
    $br.Dispose(); $g.Dispose()
    return $b
}

function Add-MenuEtiqueta($Menu, [string]$Id) {
    # submenu "Etiqueta" no botão direito da linha
    $c = Get-Conta $Id
    $sub = New-Object System.Windows.Forms.ToolStripMenuItem('Etiqueta')
    foreach ($e in Get-Etiquetas) {
        $it = New-Object System.Windows.Forms.ToolStripMenuItem($e)
        $it.Image = New-ImagemCor (Get-CorEtiqueta $e)
        $it.Checked = ($c.Etiqueta -eq $e)
        $it.Tag = "$Id|$e"
        $it.add_Click({ $pp = $this.Tag -split '\|', 2; Set-EtiquetaConta $pp[0] $pp[1] })
        [void]$sub.DropDownItems.Add($it)
    }
    if ($sub.DropDownItems.Count) { [void]$sub.DropDownItems.Add('-') }
    $nova = $sub.DropDownItems.Add('Nova etiqueta…'); $nova.Tag = $Id
    $nova.add_Click({
        $v = Show-EntradaTexto 'Nova etiqueta' 'Nome da etiqueta (ex.: pessoal, serviço, admin):' '' 'Aplicar'
        if ($v -and $v.Trim()) { Set-EtiquetaConta $this.Tag $v }
    })
    if ($c.Etiqueta) { $sem = $sub.DropDownItems.Add('Remover etiqueta'); $sem.Tag = $Id; $sem.add_Click({ Set-EtiquetaConta $this.Tag '' }) }
    [void]$Menu.Items.Add($sub)
}

function Show-MenuEtiquetaLinha([string]$Id) {
    <# 3.16.0: clique na própria coluna Etiqueta — navegar pela etiqueta atual, trocar para outra ou criar nova. #>
    $c = Get-Conta $Id
    if (-not $c) { return }
    $m = New-Object System.Windows.Forms.ContextMenuStrip
    if ($c.Etiqueta) {
        $nav = $m.Items.Add("Ver todas com ""$($c.Etiqueta)"""); $nav.Image = New-ImagemCor (Get-CorEtiqueta $c.Etiqueta)
        $nav.Font = New-Object System.Drawing.Font($nav.Font, [System.Drawing.FontStyle]::Bold)
        $nav.add_Click({ Set-FiltroEtiqueta $c.Etiqueta }.GetNewClosure())
        [void]$m.Items.Add('-')
    }
    foreach ($e in @(Get-Etiquetas | Where-Object { $_ -ne $c.Etiqueta })) {
        $it = $m.Items.Add($e); $it.Image = New-ImagemCor (Get-CorEtiqueta $e); $it.Tag = $e
        $it.add_Click({ Set-EtiquetaConta $Id $this.Tag }.GetNewClosure())
    }
    if ($m.Items.Count -gt 0 -and (Get-Etiquetas | Where-Object { $_ -ne $c.Etiqueta }).Count -gt 0) { [void]$m.Items.Add('-') }
    $nova = $m.Items.Add('Nova etiqueta…')
    $nova.add_Click({
        $v = Show-EntradaTexto 'Nova etiqueta' 'Nome da etiqueta (ex.: pessoal, serviço, admin):' '' 'Aplicar'
        if ($v -and $v.Trim()) { Set-EtiquetaConta $Id $v }
    }.GetNewClosure())
    if ($c.Etiqueta) { $sem = $m.Items.Add('Remover etiqueta'); $sem.add_Click({ Set-EtiquetaConta $Id '' }.GetNewClosure()) }
    if ($c.Etiqueta) {
        [void]$m.Items.Add('-')
        $cor = $m.Items.Add("Cor de ""$($c.Etiqueta)""…")
        $cor.add_Click({ Show-EscolherCorEtiqueta $c.Etiqueta }.GetNewClosure())
    }
    $m.Show([System.Windows.Forms.Cursor]::Position)
}

function Show-MenuFiltroEtiqueta {
    $h = $script:Hub
    $m = New-Object System.Windows.Forms.ContextMenuStrip
    $todas = $m.Items.Add('Todas as etiquetas'); $todas.Tag = ''
    $todas.add_Click({ Set-FiltroEtiqueta '' })
    if (-not $h.FiltroEtiqueta) { $todas.Font = New-Object System.Drawing.Font($todas.Font, [System.Drawing.FontStyle]::Bold) }
    $lista = Get-Etiquetas
    if ($lista.Count) { [void]$m.Items.Add('-') }
    foreach ($e in $lista) {
        $it = $m.Items.Add($e); $it.Tag = $e; $it.Image = New-ImagemCor (Get-CorEtiqueta $e)
        if ($h.FiltroEtiqueta -eq $e) { $it.Font = New-Object System.Drawing.Font($it.Font, [System.Drawing.FontStyle]::Bold) }
        $it.add_Click({ Set-FiltroEtiqueta $this.Tag })
    }
    [void]$m.Items.Add('-')
    $sem = $m.Items.Add('Sem etiqueta'); $sem.add_Click({ Set-FiltroEtiqueta '(sem)' })
    if (-not $lista.Count) { $dica = $m.Items.Add('Use o botão direito numa conta > Etiqueta'); $dica.Enabled = $false }
    # 3.17.0: sem botão próprio na barra — o menu abre ancorado no ⋯ "Mais", de onde este filtro é chamado.
    $b = $h.Ferramentas
    $m.Show($b, (New-Object System.Drawing.Point(0, $b.Height)))
}

function Invoke-BuscaHub([string]$Texto) {
    $h = $script:Hub
    $h.CaixaBusca.Text = $Texto
    $h.CaixaBusca.Focus()
}

# 3.17.0: menu da lupa — busca recente com memória e filtros inteligentes (status:/etiqueta:).
function Show-MenuBusca {
    $h = $script:Hub
    $m = New-Object System.Windows.Forms.ContextMenuStrip
    $rec = Get-HistoricoBusca
    if ($rec.Count) {
        $t = $m.Items.Add('Buscas recentes'); $t.Enabled = $false
        foreach ($termo in $rec) {
            $it = $m.Items.Add($termo); $it.Tag = $termo
            $it.add_Click({ Invoke-BuscaHub $this.Tag })
        }
        [void]$m.Items.Add('-')
        [void]$m.Items.Add('Limpar histórico', $null, { Clear-HistoricoBusca })
    }
    $t2 = $m.Items.Add('Filtros rápidos'); $t2.Enabled = $false
    [void]$m.Items.Add('Com problema', $null, { Invoke-BuscaHub 'status:erro' })
    [void]$m.Items.Add('Em atenção', $null, { Invoke-BuscaHub 'status:atencao' })
    [void]$m.Items.Add('Parados', $null, { Invoke-BuscaHub 'status:parado' })
    [void]$m.Items.Add('Sem etiqueta', $null, { Invoke-BuscaHub 'etiqueta:(sem)' })
    if ($h.CaixaBusca.Text) { [void]$m.Items.Add('-'); [void]$m.Items.Add('Limpar busca', $null, { Invoke-BuscaHub '' }) }
    $m.Show($h.Busca, (New-Object System.Drawing.Point(0, $h.Busca.Height)))
}

function Set-FiltroEtiqueta([string]$Etiqueta) {
    $h = $script:Hub
    $h.FiltroEtiqueta = $Etiqueta
    $h.Filtro.Text = switch ($Etiqueta) { '' { 'Etiquetas ' + [char]0x25BE } '(sem)' { 'Sem etiqueta ' + [char]0x25BE } default { "$Etiqueta " + [char]0x25BE } }
    $h.Filtro.Invalidate()
    Update-TabelaHub -Forcar
}

function Get-OrdemHub {
    $k = Join-Path $ChaveReg 'Janela'
    if (Test-Path $k) { $p = Get-ItemProperty $k; if ($p.OrdemColuna -in $ColunasOrdenaveis) { return @{ Coluna = [string]$p.OrdemColuna; Desc = [bool][int]$p.OrdemDesc } } }
    return @{ Coluna = ''; Desc = $false }
}

function Save-OrdemHub {
    $k = Join-Path $ChaveReg 'Janela'
    if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null }
    Set-ItemProperty $k -Name OrdemColuna -Value ([string]$script:Hub.Ordem.Coluna)
    Set-ItemProperty $k -Name OrdemDesc -Value ([int]$script:Hub.Ordem.Desc) -Type DWord
}

function Set-OrdemHub([string]$Coluna) {
    # clique no título: crescente -> decrescente -> sem ordenação
    $o = $script:Hub.Ordem
    if ($o.Coluna -ne $Coluna) { $o.Coluna = $Coluna; $o.Desc = $false }
    elseif (-not $o.Desc) { $o.Desc = $true }
    else { $o.Coluna = ''; $o.Desc = $false }
    Save-OrdemHub
    Update-TabelaHub -Forcar
}
#endregion

#region ============================ Painel (Hub) ============================
function Get-SituacaoTexto($C, [bool]$Ativo) {
    if ($C.Tipo -eq 'Microsoft') { return @('Conta Microsoft · PIM e senha no navegador', [System.Drawing.Color]::FromArgb(96, 165, 250)) }
    if (-not $Ativo) { if ($C.Monitorar) { return @('Parado', $Cor.Suave) } else { return @('Não monitorada', $Cor.Suave) } }
    $quando = if ($C.ConsultadoEm) { ' · ' + $C.ConsultadoEm.ToString('dd/MM HH:mm') } else { '' }
    if ($C.Situacao -eq 'OK' -and $C.Bloqueada) { return @('Conta bloqueada no AD', $Cor.Erro) }
    if ($C.Situacao -eq 'OK' -and $C.Tentativas -gt 0) { return @("Monitorando · $($C.Tentativas) tentativa(s) inválida(s)", $Cor.Alerta) }
    switch ($C.Situacao) {
        'OK'      { return @("Monitorando$quando", $Cor.Ok) }
        'Trocada' { return @('Senha trocada · reautenticar', $Cor.Alerta) }
        'Rede'    { return @('AD indisponível (VPN?)', $Cor.Alerta) }
        { $_ -in 'Credencial', 'Bloqueada', 'Expirada' } { return @('Pausado · reautenticar', $Cor.Erro) }
        default   { return @('Iniciando...', $Cor.Suave) }
    }
}

function Update-TabelaHub([switch]$Forcar) {
    $h = $script:Hub
    if (-not $h) { return }
    if ($h.Grade -and $h.Grade.IsCurrentCellInEditMode) { return }   # não atrapalha quem está editando
    $pref = Get-Preferencias
    $pAt = $pref.AtencaoDias / [math]::Max(1, $pref.ValidadeDias)
    $pUr = $pref.UrgenteDias / [math]::Max(1, $pref.ValidadeDias)
    $busca = if ($h.CaixaBusca) { $h.CaixaBusca.Text.Trim() } else { '' }
    # 3.17.0: filtros inteligentes por prefixo (status:erro|atencao|ok|parado, etiqueta:nome) antes do texto livre.
    $buscaStatus = $null; $buscaEtiqueta = $null; $buscaTexto = $busca
    if ($busca -match '(?i)^status:(\S+)\s*(.*)$') { $buscaStatus = $matches[1].ToLowerInvariant(); $buscaTexto = $matches[2].Trim() }
    elseif ($busca -match '(?i)^etiqueta:(\S+)\s*(.*)$') { $buscaEtiqueta = $matches[1]; $buscaTexto = $matches[2].Trim() }
    $filtro = [string]$h.FiltroEtiqueta
    $todas = @(Get-Contas)
    $h.DicasVenc = @{}

    $linhas = foreach ($c in $todas) {
        if ($filtro -eq '(sem)' -and $c.Etiqueta) { continue }
        if ($filtro -and $filtro -ne '(sem)' -and $c.Etiqueta -ne $filtro) { continue }
        $ativo = Test-MonitorAtivo $c.Id
        $prog = [SenhaAD.Progresso]::new()
        $chaveUlt = [datetime]::MinValue; $chaveVenc = [datetime]::MaxValue; $chaveDias = 999999
        if ($c.PwdLastSet) {
            $calc = Get-CalculoSenha ([int64]$c.PwdLastSet) $pref ([int64]$c.ExpiraAD)
            $ult  = if ($calc.UltimaTroca) { $calc.UltimaTroca.ToString('dd/MM/yyyy') } else { 'Troca obrigatória' }
            $venc = $calc.Expira.ToString('dd/MM/yyyy')
            if ($calc.UltimaTroca) { $chaveUlt = $calc.UltimaTroca }
            $chaveVenc = $calc.Expira; $chaveDias = $calc.Dias
            # vencimento oficial do AD x regra de N dias: marca com * quando divergem
            $exp = [int64]$c.ExpiraAD
            if ($exp -gt 0 -and $exp -lt [int64]::MaxValue -and $calc.UltimaTroca) {
                $dataAD = [DateTime]::FromFileTime($exp)
                $dataRegra = $calc.UltimaTroca.AddDays($pref.ValidadeDias)
                if ([math]::Abs(($dataAD - $dataRegra).TotalHours) -ge 24) {
                    $venc += ' *'
                    $usada = if ($pref.UsarVencimentoAD) { 'em uso: AD' } else { "em uso: regra de $($pref.ValidadeDias) dias" }
                    $h.DicasVenc[$c.Id] = "Vencimento segundo o AD: $($dataAD.ToString('dd/MM/yyyy HH:mm')) · pela regra de $($pref.ValidadeDias) dias: $($dataRegra.ToString('dd/MM/yyyy HH:mm')) ($usada; ajuste em Notificações)"
                }
            } elseif ($exp -eq [int64]::MaxValue) { $h.DicasVenc[$c.Id] = 'Segundo o AD, a senha desta conta nunca expira.' }
            $prog.Pct = $calc.Pct
            $prog.Texto = if ($calc.Expirada) { 'Expirada' } else { "$(Format-Dias $calc.Dias) · $([int][math]::Round($calc.Pct * 100))%" }
            $prog.Cor = [SenhaAD.Cores]::Progresso($calc.Pct, $pAt, $pUr)
        } else {
            $ult = '—'; $venc = '—'
            $prog.Pct = -1; $prog.Texto = 'sem leitura'; $prog.Cor = $Cor.Suave
        }
        $sit = Get-SituacaoTexto $c $ativo
        if ($buscaStatus) {
            $okStatus = switch ($buscaStatus) {
                'erro' { $sit[1] -eq $Cor.Erro }
                'atencao' { $sit[1] -eq $Cor.Alerta }
                'ok' { $sit[1] -eq $Cor.Ok }
                'parado' { -not $ativo }
                default { $true }
            }
            if (-not $okStatus) { continue }
        }
        if ($buscaEtiqueta) {
            if ($buscaEtiqueta -eq '(sem)') { if ($c.Etiqueta) { continue } }
            elseif ($c.Etiqueta -ne $buscaEtiqueta) { continue }
        }
        if ($buscaTexto) {
            $alvoBusca = '{0} {1} {2} {3}' -f $c.Usuario, $c.Dominio, $c.Etiqueta, $sit[0]
            if ($alvoBusca.IndexOf($buscaTexto, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        }
        $acao = [SenhaAD.Acoes]::new()
        $acao.Ativo = $ativo
        $acao.Microsoft = ($c.Tipo -eq 'Microsoft')
        $et = [SenhaAD.Etiqueta]::new()
        $et.Texto = [string]$c.Etiqueta
        if ($et.Texto) { $et.Cor = Get-CorEtiqueta $et.Texto }
        $seg = [SenhaAD.Segredo]::new()
        $seg.Tem = [bool]($c.SenhaCifrada -or $c.SenhaPendente)
        if ($seg.Tem -and $h.Reveladas -and $h.Reveladas.ContainsKey($c.Id)) {
            $seg.Revelado = $true
            try { $seg.Texto = Get-SenhaConta $c.Id } catch { $seg.Texto = '(cofre bloqueado)' }
        }
        @{
            Id = $c.Id
            Valores = @([bool]$c.Monitorar, $c.Usuario, $c.Dominio, $et, $seg, $ult, $venc, $prog, $sit[0], $acao)
            CorSit = $sit[1]
            Chaves = @{ Usuario = $c.Usuario.ToLower(); Dominio = $c.Dominio.ToLower(); Etiqueta = $(if ($c.Etiqueta) { $c.Etiqueta.ToLower() } else { [string][char]0xFFFF })
                        UltimaTroca = $chaveUlt; Vencimento = $chaveVenc; Validade = $chaveDias; Situacao = $sit[0] }
            Assinatura = '{0}|{1}|{2}|{3}|{4}|{5}|{6}|S{7}|R{8}|E{9}|V{10}|T{11}' -f $c.Id, $c.Monitorar, $c.Usuario, $c.Dominio, $ult, $prog.Texto, $sit[0], $seg.Tem, $seg.Revelado, $c.Etiqueta, $venc, $c.Tipo
        }
    }
    $linhas = @($linhas)
    $o = $h.Ordem
    if ($o -and $o.Coluna) { $linhas = @($linhas | Sort-Object -Property @{ Expression = { $_.Chaves[$o.Coluna] }; Descending = [bool]$o.Desc }, @{ Expression = { $_.Chaves.Usuario } }) }
    $assin = (@("B:$busca|F:$filtro|O:$($o.Coluna)$($o.Desc)") + ($linhas | ForEach-Object { $_.Assinatura })) -join "`n"
    if (-not $Forcar -and $assin -eq $h.Assinatura) { return }
    $h.Assinatura = $assin

    $g = $h.Grade
    $selId = if ($g.CurrentRow) { $g.CurrentRow.Tag } else { $h.Selecionado }
    $idsNovos = (@($linhas | ForEach-Object { $_.Id })) -join '|'
    $idsAtuais = (@($g.Rows | ForEach-Object { [string]$_.Tag })) -join '|'
    if (-not $h.AssinLinha) { $h.AssinLinha = @{} }
    $h.Carregando = $true
    try {
        if (-not $Forcar -and $g.Rows.Count -eq $linhas.Count -and $idsNovos -eq $idsAtuais) {
            # mesma ordem: só reescreve as linhas que mudaram (sem apagar/recriar a tabela = sem piscar)
            for ($i = 0; $i -lt $linhas.Count; $i++) {
                $l = $linhas[$i]
                if ($h.AssinLinha[$l.Id] -eq $l.Assinatura) { continue }
                $linha = $g.Rows[$i]
                for ($k = 0; $k -lt $l.Valores.Count; $k++) { $linha.Cells[$k].Value = $l.Valores[$k] }
                $linha.Cells['Situacao'].Style.ForeColor = $l.CorSit
                $linha.Cells['Situacao'].Style.SelectionForeColor = $l.CorSit
                $h.AssinLinha[$l.Id] = $l.Assinatura
                $g.InvalidateRow($i)
            }
        } else {
            $g.SuspendLayout()
            try {
                $g.Rows.Clear()
                $h.AssinLinha = @{}
                foreach ($l in $linhas) {
                    $i = $g.Rows.Add([object[]]$l.Valores)
                    $g.Rows[$i].Tag = $l.Id
                    $g.Rows[$i].Cells['Situacao'].Style.ForeColor = $l.CorSit
                    $g.Rows[$i].Cells['Situacao'].Style.SelectionForeColor = $l.CorSit
                    $h.AssinLinha[$l.Id] = $l.Assinatura
                }
            } finally { $g.ResumeLayout() }
            $g.ClearSelection()
            foreach ($r in $g.Rows) { if ($r.Tag -eq $selId) { $r.Selected = $true; $g.CurrentCell = $r.Cells['Usuario'] } }
        }
        foreach ($col in $g.Columns) {
            if ($col.SortMode -ne 'NotSortable') {
                $col.HeaderCell.SortGlyphDirection = if ($o -and $o.Coluna -eq $col.Name) { if ($o.Desc) { 'Descending' } else { 'Ascending' } } else { 'None' }
            }
        }
    } finally { $h.Carregando = $false }
    if ($todas.Count -eq 0) { $h.Vazio.Text = 'Nenhuma conta cadastrada. Clique em "+ Nova conta" para começar.' }
    else { $h.Vazio.Text = 'Nenhuma conta encontrada com a busca ou o filtro atual.' }
    $h.Vazio.Visible = ($linhas.Count -eq 0)
    if ($h.Vazio.Visible -and $h.Caixa) {
        Set-TextoRotulo $h.Vazio $h.Vazio.Text ([math]::Max((D 100), $h.Caixa.Width - (D 40)))
        $h.Vazio.Location = New-Object System.Drawing.Point((D 20), [int](($h.Caixa.Height - $h.Vazio.Height) / 2))
    }
}

function Get-ContaSelecionada {
    $g = $script:Hub.Grade
    $id = if ($g.CurrentRow -and $g.CurrentRow.Selected) { $g.CurrentRow.Tag } else { $null }
    if (-not $id) { Set-MensagemHub 'Selecione uma conta na tabela.' $Cor.Alerta; return $null }
    return Get-Conta $id
}

function Set-MensagemHub([string]$Texto, $CorTexto = $Cor.Suave) {
    $h = $script:Hub
    $m = $h.Mensagem
    $m.ForeColor = $CorTexto
    $m.Text = $Texto
    if ($h.Mini -and $Texto.Trim()) {
        # na miniatura não há área de mensagens: o título mostra o aviso por 3 s
        $h.Titulo.Text = $Texto; $h.Titulo.ForeColor = $(if ($CorTexto -eq $Cor.Suave) { $Cor.Titulo } else { $CorTexto })
        $h.TituloAte = (Get-Date).AddSeconds(3)
    }
}

# 3.18.0: barra de progresso grande no rodapé, no lugar da faixa de pontos de status (achada confusa). Sem um
# sinal real de conclusão vindo do processo isolado do monitor, o avanço é estimado por tempo (como o indicador
# "quase pronto" de várias transferências do Windows): enche de forma previsível até a duração estimada, segura
# um instante em 100% e recolhe sozinha — tudo isso só enquanto o timer roda; ociosa, a barra fica parada e vazia.
function Start-ProgressoHub([string]$Texto, [double]$DuracaoSeg = 6) {
    $h = $script:Hub
    $h.ProgOperacao = $true
    $h.ProgInicio = Get-Date
    $h.ProgDuracaoEstimada = [math]::Max(0.5, $DuracaoSeg)
    $h.ProgTextoBase = $Texto
    $h.ProgPct = 0.0
    $h.ProgFimEm = $null
    Set-MensagemHub "$Texto  0%" $Cor.Texto
    Update-BarraProgresso
    if ($h.TimerProgresso -and -not $h.TimerProgresso.Enabled) { $h.TimerProgresso.Start() }
}

function Update-BarraProgresso {
    # redesenha o preenchimento da barra de progresso do rodapé a partir de $h.ProgPct; chamada pelo timer de
    # animação e também ao redimensionar, para a barra acompanhar a largura da janela enquanto está em andamento.
    $h = $script:Hub
    if (-not $h.BarraProgresso -or -not $h.BarraProgressoPreench) { return }
    $alt = $h.BarraProgresso.Height
    $larg = [int]($h.BarraProgresso.Width * [math]::Min(1.0, [math]::Max(0.0, [double]$h.ProgPct)))
    $h.BarraProgressoPreench.Size = New-Object System.Drawing.Size([math]::Max(0, $larg), $alt)
}

function Get-RetVisivel($Ret, [int]$MinL = 200, [int]$MinA = 120) {
    # devolve o retângulo (limitado ao monitor) se ainda estiver visível em algum monitor; senão $null
    if (-not $Ret -or $Ret.Width -le 0 -or $Ret.Height -le 0) { return $null }
    $vis = @([System.Windows.Forms.Screen]::AllScreens | Where-Object {
        $i = [System.Drawing.Rectangle]::Intersect($_.WorkingArea, $Ret); $i.Width -ge (D $MinL) -and $i.Height -ge (D $MinA)
    })
    if (-not $vis.Count) { return $null }
    $wa = $vis[0].WorkingArea
    $Ret.Width = [math]::Min($Ret.Width, $wa.Width); $Ret.Height = [math]::Min($Ret.Height, $wa.Height)
    return $Ret
}

function ConvertTo-Int32Seguro($Valor) {
    <#
      Coordenadas de monitores à esquerda/acima do principal são negativas (ex.: -1322).
      Gravadas como DWORD, podem voltar como 4294965974 (mesmos 32 bits, sem sinal) e o [int]
      do PowerShell estoura. Aqui a conversão é feita "bit a bit", sem estouro.
    #>
    if ($null -eq $Valor) { return $null }
    try { $n = [int64]$Valor } catch { return $null }
    if ($n -gt [int32]::MaxValue -and $n -le [uint32]::MaxValue) { $n -= 4294967296 }
    if ($n -lt [int32]::MinValue -or $n -gt [int32]::MaxValue) { return $null }
    return [int]$n
}

function Set-RegistroInt([string]$Caminho, [hashtable]$Valores) {
    # grava DWORDs pela API do .NET (aceita negativos); o Set-ItemProperty do PowerShell 5.1 recusa
    $sub = ($Caminho -replace '^HKCU:\\', '')
    $chave = [Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($sub)
    try { foreach ($n in $Valores.Keys) { $chave.SetValue($n, [int]$Valores[$n], [Microsoft.Win32.RegistryValueKind]::DWord) } }
    finally { $chave.Close() }
}

function Get-GeometriaHub {
    $k = Join-Path $ChaveReg 'Janela'
    if (-not (Test-Path $k)) { return $null }
    $g = Get-ItemProperty $k
    $x = ConvertTo-Int32Seguro $g.X; $y = ConvertTo-Int32Seguro $g.Y
    $l = ConvertTo-Int32Seguro $g.L; $a = ConvertTo-Int32Seguro $g.A
    if ($null -eq $x -or $null -eq $y -or $null -eq $l -or $null -eq $a) { return $null }
    $r = Get-RetVisivel (New-Object System.Drawing.Rectangle($x, $y, $l, $a))
    if (-not $r) { return $null }
    $rm = $null
    $mx = ConvertTo-Int32Seguro $g.MX; $my = ConvertTo-Int32Seguro $g.MY
    $ml = ConvertTo-Int32Seguro $g.ML; $ma = ConvertTo-Int32Seguro $g.MA
    if ($null -ne $mx -and $null -ne $my -and $null -ne $ml -and $null -ne $ma) {
        $rm = Get-RetVisivel (New-Object System.Drawing.Rectangle($mx, $my, $ml, $ma)) 120 60
    }
    return @{ Ret = $r; Max = [bool](ConvertTo-Int32Seguro $g.Max); Mini = [bool](ConvertTo-Int32Seguro $g.Mini); RetMini = $rm }
}

function Save-GeometriaHub($Form) {
    $h = $script:Hub
    $k = Join-Path $ChaveReg 'Janela'
    if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null }
    $normal = if ($h.Mini) { $h.BoundsNormal } elseif ($Form.WindowState -eq 'Normal') { $Form.Bounds } else { $Form.RestoreBounds }
    $mini = if ($h.Mini) { if ($Form.WindowState -eq 'Normal') { $Form.Bounds } else { $Form.RestoreBounds } } else { $h.BoundsMini }
    if (-not $normal -or $normal.Width -le 0) { return }
    $v = @{ X = $normal.X; Y = $normal.Y; L = $normal.Width; A = $normal.Height
            Max = [int](-not $h.Mini -and $Form.WindowState -eq 'Maximized'); Mini = [int][bool]$h.Mini }
    if ($mini -and $mini.Width -gt 0) { $v.MX = $mini.X; $v.MY = $mini.Y; $v.ML = $mini.Width; $v.MA = $mini.Height }
    Set-RegistroInt $k $v
}

function Invoke-LayoutHub {
    # layout em um único quadro: congela a pintura, reposiciona tudo e redesenha de uma vez (sem "tremidas")
    $h = $script:Hub
    if (-not $h -or $h.Montando) { return }
    # 3.9: sem WM_SETREDRAW (deixava restos de pintura e bolinhas "fantasmas").
    # Update-LayoutHub já suspende o layout e redesenha uma única vez.
    Update-LayoutHub
}

function Update-LayoutMini {
    $h = $script:Hub; $f = $h.Form
    $W = $f.ClientSize.Width; $AltCli = $f.ClientSize.Height
    $P = D 12
    $ponto = { param($x, $y) New-Object System.Drawing.Point([int]$x, [int]$y) }
    $bx = $W - (D 4)
    foreach ($b in $h.BotoesJanela) { if (-not $b.Visible) { continue }; $bx -= $b.Width; $b.Location = & $ponto $bx (D 4) }
    $h.Icone.Size = New-Object System.Drawing.Size((D 22), (D 22))
    $h.Icone.Location = & $ponto $P (D 9)
    $h.Titulo.Location = & $ponto ($P + (D 30)) (D 9)
    $h.Titulo.Size = New-Object System.Drawing.Size([int][math]::Max((D 40), $bx - $h.Titulo.Left - (D 6)), $h.TituloAltura)
    $y = D 40
    $h.Caixa.Location = & $ponto (D 8) $y
    $h.Caixa.Size = New-Object System.Drawing.Size(($W - 2 * (D 8)), [int][math]::Max((D 40), $AltCli - $y - (D 8)))
    $quer = @{}
    foreach ($coluna in $h.Grade.Columns) { $quer[$coluna.Name] = ($coluna.Name -in @('Usuario', 'Validade')) -or ($coluna.Name -eq 'Senha' -and $h.ColunasUsuario['Senha'] -ne $false) }
    Set-ColunasCabem $h.Grade ($h.Caixa.Width - $h.Caixa.Padding.Horizontal) $quer @('Senha')
    $h.Vazio.Visible = $false
    if ($h.FaixaAtu) { $h.FaixaAtu.Visible = $false }
    if ($h.Atualizar) { $h.Atualizar.Visible = $false }
}

function Get-TamanhoMini {
    $n = [math]::Max(1, [math]::Min(6, @(Get-Contas | Where-Object { $_.Monitorar }).Count))
    if ($n -eq 0) { $n = 1 }
    $l = D 460
    $a = (D 40) + (D 16) + $n * (D 36) + (D 4)
    return New-Object System.Drawing.Size($l, $a)
}

function Set-ModoMini([bool]$Ligar) {
    <# Miniatura: janela compacta, sempre visível, só com usuário, validade e senha. #>
    $h = $script:Hub; $f = $h.Form; $g = $h.Grade
    if ([bool]$h.Mini -eq $Ligar) { return }
    # 3.16.1: a miniatura também é um "minimizar" na prática (fica só olhando a bandeja) — bloqueia o cofre
    # na hora, do mesmo jeito que o minimizar de verdade e o Win+L. Não bloqueia ao voltar para o painel normal.
    if ($Ligar) { try { Lock-Cofre 'programa em miniatura' } catch { } }
    $h.Montando = $true
    $f.SuspendLayout()
    try {
        if ($f.WindowState -ne 'Normal') { $f.WindowState = 'Normal' }
        if ($Ligar) { $h.BoundsNormal = $f.Bounds } else { $h.BoundsMini = $f.Bounds }
        $h.Mini = $Ligar
        foreach ($c in $h.SoNormal) { $c.Visible = -not $Ligar }
        $h.Maximizar.Visible = -not $Ligar
        $h.BotaoMini.Text = if ($Ligar) { $h.GlifoNormal } else { $h.GlifoMini }
        $f.TopMost = $Ligar
        $f.Radius = if ($Ligar) { D 12 } else { D 16 }
        $f.AlturaTitulo = if ($Ligar) { D 38 } else { D 46 }
        $g.ColumnHeadersVisible = -not $Ligar
        $g.RowTemplate.Height = if ($Ligar) { D 36 } else { D 40 }
        $h.Titulo.Font = New-Object System.Drawing.Font('Segoe UI', $(if ($Ligar) { 10.5 } else { 12.5 }), [System.Drawing.FontStyle]::Bold)
        $h.Titulo.Text = if ($Ligar) { 'Senha AD' } else { $h.TituloNormal }
        $h.TituloAltura = [System.Windows.Forms.TextRenderer]::MeasureText('Ag', $h.Titulo.Font).Height + (D 2)
        if (-not $Ligar) { $h.Icone.Size = New-Object System.Drawing.Size((D 30), (D 30)) }
        $f.MinimumSize = if ($Ligar) { New-Object System.Drawing.Size((D 300), (D 120)) } else { $h.MinimoNormal }
        if ($Ligar) {
            if ($h.BoundsMini) { $f.Bounds = $h.BoundsMini }
            else {
                # primeira vez: canto inferior direito do monitor atual, perto da bandeja
                $wa = [System.Windows.Forms.Screen]::FromControl($f).WorkingArea
                $tam = Get-TamanhoMini
                $f.Bounds = New-Object System.Drawing.Rectangle(($wa.Right - $tam.Width - (D 16)), ($wa.Bottom - $tam.Height - (D 16)), $tam.Width, $tam.Height)
            }
        } elseif ($h.BoundsNormal) { $f.Bounds = $h.BoundsNormal }
    } finally {
        $h.Montando = $false
        Update-LayoutHub
        $f.ResumeLayout($false)
        $h.Assinatura = $null; Update-TabelaHub -Forcar
        $f.Invalidate($true)
    }
}

function New-BotaoJanela([string]$Glifo, [string]$Reserva, [string]$Acao) {
    $b = New-Object System.Windows.Forms.Label
    $b.Size = New-Object System.Drawing.Size((D 40), (D 30))
    $b.TextAlign = 'MiddleCenter'
    $b.ForeColor = $Cor.Suave; $b.BackColor = [System.Drawing.Color]::Transparent
    if ($script:FonteGlifos) { $b.Font = $script:FonteGlifos; $b.Text = $Glifo } else { $b.Font = New-Object System.Drawing.Font('Segoe UI', 11); $b.Text = $Reserva }
    $b.Cursor = [System.Windows.Forms.Cursors]::Hand
    $b.Tag = $Acao
    $b.add_MouseEnter({
        if ($this.Tag -eq 'Fechar') { $this.BackColor = [System.Drawing.Color]::FromArgb(196, 43, 28); $this.ForeColor = [System.Drawing.Color]::White }
        else { $this.BackColor = [System.Drawing.Color]::FromArgb(62, 62, 62); $this.ForeColor = $Cor.Titulo }
    })
    $b.add_MouseLeave({ $this.BackColor = [System.Drawing.Color]::Transparent; $this.ForeColor = $Cor.Suave })
    $b.add_Click({
        $fm = $this.FindForm()
        switch ($this.Tag) {
            'Fechar'    { $fm.Close() }
            'Maximizar' { $fm.AlternarMaximizar() }
            'Minimizar' { $fm.WindowState = 'Minimized' }
            'Mini'      { Set-ModoMini (-not [bool]$script:Hub.Mini) }
        }
    })
    return $b
}

function New-BotaoIcone([string]$Glifo, [string]$Reserva, [int]$Largura = 38) {
    $b = New-Object SenhaAD.RoundButton
    $b.Radius = D 8
    $b.Size = New-Object System.Drawing.Size((D $Largura), (D 34))
    if ($script:FonteGlifos) { $b.Font = New-Object System.Drawing.Font('Segoe MDL2 Assets', 11); $b.Text = $Glifo }
    else { $b.Font = New-Object System.Drawing.Font('Segoe UI Symbol', 11); $b.Text = $Reserva }
    return $b
}

function Rename-Conta([string]$IdAntigo, [string]$NovoUsuario, [string]$NovoDominio) {
    <# Muda usuário/domínio de uma conta: move a senha guardada, o estado e reinicia o monitor se estava ativo. #>
    $NovoUsuario = "$NovoUsuario".Trim(); $NovoDominio = "$NovoDominio".Trim()
    $falha = { param($m) @{ Ok = $false; Msg = $m; NovoId = $IdAntigo } }
    if (-not $NovoUsuario -or -not $NovoDominio) { return (& $falha 'Usuário e domínio não podem ficar vazios.') }
    if ($NovoUsuario -match '[\\@\s]') { return (& $falha 'Use só o login (ex.: nome.sobrenome), sem domínio e sem espaços.') }
    if ($NovoDominio -notmatch '^[A-Za-z0-9][A-Za-z0-9.-]*$') { return (& $falha 'Domínio inválido (ex.: empresa.local).') }
    $c = Get-Conta $IdAntigo
    if (-not $c) { return (& $falha 'Conta não encontrada.') }
    $novoId = Get-IdConta $NovoUsuario $NovoDominio
    if ($novoId -eq $IdAntigo) {
        $c.Usuario = $NovoUsuario; $c.Dominio = $NovoDominio; Save-Conta $c
        return @{ Ok = $true; Msg = "Conta atualizada: $NovoUsuario ($NovoDominio)."; NovoId = $novoId }
    }
    if (Get-Conta $novoId) { return (& $falha "Já existe a conta $NovoUsuario ($NovoDominio).") }
    $senha = $null
    if ($c.SenhaCifrada -or $c.SenhaPendente) {
        if (-not (Unlock-Cofre 'mover a senha guardada para a conta editada')) { return (& $falha 'Edição cancelada: desbloqueie o cofre para mover a senha guardada.') }
        try { $senha = Get-SenhaConta $IdAntigo } catch { return (& $falha "Não foi possível ler a senha guardada: $($_.Exception.Message)") }
    }
    $ativo = Test-MonitorAtivo $IdAntigo
    if ($ativo) { [void](Send-Sinal $IdAntigo 'Sair') }
    $runas = if ($c.RunasUsuario -and $c.RunasUsuario -ne $c.Usuario) { $c.RunasUsuario } else { $NovoUsuario }
    Save-Conta ([ordered]@{ Id = $novoId; Usuario = $NovoUsuario; Dominio = $NovoDominio; Tipo = $c.Tipo; Controlador = $c.Controlador; RunasUsuario = $runas; Monitorar = $c.Monitorar; Etiqueta = $c.Etiqueta })
    if ($senha) { Save-SenhaConta $novoId $senha; $senha = $null }
    Remove-Conta $IdAntigo
    Write-Log "Conta editada: $IdAntigo -> $novoId"
    $msg = "Conta atualizada: $NovoUsuario ($NovoDominio)."
    if ($ativo) { Start-ViaRunas (Get-Conta $novoId); $msg += ' O monitor foi reiniciado.' }
    return @{ Ok = $true; Msg = $msg; NovoId = $novoId }
}

function New-CampoIcone([string]$Rotulo, [string]$Icone, $Form, [string]$Dica = '', [string]$Ajuda = '', [switch]$Senha, [string]$Valor = '') {
    <# Campo com ícone à esquerda, texto de exemplo, nota de ajuda/erro embaixo e (senha) olho para revelar. #>
    $rot = New-Rotulo $Rotulo 0 0 (D 100) 9 'Bold' $Cor.Texto
    $rot.AutoEllipsis = $true
    $pn = New-Object SenhaAD.RoundPanel
    $pn.Radius = D 8; $pn.Fill = $Cor.Campo; $pn.BackColor = $Form.BackColor
    $pn.Size = New-Object System.Drawing.Size((D 100), (D 40))
    $tamIc = D 18
    $icNormal = [SenhaAD.Kit]::IconeCampo($Icone, $tamIc, $Cor.Suave)
    $icFoco = [SenhaAD.Kit]::IconeCampo($Icone, $tamIc, [System.Drawing.Color]::White)
    $ic = New-Object System.Windows.Forms.PictureBox
    $ic.Size = New-Object System.Drawing.Size($tamIc, $tamIc); $ic.BackColor = $Cor.Campo
    $ic.Image = $icNormal
    $ic.Location = New-Object System.Drawing.Point((D 12), [int](((D 40) - $tamIc) / 2))
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.BorderStyle = 'None'; $tb.BackColor = $Cor.Campo; $tb.ForeColor = $Cor.Titulo
    $tb.Font = New-Object System.Drawing.Font('Segoe UI', 10.5)
    $tb.UseSystemPasswordChar = [bool]$Senha
    $tb.Text = $Valor
    $tb.Location = New-Object System.Drawing.Point((D 40), [int](((D 40) - $tb.PreferredHeight) / 2))
    $campo = @{ Rotulo = $rot; Painel = $pn; Caixa = $tb; Icone = $ic; IcNormal = $icNormal; IcFoco = $icFoco
                AjudaTexto = $Ajuda; Nota = $null; Olho = $null; Senha = [bool]$Senha; Dica = $Dica }
    $tb.Tag = $campo
    $tb.add_Enter({ $c = $this.Tag; $c.Painel.Borda = $Cor.Foco; $c.Icone.Image = $c.IcFoco; $c.Painel.Invalidate() })
    $tb.add_Leave({ $c = $this.Tag; $c.Painel.Borda = [System.Drawing.Color]::Empty; $c.Icone.Image = $c.IcNormal; $c.Painel.Invalidate() })
    $tb.add_HandleCreated({ if ($this.Tag.Dica) { [SenhaAD.Kit]::Dica($this, $this.Tag.Dica) } })
    $ic.Tag = $tb; $ic.add_Click({ $this.Tag.Focus() })
    $pn.Tag = $tb; $pn.add_Click({ $this.Tag.Focus() }); $pn.Cursor = [System.Windows.Forms.Cursors]::IBeam
    $pn.Controls.AddRange(@($ic, $tb))
    if ($Senha) {
        $olho = New-Object System.Windows.Forms.PictureBox
        $olho.Size = New-Object System.Drawing.Size($tamIc, $tamIc); $olho.BackColor = $Cor.Campo
        $olho.Cursor = [System.Windows.Forms.Cursors]::Hand
        $olho.Image = [SenhaAD.Kit]::IconeCampo('olho', $tamIc, $Cor.Suave)
        $olho.Tag = $campo
        $olho.add_Click({
            $c = $this.Tag; $tbx = $c.Caixa
            $tbx.UseSystemPasswordChar = -not $tbx.UseSystemPasswordChar
            $nome = if ($tbx.UseSystemPasswordChar) { 'olho' } else { 'olhofechado' }
            $corIc = if ($tbx.UseSystemPasswordChar) { $Cor.Suave } else { [System.Drawing.Color]::White }
            $this.Image = [SenhaAD.Kit]::IconeCampo($nome, $this.Width, $corIc)
            [SenhaAD.Kit]::ProtegerCaptura($this.FindForm().Handle, -not $tbx.UseSystemPasswordChar)
            $tbx.Focus(); $tbx.SelectionStart = $tbx.TextLength
        })
        $dicaOlho = New-Object System.Windows.Forms.ToolTip
        $dicaOlho.SetToolTip($olho, 'Mostrar/ocultar a senha')
        $pn.Controls.Add($olho)
        $campo.Olho = $olho
    }
    $nota = New-Rotulo ' ' 0 0 (D 100) 8.5 'Regular' $Cor.Suave
    $campo.Nota = $nota
    $Form.Controls.AddRange(@($rot, $pn, $nota))
    Set-NotaCampo $campo
    return $campo
}

function Set-NotaCampo($Campo, [string]$Texto = '', $CorNota = $null) {
    # sem texto: volta à ajuda do campo (ou some, se não houver ajuda)
    if (-not $Texto) { $Texto = $Campo.AjudaTexto; $CorNota = $Cor.Suave }
    $Campo.NotaAtual = $Texto
    $Campo.Nota.ForeColor = $(if ($CorNota) { $CorNota } else { $Cor.Suave })
    $Campo.Nota.Visible = [bool]$Texto
    $Campo.Painel.Fill = $(if ($CorNota -eq $Cor.Erro) { [System.Drawing.Color]::FromArgb(70, 50, 50) } else { $Cor.Campo })
    foreach ($ctl in @($Campo.Caixa, $Campo.Icone, $Campo.Olho)) { if ($ctl) { $ctl.BackColor = $Campo.Painel.Fill } }
    $Campo.Painel.Invalidate()
}

function Set-PosCampo($Campo, [int]$X, [int]$Y, [int]$Larg) {
    # posiciona rótulo, caixa e nota; devolve o y logo abaixo do campo
    Set-TextoRotulo $Campo.Rotulo $Campo.Rotulo.Text $Larg
    $Campo.Rotulo.Location = New-Object System.Drawing.Point($X, $Y)
    $Campo.Painel.Location = New-Object System.Drawing.Point($X, ($Campo.Rotulo.Bottom + (D 5)))
    $Campo.Painel.Width = $Larg
    $resto = if ($Campo.Olho) { D 34 } else { D 12 }
    $Campo.Caixa.Width = [math]::Max((D 40), $Larg - (D 40) - $resto)
    if ($Campo.Olho) { $Campo.Olho.Location = New-Object System.Drawing.Point(($Larg - (D 12) - $Campo.Olho.Width), [int](((D 40) - $Campo.Olho.Height) / 2)) }
    $fim = $Campo.Painel.Bottom
    # não lê .Visible: antes de a janela aparecer o Windows responde sempre "invisível" (era o que empilhava as notas no topo)
    $mostrarNota = [bool]$Campo.NotaAtual
    $Campo.Nota.Visible = $mostrarNota
    if ($mostrarNota) {
        Set-TextoRotulo $Campo.Nota $Campo.NotaAtual $Larg
        $Campo.Nota.Location = New-Object System.Drawing.Point($X, ($fim + (D 4)))
        $fim = $Campo.Nota.Bottom
    }
    return $fim
}

function Show-CadastroConta([string]$Id = '') {
    <#
      Janela de nova conta / edição. Devolve @{ Id; Msg; Iniciar } ao salvar, ou $null se cancelada.
      Campos essenciais primeiro (usuário e domínio), prévia de como a conexão será feita,
      cofre/etiqueta em seguida e o que é raro (controlador, runas) recolhido em "Opções avançadas".
    #>
    $conta = if ($Id) { Get-Conta $Id } else { $null }
    $a = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    # largura: até 580, mas sempre dentro da tela; em telas estreitas os campos ficam em uma coluna
    $W = [math]::Max([math]::Min((D 360), $a.Width - (D 16)), [math]::Min((D 580), $a.Width - (D 40)))
    $P = if ($W -lt (D 460)) { D 18 } else { D 26 }
    $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 16; $f.Width = $W; $f.Height = D 600
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.AlturaTitulo = D 70
    $f.Text = $(if ($conta) { 'Editar conta' } else { 'Nova conta' })
    $f.SuspendLayout()

    # Cabeçalho: ícone em "selo", título, explicação e fechar
    $selo = New-Object SenhaAD.RoundPanel
    $selo.Radius = D 12; $selo.Fill = [System.Drawing.Color]::FromArgb(62, 62, 62); $selo.BackColor = $f.BackColor
    $selo.Size = New-Object System.Drawing.Size((D 44), (D 44)); $selo.Location = New-Object System.Drawing.Point($P, (D 22))
    $icSelo = New-Object System.Windows.Forms.PictureBox
    $icSelo.Size = New-Object System.Drawing.Size((D 24), (D 24)); $icSelo.Location = New-Object System.Drawing.Point((D 10), (D 10))
    $icSelo.BackColor = $selo.Fill
    $icSelo.Image = [SenhaAD.Kit]::IconeCampo($(if ($conta) { 'usuario' } else { 'novaconta' }), (D 24), [System.Drawing.Color]::White)
    $selo.Controls.Add($icSelo)
    $xTit = $P + (D 58)
    $tit = New-Rotulo $f.Text $xTit (D 22) ($Larg - (D 90)) 13.5 'Bold' $Cor.Titulo
    $subTxt = if ($conta) { "Altere os dados de $($conta.Usuario). O que ficar vazio nas opções avançadas é detectado automaticamente." }
              else { 'Cadastre a conta do Active Directory que o Senha AD vai acompanhar. Só usuário e domínio são obrigatórios.' }
    $sub = New-Rotulo $subTxt $xTit ($tit.Bottom + (D 2)) ($Larg - (D 58)) 9.25 'Regular' $Cor.Suave
    $fechar = New-Object System.Windows.Forms.Label
    $fechar.Text = [string][char]0x2715; $fechar.Font = New-Object System.Drawing.Font('Segoe UI', 11)
    $fechar.ForeColor = $Cor.Suave; $fechar.AutoSize = $false; $fechar.TextAlign = 'MiddleCenter'
    $fechar.Size = New-Object System.Drawing.Size((D 34), (D 30)); $fechar.Location = New-Object System.Drawing.Point(($W - (D 44)), (D 12))
    $fechar.Cursor = [System.Windows.Forms.Cursors]::Hand
    $fechar.add_MouseEnter({ $this.ForeColor = [System.Drawing.Color]::White }); $fechar.add_MouseLeave({ $this.ForeColor = $Cor.Suave })
    $fechar.add_Click({ $this.FindForm().Close() })
    $f.Controls.AddRange(@($selo, $tit, $sub, $fechar))

    # Corpo rolável entre o cabeçalho e o rodapé fixos: os botões ficam SEMPRE visíveis, em qualquer tela
    $corpo = New-Object System.Windows.Forms.Panel
    $corpo.AutoScroll = $true; $corpo.BackColor = $f.BackColor
    [SenhaAD.Kit]::DuploBuffer($corpo)
    $f.Controls.Add($corpo)

    $novaSecao = {
        param($Texto)
        $l = New-Rotulo $Texto 0 0 (D 200) 8.25 'Bold' $Cor.Suave
        $corpo.Controls.Add($l); $l
    }
    $sec1 = & $novaSecao 'CONTA NO ACTIVE DIRECTORY'
    $cU = New-CampoIcone 'Usuário' 'usuario' $corpo -Dica 'ex.: nome.sobrenome' -Ajuda 'Só o login, sem domínio.'
    $cD = New-CampoIcone 'Domínio' 'dominio' $corpo -Dica 'ex.: empresa.local' -Ajuda 'Nome completo do domínio.'

    # 3.15.0: conta Microsoft (Entra ID, só nuvem): sem AD, sem monitor e sem conferência de senha
    $tgMs = New-Object SenhaAD.Toggle
    $tgMs.Text = 'Conta Microsoft (Entra ID, só nuvem)'
    $tgMs.Height = D 26; $tgMs.BackColor = $f.BackColor
    $tgMs.Checked = [bool]($conta -and $conta.Tipo -eq 'Microsoft')
    $tgMsNota = New-Rotulo 'Ex.: conta admin @empresa.onmicrosoft.com. Não usa o AD: a senha não é conferida ao cadastrar e a linha ganha os botões "Ativar funções (PIM)" e "Trocar senha", abertos num navegador separado só desta conta.' 0 0 (D 200) 8.5 'Regular' $Cor.Suave
    $corpo.Controls.AddRange(@($tgMs, $tgMsNota))

    # Prévia da conexão (atualiza enquanto digita)
    $prev = New-Object SenhaAD.RoundPanel
    $prev.Radius = D 8; $prev.Fill = [System.Drawing.Color]::FromArgb(36, 36, 36); $prev.BackColor = $f.BackColor
    $prev.Borda = $Cor.Linha
    $icPrev = New-Object System.Windows.Forms.PictureBox
    $icPrev.Size = New-Object System.Drawing.Size((D 18), (D 18)); $icPrev.BackColor = $prev.Fill
    $icPrev.Image = [SenhaAD.Kit]::IconeCampo('terminal', (D 18), $Cor.Suave)
    $txPrev = New-Object System.Windows.Forms.Label
    $txPrev.Font = New-Object System.Drawing.Font('Consolas', 9.25); $txPrev.ForeColor = $Cor.Texto; $txPrev.BackColor = $prev.Fill
    $txPrev.AutoSize = $false; $txPrev.AutoEllipsis = $true; $txPrev.TextAlign = 'MiddleLeft'
    $prev.Controls.AddRange(@($icPrev, $txPrev))
    $corpo.Controls.Add($prev)

    $sec2 = & $novaSecao 'COFRE E ORGANIZAÇÃO'
    $ajudaSenha = if ($conta -and ($conta.SenhaCifrada -or $conta.SenhaPendente)) { 'Já existe uma senha guardada. Deixe vazio para mantê-la.' }
                  else { 'Opcional. Fica criptografada no seu perfil do Windows, para copiar quando precisar.' }
    $cS = New-CampoIcone 'Senha atual' 'senha' $corpo -Senha -Dica 'opcional' -Ajuda $ajudaSenha
    $cE = New-CampoIcone 'Etiqueta' 'etiqueta' $corpo -Dica 'ex.: serviço, pessoal, admin' -Ajuda ''
    # atalhos com as etiquetas que já existem
    $chips = @()
    foreach ($e in @(Get-Etiquetas | Select-Object -First 8)) {
        $ch = New-Object System.Windows.Forms.Label
        $ch.Text = $e; $ch.Font = New-Object System.Drawing.Font('Segoe UI', 8.75)
        $ch.ForeColor = $Cor.Texto; $ch.BackColor = [System.Drawing.Color]::FromArgb(58, 58, 58)
        $ch.Image = New-ImagemCor (Get-CorEtiqueta $e); $ch.ImageAlign = 'MiddleLeft'; $ch.TextAlign = 'MiddleRight'
        $ch.AutoSize = $false; $ch.Padding = New-Object System.Windows.Forms.Padding((D 8), 0, (D 8), 0)
        $ch.Size = New-Object System.Drawing.Size(([System.Windows.Forms.TextRenderer]::MeasureText($e, $ch.Font).Width + (D 30)), (D 24))
        $ch.Cursor = [System.Windows.Forms.Cursors]::Hand
        $ch.Tag = $cE.Caixa
        $ch.add_Click({ $this.Tag.Text = $this.Text; $this.Tag.Focus(); $this.Tag.SelectionStart = $this.Tag.TextLength })
        $ch.add_MouseEnter({ $this.BackColor = $Cor.CampoH }); $ch.add_MouseLeave({ $this.BackColor = [System.Drawing.Color]::FromArgb(58, 58, 58) })
        $corpo.Controls.Add($ch); $chips += $ch
    }

    # Opções avançadas (recolhidas)
    $lnkAv = New-Object System.Windows.Forms.Label
    $lnkAv.Font = New-Object System.Drawing.Font('Segoe UI', 9.25, [System.Drawing.FontStyle]::Bold)
    $lnkAv.ForeColor = $Cor.Texto; $lnkAv.AutoSize = $true; $lnkAv.Cursor = [System.Windows.Forms.Cursors]::Hand
    $corpo.Controls.Add($lnkAv)
    $cC = New-CampoIcone 'Controlador de domínio' 'servidor' $corpo -Dica 'detectar automaticamente' -Ajuda 'Vazio = localiza sozinho.'
    $cR = New-CampoIcone 'Usuário no runas' 'terminal' $corpo -Dica 'igual ao usuário' -Ajuda 'Só se o login do runas for diferente.'

    $tgMon = New-Object SenhaAD.Toggle
    $tgMon.Text = 'Começar a monitorar agora'
    $tgMon.Height = D 26; $tgMon.BackColor = $f.BackColor
    $tgMon.Checked = $true
    $tgMon.Visible = -not $conta
    $tgNota = New-Rotulo 'Ao salvar, usa a senha do cofre ou pede a senha numa janela do programa (sem cmd).' 0 0 (D 200) 8.5 'Regular' $Cor.Suave
    $tgNota.Visible = -not $conta
    $corpo.Controls.AddRange(@($tgMon, $tgNota))

    $linha = New-Object System.Windows.Forms.Panel
    $linha.Height = 1; $linha.BackColor = $Cor.Linha
    $msg = New-Rotulo ' ' 0 0 (D 200) 9 'Regular' $Cor.Erro
    $bCancelar = New-Botao 'Cancelar' 0 0 (D 120)
    $bSalvar = New-Botao $(if ($conta) { 'Salvar alterações' } else { 'Adicionar conta' }) 0 0 (D 170) -Primario
    $f.Controls.AddRange(@($linha, $msg, $bCancelar, $bSalvar))

    if ($conta) {
        $cU.Caixa.Text = $conta.Usuario; $cD.Caixa.Text = $conta.Dominio
        $cC.Caixa.Text = $conta.Controlador
        if ($conta.RunasUsuario -and $conta.RunasUsuario -ne $conta.Usuario) { $cR.Caixa.Text = $conta.RunasUsuario }
        $cE.Caixa.Text = $conta.Etiqueta
    }

    $script:Cad = @{
        Form = $f; Conta = $conta; Id = $Id; P = $P; Larg = $Larg; W = $W; Tela = $a; Corpo = $corpo; TgNota = $tgNota; MostrarMonitor = (-not $conta); Fechar = $fechar; XTit = $xTit; SubTexto = $subTxt
        Selo = $selo; Titulo = $tit; Sub = $sub; Sec1 = $sec1; Sec2 = $sec2; U = $cU; D = $cD; S = $cS; E = $cE; C = $cC; R = $cR
        Previa = $prev; IcPrevia = $icPrev; TxPrevia = $txPrev; Chips = $chips; LinkAv = $lnkAv; Avancado = [bool]($conta -and ($conta.Controlador -or ($conta.RunasUsuario -and $conta.RunasUsuario -ne $conta.Usuario)))
        Ms = $tgMs; MsNota = $tgMsNota
        Monitorar = $tgMon; Linha = $linha; Msg = $msg; Cancelar = $bCancelar; Salvar = $bSalvar; Resultado = $null
    }

    $script:Cad.LayoutCorpo = {
        # posiciona o conteúdo do corpo (coordenadas já descontando a rolagem); devolve a altura total
        param([int]$Larg)
        $k = $script:Cad; $P = $k.P
        $ponto = { param($x, $y) New-Object System.Drawing.Point([int]$x, [int]$y) }
        $sy = $k.Corpo.AutoScrollPosition.Y
        $duas = ($Larg -ge (D 440))                    # Usuário|Domínio lado a lado só se couber
        $gap = D 14; $meia = if ($duas) { [int](($Larg - $gap) / 2) } else { $Larg }
        $y = $sy + (D 2)
        $k.Sec1.Location = & $ponto $P $y; $y = $k.Sec1.Bottom + (D 8)
        if ($duas) {
            $y1 = Set-PosCampo $k.U $P $y $meia
            $y2 = Set-PosCampo $k.D ($P + $meia + $gap) $y $meia
            $y = [math]::Max($y1, $y2) + (D 10)
        } else {
            $y = (Set-PosCampo $k.U $P $y $Larg) + (D 12)
            $y = (Set-PosCampo $k.D $P $y $Larg) + (D 10)
        }
        $ms = $k.Ms.Checked
        $k.Ms.Location = & $ponto $P $y; $k.Ms.Width = $Larg; $y = $k.Ms.Bottom + (D 2)
        $k.MsNota.Visible = $ms
        if ($ms) { $k.MsNota.Location = & $ponto $P $y; Set-TextoRotulo $k.MsNota $k.MsNota.Text $Larg; $y = $k.MsNota.Bottom }
        $y += D 10
        $k.Previa.Visible = -not $ms   # prévia do runas só faz sentido para conta do AD
        if (-not $ms) {
            $k.Previa.Location = & $ponto $P $y; $k.Previa.Size = New-Object System.Drawing.Size($Larg, (D 34))
            $k.IcPrevia.Location = & $ponto (D 10) (D 8)
            $k.TxPrevia.Location = & $ponto (D 36) 0; $k.TxPrevia.Size = New-Object System.Drawing.Size(($Larg - (D 46)), (D 34))
            $y = $k.Previa.Bottom + (D 20)
        } else { $y += D 10 }
        $k.Sec2.Location = & $ponto $P $y; $y = $k.Sec2.Bottom + (D 8)
        $y = (Set-PosCampo $k.S $P $y $Larg) + (D 12)
        $y = Set-PosCampo $k.E $P $y $Larg
        if ($k.Chips.Count) {
            $y += D 8; $x = $P
            foreach ($ch in $k.Chips) {
                if ($x -gt $P -and $x + $ch.Width -gt $P + $Larg) { $x = $P; $y += $ch.Height + (D 6) }
                $ch.Location = & $ponto $x $y; $x += $ch.Width + (D 6)
            }
            $y += $k.Chips[0].Height
        }
        $y += D 18
        if ($ms) {
            # conta Microsoft: sem opções avançadas (controlador/runas) e sem monitor
            foreach ($ctl in @($k.LinkAv, $k.C.Rotulo, $k.C.Painel, $k.C.Nota, $k.R.Rotulo, $k.R.Painel, $k.R.Nota, $k.Monitorar, $k.TgNota)) { $ctl.Visible = $false }
            return [int]($y - $sy + (D 10))
        }
        $k.LinkAv.Visible = $true
        if ($k.MostrarMonitor) { $k.Monitorar.Visible = $true; $k.TgNota.Visible = $true }
        $k.LinkAv.Text = $(if ($k.Avancado) { [string][char]0x25BE + '  Opções avançadas' }
                           elseif ($Larg -ge (D 440)) { [string][char]0x25B8 + '  Opções avançadas  (controlador, usuário do runas)' }
                           else { [string][char]0x25B8 + '  Opções avançadas' })
        $k.LinkAv.Location = & $ponto $P $y; $y = $k.LinkAv.Bottom + (D 10)
        foreach ($cc in @($k.C, $k.R)) {
            foreach ($ctl in @($cc.Rotulo, $cc.Painel)) { $ctl.Visible = $k.Avancado }
            if (-not $k.Avancado) { $cc.Nota.Visible = $false }   # aberto: Set-PosCampo decide
        }
        if ($k.Avancado) {
            if ($duas) {
                $y1 = Set-PosCampo $k.C $P $y $meia
                $y2 = Set-PosCampo $k.R ($P + $meia + $gap) $y $meia
                $y = [math]::Max($y1, $y2) + (D 14)
            } else {
                $y = (Set-PosCampo $k.C $P $y $Larg) + (D 12)
                $y = (Set-PosCampo $k.R $P $y $Larg) + (D 14)
            }
        }
        if ($k.MostrarMonitor) {
            $k.Monitorar.Location = & $ponto $P $y; $k.Monitorar.Width = $Larg; $y = $k.Monitorar.Bottom + (D 4)
            $k.TgNota.Location = & $ponto $P $y; Set-TextoRotulo $k.TgNota $k.TgNota.Text $Larg; $y = $k.TgNota.Bottom
        }
        return [int]($y - $sy + (D 10))
    }

    $script:Cad.Layout = {
        <#
          Cabeçalho e rodapé fixos; o corpo ocupa o que sobra da tela e rola se não couber.
          Telas baixas: some a descrição do cabeçalho. Telas estreitas: campos em uma coluna e botões divididos.
        #>
        $k = $script:Cad; $fm = $k.Form; $P = $k.P; $W = $k.W
        $wa = $k.Tela
        $ponto = { param($x, $y) New-Object System.Drawing.Point([int]$x, [int]$y) }
        $fm.SuspendLayout(); $k.Corpo.SuspendLayout()
        $compacto = ($wa.Height -lt (D 720))
        # cabeçalho
        $largTit = [math]::Max((D 120), $W - $k.XTit - (D 50))
        Set-TextoRotulo $k.Titulo $k.Titulo.Text $largTit
        $k.Fechar.Location = & $ponto ($W - (D 44)) (D 12)
        $k.Sub.Visible = -not $compacto
        if (-not $compacto) { $k.Sub.Top = $k.Titulo.Bottom + (D 2); Set-TextoRotulo $k.Sub $k.SubTexto ($W - $k.XTit - $P) }
        $topo = [math]::Max($k.Selo.Bottom, $(if (-not $compacto) { $k.Sub.Bottom } else { $k.Titulo.Bottom })) + $(if ($compacto) { D 12 } else { D 18 })
        # rodapé
        $largRod = $W - 2 * $P
        $temMsg = [bool]$k.Msg.Text.Trim()
        $k.Msg.Visible = $temMsg
        $hMsg = 0
        if ($temMsg) { Set-TextoRotulo $k.Msg $k.Msg.Text $largRod; $hMsg = $k.Msg.Height + (D 8) }
        $rodape = 1 + (D 14) + $hMsg + (D 34) + $(if ($compacto) { D 16 } else { $P })
        # corpo: 1ª passada na largura cheia; se precisar rolar, refaz descontando a barra de rolagem
        $disp = $wa.Height - (D 16) - $topo - $rodape
        $barra = [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth
        $hCorpo = & $k.LayoutCorpo ($W - 2 * $P)
        if ($hCorpo -gt $disp) { $hCorpo = & $k.LayoutCorpo ($W - 2 * $P - $barra) }
        $altCorpo = [int][math]::Max((D 120), [math]::Min($hCorpo, $disp))
        $k.Corpo.Location = & $ponto 0 $topo
        $k.Corpo.Size = New-Object System.Drawing.Size($W, $altCorpo)
        # rodapé fixo
        $y = $topo + $altCorpo
        $k.Linha.Location = & $ponto 0 $y; $k.Linha.Width = $W; $y += 1 + (D 14)
        if ($temMsg) { $k.Msg.Location = & $ponto $P $y; $y += $hMsg }
        if ($largRod -lt (D 330)) { $bw = [int](($largRod - (D 10)) / 2); $k.Cancelar.Width = $bw; $k.Salvar.Width = $bw }
        else { $k.Cancelar.Width = D 120; $k.Salvar.Width = D 170 }
        $k.Salvar.Location = & $ponto ($P + $largRod - $k.Salvar.Width) $y
        $k.Cancelar.Location = & $ponto ($k.Salvar.Left - (D 10) - $k.Cancelar.Width) $y
        $fm.ClientSize = New-Object System.Drawing.Size($W, ($y + (D 34) + $(if ($compacto) { D 16 } else { $P })))
        # mantém a janela inteira dentro da área útil da tela
        if ($fm.IsHandleCreated) {
            $x0 = [math]::Min([math]::Max($fm.Left, $wa.Left + (D 8)), $wa.Right - $fm.Width - (D 8))
            $y0 = [math]::Min([math]::Max($fm.Top, $wa.Top + (D 8)), $wa.Bottom - $fm.Height - (D 8))
            if ($x0 -ne $fm.Left -or $y0 -ne $fm.Top) { $fm.Location = & $ponto $x0 $y0 }
        }
        $k.Corpo.ResumeLayout(); $fm.ResumeLayout()
        $fm.Invalidate()
    }

    $script:Cad.Validar = {
        param([bool]$Final = $false)
        <# Valida enquanto digita; devolve $true se pode salvar. Erros só aparecem após sair do campo ou ao salvar. #>
        $k = $script:Cad
        $u = $k.U.Caixa.Text.Trim(); $d = $k.D.Caixa.Text.Trim()
        $ok = $true
        $erroU = ''; $erroD = ''; $avisoD = ''
        if (-not $u) { $ok = $false; if ($Final -or $k.TocouU) { $erroU = 'Informe o usuário.' } }
        elseif ($u -match '\s') { $ok = $false; $erroU = 'O login não pode ter espaços.' }
        elseif ($u -match '[\\@]') { $ok = $false; $erroU = 'Só o login, sem domínio (ex.: nome.sobrenome).' }
        if (-not $d) { $ok = $false; if ($Final -or $k.TocouD) { $erroD = 'Informe o domínio.' } }
        elseif ($d -match '\s|[\\/@]') { $ok = $false; $erroD = 'Domínio inválido.' }
        elseif ($d -notmatch '\.') { $avisoD = 'Prefira o nome completo (ex.: empresa.local).' }
        if ($ok) {
            $novoId = Get-IdConta $u $d
            if ($novoId -ne $k.Id -and (Get-Conta $novoId)) { $ok = $false; $erroU = 'Esta conta já está cadastrada.' }
        }
        if ($erroU) { Set-NotaCampo $k.U $erroU $Cor.Erro } else { Set-NotaCampo $k.U }
        if ($erroD) { Set-NotaCampo $k.D $erroD $Cor.Erro } elseif ($avisoD) { Set-NotaCampo $k.D $avisoD $Cor.Alerta } else { Set-NotaCampo $k.D }
        $runas = if ($k.R.Caixa.Text.Trim()) { $k.R.Caixa.Text.Trim() } elseif ($u) { $u } else { 'usuario' }
        $k.TxPrevia.Text = 'runas /netonly /user:{0}   ·   {1}@{2}' -f $runas, $(if ($u) { $u } else { 'usuario' }), $(if ($d) { $d } else { 'dominio' })
        $k.TxPrevia.ForeColor = $(if ($u -and $d) { $Cor.Texto } else { $Cor.Suave })
        $k.Salvar.Enabled = ($u -and $d -and -not $erroU -and -not $erroD)
        return $ok
    }

    # "nome.sobrenome@empresa.local" ou "EMPRESA\nome.sobrenome" no usuário: separa sozinho
    $cU.Caixa.add_Leave({
        $k = $script:Cad; $k.TocouU = $true
        $t = $this.Text.Trim()
        if ($t -match '^([^@\\\s]+)@([^@\\\s]+)$') {
            $this.Text = $Matches[1]; if (-not $k.D.Caixa.Text.Trim()) { $k.D.Caixa.Text = $Matches[2] }
            if ($Matches[2] -match '\.onmicrosoft\.com$' -and -not $k.Ms.Checked) { $k.Ms.Checked = $true }
        }
        elseif ($t -match '^[^\\\s]+\\([^\\\s]+)$') { $this.Text = $Matches[1] }
        [void](& $k.Validar); & $k.Layout
    })
    $cD.Caixa.add_Leave({
        $k = $script:Cad; $k.TocouD = $true
        if ($this.Text.Trim() -match '\.onmicrosoft\.com$' -and -not $k.Ms.Checked) { $k.Ms.Checked = $true }   # domínio do tenant: conta Microsoft
        [void](& $k.Validar); & $k.Layout
    })
    $tgMs.add_CheckedChanged({ if ($script:Cad) { & $script:Cad.Layout } })
    foreach ($tb in @($cU.Caixa, $cD.Caixa, $cR.Caixa)) {
        $tb.add_TextChanged({
            $k = $script:Cad
            $antes = @($k.U.NotaAtual, $k.D.NotaAtual) -join '|'
            [void](& $k.Validar)
            if ((@($k.U.NotaAtual, $k.D.NotaAtual) -join '|') -ne $antes) { & $k.Layout }   # só refaz o layout se a altura das notas mudou
        })
    }
    $lnkAv.add_Click({ $script:Cad.Avancado = -not $script:Cad.Avancado; & $script:Cad.Layout; if ($script:Cad.Avancado) { $script:Cad.C.Caixa.Focus() } })
    $lnkAv.add_MouseEnter({ $this.ForeColor = [System.Drawing.Color]::White }); $lnkAv.add_MouseLeave({ $this.ForeColor = $Cor.Texto })
    $bCancelar.add_Click({ $this.FindForm().Close() })
    $bSalvar.add_Click({
        $k = $script:Cad
        $k.TocouU = $true; $k.TocouD = $true
        if (-not (& $k.Validar $true)) {
            & $k.Layout
            $alvo = if ($k.U.NotaAtual -and $k.U.Nota.ForeColor -eq $Cor.Erro) { $k.U } else { $k.D }
            $k.Corpo.ScrollControlIntoView($alvo.Painel); $alvo.Caixa.Focus()
            return
        }
        $r = Save-CadastroConta -IdAtual $k.Id -Usuario $k.U.Caixa.Text.Trim() -Dominio $k.D.Caixa.Text.Trim() `
                 -Controlador $k.C.Caixa.Text.Trim() -Runas $k.R.Caixa.Text.Trim() -Etiqueta $k.E.Caixa.Text.Trim() `
                 -Senha $k.S.Caixa.Text -Monitorar:($k.MostrarMonitor -and $k.Monitorar.Checked -and -not $k.Ms.Checked) `
                 -Tipo $(if ($k.Ms.Checked) { 'Microsoft' } else { 'AD' })
        $k.S.Caixa.Text = ''
        if (-not $r.Ok) { $k.Msg.ForeColor = $Cor.Erro; $k.Msg.Text = $r.Msg; & $k.Layout; return }   # mensagem no rodapé fixo (sempre visível)
        $k.Resultado = $r
        $k.Form.Close()
    })
    $f.AcceptButton = $bSalvar
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate(); $script:Cad.U.Caixa.Focus(); $script:Cad.U.Caixa.SelectAll() })
    $f.add_FormClosed({ [SenhaAD.Kit]::ProtegerCaptura($this.Handle, $false) })

    [void](& $script:Cad.Validar)
    & $script:Cad.Layout
    $f.ResumeLayout()
    Set-Centro $f
    [void]$f.ShowDialog()
    $res = $script:Cad.Resultado
    $f.Dispose(); $script:Cad = $null
    return $res
}

function Save-CadastroConta {
    <# Grava uma conta nova ou editada. Devolve @{ Ok; Msg; Id; Iniciar }. #>
    param([string]$IdAtual, [string]$Usuario, [string]$Dominio, [string]$Controlador, [string]$Runas,
          [string]$Etiqueta, [string]$Senha, [switch]$Monitorar, [string]$Tipo = 'AD')
    $id = Get-IdConta $Usuario $Dominio
    if ($Tipo -eq 'Microsoft') { $Monitorar = $false; $Controlador = ''; $Runas = '' }
    $msgs = @()
    if ($IdAtual) {
        if ($id -ne $IdAtual) {
            $r = Rename-Conta $IdAtual $Usuario $Dominio
            if (-not $r.Ok) { return @{ Ok = $false; Msg = $r.Msg } }
            $msgs += $r.Msg
        }
        $c = Get-Conta $id
        $nova = $false
    } else {
        if (Get-Conta $id) { return @{ Ok = $false; Msg = "A conta $Usuario ($Dominio) já está cadastrada." } }
        $c = [ordered]@{ Id = $id; Monitorar = [bool]$Monitorar }
        $nova = $true
    }
    $c.Usuario = $Usuario; $c.Dominio = $Dominio
    $c.Tipo = $Tipo
    if ($Tipo -eq 'Microsoft') { $c.Monitorar = $false; if (Test-MonitorAtivo $id) { [void](Send-Sinal $id 'Sair') } }
    $c.Controlador = $Controlador
    $c.RunasUsuario = if ($Runas) { $Runas } else { $Usuario }
    $c.Etiqueta = $Etiqueta
    Save-Conta $c
    Write-Log $(if ($nova) { "Conta cadastrada: $id" } else { "Conta editada: $id" })
    if ($nova) { Add-Notificacao 'adicao' "Conta adicionada: $Usuario" "$Usuario ($Dominio)" 0 "conta:$id" }
    else { Add-Notificacao 'edicao' "Conta alterada: $Usuario" "$Usuario ($Dominio)" 1 "conta:$id" }
    if ($Senha) {
        if (Unlock-Cofre 'guardar a senha') {
            try { Save-SenhaConta $id $Senha; $msgs += 'Senha guardada (criptografada).'; Write-Log "Senha guardada no cofre: $id" }
            catch { Write-Log ('Falha ao guardar senha: ' + (Format-ErroLog $_)) 'ERRO'; $msgs += 'A senha não pôde ser guardada (veja o log).' }
        } else { $msgs += 'Cofre bloqueado: a senha não foi guardada.' }
    }
    $txt = if ($nova -and $Tipo -eq 'Microsoft') { "Conta Microsoft $Usuario@$Dominio cadastrada. Use o escudo da linha para ativar as funções (PIM)." }
           elseif ($nova) { "Conta $Usuario ($Dominio) cadastrada." + $(if ($Monitorar) { ' O monitor começa assim que a senha for conferida.' } else { ' Ligue "Monitorar" quando quiser acompanhá-la.' }) }
           elseif (-not $msgs.Count) { "Conta $Usuario ($Dominio) atualizada." } else { '' }
    return @{ Ok = $true; Id = $id; Msg = (($txt, ($msgs -join ' ')) -join ' ').Trim(); Iniciar = ($nova -and [bool]$Monitorar) }
}

function Open-Cadastro([string]$Id = '') {
    $h = $script:Hub
    $h.CadastroAberto = $false; $h.EditandoId = $null   # o cadastro antigo, embutido no painel, não é mais usado
    $r = Show-CadastroConta $Id
    if (-not $r) { return }
    $h.Selecionado = $r.Id
    Set-MensagemHub $r.Msg $Cor.Ok
    if ($r.Iniciar) { Invoke-AcaoHub 'Iniciar' $r.Id } else { Update-TabelaHub -Forcar }
}

function Close-Cadastro {
    $h = $script:Hub
    foreach ($tb in $h.Usuario, $h.Dominio, $h.Controlador, $h.Runas, $h.Senha, $h.EtiquetaCampo) { $tb.Text = '' }
    $h.CadastroAberto = $false; $h.EditandoId = $null
    Invoke-LayoutHub
}

function Invoke-AcaoLinha([string]$Id, [int]$Zona) {
    $c = Get-Conta $Id
    if ($c -and $c.Tipo -eq 'Microsoft') {
        switch ($Zona) {
            1 { Open-PimConta $c }
            3 { Open-TrocaSenhaMicrosoft $c }
            4 { Invoke-AcaoHub 'Remover' $Id }
        }
        return
    }
    switch ($Zona) {
        1 { Invoke-AcaoHub 'Verificar' $Id }
        2 { if (Test-MonitorAtivo $Id) { Invoke-AcaoHub 'Parar' $Id } else { Set-MensagemHub 'O monitor desta conta já está parado.' } }
        3 { Invoke-AcaoHub 'Trocar' $Id }
        4 { Invoke-AcaoHub 'Remover' $Id }
    }
}

function Get-DicaAcao([int]$Zona, [bool]$Ativo, [bool]$Microsoft = $false) {
    if ($Microsoft) {
        switch ($Zona) {
            1 { return 'Ativar funções (PIM) no portal, no navegador desta conta' }
            3 { return 'Trocar a senha na página da Microsoft' }
            4 { return 'Remover conta' }
            default { return '' }
        }
    }
    switch ($Zona) {
        1 { if ($Ativo) { 'Verificar agora' } else { 'Iniciar monitor e verificar' } }
        2 { if ($Ativo) { 'Parar monitor' } else { 'Monitor parado' } }
        3 { 'Renovar a senha (alterar)' }
        4 { 'Remover conta' }
        default { '' }
    }
}

function Set-AncorasHub {
    # cada controle "gruda" nas bordas certas; as posições continuam vindo do Update-LayoutHub
    $h = $script:Hub
    $topoDir = [System.Windows.Forms.AnchorStyles]'Top, Right'
    $topoLarg = [System.Windows.Forms.AnchorStyles]'Top, Left, Right'
    $tudo = [System.Windows.Forms.AnchorStyles]'Top, Bottom, Left, Right'
    $baixoLarg = [System.Windows.Forms.AnchorStyles]'Bottom, Left, Right'
    foreach ($c in @($h.BotoesJanela) + @($h.Engrenagem, $h.Atualizar, $h.Sino, $h.Ferramentas, $h.SepJanela)) { if ($c) { $c.Anchor = $topoDir } }
    # barra da lista (Nova conta, busca, etiquetas) fica presa à esquerda, como em outros apps
    if ($h.FaixaAtu) { $h.FaixaAtu.Anchor = [System.Windows.Forms.AnchorStyles]'Bottom, Left, Right' }
    foreach ($c in @($h.Titulo, $h.Sub, $h.Mensagem)) { if ($c) { $c.Anchor = $topoLarg } }
    if ($h.Caixa) { $h.Caixa.Anchor = $tudo }
    foreach ($c in @($h.Legenda, $h.Versao)) { if ($c) { $c.Anchor = $baixoLarg } }
}

function Set-ColunasCabem($Grade, [int]$Disponivel, [hashtable]$Quer, [string[]]$OrdemOcultar) {
    <#
      3.9: escolhe as colunas pela largura REAL da tabela (soma das larguras mínimas), e não por limites fixos.
      Antes a soma das mínimas passava da largura e Ações/Situação ficavam cortadas para fora da janela.
      Monitorar, Usuário, Validade e Ações nunca somem. Só mexe em Visible quando muda (evita relayout).
    #>
    $disp = $Disponivel - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - 2
    $mostrar = @{}
    $soma = 0
    foreach ($c in $Grade.Columns) {
        $mostrar[$c.Name] = [bool]$Quer[$c.Name]
        if ($mostrar[$c.Name]) { $soma += [math]::Max($c.MinimumWidth, $(if ($c.AutoSizeMode -eq 'None') { $c.Width } else { 0 })) }
    }
    foreach ($nome in $OrdemOcultar) {
        if ($soma -le $disp) { break }
        $c = $Grade.Columns[$nome]
        if (-not $c -or -not $mostrar[$nome]) { continue }
        $mostrar[$nome] = $false
        $soma -= $c.MinimumWidth
    }
    foreach ($c in $Grade.Columns) { if ($c.Visible -ne $mostrar[$c.Name]) { $c.Visible = $mostrar[$c.Name] } }
}

function Update-LayoutHub {
    <#
      Layout responsivo do painel:
        - cabeçalho: + Nova conta, engrenagem (notificações) e ⋯ (ferramentas)
        - cadastro só aparece quando aberto (Nova conta / Editar detalhes)
        - campos: todos numa linha, 3 ou 2 por linha conforme a largura
        - colunas somem por prioridade (Última troca > Vencimento > Senha > Domínio)
        - em telas baixas, a descrição e a legenda são ocultadas para a tabela ganhar espaço
    #>
    $h = $script:Hub
    if (-not $h -or $h.Montando) { return }
    $f = $h.Form
    if ($f.WindowState -eq 'Minimized') { return }
    if ($h.Mini) { Update-LayoutMini; return }
    $W = $f.ClientSize.Width; $AltCli = $f.ClientSize.Height
    $P = if ($W -lt (D 720)) { D 16 } else { D 24 }
    $Larg = $W - 2 * $P
    $compacto = $AltCli -lt (D 660)
    $ponto = { param($x, $y) New-Object System.Drawing.Point([int]$x, [int]$y) }

    $f.SuspendLayout()
    try {
        # Barra de título: tudo centralizado na mesma linha dos botões da janela (centro em y = 21)
        $centro = D 21
        $bx = $W - (D 6)
        foreach ($b in $h.BotoesJanela) { if (-not $b.Visible) { continue }; $bx -= $b.Width; $b.Location = & $ponto $bx (D 6) }
        $h.Maximizar.Text = if ($f.Maximizada) { $h.GlifoRestaurar } else { $h.GlifoMaximizar }
        $h.SepJanela.Location = & $ponto ($bx - (D 8)) ($centro - $h.SepJanela.Height / 2)
        $x = $h.SepJanela.Left - (D 8)
        $h.Atualizar.Visible = [bool]$h.AtualizarVisivel
        foreach ($b in @($h.Ferramentas, $h.Engrenagem, $h.Sino, $h.Atualizar)) {
            if ($b -eq $h.Atualizar -and -not $h.AtualizarVisivel) { continue }
            $x -= $b.Width; $b.Location = & $ponto $x ($centro - $b.Height / 2); $x -= D 2
        }
        $h.Icone.Size = New-Object System.Drawing.Size((D 24), (D 24))
        $h.Icone.Location = & $ponto $P ($centro - (D 12))
        $h.Titulo.Location = & $ponto ($P + (D 34)) ($centro - $h.TituloAltura / 2)
        $h.Titulo.Size = New-Object System.Drawing.Size([int][math]::Max(0, $x - (D 12) - $h.Titulo.Left), $h.TituloAltura)   # janela estreita: o título encolhe com reticências
        $y = D 50

        $h.Sub.Visible = -not $compacto
        if ($h.Sub.Visible) { $h.Sub.Location = & $ponto $P $y; Set-TextoRotulo $h.Sub $h.SubTexto $Larg; $y = $h.Sub.Bottom + (D 14) }
        else { $y += D 4 }

        # Cadastro (só quando aberto)
        $aberto = [bool]$h.CadastroAberto
        foreach ($ctl in @($h.Sec1, $h.Salvar, $h.Limpar) + @($h.Campos | ForEach-Object { $_.Rotulo; $_.Painel })) { $ctl.Visible = $aberto }
        if ($aberto) {
            $h.Sec1.Location = & $ponto $P $y; Set-TextoRotulo $h.Sec1 $h.Sec1.Text $Larg; $y = $h.Sec1.Bottom + (D 6)
            $nCampos = $h.Campos.Count
            $cols = if ($Larg -ge (D 1180)) { $nCampos } elseif ($Larg -ge (D 620)) { 3 } else { 2 }
            $gap = D 12
            $cw = [int](($Larg - ($cols - 1) * $gap) / $cols)
            for ($i = 0; $i -lt $nCampos; $i++) {
                $c = $h.Campos[$i]
                $col = $i % $cols; $lin = [math]::Floor($i / $cols)
                $x = $P + $col * ($cw + $gap)
                $yy = $y + $lin * ($h.AlturaCampo + (D 10))
                $c.Rotulo.Location = & $ponto $x $yy; $c.Rotulo.Width = $cw
                $c.Painel.Location = & $ponto $x ($c.Rotulo.Bottom + (D 4)); $c.Painel.Width = $cw
                $c.Caixa.Width = $cw - (D 24)
            }
            $y = ($h.Campos | ForEach-Object { $_.Painel.Bottom } | Measure-Object -Maximum).Maximum + (D 12)
            $h.Salvar.Location = & $ponto $P $y
            $h.Limpar.Location = & $ponto ($h.Salvar.Right + (D 10)) $y
            $y = $h.Salvar.Bottom + (D 18)
        }

        # Barra de ferramentas da lista: [+ Nova conta] [busca .........]   mensagem de status
        # (ação principal à esquerda, como "Novo" no Outlook/GitHub; a busca ocupa o espaço que sobra, até um limite)
        # 3.17.0: o botão "Etiquetas ▾" saiu daqui — o filtro por etiqueta mora agora em ⋯ "Mais" (a coluna
        # Etiqueta já filtra com um clique). $h.Filtro continua existindo, só que fora da tela, só como âncora.
        $h.Sec2.Visible = $false
        $altBarra = D 34
        if ($Larg -lt (D 560)) { $h.NovaConta.Text = '+'; $h.NovaConta.Width = D 40 } else { $h.NovaConta.Text = '+  Nova conta'; $h.NovaConta.Width = D 136 }
        $h.NovaConta.Height = $altBarra
        $h.NovaConta.Location = & $ponto $P $y
        $livre = $Larg - $h.NovaConta.Width - (D 20)
        $largBusca = [int][math]::Max((D 120), [math]::Min((D 380), $livre - $(if ($Larg -ge (D 900)) { D 220 } else { 0 })))
        $h.Busca.Location = & $ponto ($h.NovaConta.Right + (D 10)) $y
        $h.Busca.Size = New-Object System.Drawing.Size($largBusca, $altBarra)
        $h.CaixaBusca.Width = $largBusca - (D 40)
        $h.CaixaBusca.Top = [int](($altBarra - $h.CaixaBusca.PreferredHeight) / 2); $h.DicaBusca.Top = $h.CaixaBusca.Top
        $h.DicaBusca.Text = if ($largBusca -ge (D 300)) { 'Buscar conta, domínio ou etiqueta  (Ctrl+F)' } else { 'Buscar  (Ctrl+F)' }
        $yTabela = $y + $altBarra + (D 10)

        # Rodapé, de baixo para cima
        Set-TextoRotulo $h.Versao $h.VersaoTexto $Larg
        $yb = $AltCli - $P - $h.Versao.Height
        $h.Versao.Location = & $ponto $P $yb
        # 3.18.0: a mensagem de status (a mesma de sempre, Set-MensagemHub) mudou da barra de ferramentas para
        # cá, logo abaixo da barra de progresso — é onde o "Iniciando o monitor de X… NN%" aparece agora.
        $h.Mensagem.Visible = $true
        $yb -= (D 2) + $h.Mensagem.Height
        $h.Mensagem.Location = & $ponto $P $yb
        $h.Mensagem.Width = $Larg
        # Barra de progresso grande — acompanha a largura da janela; parada e vazia quando não há nada em andamento.
        $yb -= (D 6) + $h.BarraProgresso.Height
        $h.BarraProgresso.Location = & $ponto $P $yb
        $h.BarraProgresso.Width = $Larg
        Update-BarraProgresso
        $h.FaixaAtu.Visible = [bool]$h.FaixaVisivel
        if ($h.FaixaVisivel) {
            $hf = D 44
            $yb -= (D 8) + $hf
            $h.FaixaAtu.Location = & $ponto $P $yb
            $h.FaixaAtu.Size = New-Object System.Drawing.Size($Larg, $hf)
            $h.FaixaIcone.Location = & $ponto (D 12) (($hf - $h.FaixaIcone.Height) / 2)
            $h.FaixaBotao.Width = $(if ($Larg -lt (D 520)) { D 112 } else { D 140 })
            $h.FaixaBotao.Text = $(if ($Larg -lt (D 520)) { 'Atualizar' } else { 'Atualizar agora' })
            $h.FaixaBotao.Location = & $ponto ($Larg - (D 8) - $h.FaixaBotao.Width) (($hf - $h.FaixaBotao.Height) / 2)
            $h.FaixaLink.Visible = ($Larg -ge (D 600))
            $xl = $h.FaixaBotao.Left - (D 12)
            if ($h.FaixaLink.Visible) { $xl -= $h.FaixaLink.PreferredWidth; $h.FaixaLink.Location = & $ponto $xl (($hf - $h.FaixaLink.PreferredHeight) / 2); $xl -= D 12 }
            $h.FaixaTexto.Location = & $ponto (D 40) 0
            $h.FaixaTexto.Size = New-Object System.Drawing.Size([int][math]::Max((D 40), $xl - (D 40)), $hf)
        }
        $h.Legenda.Visible = -not $compacto
        if ($h.Legenda.Visible) {
            Set-TextoRotulo $h.Legenda $h.LegendaTexto $Larg
            $yb -= (D 6) + $h.Legenda.Height
            $h.Legenda.Location = & $ponto $P $yb
        }

        # Tabela ocupa todo o espaço que sobra
        $alt = [math]::Max((D 110), $yb - (D 12) - $yTabela)
        $h.Caixa.Location = & $ponto $P $yTabela
        $h.Caixa.Size = New-Object System.Drawing.Size($Larg, $alt)
        $g = $h.Grade
        $quer = @{}
        foreach ($coluna in $g.Columns) {
            $quer[$coluna.Name] = if ($h.ColunasUsuario.ContainsKey($coluna.Name)) { [bool]$h.ColunasUsuario[$coluna.Name] } else { $true }
        }
        Set-ColunasCabem $g ($h.Caixa.Width - $h.Caixa.Padding.Horizontal) $quer @('UltimaTroca', 'Vencimento', 'Dominio', 'Etiqueta', 'Situacao', 'Senha')
        Set-TextoRotulo $h.Vazio $h.Vazio.Text ([math]::Max((D 100), $h.Caixa.Width - (D 40)))
        $h.Vazio.Location = & $ponto (D 20) ([int](($h.Caixa.Height - $h.Vazio.Height) / 2))
    } finally {
        $f.ResumeLayout()
        $f.Invalidate()
    }
}


#region ============================ Registro de diagnóstico ============================
# Arquivos em %LOCALAPPDATA%\SenhaAD\logs, um por dia, com rotação (2 MB) e limpeza (14 dias).
# NUNCA registra senhas: só eventos, códigos de erro e contexto.
$DirLogs = Join-Path $env:LOCALAPPDATA 'SenhaAD\logs'
$script:LogLimpo = $false

function Write-Log([string]$Mensagem, [string]$Nivel = 'INFO') {
    try {
        if (-not (Test-Path $DirLogs)) { New-Item -ItemType Directory -Path $DirLogs -Force | Out-Null }
        if (-not $script:LogLimpo) {
            $script:LogLimpo = $true
            Get-ChildItem $DirLogs -Filter 'SenhaAD-*.log' -ErrorAction SilentlyContinue |
                Where-Object { $_.LastWriteTime -lt (Get-Date).AddDays(-14) } | Remove-Item -Force -ErrorAction SilentlyContinue
        }
        $arq = Join-Path $DirLogs ('SenhaAD-{0}.log' -f (Get-Date -Format 'yyyyMMdd'))
        $ctx = $Modo
        if ($script:Config -and $script:Config.Id) { $ctx += ':' + $script:Config.Id }
        $linha = '{0} [{1,-5}] [{2,6}] [{3}] {4}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'), $Nivel, $PID, $ctx, ($Mensagem -replace "`r?`n", ' | ')
        $mx = New-Object System.Threading.Mutex($false, 'Local\SenhaAD-Log')
        $tem = $false
        try {
            try { $tem = $mx.WaitOne(2000) } catch [System.Threading.AbandonedMutexException] { $tem = $true }
            if ((Test-Path $arq) -and (Get-Item $arq).Length -gt 2MB) {
                Move-Item $arq ($arq -replace '\.log$', ('-' + (Get-Date -Format 'HHmmss') + '.log')) -Force
            }
            [System.IO.File]::AppendAllText($arq, $linha + "`r`n", (New-Object System.Text.UTF8Encoding($false)))
        } finally {
            if ($tem) { try { $mx.ReleaseMutex() } catch { } }
            $mx.Dispose()
        }
    } catch { }
    if ($Nivel -eq 'ERRO' -and (Get-Command Add-Notificacao -ErrorAction SilentlyContinue)) {
        # todo erro registrado também aparece no sino (o texto completo fica no log)
        $curto = ($Mensagem -split ' \| tipos:')[0]
        if ($curto.Length -gt 220) { $curto = $curto.Substring(0, 217) + '...' }
        try { Add-Notificacao 'erro' 'Erro no Senha AD' $curto 3 'logs' } catch { }
    }
}

function Format-ErroLog($Registro) {
    # mensagem + códigos de toda a cadeia de exceções + pilha do script
    $ex = if ($Registro -is [System.Management.Automation.ErrorRecord]) { $Registro.Exception } else { $Registro }
    $x = Get-CodigosErro $ex
    $pilha = if ($Registro -is [System.Management.Automation.ErrorRecord]) { $Registro.ScriptStackTrace } else { '' }
    "{0} | tipos: {1} | códigos: {2}{3}" -f $ex.Message, ($x.Tipos -join ','), ($x.Codigos -join ','), $(if ($pilha) { " | pilha: $pilha" } else { '' })
}

function Export-Diagnostico {
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Title = 'Salvar diagnóstico do Senha AD'
    $dlg.Filter = 'Pacote de diagnóstico (*.zip)|*.zip'
    $dlg.FileName = 'SenhaAD-diagnostico-{0}.zip' -f (Get-Date -Format 'yyyyMMdd-HHmm')
    $dlg.InitialDirectory = [Environment]::GetFolderPath('Desktop')
    if ($dlg.ShowDialog() -ne 'OK') { return }
    $tmp = Join-Path $env:TEMP ('SenhaAD-diag-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    try {
        New-Item -ItemType Directory -Path (Join-Path $tmp 'logs') -Force | Out-Null
        Get-ChildItem $DirLogs -Filter 'SenhaAD-*.log' -ErrorAction SilentlyContinue |
            Where-Object { $_.LastWriteTime -ge (Get-Date).AddDays(-7) } | Copy-Item -Destination (Join-Path $tmp 'logs')

        $l = New-Object System.Collections.Generic.List[string]
        $l.Add("Diagnóstico do Senha AD - $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
        $l.Add('Este arquivo NÃO contém senhas.')
        $l.Add('')
        $l.Add("Versão em execução: $VersaoApp  ·  instalada: $(Get-VersaoInstalada)")
        $l.Add("Executável: $([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName)")
        $l.Add("PowerShell: $($PSVersionTable.PSVersion)  ·  CLR: $($PSVersionTable.CLRVersion)  ·  64 bits: $([Environment]::Is64BitProcess)")
        try { $l.Add(".NET Framework (release): $((Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full').Release)") } catch { }
        try { $os = Get-CimInstance Win32_OperatingSystem; $l.Add("Windows: $($os.Caption) $($os.Version) build $($os.BuildNumber)") } catch { }
        $l.Add("Idioma: $((Get-Culture).Name)  ·  escala de tela: $([math]::Round($script:Escala * 100))%")
        foreach ($t in [System.Windows.Forms.Screen]::AllScreens) { $l.Add("Monitor: $($t.DeviceName) $($t.Bounds.Width)x$($t.Bounds.Height) área útil $($t.WorkingArea) principal=$($t.Primary)") }
        $l.Add("RSAT (módulo ActiveDirectory): $([bool](Get-Module -ListAvailable ActiveDirectory))  ·  ps2exe: $([bool](Get-Module -ListAvailable ps2exe))")
        $l.Add("Ícone da bandeja ativo: $(Test-BandejaAtiva)")
        $cfgCofre = Get-ConfigCofre
        $l.Add("Cofre: proteção=$($cfgCofre.Modo)  ·  bloqueio automático=$($cfgCofre.BloqueioMin) min")
        $l.Add('')
        $l.Add('Preferências de avisos:')
        $p = Get-Preferencias; foreach ($k in $p.Keys) { $l.Add("  $k = $($p[$k])") }
        $l.Add('')
        $l.Add('Contas (sem senhas):')
        foreach ($c in Get-Contas) {
            $l.Add(("  {0} | monitorar={1} | monitor ativo={2} | situação={3} | consulta={4} | controlador={5} | runas={6} | senha guardada={7}" -f
                $c.Id, $c.Monitorar, (Test-MonitorAtivo $c.Id), $c.Situacao, $c.ConsultadoEm, $c.Controlador, $c.RunasUsuario, [bool]($c.SenhaCifrada -or $c.SenhaPendente)))
        }
        $l.Add('')
        $l.Add('Processos do Senha AD:')
        try {
            Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='SenhaAD.exe'" |
                Where-Object { $_.CommandLine -match 'AD-SenhaMonitor\.ps1|SenhaAD\.exe' } |
                ForEach-Object { $l.Add("  PID $($_.ProcessId): $($_.CommandLine)") }
        } catch { }
        $l.Add('')
        $at = Get-AtalhosApp
        foreach ($n in $at.Keys) { $l.Add("Atalho $n : $($at[$n]) existe=$(Test-Path $at[$n])") }
        [System.IO.File]::WriteAllLines((Join-Path $tmp 'ambiente.txt'), $l, (New-Object System.Text.UTF8Encoding($true)))

        if (Test-Path $dlg.FileName) { Remove-Item $dlg.FileName -Force }
        Compress-Archive -Path (Join-Path $tmp '*') -DestinationPath $dlg.FileName -Force
        Write-Log "Diagnóstico exportado: $($dlg.FileName)"
        if (Show-Confirmacao 'Diagnóstico salvo' "Arquivo: $($dlg.FileName)`r`n`r`nEle traz os registros dos últimos 7 dias e informações do ambiente, sem nenhuma senha." 0 'Mostrar na pasta' 'Fechar') {
            Start-Process explorer.exe "/select,`"$($dlg.FileName)`""
        }
    } catch {
        Write-Log ("Falha ao exportar diagnóstico: " + (Format-ErroLog $_)) 'ERRO'
        [void](Show-Confirmacao 'Diagnóstico' "Não foi possível gerar o arquivo: $($_.Exception.Message)" 3 'OK' -SemCancelar)
    } finally {
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}
#endregion

#region ============================ Cofre: proteção (Windows / Windows Hello / senha mestra) ============================
# Camadas:
#   - sempre: DPAPI do Windows (só o seu usuário, nesta máquina)
#   - "Senha mestra": além da DPAPI, cada senha é cifrada com AES-256 + HMAC, chave derivada da senha mestra
#     (PBKDF2-SHA256, 310 mil iterações). Sem a senha mestra, nem um programa com o seu usuário consegue ler.
#   - "Windows Hello": PIN/biometria antes de revelar ou copiar (barreira de presença, sobre a DPAPI).
$IteracoesCofre = 310000
$script:Cofre = @{ Chave = $null; AbertoAte = [datetime]::MinValue; Falhas = 0; EsperaAte = [datetime]::MinValue; Modo = $null }

function Get-ConfigCofre {
    $k = Join-Path $ChaveReg 'Cofre'
    $c = @{ Modo = 'Windows'; BloqueioMin = 5; LembrarHoras = 8; Sal = $null; Verificador = $null; Iteracoes = $IteracoesCofre; RecSal = $null; RecCifra = $null }
    if (Test-Path $k) {
        $p = Get-ItemProperty $k
        if ($p.Modo -in 'Windows', 'Hello', 'Mestra') { $c.Modo = [string]$p.Modo }
        if ($p.BloqueioMin) { $c.BloqueioMin = [int]$p.BloqueioMin }
        if ($null -ne $p.LembrarHoras) { $c.LembrarHoras = [int]$p.LembrarHoras }
        if ($p.Sal) { $c.Sal = [string]$p.Sal }
        if ($p.Verificador) { $c.Verificador = [string]$p.Verificador }
        if ($p.Iteracoes) { $c.Iteracoes = [int]$p.Iteracoes }
        if ($p.RecSal) { $c.RecSal = [string]$p.RecSal }
        if ($p.RecCifra) { $c.RecCifra = [string]$p.RecCifra }
    }
    return $c
}

function Save-ConfigCofre([hashtable]$Valores) {
    $k = Join-Path $ChaveReg 'Cofre'
    if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null }
    foreach ($n in $Valores.Keys) {
        if ($null -eq $Valores[$n]) { Remove-ItemProperty $k -Name $n -ErrorAction SilentlyContinue }
        elseif ($Valores[$n] -is [int]) { Set-ItemProperty $k -Name $n -Value $Valores[$n] -Type DWord }
        else { Set-ItemProperty $k -Name $n -Value ([string]$Valores[$n]) }
    }
    $script:Cofre.Modo = $null
}

function Get-ModoCofre {
    if (-not $script:Cofre.Modo) { $script:Cofre.Modo = (Get-ConfigCofre).Modo }
    return $script:Cofre.Modo
}

function Test-CofreAberto {
    $m = Get-ModoCofre
    if ($m -eq 'Windows') { return $true }
    if ((Get-Date) -ge $script:Cofre.AbertoAte) { return $false }
    if ($m -eq 'Mestra' -and -not $script:Cofre.Chave) { return $false }
    return $true
}

function Test-ChaveCofre([byte[]]$Chave) {
    $cfg = Get-ConfigCofre
    if (-not $cfg.Verificador) { return $false }
    try { return ([System.Text.Encoding]::UTF8.GetString([SenhaAD.Cripto]::Abrir($Chave, $cfg.Verificador)) -eq 'SenhaAD-cofre-ok') } catch { return $false }
}

$script:EntropiaCacheCofre = [System.Text.Encoding]::UTF8.GetBytes('SenhaAD-cache-chave-mestra-v1')

function Save-CacheChaveCofre([byte[]]$Chave, [int]$Horas) {
    <#
      3.16.0: lembrar a chave mestra entre aberturas do programa (não só dentro da mesma sessão), para não pedir
      a senha "toda vez que entro no programa" — só quando algo de fato indica risco (ver Clear-CacheChaveCofre).
      Protegida com DPAPI (CurrentUser): só é lida por um processo rodando com a sua conta do Windows.
    #>
    $k = Join-Path $ChaveReg 'Cofre'
    if ($Horas -le 0) { Clear-CacheChaveCofre; return }
    try {
        $cifra = [Convert]::ToBase64String([System.Security.Cryptography.ProtectedData]::Protect($Chave, $script:EntropiaCacheCofre, 'CurrentUser'))
        Set-ItemProperty $k -Name ChaveCache -Value $cifra
        Set-ItemProperty $k -Name ChaveCacheAte -Value ((Get-Date).AddHours($Horas).ToString('o'))
    } catch { Write-Log ('Não foi possível lembrar a chave do cofre: ' + (Format-ErroLog $_)) 'AVISO' }
}

function Get-CacheChaveCofre {
    $k = Join-Path $ChaveReg 'Cofre'
    if (-not (Test-Path $k)) { return $null }
    $p = Get-ItemProperty $k
    if (-not $p.ChaveCache -or -not $p.ChaveCacheAte) { return $null }
    try { if ((Get-Date) -ge [datetime]::Parse([string]$p.ChaveCacheAte, $null, [System.Globalization.DateTimeStyles]::RoundtripKind)) { Clear-CacheChaveCofre; return $null } }
    catch { Clear-CacheChaveCofre; return $null }
    try {
        $kb = [System.Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String([string]$p.ChaveCache), $script:EntropiaCacheCofre, 'CurrentUser')
        if (Test-ChaveCofre $kb) { return $kb }
        [Array]::Clear($kb, 0, $kb.Length)
    } catch { }
    Clear-CacheChaveCofre
    return $null
}

function Clear-CacheChaveCofre {
    $k = Join-Path $ChaveReg 'Cofre'
    Remove-ItemProperty $k -Name ChaveCache, ChaveCacheAte -ErrorAction SilentlyContinue
}

function Invoke-WindowsHello([string]$Mensagem) {
    try {
        Add-Type -AssemblyName System.Runtime.WindowsRuntime
        $null = [Windows.Security.Credentials.UI.UserConsentVerifier, Windows.Security.Credentials.UI, ContentType = WindowsRuntime]
        $asTask = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
            $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
        } | Select-Object -First 1
        $aguardar = {
            param($operacao, [type]$tipo)
            $t = $asTask.MakeGenericMethod($tipo).Invoke($null, @($operacao))
            while (-not $t.IsCompleted) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 40 }
            $t.Result
        }
        $disp = & $aguardar ([Windows.Security.Credentials.UI.UserConsentVerifier]::CheckAvailabilityAsync()) ([Windows.Security.Credentials.UI.UserConsentVerifierAvailability])
        if ("$disp" -ne 'Available') { return @{ Ok = $false; Motivo = "Windows Hello indisponível nesta máquina ($disp)." } }
        $r = & $aguardar ([Windows.Security.Credentials.UI.UserConsentVerifier]::RequestVerificationAsync($Mensagem)) ([Windows.Security.Credentials.UI.UserConsentVerificationResult])
        return @{ Ok = ("$r" -eq 'Verified'); Motivo = "$r" }
    } catch {
        return @{ Ok = $false; Motivo = "Windows Hello não pôde ser usado: $($_.Exception.Message)" }
    }
}

function Unlock-Cofre([string]$Motivo) {
    $modo = Get-ModoCofre
    if ($modo -eq 'Windows') { return $true }
    $cfg = Get-ConfigCofre
    if (Test-CofreAberto) { $script:Cofre.AbertoAte = (Get-Date).AddMinutes($cfg.BloqueioMin); return $true }
    if ($modo -eq 'Mestra' -and -not $script:Cofre.Chave) {
        $kb = Get-CacheChaveCofre
        if ($kb) {
            $script:Cofre.Chave = $kb
            $script:Cofre.AbertoAte = (Get-Date).AddMinutes($cfg.BloqueioMin)
            Write-Log "Cofre desbloqueado automaticamente (chave lembrada) para: $Motivo"
            Move-SenhasPendentes
            return $true
        }
    }
    if ((Get-Date) -lt $script:Cofre.EsperaAte) {
        [void](Show-Confirmacao 'Cofre bloqueado' "Muitas tentativas incorretas. Tente de novo em $([int]($script:Cofre.EsperaAte - (Get-Date)).TotalSeconds) segundos." 3 'OK' -SemCancelar)
        return $false
    }
    if ($modo -eq 'Mestra' -and -not $cfg.Sal) {
        [void](Show-Confirmacao 'Cofre' 'A configuração da senha mestra está incompleta. Redefina a proteção em Ferramentas > Proteção do cofre.' 3 'OK' -SemCancelar)
        return $false
    }
    $ok = $false
    $janela = if ($script:Hub) { $script:Hub.Form } else { $null }
    $topo = if ($janela) { $janela.TopMost } else { $false }
    if ($janela) { $janela.TopMost = $false }   # o diálogo do Windows Hello não pode ficar atrás da miniatura
    try {
        if ($modo -eq 'Hello') {
            $r = Invoke-WindowsHello "Senha AD: confirme sua identidade para $Motivo."
            $ok = $r.Ok
            if (-not $ok) {
                Write-Log "Desbloqueio pelo Windows Hello recusado: $($r.Motivo)" 'AVISO'
                if ($r.Motivo -match 'indisponível|não pôde') { [void](Show-Confirmacao 'Windows Hello' "$($r.Motivo) Ajuste a proteção em Ferramentas > Proteção do cofre." 3 'OK' -SemCancelar) }
            }
        } else {
            $erro = ''
            for ($tent = 0; $tent -lt 3 -and -not $ok; $tent++) {
                $s = Show-SenhaDialogo -Titulo 'Desbloquear cofre' -Texto "Digite a senha mestra para $Motivo." -Erro $erro -Ok 'Desbloquear'
                if ($null -eq $s) { break }
                [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
                $k = [SenhaAD.Cripto]::Derivar($s, [Convert]::FromBase64String($cfg.Sal), $cfg.Iteracoes)
                $s = $null
                if (Test-ChaveCofre $k) { $script:Cofre.Chave = $k; $ok = $true; Save-CacheChaveCofre $k $cfg.LembrarHoras }
                else {
                    [Array]::Clear($k, 0, $k.Length)
                    $script:Cofre.Falhas++
                    $erro = 'Senha mestra incorreta.'
                    Write-Log "Senha mestra incorreta (falha $($script:Cofre.Falhas))" 'AVISO'
                }
            }
            if (-not $ok -and $script:Cofre.Falhas -ge 3) { $script:Cofre.EsperaAte = (Get-Date).AddSeconds(30 * [math]::Min(10, $script:Cofre.Falhas - 2)) }
        }
    } finally {
        if ($janela) { $janela.TopMost = $topo }
    }
    if ($ok) {
        $script:Cofre.Falhas = 0
        $script:Cofre.AbertoAte = (Get-Date).AddMinutes($cfg.BloqueioMin)
        Write-Log "Cofre desbloqueado ($modo) para: $Motivo"
        Move-SenhasPendentes
    }
    return $ok
}

function Lock-Cofre([string]$Motivo = 'manual', [switch]$ManterLembranca) {
    <#
      3.16.0: $ManterLembranca mantém a chave lembrada em disco (ver Save-CacheChaveCofre) — usado só ao fechar o
      painel normalmente, para reabrir sem pedir a senha de novo. Qualquer gatilho de risco (bloquear o Windows,
      minimizar, "Bloquear o cofre agora") chama sem isso e apaga a lembrança também.
    #>
    $estava = ($script:Cofre.Chave -or $script:Cofre.AbertoAte -gt (Get-Date))
    if ($script:Cofre.Chave) { [Array]::Clear($script:Cofre.Chave, 0, $script:Cofre.Chave.Length); $script:Cofre.Chave = $null }
    $script:Cofre.AbertoAte = [datetime]::MinValue
    if (-not $ManterLembranca) { try { Clear-CacheChaveCofre } catch { } }
    $h = $script:Hub
    if ($h -and $h.Reveladas -and $h.Reveladas.Count) {
        $h.Reveladas.Clear()
        [SenhaAD.Kit]::ProtegerCaptura($h.Form.Handle, $false)
        Update-TabelaHub -Forcar
    }
    if ($estava) { Write-Log "Cofre bloqueado ($Motivo)" }
}

# ---------- DPAPI + camada da senha mestra ----------
function Protect-Dpapi([string]$Id, [string]$Texto) {
    $b = [System.Text.Encoding]::UTF8.GetBytes($Texto)
    try { return [Convert]::ToBase64String([System.Security.Cryptography.ProtectedData]::Protect($b, (Get-EntropiaConta $Id), 'CurrentUser')) }
    finally { [Array]::Clear($b, 0, $b.Length) }
}

function Unprotect-Dpapi([string]$Id, [string]$Cifra) {
    $b = [System.Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($Cifra), (Get-EntropiaConta $Id), 'CurrentUser')
    try { return [System.Text.Encoding]::UTF8.GetString($b) } finally { [Array]::Clear($b, 0, $b.Length) }
}

function Protect-SenhaConta([string]$Id, [string]$Texto) {
    $interno = $Texto
    if ((Get-ModoCofre) -eq 'Mestra') {
        if (-not $script:Cofre.Chave) { throw 'Cofre bloqueado: desbloqueie com a senha mestra.' }
        $interno = 'm1:' + [SenhaAD.Cripto]::Selar($script:Cofre.Chave, [System.Text.Encoding]::UTF8.GetBytes($Texto))
    }
    return Protect-Dpapi $Id $interno
}

function Unprotect-SenhaConta([string]$Id, [string]$Cifra) {
    $interno = Unprotect-Dpapi $Id $Cifra
    if ($interno.StartsWith('m1:')) {
        if (-not $script:Cofre.Chave) { throw 'Cofre bloqueado: desbloqueie com a senha mestra.' }
        $b = [SenhaAD.Cripto]::Abrir($script:Cofre.Chave, $interno.Substring(3))
        try { return [System.Text.Encoding]::UTF8.GetString($b) } finally { [Array]::Clear($b, 0, $b.Length) }
    }
    return $interno
}

function Save-SenhaConta([string]$Id, $Texto) {
    $k = Join-Path (Join-Path $ChaveReg 'Contas') $Id
    if (-not (Test-Path $k)) { return }
    if ($null -eq $Texto -or $Texto -eq '') {
        Remove-ItemProperty $k -Name SenhaCifrada, SenhaGuardadaEm, SenhaPendente -ErrorAction SilentlyContinue
        Write-Log "Senha guardada removida: $Id"
    } else {
        Set-ItemProperty $k -Name SenhaCifrada -Value (Protect-SenhaConta $Id $Texto)
        Set-ItemProperty $k -Name SenhaGuardadaEm -Value ((Get-Date).ToString('yyyy-MM-dd HH:mm'))
        Remove-ItemProperty $k -Name SenhaPendente -ErrorAction SilentlyContinue
    }
}

function Save-SenhaPendente([string]$Id, [string]$Texto) {
    # usado pelo monitor quando o cofre tem senha mestra: guarda só com DPAPI até o próximo desbloqueio no painel
    $k = Join-Path (Join-Path $ChaveReg 'Contas') $Id
    if (Test-Path $k) { Set-ItemProperty $k -Name SenhaPendente -Value (Protect-Dpapi $Id $Texto) }
}

function Get-SenhaConta([string]$Id) {
    $c = Get-Conta $Id
    if (-not $c) { return $null }
    if ($c.SenhaPendente) { return Unprotect-Dpapi $Id $c.SenhaPendente }
    if ($c.SenhaCifrada) { return Unprotect-SenhaConta $Id $c.SenhaCifrada }
    return $null
}

function Move-SenhasPendentes {
    if ((Get-ModoCofre) -ne 'Mestra' -or -not $script:Cofre.Chave) { return }
    foreach ($c in Get-Contas) {
        if (-not $c.SenhaPendente) { continue }
        try { Save-SenhaConta $c.Id (Unprotect-Dpapi $c.Id $c.SenhaPendente); Write-Log "Senha pendente incorporada ao cofre: $($c.Id)" }
        catch { Write-Log ("Falha ao incorporar senha pendente de $($c.Id): " + (Format-ErroLog $_)) 'ERRO' }
    }
}

function Update-SenhaAposTroca([string]$Id, [string]$Texto) {
    # chamado pelo monitor depois de uma troca bem-sucedida
    $c = Get-Conta $Id
    if (-not $c -or -not ($c.SenhaCifrada -or $c.SenhaPendente)) { return $false }
    if ((Get-ModoCofre) -eq 'Mestra') { Save-SenhaPendente $Id $Texto } else { Save-SenhaConta $Id $Texto }
    Write-Log "Senha guardada atualizada após a troca ($((Get-ModoCofre)))"
    return $true
}

function Get-SenhasEmClaro {
    # para mudar a proteção, exportar backup etc. (exige cofre aberto)
    $r = @{}
    foreach ($c in Get-Contas) {
        if ($c.SenhaCifrada -or $c.SenhaPendente) { $r[$c.Id] = Get-SenhaConta $c.Id }
    }
    return $r
}

function New-CodigoRecuperacao {
    <# 3.17.0: código legível (sem 0/O/1/I/L) para o kit de recuperação da senha mestra. #>
    $alfabeto = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'
    $bytes = [SenhaAD.Cripto]::Aleatorio(20)
    $sb = New-Object System.Text.StringBuilder
    foreach ($b in $bytes) { [void]$sb.Append($alfabeto[$b % $alfabeto.Length]) }
    $s = $sb.ToString()
    return ($s -split '(.{5})' | Where-Object { $_ }) -join '-'
}

function New-ChaveMestra([string]$Senha) {
    $sal = [SenhaAD.Cripto]::Aleatorio(16)
    $k = [SenhaAD.Cripto]::Derivar($Senha, $sal, $IteracoesCofre)
    $verif = [SenhaAD.Cripto]::Selar($k, [System.Text.Encoding]::UTF8.GetBytes('SenhaAD-cofre-ok'))
    # 3.17.0: kit de recuperação — a mesma chave também fica selada sob um código aleatório, para dar acesso
    # numa troca de máquina ou senha mestra esquecida, sem precisar enviar nada por e-mail.
    $codigo = New-CodigoRecuperacao
    $recSal = [SenhaAD.Cripto]::Aleatorio(16)
    $recK = [SenhaAD.Cripto]::Derivar($codigo, $recSal, $IteracoesCofre)
    $recCifra = [SenhaAD.Cripto]::Selar($recK, $k)
    [Array]::Clear($recK, 0, $recK.Length)
    return @{ Chave = $k; Sal = [Convert]::ToBase64String($sal); Verificador = $verif; Codigo = $codigo; RecSal = [Convert]::ToBase64String($recSal); RecCifra = $recCifra }
}

function Show-KitRecuperacao([string]$Codigo) {
    $W = D 440; $P = D 24; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = 'Código de recuperação'
    $f.Controls.Add((New-Icone 1 $P ($P - (D 2))))
    $tit = New-Rotulo 'Guarde seu código de recuperação' ($P + (D 38)) ($P + (D 1)) ($Larg - (D 38)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $sub = New-Rotulo 'Se esquecer a senha mestra ou trocar de computador, esse código é a única forma de voltar a acessar as senhas guardadas. Ele só aparece agora; o programa não guarda uma cópia dele. Anote, imprima ou guarde num lugar seguro.' $P ($tit.Bottom + (D 12)) $Larg 9.5 'Regular' $Cor.Texto
    $f.Controls.Add($sub)
    $y = $sub.Bottom + (D 16)
    $caixa = New-Object SenhaAD.RoundPanel
    $caixa.Radius = D 10; $caixa.Fill = $Cor.Campo; $caixa.BackColor = $Cor.Campo
    $caixa.Location = New-Object System.Drawing.Point($P, $y); $caixa.Size = New-Object System.Drawing.Size($Larg, (D 54))
    $lblCod = New-Rotulo $Codigo (D 14) (D 16) ($Larg - (D 28)) 13 'Bold' $Cor.Titulo
    $lblCod.TextAlign = 'MiddleCenter'
    $caixa.Controls.Add($lblCod)
    $f.Controls.Add($caixa)
    $y = $caixa.Bottom + (D 12)
    $bCopiar = New-Botao 'Copiar código' $P $y $Larg
    $f.Controls.Add($bCopiar); $y = $bCopiar.Bottom + (D 14)
    $bOk = New-Botao 'Já guardei, continuar' $P $y $Larg -Primario
    $f.Controls.Add($bOk); $y = $bOk.Bottom + $P
    $f.Height = $y
    Set-Centro $f
    $bCopiar.add_Click({ [System.Windows.Forms.Clipboard]::SetText($Codigo); $this.Text = 'Copiado ' + [char]0x2713 })
    $bOk.add_Click({ $this.FindForm().Close() })
    $f.add_Shown({ $this.Activate() })
    [void]$f.ShowDialog()
    $f.Dispose()
}

function Show-RecuperarSenhaMestra {
    <# 3.17.0: recupera o acesso com o código do kit de recuperação, sem precisar da senha mestra esquecida. #>
    $cfg = Get-ConfigCofre
    if ($cfg.Modo -ne 'Mestra' -or -not $cfg.RecCifra) {
        [void](Show-Confirmacao 'Recuperação' 'Não há um código de recuperação configurado para esta instalação do cofre.' 3 'OK' -SemCancelar)
        return
    }
    $codigo = Show-EntradaTexto 'Recuperar acesso' 'Digite o código de recuperação mostrado quando a senha mestra foi criada (formato XXXXX-XXXXX-XXXXX-XXXXX):' '' 'Continuar'
    if (-not $codigo) { return }
    $codigo = $codigo.Trim().ToUpper()
    [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
    $kOriginal = $null
    try {
        $recK = [SenhaAD.Cripto]::Derivar($codigo, [Convert]::FromBase64String($cfg.RecSal), $cfg.Iteracoes)
        $kOriginal = [SenhaAD.Cripto]::Abrir($recK, $cfg.RecCifra)
        [Array]::Clear($recK, 0, $recK.Length)
    } catch { $kOriginal = $null }
    if (-not $kOriginal -or -not (Test-ChaveCofre $kOriginal)) {
        if ($kOriginal) { [Array]::Clear($kOriginal, 0, $kOriginal.Length) }
        [void](Show-Confirmacao 'Recuperação' 'Código de recuperação incorreto.' 3 'OK' -SemCancelar)
        return
    }
    if ($script:Cofre.Chave) { [Array]::Clear($script:Cofre.Chave, 0, $script:Cofre.Chave.Length) }
    $script:Cofre.Chave = $kOriginal
    $script:Cofre.AbertoAte = (Get-Date).AddMinutes($cfg.BloqueioMin)
    Write-Log 'Cofre desbloqueado pelo código de recuperação; nova senha mestra será definida' 'AVISO'
    [void](Show-Confirmacao 'Código aceito' 'Agora defina a nova senha mestra.' 0 'OK' -SemCancelar)
    if (-not (Set-ModoCofre 'Mestra' -TrocarMestra -JaAutenticado)) { Lock-Cofre 'recuperação cancelada' }
}

function Set-ModoCofre([string]$Novo, [switch]$TrocarMestra, [switch]$JaAutenticado) {
    $atual = Get-ModoCofre
    if ($atual -eq $Novo -and -not $TrocarMestra) { return $true }
    if (-not $JaAutenticado -and -not (Unlock-Cofre 'alterar a proteção do cofre')) { return $false }
    try { $senhas = Get-SenhasEmClaro } catch {
        Write-Log ("Falha ao ler senhas para mudar a proteção: " + (Format-ErroLog $_)) 'ERRO'
        [void](Show-Confirmacao 'Proteção do cofre' "Não foi possível ler as senhas guardadas: $($_.Exception.Message)" 3 'OK' -SemCancelar)
        return $false
    }
    switch ($Novo) {
        'Mestra' {
            $m = Show-SenhaDialogo -Titulo $(if ($TrocarMestra) { 'Nova senha mestra' } else { 'Criar senha mestra' }) -Confirmar -Minimo 10 -Ok 'Salvar' -Nivel 2 `
                 -Texto 'Mínimo de 10 caracteres. Ela não fica guardada em lugar nenhum. Ao salvar, você recebe um código de recuperação único: guarde-o, pois é a única forma de recuperar o acesso se esquecer esta senha.'
            if (-not $m) { return $false }
            [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
            $nk = New-ChaveMestra $m; $m = $null
            Save-ConfigCofre @{ Modo = 'Mestra'; Sal = $nk.Sal; Verificador = $nk.Verificador; Iteracoes = $IteracoesCofre; RecSal = $nk.RecSal; RecCifra = $nk.RecCifra }
            if ($script:Cofre.Chave) { [Array]::Clear($script:Cofre.Chave, 0, $script:Cofre.Chave.Length) }
            $script:Cofre.Chave = $nk.Chave
        }
        'Hello' {
            $r = Invoke-WindowsHello 'Senha AD: confirme para usar o Windows Hello no cofre.'
            if (-not $r.Ok) { [void](Show-Confirmacao 'Windows Hello' "Não foi possível ativar: $($r.Motivo)" 3 'OK' -SemCancelar); return $false }
            Save-ConfigCofre @{ Modo = 'Hello'; Sal = $null; Verificador = $null; RecSal = $null; RecCifra = $null }
            if ($script:Cofre.Chave) { [Array]::Clear($script:Cofre.Chave, 0, $script:Cofre.Chave.Length); $script:Cofre.Chave = $null }
        }
        default {
            Save-ConfigCofre @{ Modo = 'Windows'; Sal = $null; Verificador = $null; RecSal = $null; RecCifra = $null }
            if ($script:Cofre.Chave) { [Array]::Clear($script:Cofre.Chave, 0, $script:Cofre.Chave.Length); $script:Cofre.Chave = $null }
        }
    }
    foreach ($id in @($senhas.Keys)) { Save-SenhaConta $id $senhas[$id] }   # regrava no novo formato
    $senhas.Clear()
    $script:Cofre.AbertoAte = (Get-Date).AddMinutes((Get-ConfigCofre).BloqueioMin)
    Write-Log "Proteção do cofre alterada: $atual -> $Novo$(if ($TrocarMestra) { ' (senha mestra trocada)' })"
    if ($Novo -eq 'Mestra' -and $nk.Codigo) { Show-KitRecuperacao $nk.Codigo }
    return $true
}

function Show-SenhaDialogo {
    <# Pede uma senha no visual escuro. Retorna o texto ou $null (cancelado). #>
    param([string]$Titulo, [string]$Texto, [switch]$Confirmar, [int]$Minimo = 0, [string]$Erro = '', [int]$Nivel = 1, [string]$Ok = 'Continuar')
    $W = D 420; $P = D 22; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 300
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = $Titulo
    $f.Controls.Add((New-Icone $Nivel $P ($P - (D 2))))
    $tit = New-Rotulo $Titulo ($P + (D 38)) ($P + (D 1)) ($Larg - (D 38)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $txt = New-Rotulo $Texto $P ([math]::Max($tit.Bottom, $P + (D 28)) + (D 10)) $Larg 9.5 'Regular' $Cor.Texto
    $f.Controls.Add($txt)
    $c1 = New-Campo 'Senha' $P ($txt.Bottom + (D 12)) $Larg $f -Senha
    $fim = $c1.Fim
    $c2 = $null
    if ($Confirmar) { $c2 = New-Campo 'Confirmar senha' $P ($c1.Fim + (D 10)) $Larg $f -Senha; $fim = $c2.Fim }
    $mostrar = New-Object SenhaAD.Toggle
    $mostrar.Text = 'Mostrar'; $mostrar.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $mostrar.Location = New-Object System.Drawing.Point($P, ($fim + (D 8))); $mostrar.Size = New-Object System.Drawing.Size($Larg, (D 24))
    $f.Controls.Add($mostrar)
    $status = New-Rotulo $(if ($Erro) { $Erro } else { ' ' }) $P ($mostrar.Bottom + (D 6)) $Larg 9 'Regular' $Cor.Erro
    $f.Controls.Add($status)
    $meia = [int](($Larg - (D 8)) / 2)
    $y = $status.Bottom + (D 10)
    $bNao = New-Botao 'Cancelar' $P $y $meia
    $bSim = New-Botao $Ok ($P + $meia + (D 8)) $y $meia -Primario
    $f.Controls.AddRange(@($bNao, $bSim))
    $f.Height = $bSim.Bottom + $P
    Set-Centro $f
    $script:Dlg = @{ Form = $f; A = $c1.Caixa; B = $(if ($c2) { $c2.Caixa } else { $null }); Status = $status; Larg = $Larg; Minimo = $Minimo; Resultado = $null }
    $mostrar.add_CheckedChanged({ foreach ($tb in @($script:Dlg.A, $script:Dlg.B)) { if ($tb) { $tb.UseSystemPasswordChar = -not $this.Checked } } })
    $bNao.add_Click({ $this.FindForm().Close() })
    $bSim.add_Click({
        $d = $script:Dlg
        $e = $null
        if (-not $d.A.Text) { $e = 'Digite a senha.' }
        elseif ($d.Minimo -gt 0 -and $d.A.Text.Length -lt $d.Minimo) { $e = "Use pelo menos $($d.Minimo) caracteres." }
        elseif ($d.B -and $d.A.Text -cne $d.B.Text) { $e = 'A confirmação não confere.' }
        if ($e) { $d.Status.Text = $e; return }
        $d.Resultado = $d.A.Text
        $d.A.Text = ''; if ($d.B) { $d.B.Text = '' }
        $d.Form.Close()
    })
    $f.AcceptButton = $bSim
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ [SenhaAD.Kit]::ProtegerCaptura($this.Handle, $true); $this.Activate(); $script:Dlg.A.Focus() })
    [void]$f.ShowDialog()
    $r = $script:Dlg.Resultado
    $f.Dispose(); $script:Dlg = $null
    return $r
}

function Show-ProtecaoCofre {
    $cfg = Get-ConfigCofre
    $W = D 470; $P = D 24; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 560
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = 'Proteção do cofre'
    $f.Controls.Add((New-Icone 1 $P ($P - (D 2))))
    $tit = New-Rotulo 'Proteção do cofre' ($P + (D 38)) ($P + (D 1)) ($Larg - (D 62)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit); $f.Controls.Add((New-Fechar $W $P))
    $sub = New-Rotulo 'Defina o que é pedido antes de revelar, copiar, exportar ou guardar senhas. As senhas continuam sempre criptografadas pelo Windows.' $P ($tit.Bottom + (D 12)) $Larg 9.5 'Regular' $Cor.Texto
    $f.Controls.Add($sub)
    $y = $sub.Bottom + (D 14)
    $opcoes = @(
        @{ Modo = 'Windows'; T = 'Somente o Windows';  D = 'Sem pedir nada. Protege contra outros usuários e outros computadores.' }
        @{ Modo = 'Hello';   T = 'Windows Hello';      D = 'Pede PIN, digital ou rosto antes de revelar ou copiar. Prático; é uma barreira de presença sobre a proteção do Windows.' }
        @{ Modo = 'Mestra';  T = 'Senha mestra';       D = 'Cifra cada senha também com uma chave derivada da senha mestra. Mais forte: nem um programa rodando com o seu usuário consegue ler. Gera um código de recuperação para o caso de esquecer a senha ou trocar de máquina.' }
    )
    $toggles = @()
    foreach ($o in $opcoes) {
        $t = New-Object SenhaAD.Toggle
        $t.Text = $o.T; $t.Tag = $o.Modo; $t.Checked = ($cfg.Modo -eq $o.Modo)
        $t.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold); $t.ForeColor = $Cor.Titulo
        $t.Location = New-Object System.Drawing.Point($P, $y); $t.Size = New-Object System.Drawing.Size($Larg, (D 28))
        $f.Controls.Add($t); $toggles += $t
        $dsc = New-Rotulo $o.D ($P + (D 46)) ($t.Bottom) ($Larg - (D 46)) 8.75 'Regular' $Cor.Suave
        $f.Controls.Add($dsc)
        $y = $dsc.Bottom + (D 10)
    }
    $rot = New-Rotulo 'Bloquear automaticamente após (minutos)' $P ($y + (D 8)) ($Larg - (D 130)) 9.75 'Regular' $Cor.Texto
    $f.Controls.Add($rot)
    $passo = New-Passo 1 60 $cfg.BloqueioMin ($W - $P - (D 116)) ($y + (D 2))
    $f.Controls.Add($passo)
    $y = $passo.Bottom + (D 10)
    # 3.16.0: quanto tempo a senha mestra fica "lembrada" entre uma abertura e outra do programa.
    $rot2 = New-Rotulo 'Lembrar a senha mestra entre aberturas (horas)' $P ($y + (D 8)) ($Larg - (D 130)) 9.75 'Regular' $Cor.Texto
    $f.Controls.Add($rot2)
    $passoLembrar = New-Passo 0 24 $cfg.LembrarHoras ($W - $P - (D 116)) ($y + (D 2))
    $f.Controls.Add($passoLembrar)
    $y = $passoLembrar.Bottom + (D 6)
    $obs = New-Rotulo 'O cofre se bloqueia na hora quando você bloqueia o Windows (Win+L) ou minimiza o programa; fechar e reabrir o painel não pede a senha de novo dentro do tempo acima (0 = sempre pedir).' $P $y $Larg 8.75 'Regular' $Cor.Suave
    $f.Controls.Add($obs)
    $y = $obs.Bottom + (D 14)
    $bTrocar = $null
    if ($cfg.Modo -eq 'Mestra') {
        $meiaT = [int](($Larg - (D 8)) / 2)
        $bTrocar = New-Botao 'Trocar a senha mestra' $P $y $meiaT
        $bTrocar.add_Click({ if (Set-ModoCofre 'Mestra' -TrocarMestra) { [void](Show-Confirmacao 'Senha mestra' 'Senha mestra trocada.' 0 'OK' -SemCancelar) } })
        $f.Controls.Add($bTrocar)
        $bEsqueci = New-Botao 'Esqueci a senha mestra' ($P + $meiaT + (D 8)) $y $meiaT
        $bEsqueci.add_Click({ $fm = $this.FindForm(); $fm.TopMost = $false; Show-RecuperarSenhaMestra; $fm.Close() })
        $f.Controls.Add($bEsqueci)
        $y = $bTrocar.Bottom + (D 10)
    }
    $meia = [int](($Larg - (D 8)) / 2)
    $bNao = New-Botao 'Cancelar' $P $y $meia
    $bSim = New-Botao 'Salvar' ($P + $meia + (D 8)) $y $meia -Primario
    $f.Controls.AddRange(@($bNao, $bSim))
    $f.Height = $bSim.Bottom + $P
    Set-Centro $f
    $script:Prot = @{ Toggles = $toggles; Passo = $passo; PassoLembrar = $passoLembrar; Mudando = $false; Salvo = $false }
    foreach ($t in $toggles) {
        $t.add_CheckedChanged({
            $pr = $script:Prot
            if ($pr.Mudando) { return }
            $pr.Mudando = $true
            if ($this.Checked) { foreach ($o in $pr.Toggles) { if ($o -ne $this) { $o.Checked = $false } } }
            elseif (-not ($pr.Toggles | Where-Object { $_.Checked })) { $this.Checked = $true }   # sempre uma opção marcada
            $pr.Mudando = $false
        })
    }
    $bNao.add_Click({ $this.FindForm().Close() })
    $bSim.add_Click({
        $pr = $script:Prot
        $novo = ($pr.Toggles | Where-Object { $_.Checked } | Select-Object -First 1).Tag
        $fm = $this.FindForm()
        Save-ConfigCofre @{ BloqueioMin = [int]$pr.Passo.Tag.Valor; LembrarHoras = [int]$pr.PassoLembrar.Tag.Valor }
        if ([int]$pr.PassoLembrar.Tag.Valor -le 0) { Clear-CacheChaveCofre }
        $fm.TopMost = $false   # os diálogos de senha/Windows Hello aparecem por cima
        if (Set-ModoCofre $novo) { $pr.Salvo = $true; $fm.Close() } else { $fm.TopMost = $true }
    })
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    [void]$f.ShowDialog()
    $f.Dispose()
    $r = $script:Prot.Salvo; $script:Prot = $null
    return $r
}

function Show-ExigirSenhaMestra {
    <#
      3.16.0: primeira vez que o cofre é usado (a chave 'Cofre' nunca existiu no registro) — em vez de ficar sempre
      no modo "Somente o Windows" sem nunca perguntar nada, o programa pede para decidir a proteção agora, com a
      senha mestra em destaque. Sem botão de fechar nem Escape: é preciso escolher uma das duas opções.
    #>
    $W = D 440; $P = D 24; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = 'Proteja suas senhas'
    $f.Controls.Add((New-Icone 1 $P ($P - (D 2))))
    $tit = New-Rotulo 'Proteja suas senhas' ($P + (D 38)) ($P + (D 1)) ($Larg - (D 38)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $sub = New-Rotulo 'Antes de guardar a primeira senha, escolha a proteção do cofre. Recomendado: senha mestra — cifra tudo com uma chave que nem outro programa rodando com a sua conta do Windows consegue ler. Dá para mudar depois em Configurações > Proteção do cofre.' $P ($tit.Bottom + (D 12)) $Larg 9.5 'Regular' $Cor.Texto
    $f.Controls.Add($sub)
    $y = $sub.Bottom + (D 16)
    $bMestra = New-Botao 'Criar senha mestra (recomendado)' $P $y $Larg -Primario
    $f.Controls.Add($bMestra); $y = $bMestra.Bottom + (D 8)
    $bWindows = New-Botao 'Usar somente a proteção do Windows' $P $y $Larg
    $f.Controls.Add($bWindows); $y = $bWindows.Bottom + (D 14)
    $f.Height = $y + $P
    Set-Centro $f
    $bMestra.add_Click({ if (Set-ModoCofre 'Mestra') { $this.FindForm().Close() } })
    $bWindows.add_Click({ Save-ConfigCofre @{ Modo = 'Windows' }; $this.FindForm().Close() })
    $f.add_Shown({ $this.Activate() })
    [void]$f.ShowDialog()
    $f.Dispose()
}
#endregion

#region ============================ Backup criptografado ============================
function Export-BackupCofre {
    if (-not (Unlock-Cofre 'exportar o backup')) { return }
    $sb = Show-SenhaDialogo -Titulo 'Senha do backup' -Confirmar -Minimo 10 -Ok 'Continuar' -Nivel 1 `
          -Texto 'Crie uma senha só para este arquivo (mínimo de 10 caracteres). Ela será pedida para importar em qualquer computador; sem ela, o backup não pode ser aberto.'
    if (-not $sb) { return }
    $dlg = New-Object System.Windows.Forms.SaveFileDialog
    $dlg.Title = 'Salvar backup do Senha AD'
    $dlg.Filter = 'Backup do Senha AD (*.senhaad)|*.senhaad'
    $dlg.FileName = 'SenhaAD-backup-{0}.senhaad' -f (Get-Date -Format 'yyyyMMdd-HHmm')
    $dlg.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
    if ($dlg.ShowDialog() -ne 'OK') { $sb = $null; return }
    $k = $null; $bytes = $null
    try {
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        $nSenhas = 0
        $contas = foreach ($c in Get-Contas) {
            $s = $null
            if ($c.SenhaCifrada -or $c.SenhaPendente) { $s = Get-SenhaConta $c.Id; $nSenhas++ }
            [ordered]@{ Usuario = $c.Usuario; Dominio = $c.Dominio; Tipo = $c.Tipo; Controlador = $c.Controlador; RunasUsuario = $c.RunasUsuario; Monitorar = [bool]$c.Monitorar; Etiqueta = $c.Etiqueta; Senha = $s }
        }
        $conteudo = [ordered]@{ App = 'Senha AD'; Versao = $VersaoApp; Criado = (Get-Date).ToString('o'); Computador = $env:COMPUTERNAME; Contas = @($contas); Preferencias = (Get-Preferencias) }
        $bytes = [System.Text.Encoding]::UTF8.GetBytes(($conteudo | ConvertTo-Json -Depth 6))
        $conteudo = $null; $contas = $null
        $sal = [SenhaAD.Cripto]::Aleatorio(16)
        $k = [SenhaAD.Cripto]::Derivar($sb, $sal, $IteracoesCofre)
        $sb = $null
        $envelope = [ordered]@{
            Formato = 'SenhaAD-Backup'; Versao = 1; Kdf = 'PBKDF2-SHA256'; Iteracoes = $IteracoesCofre; Cifra = 'AES-256-CBC + HMAC-SHA256'
            Sal = [Convert]::ToBase64String($sal); Dados = [SenhaAD.Cripto]::Selar($k, $bytes)
        }
        [System.IO.File]::WriteAllText($dlg.FileName, ($envelope | ConvertTo-Json), (New-Object System.Text.UTF8Encoding($false)))
        Write-Log "Backup exportado: $($dlg.FileName) ($(@(Get-Contas).Count) contas, $nSenhas senhas)"
        [void](Show-Confirmacao 'Backup salvo' "Arquivo: $($dlg.FileName)`r`n$(@(Get-Contas).Count) conta(s) e $nSenhas senha(s).`r`n`r`nGuarde a senha do backup em local seguro: sem ela o arquivo não abre." 0 'OK' -SemCancelar)
    } catch {
        Write-Log ("Falha ao exportar backup: " + (Format-ErroLog $_)) 'ERRO'
        [void](Show-Confirmacao 'Backup' "Não foi possível exportar: $($_.Exception.Message)" 3 'OK' -SemCancelar)
    } finally {
        if ($k) { [Array]::Clear($k, 0, $k.Length) }
        if ($bytes) { [Array]::Clear($bytes, 0, $bytes.Length) }
    }
}

function Import-BackupCofre {
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Abrir backup do Senha AD'
    $dlg.Filter = 'Backup do Senha AD (*.senhaad)|*.senhaad'
    $dlg.InitialDirectory = [Environment]::GetFolderPath('MyDocuments')
    if ($dlg.ShowDialog() -ne 'OK') { return }
    try { $envelope = Get-Content -LiteralPath $dlg.FileName -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $envelope = $null }
    if (-not $envelope -or $envelope.Formato -ne 'SenhaAD-Backup') { [void](Show-Confirmacao 'Backup' 'O arquivo escolhido não é um backup do Senha AD.' 3 'OK' -SemCancelar); return }

    $json = $null; $erro = ''
    for ($tent = 0; $tent -lt 3 -and -not $json; $tent++) {
        $sb = Show-SenhaDialogo -Titulo 'Abrir backup' -Texto "Digite a senha definida ao exportar o backup.`r`n$([IO.Path]::GetFileName($dlg.FileName))" -Erro $erro -Ok 'Abrir'
        if ($null -eq $sb) { return }
        [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor
        $k = [SenhaAD.Cripto]::Derivar($sb, [Convert]::FromBase64String($envelope.Sal), [int]$envelope.Iteracoes)
        $sb = $null
        try { $b = [SenhaAD.Cripto]::Abrir($k, $envelope.Dados); $json = [System.Text.Encoding]::UTF8.GetString($b); [Array]::Clear($b, 0, $b.Length) }
        catch { $erro = 'Senha do backup incorreta ou arquivo alterado.'; Write-Log 'Importação de backup: senha incorreta ou arquivo alterado' 'AVISO' }
        finally { [Array]::Clear($k, 0, $k.Length) }
    }
    if (-not $json) { return }
    $dados = $json | ConvertFrom-Json
    $json = $null

    $existentes = @(Get-Contas | ForEach-Object { $_.Id })
    $lista = @($dados.Contas)
    $novas = @($lista | Where-Object { $existentes -notcontains (Get-IdConta $_.Usuario $_.Dominio) }).Count
    $comSenha = @($lista | Where-Object { $_.Senha }).Count
    $texto = "Backup de $($dados.Computador), criado em $(([datetime]$dados.Criado).ToString('dd/MM/yyyy HH:mm')) (versão $($dados.Versao)).`r`n`r`n" +
             "$($lista.Count) conta(s): $novas nova(s) e $($lista.Count - $novas) já cadastrada(s), que serão atualizadas. $comSenha senha(s) guardada(s).`r`n" +
             'Contas que não estão no backup são mantidas.'
    if (-not (Show-Confirmacao 'Importar backup' $texto 1 'Importar')) { return }
    $aplicarPref = Show-Confirmacao 'Configurações de avisos' 'Aplicar também as configurações de notificações do backup?' 1 'Aplicar' 'Manter as atuais'
    if ($comSenha -and -not (Unlock-Cofre 'importar as senhas do backup')) { return }
    try {
        foreach ($a in $lista) {
            $id = Get-IdConta $a.Usuario $a.Dominio
            $c = Get-Conta $id
            if (-not $c) { $c = [ordered]@{ Id = $id; Monitorar = [bool]$a.Monitorar } }
            $c.Usuario = $a.Usuario; $c.Dominio = $a.Dominio; $c.Controlador = [string]$a.Controlador; $c.RunasUsuario = [string]$a.RunasUsuario
            if ($a.Etiqueta) { $c.Etiqueta = [string]$a.Etiqueta }
            if ($a.Tipo) { $c.Tipo = [string]$a.Tipo }
            Save-Conta $c
            if ($a.Senha) { Save-SenhaConta $id ([string]$a.Senha) }
        }
        if ($aplicarPref -and $dados.Preferencias) {
            $p = Get-Preferencias
            foreach ($k2 in $PrefPadrao.Keys) { if ($null -ne $dados.Preferencias.$k2) { $p[$k2] = [int]$dados.Preferencias.$k2 } }
            Save-Preferencias $p
        }
        Write-Log "Backup importado: $($dlg.FileName) ($($lista.Count) contas, $comSenha senhas, preferências=$aplicarPref)"
        [void](Show-Confirmacao 'Backup importado' "$($lista.Count) conta(s) importada(s). Ligue ""Monitorar"" nas contas que o sistema deve verificar nesta máquina." 0 'OK' -SemCancelar)
    } catch {
        Write-Log ("Falha ao importar backup: " + (Format-ErroLog $_)) 'ERRO'
        [void](Show-Confirmacao 'Backup' "Falha ao importar: $($_.Exception.Message)" 3 'OK' -SemCancelar)
    } finally {
        $dados = $null
        if ($script:Hub) { Update-TabelaHub -Forcar }
    }
}

#region ============================ RSAT: verificação e instalação ============================
function Test-RsatInstalado {
    try { return [bool](Get-Module -ListAvailable -Name ActiveDirectory -ErrorAction SilentlyContinue) } catch { return $false }
}

function Test-RsatPerguntar {
    if (Test-RsatInstalado) { return $false }
    if ($script:RsatInst -and -not $script:RsatInst.Fim) { return $false }   # já instalando
    try { return -not [bool](Get-ItemProperty $ChaveReg -Name RsatNaoPerguntar -ErrorAction SilentlyContinue).RsatNaoPerguntar } catch { return $true }
}

function Start-InstalacaoRsat {
    <#
      Instala o RSAT (Rsat.ActiveDirectory.DS-LDS.Tools) por Recursos sob Demanda, num PowerShell elevado (UAC).
      O processo elevado escreve o andamento em logs\rsat-instalacao.txt e devolve:
        0 = instalado/já estava, 1 = erro, 2 = bloqueado pelo WSUS/sem fonte, 3 = recurso indisponível nesta edição.
      Devolve $true se o processo foi iniciado (o usuário aceitou o UAC).
    #>
    if (-not (Test-Path $DirLogs)) { New-Item -ItemType Directory $DirLogs -Force | Out-Null }
    $log = Join-Path $DirLogs 'rsat-instalacao.txt'
    Set-Content -LiteralPath $log -Value ((Get-Date -Format 'HH:mm:ss') + ' Aguardando permissão de administrador...') -Encoding UTF8
    $logLit = $log.Replace("'", "''")
    $codigo = @"
`$ErrorActionPreference = 'Stop'
`$ProgressPreference = 'SilentlyContinue'
`$log = '$logLit'
function L([string]`$t) { try { Add-Content -LiteralPath `$log -Value ((Get-Date -Format 'HH:mm:ss') + ' ' + `$t) -Encoding UTF8 } catch { } }
try {
    L 'Permissão concedida. Procurando o recurso RSAT do Active Directory...'
    `$cap = Get-WindowsCapability -Online | Where-Object { `$_.Name -like 'Rsat.ActiveDirectory.DS-LDS.Tools*' } | Select-Object -First 1
    if (-not `$cap) { L 'O recurso não está disponível nesta edição do Windows.'; exit 3 }
    if (`$cap.State -eq 'Installed') { L 'O RSAT já estava instalado.'; exit 0 }
    L ('Baixando e instalando ' + `$cap.Name + ' (pode levar de 5 a 20 minutos)...')
    `$r = Add-WindowsCapability -Online -Name `$cap.Name
    if (`$r.RestartNeeded) { L 'Instalado. O Windows pede reinicialização para concluir.' } else { L 'Instalação concluída.' }
    exit 0
} catch {
    `$hr = '0x{0:X8}' -f `$_.Exception.HResult
    L ('ERRO: ' + `$_.Exception.Message + ' (' + `$hr + ')')
    if (`$hr -eq '0x800F0954' -or `$hr -eq '0x800F081F' -or `$_.Exception.Message -match '0x800f0954|0x800f081f') { exit 2 }
    exit 1
}
"@
    $b64 = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($codigo))
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'   # 64 bits: o RSAT é instalado para o Windows todo
    if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) { $ps = Join-Path $env:SystemRoot 'Sysnative\WindowsPowerShell\v1.0\powershell.exe' }
    try {
        $proc = Start-Process -FilePath $ps -Verb RunAs -PassThru -WindowStyle Hidden `
                    -ArgumentList "-NoProfile -ExecutionPolicy Bypass -NonInteractive -EncodedCommand $b64"
    } catch {
        Write-Log ('RSAT: elevação recusada ou cancelada: ' + $_.Exception.Message) 'AVISO'
        Add-Content -LiteralPath $log -Value ((Get-Date -Format 'HH:mm:ss') + ' Permissão de administrador negada ou cancelada.') -Encoding UTF8
        return $false
    }
    Write-Log "RSAT: instalação iniciada (processo elevado $($proc.Id))."
    $script:RsatInst = @{ Proc = $proc; Inicio = Get-Date; Log = $log; Fim = $false; Codigo = $null }
    return $true
}

function Get-AndamentoRsat {
    # última linha do log do processo elevado + se terminou
    $i = $script:RsatInst
    if (-not $i) { return $null }
    $linha = ''
    try { $linha = (Get-Content -LiteralPath $i.Log -Encoding UTF8 -ErrorAction Stop | Select-Object -Last 1) -replace '^\d\d:\d\d:\d\d\s+', '' } catch { }
    if (-not $i.Fim) {
        try { if ($i.Proc.HasExited) { $i.Fim = $true; $i.Codigo = $i.Proc.ExitCode } } catch { $i.Fim = $true; $i.Codigo = 1 }
        if ($i.Fim -and $i.Codigo -eq 0 -and -not (Test-RsatInstalado)) { $i.Codigo = 4 }   # terminou "ok" mas o módulo não apareceu
    }
    return @{ Linha = $linha; Fim = $i.Fim; Codigo = $i.Codigo; Tempo = ((Get-Date) - $i.Inicio) }
}

function Get-TextoResultadoRsat([int]$Codigo, [string]$Linha) {
    switch ($Codigo) {
        0 { @(0, 'RSAT instalado', 'O módulo ActiveDirectory está disponível. O painel já passa a usá-lo; os monitores em execução passam a usá-lo na próxima vez que forem iniciados.') }
        2 { @(3, 'O Windows Update da empresa bloqueou o download', "O servidor de atualizações da empresa (WSUS) não fornece o RSAT. Peça à TI para liberar os Recursos sob Demanda ou instalar 'RSAT: Active Directory Domain Services and Lightweight Directory Services Tools'.`r`n`r`nEnquanto isso, o Senha AD continua funcionando no modo nativo (.NET).") }
        3 { @(3, 'RSAT indisponível nesta edição', 'Esta edição do Windows não oferece o RSAT (ex.: Home). O Senha AD continua funcionando no modo nativo (.NET).') }
        4 { @(2, 'Instalação concluída, módulo ainda não visível', 'O Windows terminou sem erro, mas o módulo ActiveDirectory ainda não apareceu. Reinicie o computador e abra o painel de novo.') }
        default { @(3, 'Não foi possível instalar o RSAT', "Detalhe: $Linha`r`n`r`nO registro completo está em logs\rsat-instalacao.txt. O Senha AD continua funcionando no modo nativo (.NET).") }
    }
}

function Complete-InstalacaoRsat {
    # chamado quando o processo elevado termina (na janela de progresso ou em segundo plano no painel)
    $and = Get-AndamentoRsat
    if (-not $and -or -not $and.Fim -or $script:RsatInst.Avisado) { return }
    $script:RsatInst.Avisado = $true
    Write-Log "RSAT: instalação terminou com código $($and.Codigo): $($and.Linha)" $(if ($and.Codigo -eq 0) { 'INFO' } else { 'AVISO' })
    if ($and.Codigo -eq 0) { [void](Import-ModuloAD); Add-Notificacao 'info' 'RSAT instalado' 'O acesso ao AD passa a usar Get-ADUser / Set-ADAccountPassword.' 0 }
    else { Add-Notificacao 'erro' 'RSAT não instalado' $and.Linha 3 }
    $t = Get-TextoResultadoRsat ([int]$and.Codigo) $and.Linha
    if ($script:Hub) { Set-MensagemHub $t[1] $(if ($and.Codigo -eq 0) { $Cor.Ok } else { $Cor.Alerta }) }
    return $t
}

function Show-InstalarRsat([switch]$Automatico) {
    <# Pergunta e acompanha a instalação do RSAT. -Automatico = aberto pelo painel ao iniciar (oferece "não perguntar de novo"). #>
    $a = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $W = [math]::Min((D 520), $a.Width - (D 40)); $P = D 26; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 16; $f.Width = $W; $f.Height = D 400
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.AlturaTitulo = D 70; $f.Text = 'Instalar o RSAT'
    $selo = New-Object SenhaAD.RoundPanel
    $selo.Radius = D 12; $selo.Fill = [System.Drawing.Color]::FromArgb(62, 62, 62); $selo.BackColor = $f.BackColor
    $selo.Size = New-Object System.Drawing.Size((D 44), (D 44)); $selo.Location = New-Object System.Drawing.Point($P, (D 22))
    $ic = New-Object System.Windows.Forms.PictureBox
    $ic.Size = New-Object System.Drawing.Size((D 24), (D 24)); $ic.Location = New-Object System.Drawing.Point((D 10), (D 10)); $ic.BackColor = $selo.Fill
    $ic.Image = [SenhaAD.Kit]::IconeCampo('ferramenta', (D 24), [System.Drawing.Color]::White)
    $selo.Controls.Add($ic)
    $xT = $P + (D 58)
    $tit = New-Rotulo 'RSAT não encontrado' $xT (D 22) ($Larg - (D 58)) 13.5 'Bold' $Cor.Titulo
    $sub = New-Rotulo 'Ferramentas de Administração de Servidor Remoto (Active Directory)' $xT ($tit.Bottom + (D 2)) ($Larg - (D 58)) 9.25 'Regular' $Cor.Suave
    $txt = New-Rotulo ("O Senha AD funciona sem o RSAT, pelo modo nativo do Windows (.NET). Com o RSAT, ele usa os mesmos comandos do seu método manual (Get-ADUser e Set-ADAccountPassword).`r`n`r`n" +
                       "A instalação é um recurso do Windows: precisa de permissão de administrador (o Windows vai perguntar), baixa os arquivos pelo Windows Update e costuma levar de 5 a 20 minutos.") `
                      $P ([math]::Max($selo.Bottom, $sub.Bottom) + (D 18)) $Larg 9.75 'Regular' $Cor.Texto
    $f.Controls.AddRange(@($selo, $tit, $sub, $txt))
    $y = $txt.Bottom + (D 16)
    $tg = $null
    if ($Automatico) {
        $tg = New-Object SenhaAD.Toggle
        $tg.Text = 'Não perguntar de novo (dá para instalar depois em ⋯ > Instalar o RSAT)'
        $tg.Location = New-Object System.Drawing.Point($P, $y); $tg.Size = New-Object System.Drawing.Size($Larg, (D 26)); $tg.BackColor = $f.BackColor
        $f.Controls.Add($tg); $y = $tg.Bottom + (D 14)
    }
    # área de progresso (aparece ao instalar)
    $barra = New-Object System.Windows.Forms.ProgressBar
    $barra.Style = 'Marquee'; $barra.MarqueeAnimationSpeed = 30
    $barra.Location = New-Object System.Drawing.Point($P, $y); $barra.Size = New-Object System.Drawing.Size($Larg, (D 8)); $barra.Visible = $false
    $estado = New-Rotulo ' ' $P ($y + (D 16)) $Larg 9 'Regular' $Cor.Suave
    $estado.Visible = $false
    $f.Controls.AddRange(@($barra, $estado))
    $yb = $y + (D 4)
    $meia = [int](($Larg - (D 10)) / 2)
    $bNao = New-Botao 'Agora não' $P $yb $meia
    $bSim = New-Botao 'Instalar (administrador)' ($P + $meia + (D 10)) $yb $meia -Primario
    $f.Controls.AddRange(@($bNao, $bSim))
    $f.Height = $bSim.Bottom + $P

    $script:DlgRsat = @{ Form = $f; Barra = $barra; Estado = $estado; Nao = $bNao; Sim = $bSim; Toggle = $tg; Titulo = $tit; Texto = $txt; P = $P; Larg = $Larg; Fase = 'Pergunta' }
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 1000
    $script:DlgRsat.Timer = $timer
    $timer.add_Tick({
        $k = $script:DlgRsat
        $and = Get-AndamentoRsat
        if (-not $and) { return }
        $min = [int][math]::Floor($and.Tempo.TotalMinutes); $seg = $and.Tempo.Seconds
        Set-TextoRotulo $k.Estado ('{0}  ·  {1}:{2:00}' -f $and.Linha, $min, $seg) $k.Larg
        if (-not $and.Fim) { return }
        $this.Stop()
        $t = Complete-InstalacaoRsat
        if (-not $t) { $t = Get-TextoResultadoRsat ([int]$and.Codigo) $and.Linha }
        $k.Fase = 'Fim'
        $k.Barra.Visible = $false
        $k.Titulo.Text = $t[1]
        Set-TextoRotulo $k.Estado $t[2] $k.Larg
        $k.Estado.ForeColor = $(if ($and.Codigo -eq 0) { $Cor.Ok } else { $Cor.Texto })
        $k.Estado.Top = $k.Barra.Top
        $k.Nao.Visible = $false
        $k.Sim.Text = 'Fechar'; $k.Sim.Enabled = $true
        $k.Sim.Top = $k.Estado.Bottom + (D 18)
        $k.Form.Height = $k.Sim.Bottom + $k.P
    })
    $bNao.add_Click({
        $k = $script:DlgRsat
        if ($k.Toggle -and $k.Toggle.Checked) { try { Set-ItemProperty $ChaveReg -Name RsatNaoPerguntar -Value 1 -Type DWord } catch { } }
        $k.Form.Close()
    })
    $bSim.add_Click({
        $k = $script:DlgRsat
        if ($k.Fase -ne 'Pergunta') { $k.Form.Close(); return }
        $k.Sim.Enabled = $false; $k.Sim.Text = 'Aguardando permissão...'
        if (-not (Start-InstalacaoRsat)) {
            $k.Sim.Enabled = $true; $k.Sim.Text = 'Tentar de novo'
            $k.Estado.Visible = $true; $k.Estado.ForeColor = $Cor.Alerta
            Set-TextoRotulo $k.Estado 'A permissão de administrador foi negada ou cancelada. Sem ela o Windows não instala o RSAT; se você não tem acesso de administrador, peça à TI.' $k.Larg
            $k.Estado.Top = $k.Barra.Top
            $k.Nao.Top = $k.Estado.Bottom + (D 16); $k.Sim.Top = $k.Nao.Top
            $k.Form.Height = $k.Sim.Bottom + $k.P
            return
        }
        $k.Fase = 'Instalando'
        if ($k.Toggle) { $k.Toggle.Visible = $false }
        $k.Titulo.Text = 'Instalando o RSAT...'
        $k.Barra.Top = $k.Texto.Bottom + (D 18); $k.Barra.Visible = $true
        $k.Estado.Top = $k.Barra.Bottom + (D 10); $k.Estado.Visible = $true; $k.Estado.ForeColor = $Cor.Suave
        Set-TextoRotulo $k.Estado 'Iniciando...' $k.Larg
        $k.Nao.Text = 'Continuar em segundo plano'
        $k.Sim.Text = 'Instalando...'
        $k.Nao.Top = $k.Estado.Bottom + (D 22); $k.Sim.Top = $k.Nao.Top
        $k.Form.Height = $k.Sim.Bottom + $k.P
        $k.Timer.Start()
    })
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    Set-Centro $f
    [void]$f.ShowDialog()
    $timer.Stop(); $timer.Dispose()
    $f.Dispose(); $script:DlgRsat = $null
    # se ficou instalando em segundo plano, o painel acompanha e avisa no fim
    if ($script:RsatInst -and -not $script:RsatInst.Fim -and $script:Hub -and $script:Hub.TimerRsat) {
        Set-MensagemHub 'Instalando o RSAT em segundo plano. Você será avisado ao terminar.' $Cor.Texto
        $script:Hub.TimerRsat.Start()
    }
}
#endregion

#region ============================ Notificações (sino) ============================
<#
  Central de notificações compartilhada por painel, bandeja e monitores (todos rodam com o mesmo usuário do Windows):
  %LOCALAPPDATA%\SenhaAD\notificacoes.json, protegido por um mutex. Guarda as 150 mais recentes.
  Tipos: atualizacao, erro, aviso, parada, monitor, adicao, exclusao, edicao, senha, info.
  Nível: 0 = ok, 1 = info, 2 = atenção, 3 = erro/urgente.
#>
$ArqNotificacoes = Join-Path $env:LOCALAPPDATA 'SenhaAD\notificacoes.json'

function Use-MutexNotificacoes([scriptblock]$Bloco) {
    $mx = New-Object System.Threading.Mutex($false, 'Local\SenhaAD-Notificacoes')
    $tem = $false
    try {
        try { $tem = $mx.WaitOne(3000) } catch [System.Threading.AbandonedMutexException] { $tem = $true }
        & $Bloco
    } finally { if ($tem) { try { $mx.ReleaseMutex() } catch { } }; $mx.Dispose() }
}

function Read-ArquivoNotificacoes {
    if (-not (Test-Path -LiteralPath $ArqNotificacoes)) { return @() }
    try {
        $txt = [IO.File]::ReadAllText($ArqNotificacoes, [Text.Encoding]::UTF8)
        if (-not $txt.Trim()) { return @() }
        $o = ConvertFrom-Json -InputObject $txt
        foreach ($i in $o) { $i }   # PowerShell 5.1 devolve o array inteiro como um item: enumera aqui
    } catch { return @() }
}

function Write-ArquivoNotificacoes($Lista) {
    $dir = Split-Path $ArqNotificacoes -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory $dir -Force | Out-Null }
    $json = if (@($Lista).Count) { ConvertTo-Json -InputObject @($Lista) -Depth 3 } else { '[]' }
    $tmp = "$ArqNotificacoes.tmp"
    [IO.File]::WriteAllText($tmp, $json, (New-Object Text.UTF8Encoding $false))
    Move-Item -LiteralPath $tmp -Destination $ArqNotificacoes -Force
}

function Add-Notificacao([string]$Tipo, [string]$Titulo, [string]$Texto = '', [int]$Nivel = 1, [string]$Acao = '') {
    if ($script:GravandoNotificacao) { return }
    $script:GravandoNotificacao = $true
    try {
        Use-MutexNotificacoes {
            $lista = [System.Collections.ArrayList]@(Read-ArquivoNotificacoes)
            $agora = Get-Date
            # repetição recente e ainda não lida: só atualiza a hora (evita encher o sino com o mesmo erro)
            $igual = $lista | Where-Object { -not $_.Lida -and $_.Titulo -eq $Titulo -and $_.Texto -eq $Texto } | Select-Object -First 1
            if ($igual) {
                $igual.Data = $agora.ToString('o'); $igual.Vezes = [int]$igual.Vezes + 1
                $lista.Remove($igual); $lista.Insert(0, $igual)
            } else {
                $n = [pscustomobject]@{ Id = [guid]::NewGuid().ToString('N').Substring(0, 10); Data = $agora.ToString('o'); Tipo = $Tipo
                                        Nivel = $Nivel; Titulo = $Titulo; Texto = $Texto; Acao = $Acao; Lida = $false; Vezes = 1 }
                $lista.Insert(0, $n)
            }
            while ($lista.Count -gt 150) { $lista.RemoveAt($lista.Count - 1) }
            Write-ArquivoNotificacoes $lista
        }
    } catch { } finally { $script:GravandoNotificacao = $false }
}

function Get-Notificacoes { @(Read-ArquivoNotificacoes) }

function Set-NotificacoesLidas {
    Use-MutexNotificacoes {
        $lista = @(Read-ArquivoNotificacoes)
        foreach ($n in $lista) { $n.Lida = $true }
        Write-ArquivoNotificacoes $lista
    }
}

function Clear-Notificacoes { Use-MutexNotificacoes { Write-ArquivoNotificacoes @() } }

function Get-TempoRelativo([string]$Data) {
    try { $d = [datetime]$Data } catch { return '' }
    $s = ((Get-Date) - $d).TotalSeconds
    if ($s -lt 60) { return 'agora' }
    if ($s -lt 3600) { return "há $([int]($s / 60)) min" }
    if ($s -lt 86400) { return "há $([int]($s / 3600)) h" }
    if ($s -lt 172800) { return "ontem, $($d.ToString('HH:mm'))" }
    return $d.ToString('dd/MM HH:mm')
}

function Update-SinoHub {
    # contador do sino: relê o arquivo só quando ele muda
    $h = $script:Hub
    if (-not $h -or -not $h.Sino) { return }
    $t = [datetime]::MinValue
    if (Test-Path -LiteralPath $ArqNotificacoes) { $t = (Get-Item -LiteralPath $ArqNotificacoes).LastWriteTimeUtc }
    if ($h.SinoLido -eq $t) { return }
    $h.SinoLido = $t
    $lista = Get-Notificacoes
    $nao = @($lista | Where-Object { -not $_.Lida })
    $max = ($nao | Measure-Object -Property Nivel -Maximum).Maximum
    $h.Sino.BadgeTexto = $(if ($nao.Count -gt 9) { '9+' } elseif ($nao.Count) { [string]$nao.Count } else { '' })
    $h.Sino.CorBadge = $(if (-not $nao.Count) { [System.Drawing.Color]::Empty } elseif ($max -ge 3) { [SenhaAD.Kit]::NivelCor(3) } elseif ($max -ge 2) { [SenhaAD.Kit]::NivelCor(2) } else { [SenhaAD.Kit]::NivelCor(1) })
    $h.Sino.Invalidate()
    $h.Dicas.SetToolTip($h.Sino, $(if ($nao.Count) { "$($nao.Count) notificação(ões) nova(s)" } else { 'Notificações' }))
}

function Show-CentralNotificacoes {
    <# Painel do sino: lista as notificações (mais novas primeiro); abre = marca como lidas. #>
    $h = $script:Hub
    if ($h.PainelSino -and -not $h.PainelSino.IsDisposed) { $h.PainelSino.Close(); return }
    if ($h.SinoFechadoEm -and ((Get-Date) - $h.SinoFechadoEm).TotalMilliseconds -lt 350) { return }   # o clique no sino que fechou o painel não reabre
    $lista = @(Get-Notificacoes)
    $W = D 400; $P = D 16
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 12; $f.Width = $W; $f.ShowInTaskbar = $false; $f.TopMost = $h.Form.TopMost
    $f.StartPosition = 'Manual'
    $tit = New-Rotulo 'Notificações' $P (D 14) (D 200) 11.5 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $novoLink = {
        param($Texto, $X)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $Texto; $l.AutoSize = $true; $l.ForeColor = $Cor.Suave; $l.Cursor = [System.Windows.Forms.Cursors]::Hand
        $l.Font = New-Object System.Drawing.Font('Segoe UI', 8.75)
        $l.add_MouseEnter({ $this.ForeColor = [System.Drawing.Color]::White }); $l.add_MouseLeave({ $this.ForeColor = $Cor.Suave })
        $f.Controls.Add($l); $l
    }
    $lLimpar = & $novoLink 'Limpar tudo'
    $lLimpar.Location = New-Object System.Drawing.Point(($W - $P - $lLimpar.PreferredWidth), (D 18))
    $lLimpar.add_Click({ Clear-Notificacoes; $script:Hub.PainelSino.Close(); Update-SinoHub })

    $corpo = New-Object System.Windows.Forms.Panel
    $corpo.AutoScroll = $true; $corpo.BackColor = $f.BackColor
    [SenhaAD.Kit]::DuploBuffer($corpo)
    $corpo.Location = New-Object System.Drawing.Point(0, ($tit.Bottom + (D 10)))
    $f.Controls.Add($corpo)
    $larg = $W - 2 * $P - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth
    $y = 0
    if (-not $lista.Count) {
        $v = New-Rotulo 'Nada por aqui. Atualizações, erros, monitores parados, contas adicionadas ou removidas aparecem neste sino.' $P (D 6) $larg 9.25 'Regular' $Cor.Suave
        $corpo.Controls.Add($v); $y = $v.Bottom + (D 12)
    }
    foreach ($n in @($lista | Select-Object -First 60)) {
        $linha = New-Object SenhaAD.RoundPanel
        $linha.Radius = D 8; $linha.BackColor = $f.BackColor
        $linha.Fill = [System.Drawing.Color]::FromArgb(45, 45, 45)   # 3.16.0: um só tom; lido/não lido se distinguem só pelo ponto e pelo negrito (menos ruído visual)
        $ic = New-Object System.Windows.Forms.PictureBox
        $ic.Size = New-Object System.Drawing.Size((D 20), (D 20)); $ic.Location = New-Object System.Drawing.Point((D 10), (D 10))
        $ic.SizeMode = 'Zoom'; $ic.BackColor = $linha.Fill
        $ic.Image = [SenhaAD.Kit]::Simbolo([int]$n.Nivel, (D 20))
        $tx = $larg - (D 44)
        $t1 = New-Rotulo ([string]$n.Titulo + $(if ([int]$n.Vezes -gt 1) { "  (×$($n.Vezes))" } else { '' })) (D 38) (D 8) $tx 9.5 'Bold' $Cor.Titulo
        $t1.BackColor = $linha.Fill
        $yy = $t1.Bottom
        $t2 = $null
        if ($n.Texto) { $t2 = New-Rotulo ([string]$n.Texto) (D 38) ($yy + (D 2)) $tx 9 'Regular' $Cor.Texto; $t2.BackColor = $linha.Fill; $yy = $t2.Bottom }
        $t3 = New-Rotulo (Get-TempoRelativo $n.Data) (D 38) ($yy + (D 2)) $tx 8.25 'Regular' $Cor.Suave
        $t3.BackColor = $linha.Fill
        $linha.Controls.AddRange(@($ic, $t1, $t3)); if ($t2) { $linha.Controls.Add($t2) }
        if (-not $n.Lida) {
            $pt = New-Object System.Windows.Forms.Panel
            $pt.Size = New-Object System.Drawing.Size((D 6), (D 6)); $pt.BackColor = [SenhaAD.Kit]::NivelCor(1)
            $pt.Location = New-Object System.Drawing.Point(($larg - (D 12)), (D 14))
            $linha.Controls.Add($pt)
        }
        $linha.Location = New-Object System.Drawing.Point($P, $y)
        $linha.Size = New-Object System.Drawing.Size($larg, ($t3.Bottom + (D 8)))
        if ($n.Acao) {
            foreach ($ctl in @($linha) + @($linha.Controls)) {
                $ctl.Cursor = [System.Windows.Forms.Cursors]::Hand; $ctl.Tag = [string]$n.Acao
                $ctl.add_Click({ $a = [string]$this.Tag; $script:Hub.PainelSino.Close(); Invoke-AcaoNotificacao $a })
            }
        }
        $corpo.Controls.Add($linha)
        $y = $linha.Bottom + (D 6)
    }
    $a = [System.Windows.Forms.Screen]::FromControl($h.Form).WorkingArea
    $altCorpo = [int][math]::Min($y + (D 6), [math]::Min((D 460), $a.Height - (D 160)))
    $corpo.Size = New-Object System.Drawing.Size($W, $altCorpo)
    $f.Height = $corpo.Bottom + (D 10)
    # abre embaixo do sino, sem sair da tela
    $b = $h.Sino
    $pt0 = $b.PointToScreen((New-Object System.Drawing.Point(0, ($b.Height + (D 6)))))
    $x0 = [math]::Max($a.Left + (D 8), [math]::Min($pt0.X + $b.Width - $W, $a.Right - $W - (D 8)))
    $y0 = [math]::Min($pt0.Y, $a.Bottom - $f.Height - (D 8))
    $f.Location = New-Object System.Drawing.Point($x0, $y0)
    $f.add_Deactivate({ $this.Close() })
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_FormClosed({ $script:Hub.PainelSino = $null; $script:Hub.SinoFechadoEm = Get-Date; $this.Dispose() })
    $h.PainelSino = $f
    $f.Show($h.Form)
    $f.Activate()
    if (@($lista | Where-Object { -not $_.Lida }).Count) { Set-NotificacoesLidas; Update-SinoHub }
}

function Invoke-AcaoNotificacao([string]$Acao) {
    $partes = $Acao -split ':', 2
    switch ($partes[0]) {
        'atualizar' { Show-MenuAtualizar }
        'novidades' { Show-Novidades }
        'conta' {
            $g = $script:Hub.Grade
            foreach ($r in $g.Rows) { if ($r.Tag -eq $partes[1]) { $g.ClearSelection(); $r.Selected = $true; $g.CurrentCell = $r.Cells['Usuario'] } }
        }
        'logs' { if (Test-Path $DirLogs) { Start-Process explorer.exe $DirLogs } }
    }
}
#endregion

#region ============================ Entrada nativa (sem cmd/runas) ============================
$ScriptValidarCredencial = {
    # roda num runspace: confirma usuário/senha no AD com um bind LDAP assinado/selado (não abre console)
    param([string]$Servidor, [string]$Dominio, [string]$Usuario, [string]$Senha)
    Add-Type -AssemblyName System.DirectoryServices
    $auth = [System.DirectoryServices.AuthenticationTypes]::Secure -bor [System.DirectoryServices.AuthenticationTypes]::Sealing -bor [System.DirectoryServices.AuthenticationTypes]::Signing
    # UMA tentativa só (cada senha errada conta para o bloqueio da conta no AD)
    $nomes = if ($Usuario -match '[\\@]' -or -not $Dominio) { @($Usuario) } else { @("$Dominio\$Usuario") }
    $ultimo = $null
    foreach ($nome in $nomes) {
        try {
            $e = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$Servidor", $nome, $Senha, $auth)
            $null = $e.NativeObject
            $e.Dispose()
            return @{ Estado = 'Ok' }
        } catch {
            $base = $_.Exception.GetBaseException()
            $hr = '{0:X8}' -f $base.HResult
            $ultimo = @{ Estado = $(if ($hr -in '8007203A', '8007054B', '80005000', '8007200E') { 'SemRede' } else { 'Recusada' }); Codigo = $hr; Mensagem = $base.Message }
            if ($ultimo.Estado -eq 'SemRede') { return $ultimo }
        }
    }
    return $ultimo
}

function Test-CredencialAD($C, [System.Security.SecureString]$Senha, [int]$Segundos = 20) {
    <# Valida sem travar a janela (runspace + DoEvents). Devolve @{ Estado = Ok | Recusada | SemRede; Mensagem }. #>
    $servidor = if ($C.Controlador) { $C.Controlador } else { $C.Dominio }
    $usuario = if ($C.RunasUsuario) { $C.RunasUsuario } else { $C.Usuario }
    $ps = [powershell]::Create()
    [void]$ps.AddScript($ScriptValidarCredencial.ToString()).AddArgument($servidor).AddArgument($C.Dominio).AddArgument($usuario).AddArgument((New-Object System.Net.NetworkCredential('', $Senha)).Password)
    $hd = $ps.BeginInvoke()
    $limite = (Get-Date).AddSeconds($Segundos)
    while (-not $hd.IsCompleted -and (Get-Date) -lt $limite) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 60 }
    if (-not $hd.IsCompleted) { try { $ps.Stop() } catch { }; $ps.Dispose(); return @{ Estado = 'SemRede'; Mensagem = 'O AD não respondeu a tempo.' } }
    try { $r = @($ps.EndInvoke($hd))[0] } catch { $r = @{ Estado = 'SemRede'; Mensagem = $_.Exception.Message } } finally { $ps.Dispose() }
    if (-not $r) { $r = @{ Estado = 'SemRede'; Mensagem = 'Sem resposta.' } }
    return $r
}

function Show-CredencialConta($C, [string]$Erro = '', [string]$Motivo = '') {
    <#
      Substitui a janela preta do runas: pede a senha da conta numa janela do próprio programa,
      confere no AD e (opcional) guarda no cofre para entrar sozinho nas próximas vezes, inclusive após atualizações.
      Devolve @{ Senha = SecureString; Guardar = bool } ou $null.
    #>
    $a = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $W = [math]::Min((D 480), $a.Width - (D 30)); $P = D 24; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 16; $f.Width = $W; $f.Height = D 400; $f.TopMost = $true; $f.ShowInTaskbar = $true
    $f.AlturaTitulo = D 70; $f.Text = "Senha AD: entrar como $($C.Usuario)"
    $selo = New-Object SenhaAD.RoundPanel
    $selo.Radius = D 12; $selo.Fill = [System.Drawing.Color]::FromArgb(62, 62, 62); $selo.BackColor = $f.BackColor
    $selo.Size = New-Object System.Drawing.Size((D 44), (D 44)); $selo.Location = New-Object System.Drawing.Point($P, (D 22))
    $icS = New-Object System.Windows.Forms.PictureBox
    $icS.Size = New-Object System.Drawing.Size((D 24), (D 24)); $icS.Location = New-Object System.Drawing.Point((D 10), (D 10)); $icS.BackColor = $selo.Fill
    $icS.Image = [SenhaAD.Kit]::IconeCampo('senha', (D 24), [System.Drawing.Color]::White)
    $selo.Controls.Add($icS)
    $xT = $P + (D 58)
    $tit = New-Rotulo "Entrar como $($C.Usuario)" $xT (D 22) ($Larg - (D 58)) 13 'Bold' $Cor.Titulo
    $usuarioRede = if ($C.RunasUsuario) { $C.RunasUsuario } else { $C.Usuario }
    $sub = New-Rotulo $(if ($Motivo) { $Motivo } else { "Senha do Active Directory ($($C.Dominio)) para o monitor desta conta." }) $xT ($tit.Bottom + (D 2)) ($Larg - (D 58)) 9.25 'Regular' $Cor.Suave
    $f.Controls.AddRange(@($selo, $tit, $sub))
    $y = [math]::Max($selo.Bottom, $sub.Bottom) + (D 18)
    $cS = New-CampoIcone 'Senha da conta' 'senha' $f -Senha -Dica 'senha atual do AD' -Ajuda "Usada só na rede, como o runas /netonly (usuário $usuarioRede)."
    $y = (Set-PosCampo $cS $P $y $Larg) + (D 14)
    $tg = New-Object SenhaAD.Toggle
    $tg.Text = 'Guardar no cofre e entrar sozinho da próxima vez'
    $tg.Location = New-Object System.Drawing.Point($P, $y); $tg.Size = New-Object System.Drawing.Size($Larg, (D 26)); $tg.BackColor = $f.BackColor
    $tg.Checked = $true
    $f.Controls.Add($tg)
    $modo = Get-ModoCofre
    $txtModo = switch ($modo) {
        'Mestra' { 'Protegida pela chave mestra: ela é pedida uma vez por sessão e desbloqueia todas as contas, inclusive depois de cada atualização.' }
        'Hello'  { 'Protegida pelo Windows Hello: uma confirmação por sessão desbloqueia todas as contas.' }
        default  { 'Protegida pela sua conta do Windows (DPAPI): entra sozinho, sem perguntar. Para pedir uma chave mestra, use o link abaixo.' }
    }
    $nota = New-Rotulo $txtModo $P ($tg.Bottom + (D 4)) $Larg 8.5 'Regular' $Cor.Suave
    $f.Controls.Add($nota)
    $lnk = New-Object System.Windows.Forms.Label
    $lnk.Text = $(if ($modo -eq 'Windows') { 'Proteger com chave mestra…' } else { 'Proteção do cofre…' })
    $lnk.AutoSize = $true; $lnk.ForeColor = $Cor.Texto; $lnk.Cursor = [System.Windows.Forms.Cursors]::Hand
    $lnk.Font = New-Object System.Drawing.Font('Segoe UI', 8.75, [System.Drawing.FontStyle]::Underline)
    $lnk.Location = New-Object System.Drawing.Point($P, ($nota.Bottom + (D 4)))
    $f.Controls.Add($lnk)
    $msg = New-Rotulo $(if ($Erro) { $Erro } else { ' ' }) $P ($lnk.Bottom + (D 12)) $Larg 9 'Regular' $Cor.Erro
    $msg.Visible = [bool]$Erro
    $f.Controls.Add($msg)
    $yb = $(if ($Erro) { $msg.Bottom } else { $lnk.Bottom }) + (D 18)
    $meia = [int](($Larg - (D 10)) / 2)
    $bNao = New-Botao 'Cancelar' $P $yb $meia
    $bSim = New-Botao 'Entrar' ($P + $meia + (D 10)) $yb $meia -Primario
    $f.Controls.AddRange(@($bNao, $bSim))
    $f.Height = $bSim.Bottom + $P
    $script:DlgCred = @{ Form = $f; Conta = $C; Campo = $cS; Toggle = $tg; Msg = $msg; Sim = $bSim; Nao = $bNao; Larg = $Larg; P = $P; Lnk = $lnk; Resultado = $null; Confirmou = $false }
    $mostrarMsg = {
        param($Texto, $CorMsg)
        $k = $script:DlgCred
        $k.Msg.ForeColor = $CorMsg; Set-TextoRotulo $k.Msg $Texto $k.Larg; $k.Msg.Visible = $true
        $k.Sim.Top = $k.Msg.Bottom + (D 18); $k.Nao.Top = $k.Sim.Top
        $k.Form.Height = $k.Sim.Bottom + $k.P
    }
    $script:DlgCred.Mostrar = $mostrarMsg
    $lnk.add_Click({ [void](Show-ProtecaoCofre) })
    $bNao.add_Click({ $this.FindForm().Close() })
    $bSim.add_Click({
        $k = $script:DlgCred
        $txt = $k.Campo.Caixa.Text
        if (-not $txt) { & $k.Mostrar 'Digite a senha.' $Cor.Erro; return }
        $seg = New-Object System.Security.SecureString
        foreach ($ch in $txt.ToCharArray()) { $seg.AppendChar($ch) }
        $seg.MakeReadOnly()
        $k.Sim.Enabled = $false; $k.Nao.Enabled = $false; $k.Sim.Text = 'Conferindo no AD…'
        & $k.Mostrar 'Conferindo a senha no Active Directory…' $Cor.Suave
        $r = Test-CredencialAD $k.Conta $seg
        $k.Sim.Enabled = $true; $k.Nao.Enabled = $true; $k.Sim.Text = 'Entrar'
        switch ($r.Estado) {
            'Ok' { }
            'Recusada' {
                $seg.Dispose()
                Write-Log "Entrada nativa: o AD recusou a senha de $($k.Conta.Id) ($($r.Codigo))" 'AVISO'
                & $k.Mostrar 'O AD recusou a senha (incorreta, expirada ou conta bloqueada). Atenção: várias tentativas erradas bloqueiam a conta.' $Cor.Erro
                $k.Campo.Caixa.SelectAll(); $k.Campo.Caixa.Focus(); return
            }
            default {
                if (-not $k.Confirmou) {
                    $seg.Dispose()
                    $k.Confirmou = $true; $k.Sim.Text = 'Entrar mesmo assim'
                    & $k.Mostrar "Não consegui falar com o AD agora (VPN/rede?). A senha não pôde ser conferida; você pode entrar mesmo assim e o monitor tenta quando a rede voltar." $Cor.Alerta
                    return
                }
            }
        }
        $k.Campo.Caixa.Text = ''
        $k.Resultado = @{ Senha = $seg; Guardar = [bool]$k.Toggle.Checked; Texto = $txt }
        $k.Form.Close()
    })
    $f.AcceptButton = $bSim
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate(); $script:DlgCred.Campo.Caixa.Focus() })
    Set-Centro $f
    [void]$f.ShowDialog()
    $res = $script:DlgCred.Resultado
    $f.Dispose(); $script:DlgCred = $null
    return $res
}

function ConvertTo-SenhaSegura([string]$Texto) {
    $seg = New-Object System.Security.SecureString
    foreach ($ch in $Texto.ToCharArray()) { $seg.AppendChar($ch) }
    $seg.MakeReadOnly()
    return $seg
}

function Start-SessaoRede($C, [System.Security.SecureString]$Senha, [string]$App, [string]$Linha, [string]$Pasta) {
    <#
      Abre a sessão "só de rede" tentando formas equivalentes de informar o domínio.
      Motivo (3.14.2): em estações Full Entra ID, quando o domínio da conta é também um domínio do tenant
      (ex.: elcorp.group), o Windows encaminha a credencial ao provedor de nuvem e recusa com
      1348 "The validation information class requested was invalid". O runas /netonly /user:usuario
      (sem domínio) não passa por esse caminho, então a 2ª forma imita exatamente isso.
      A forma que funcionou fica guardada por conta e passa a ser a primeira das próximas vezes.
    #>
    $usuario = if ($C.RunasUsuario) { $C.RunasUsuario } else { $C.Usuario }
    $dominio = $C.Dominio
    $formas = New-Object System.Collections.ArrayList
    if ($usuario -match '^([^\\]+)\\(.+)$') { [void]$formas.Add(@{ Nome = 'DOMINIO\usuario'; U = $Matches[2]; D = $Matches[1] }) }
    elseif ($usuario -match '@') { [void]$formas.Add(@{ Nome = 'UPN'; U = $usuario; D = $null }) }
    else {
        # 3.14.4: com Credential Guard/Entra ID o seclogon recusa usuario+dominio (1348) e dominio nulo (1367),
        # mas aceita o UPN implícito usuario@dominio.dns com domínio nulo; por isso é a primeira forma.
        if ($dominio -match '\.') { [void]$formas.Add(@{ Nome = 'UPN'; U = "$usuario@$dominio"; D = $null }) }
        if ($dominio -and $dominio -ne '.') { [void]$formas.Add(@{ Nome = 'Dominio'; U = $usuario; D = $dominio }) }
        [void]$formas.Add(@{ Nome = 'Nulo'; U = $usuario; D = $null })                          # = runas /netonly /user:usuario (domínio NULO, não vazio)
        if ($dominio -match '\.') { [void]$formas.Add(@{ Nome = 'NetBIOS'; U = $usuario; D = ($dominio -split '\.')[0].ToUpper() }) }
        if ($dominio -match '\.') { [void]$formas.Add(@{ Nome = 'DominioNoUsuario'; U = "$($dominio)\$usuario"; D = $null }) }
        [void]$formas.Add(@{ Nome = 'SemDominio'; U = $usuario; D = '' })
    }
    $k = Join-Path (Join-Path $ChaveReg 'Contas') $C.Id
    $pref = ''
    try { $pref = [string](Get-ItemProperty $k -Name FormaLogon -ErrorAction SilentlyContinue).FormaLogon } catch { }
    $ordem = @($formas | Where-Object { $_.Nome -eq $pref }) + @($formas | Where-Object { $_.Nome -ne $pref })
    $ultimo = $null; $tentativas = @()
    foreach ($fm in $ordem) {
        try {
            $procId = [SenhaAD.NetOnly]::Iniciar($fm.U, $fm.D, $Senha, $App, $Linha, $Pasta)
            if ($fm.Nome -ne $pref) { try { Set-ItemProperty $k -Name FormaLogon -Value $fm.Nome } catch { } }
            if ($fm -ne $ordem[0]) { Write-Log "Sessão de rede de $($C.Id) aberta na forma '$($fm.Nome)' (a forma anterior foi recusada pelo Windows)" }
            return $procId
        } catch {
            $base = $_.Exception.GetBaseException()
            $cod = if ($base -is [System.ComponentModel.Win32Exception]) { $base.NativeErrorCode } else { 0 }
            Write-Log "Sessão de rede de $($C.Id): forma '$($fm.Nome)' (usuário '$($fm.U)', domínio '$(if ($null -eq $fm.D) { '<nulo>' } else { $fm.D })') recusada pelo Windows (erro $cod): $($base.Message)" 'AVISO'
            $ultimo = $_; $tentativas += "$($fm.Nome)=$cod"
            # 3.14.3: qualquer recusa do logon passa para a próxima forma (ex.: 1348 provedor de nuvem, 1367 tipo de logon);
            # só para de vez se o serviço Logon secundário estiver desativado (1058) ou o programa não existir (2)
            if ($cod -in 1058, 1068, 2, 0) { throw }
        }
    }
    throw "O Windows recusou todas as formas de abrir a sessão de rede ($($tentativas -join ', ')). Detalhe da última: $($ultimo.Exception.GetBaseException().Message)"
}

function Start-MonitorConta($C, [string]$AcaoInicial = '', [switch]$PedirSenha) {
    <#
      Inicia o monitor da conta numa sessão "só de rede" (como runas /netonly), sem console:
        1) senha guardada no cofre (chave mestra/Windows Hello pedidos UMA vez por sessão; modo Windows: nada) -> confere no AD
        2) senão, ou se o AD recusar, janela própria pedindo a senha (com opção de guardar).
      Assim, depois de cada atualização os monitores voltam sozinhos.
    #>
    if (Test-MonitorAtivo $C.Id) { if ($AcaoInicial) { [void](Send-Sinal $C.Id $AcaoInicial) }; return $true }
    $seg = $null; $erro = ''
    $temGuardada = [bool]($C.SenhaCifrada -or $C.SenhaPendente)
    if ($temGuardada -and -not $PedirSenha) {
        try {
            if (Unlock-Cofre "iniciar o monitor de $($C.Usuario)") {
                $txt = Get-SenhaConta $C.Id
                if ($txt) {
                    $seg = ConvertTo-SenhaSegura $txt; $txt = $null
                    $r = Test-CredencialAD $C $seg
                    if ($r.Estado -eq 'Recusada') {
                        Write-Log "Senha guardada de $($C.Id) recusada pelo AD: pedindo a senha" 'AVISO'
                        Add-Notificacao 'aviso' "Senha guardada de $($C.Usuario) não foi aceita" 'O AD recusou a senha do cofre (talvez alterada por outro meio). Digite a senha atual para continuar.' 2 "conta:$($C.Id)"
                        $seg.Dispose(); $seg = $null
                        $erro = 'A senha guardada no cofre não foi aceita pelo AD (talvez tenha sido alterada por outro meio). Digite a senha atual.'
                    }
                }
            }
        } catch { Write-Log ('Cofre indisponível para iniciar o monitor: ' + (Format-ErroLog $_)) 'AVISO'; $seg = $null }
    }
    if (-not $seg) {
        $motivo = switch ($AcaoInicial) { 'Trocar' { "Para trocar a senha, entre com a senha ATUAL de $($C.Usuario)." } 'Status' { '' } default { '' } }
        $r = Show-CredencialConta $C $erro $motivo
        if (-not $r) { Write-Log "Entrada de $($C.Id) cancelada pelo usuário"; return $false }
        $seg = $r.Senha
        if ($r.Guardar) {
            try {
                if (Unlock-Cofre 'guardar a senha da conta') { Save-SenhaConta $C.Id $r.Texto; Write-Log "Senha guardada no cofre: $($C.Id)" }
            } catch { Write-Log ('Falha ao guardar a senha no cofre: ' + (Format-ErroLog $_)) 'AVISO' }
        }
        $r.Texto = $null
    }
    try {
        $extra = "-Conta $($C.Id)" + $(if ($AcaoInicial) { " -Acao $AcaoInicial" } else { '' })
        $cmd = Get-AutoComando 'Monitor' $extra
        $linha = '"{0}" {1}' -f $cmd.Arquivo, $cmd.Args
        $pasta = Split-Path $cmd.Arquivo -Parent
        if ($PSCommandPath) { $pasta = Split-Path $PSCommandPath -Parent }
        $procId = Start-SessaoRede $C $seg $cmd.Arquivo $linha $pasta
        Write-Log "Monitor de $($C.Id) iniciado sem console (sessão só de rede, PID $procId)$(if ($AcaoInicial) { ", ação $AcaoInicial" })"
        Add-Notificacao 'monitor' "Monitor de $($C.Usuario) iniciado" "$($C.Usuario) ($($C.Dominio))" 0 "conta:$($C.Id)"
        return $true
    } catch {
        $m = $_.Exception.Message
        Write-Log ("Falha ao iniciar o monitor de $($C.Id): " + (Format-ErroLog $_)) 'ERRO'
        [void](Show-Confirmacao 'Não foi possível iniciar o monitor' "O Windows recusou abrir a sessão de rede para $($C.Usuario): $m`r`n`r`nSe o serviço 'Logon secundário' estiver desativado, o runas também não funcionaria; peça à TI para habilitá-lo." 3 'OK' -SemCancelar)
        return $false
    } finally { if ($seg) { $seg.Dispose() } }
}
#endregion

function Add-NotificacaoVersao($Manifesto) {
    $v = [string]$Manifesto.Versao
    $resumo = ''
    try { $resumo = [string](@((Get-NotasManifesto $Manifesto)[$v])[0]) } catch { }
    if ($resumo.Length -gt 160) { $resumo = $resumo.Substring(0, 157) + '...' }
    Add-Notificacao 'atualizacao' "Nova versão $v disponível" $resumo 1 'atualizar'
}

#region ============================ Atualização automática (canal) ============================
<#
  Canal de atualização = uma pasta (rede, OneDrive/SharePoint sincronizado) ou um endereço HTTPS com:
    ultima.json          -> { Versao, Data, Pacote, Sha256, Tamanho, Notas: { "3.11.0": [...], ... } }
    SenhaAD-<versão>.zip -> pacote gerado pelo Gerar-Pacote.ps1 (com versao.json e SHA-256 por arquivo)
  O Gerar-Pacote.ps1 -Publicar <canal> cria e publica os dois (o ultima.json por último).
  Quem verifica é o ícone da bandeja (sempre ativo); o painel tem "Atualizações…" para configurar e verificar na hora.
  Modos: Perguntar (padrão: mostra as notas e deixa escolher), Automatico (baixa sozinho e instala na próxima
  inicialização do Windows), Desligado. Nunca instala versão igual ou anterior à atual.
#>
$DirAtualizacoes = Join-Path $env:LOCALAPPDATA 'SenhaAD\atualizacoes'
$ChaveAtualizacao = Join-Path $ChaveReg 'Atualizacao'

function Get-ConfigAtualizacao {
    $c = [ordered]@{ Canal = $CanalAtualizacaoPadrao; Modo = 'Perguntar'; IntervaloHoras = 0.0333; UltimaVerificacao = ''; UltimoResultado = ''
                     VersaoPulada = ''; AdiarAte = ''; Pendente = ''; PendenteVersao = ''; VersaoCanal = ''; NotificadaVersao = ''; NotificadaEm = '' }
    if (Test-Path $ChaveAtualizacao) {
        $r = Get-ItemProperty $ChaveAtualizacao
        foreach ($k in @($c.Keys)) { if ($null -ne $r.$k -and "$($r.$k)" -ne '') { $c[$k] = $r.$k } }
        if ($null -ne $r.Canal) { $c.Canal = [string]$r.Canal }   # canal vazio gravado = desligado de propósito
    }
    $iv = 0.0333; try { $iv = [double]$c.IntervaloHoras } catch { }
    $c.IntervaloHoras = [math]::Max(0.0333, $iv)   # padrão: 2 min (consulta leve: só o ultima.json); painel aberto: 1 min
    if ($c.Modo -notin @('Perguntar', 'Automatico', 'Desligado')) { $c.Modo = 'Perguntar' }
    return $c
}

function Set-ConfigAtualizacao([hashtable]$Valores) {
    if (-not (Test-Path $ChaveAtualizacao)) { New-Item $ChaveAtualizacao -Force | Out-Null }
    foreach ($k in $Valores.Keys) { Set-ItemProperty $ChaveAtualizacao -Name $k -Value ([string]$Valores[$k]) }   # tudo texto (sem DWORD)
}

$ScriptBuscaAtualizacao = {
    # roda num runspace separado (não trava a bandeja/painel); não usa funções do programa
    param([string]$Canal, [string]$Fase, [string]$Pacote, [string]$Destino)
    $ErrorActionPreference = 'Stop'
    $ProgressPreference = 'SilentlyContinue'
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
        $web = $Canal -match '^https?://'
        if ($web) { $json = if ($Canal -match '\.json(\?|$)') { $Canal } else { $Canal.TrimEnd('/') + '/ultima.json' } }
        else { $json = if ($Canal -match '\.json$') { $Canal } else { Join-Path $Canal 'ultima.json' } }
        if ($Fase -eq 'Manifesto') {
            if ($web) {
                $r = Invoke-WebRequest -Uri $json -UseBasicParsing -UseDefaultCredentials -TimeoutSec 30
                $txt = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray())
            } else {
                if (-not (Test-Path -LiteralPath $json)) { throw "Não encontrei o ultima.json em: $json" }
                $txt = [IO.File]::ReadAllText($json, [Text.Encoding]::UTF8)
            }
            return @{ Ok = $true; Texto = $txt.TrimStart([char]0xFEFF); Origem = $json }
        }
        if ($Pacote -notmatch '^[\w .()-]+\.zip$') { throw "Nome de pacote inválido no canal: $Pacote" }
        if ($web) {
            $url = (New-Object Uri((New-Object Uri $json), $Pacote)).AbsoluteUri
            Invoke-WebRequest -Uri $url -UseBasicParsing -UseDefaultCredentials -TimeoutSec 900 -OutFile $Destino
        } else {
            Copy-Item -LiteralPath (Join-Path (Split-Path $json -Parent) $Pacote) -Destination $Destino -Force
        }
        return @{ Ok = $true; Arquivo = $Destino }
    } catch { return @{ Ok = $false; Erro = $_.Exception.Message } }
}

function Start-BuscaAtualizacao([string]$Canal, [string]$Fase = 'Manifesto', [string]$Pacote = '', [string]$Destino = '') {
    $ps = [powershell]::Create()
    [void]$ps.AddScript($ScriptBuscaAtualizacao.ToString()).AddArgument($Canal).AddArgument($Fase).AddArgument($Pacote).AddArgument($Destino)
    return @{ PS = $ps; Handle = $ps.BeginInvoke(); Fase = $Fase; Inicio = Get-Date }
}

function Receive-BuscaAtualizacao($Busca) {
    # $null enquanto não termina; depois, a hashtable de resultado (Ok/Erro/...)
    if (-not $Busca) { return @{ Ok = $false; Erro = 'Nenhuma busca em andamento.' } }
    $limite = if ($Busca.Fase -eq 'Manifesto') { 60 } else { 1200 }
    if (-not $Busca.Handle.IsCompleted) {
        if (((Get-Date) - $Busca.Inicio).TotalSeconds -lt $limite) { return $null }
        try { $Busca.PS.Stop() } catch { }
        $Busca.PS.Dispose()
        return @{ Ok = $false; Erro = 'Tempo esgotado ao acessar o canal de atualização.' }
    }
    try { $saida = $Busca.PS.EndInvoke($Busca.Handle); $r = @($saida)[0] }
    catch { $r = @{ Ok = $false; Erro = $_.Exception.Message } }
    finally { $Busca.PS.Dispose() }
    if (-not $r) { $r = @{ Ok = $false; Erro = 'Resposta vazia do canal.' } }
    return $r
}

function ConvertFrom-ManifestoCanal([string]$Texto) {
    $m = $Texto | ConvertFrom-Json
    if (-not $m.Versao -or -not $m.Pacote -or -not $m.Sha256) { throw 'ultima.json incompleto (precisa de Versao, Pacote e Sha256).' }
    if ([string]$m.Sha256 -notmatch '^[0-9A-Fa-f]{64}$') { throw 'Sha256 inválido no ultima.json.' }
    return $m
}

function Get-NotasManifesto($Manifesto, [string]$Desde = $VersaoApp) {
    # notas das versões posteriores à instalada, da mais nova para a mais antiga
    $base = ConvertTo-Versao $Desde
    $lista = @()
    if ($Manifesto.Notas) {
        foreach ($p in $Manifesto.Notas.PSObject.Properties) {
            if ((ConvertTo-Versao $p.Name) -gt $base) { $lista += [pscustomobject]@{ Versao = $p.Name; Itens = @($p.Value | ForEach-Object { [string]$_ }) } }
        }
    }
    $lista = @($lista | Sort-Object { ConvertTo-Versao $_.Versao } -Descending)
    $o = [ordered]@{}
    foreach ($n in $lista) { $o[$n.Versao] = $n.Itens }
    if (-not $o.Count) { $o[[string]$Manifesto.Versao] = @('Sem notas publicadas para esta versão.') }
    return $o
}

function Save-PacoteBaixado([string]$Zip, $Manifesto) {
    <# Confere o SHA-256 do .zip, extrai, valida cada arquivo e deixa pronto para instalar. #>
    $hash = (Get-FileHash -LiteralPath $Zip -Algorithm SHA256).Hash
    if ($hash -ne ([string]$Manifesto.Sha256).ToUpper()) { throw 'O pacote baixado não confere com o SHA-256 publicado (corrompido ou alterado).' }
    $dest = Join-Path $DirAtualizacoes ([string]$Manifesto.Versao)
    if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
    Expand-Archive -LiteralPath $Zip -DestinationPath $dest -Force
    $raiz = $dest
    if (-not (Test-Path (Join-Path $dest 'versao.json'))) {
        $sub = Get-ChildItem $dest -Directory | Where-Object { Test-Path (Join-Path $_.FullName 'versao.json') } | Select-Object -First 1
        if ($sub) { $raiz = $sub.FullName }
    }
    $t = Test-Pacote $raiz
    if (-not $t.Ok) { throw $t.Mensagem }
    if ([string]$t.Manifesto.Versao -ne [string]$Manifesto.Versao) { throw "O pacote contém a versão $($t.Manifesto.Versao), mas o canal anuncia $($Manifesto.Versao)." }
    if ((ConvertTo-Versao $t.Manifesto.Versao) -le (ConvertTo-Versao $VersaoApp)) { throw 'O pacote não é mais novo que a versão instalada.' }
    Remove-Item -LiteralPath $Zip -Force -ErrorAction SilentlyContinue
    Set-ConfigAtualizacao @{ Pendente = $raiz; PendenteVersao = [string]$Manifesto.Versao }
    # guarda as notas para mostrar depois, mesmo sem acesso ao canal
    try { (Get-NotasManifesto $Manifesto | ConvertTo-Json -Depth 4) | Set-Content -LiteralPath (Join-Path $raiz 'notas-canal.json') -Encoding UTF8 } catch { }
    Write-Log "Atualização $($Manifesto.Versao) baixada e validada em $raiz"
    # limpa versões antigas baixadas
    # compara pelo NOME da pasta: o caminho completo pode vir em formato curto (8.3, ex.: RUNNER~1) de um lado e longo do outro
    $manter = Split-Path $dest -Leaf
    Get-ChildItem $DirAtualizacoes -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -ne $manter } | Remove-Item -Recurse -Force -ErrorAction SilentlyContinue
    return $raiz
}

function Get-AtualizacaoPendente {
    $c = Get-ConfigAtualizacao
    if (-not $c.Pendente -or -not (Test-Path -LiteralPath (Join-Path $c.Pendente 'AD-SenhaMonitor.ps1'))) { return $null }
    if ((ConvertTo-Versao $c.PendenteVersao) -le (ConvertTo-Versao $VersaoApp)) { Set-ConfigAtualizacao @{ Pendente = ''; PendenteVersao = '' }; return $null }
    return @{ Pasta = $c.Pendente; Versao = $c.PendenteVersao }
}

function Install-AtualizacaoPendente([switch]$Reabrir, [switch]$RetomarInicio) {
    <# Valida de novo e entrega para o instalador da NOVA versão (ele encerra este processo, copia e reinicia). #>
    $p = Get-AtualizacaoPendente
    if (-not $p) { return $false }
    $t = Test-Pacote $p.Pasta
    if (-not $t.Ok) { Write-Log "Atualização pendente recusada: $($t.Mensagem)" 'AVISO'; Set-ConfigAtualizacao @{ Pendente = ''; PendenteVersao = '' }; return $false }
    Set-ConfigAtualizacao @{ Pendente = ''; PendenteVersao = '' }
    $ps1 = Join-Path $p.Pasta 'AD-SenhaMonitor.ps1'
    $extra = ''
    if ($Reabrir) { $extra += ' -Reabrir' }
    if ($RetomarInicio) { $extra += ' -RetomarInicio' }
    Write-Log "Instalando atualização $($p.Versao) (de $VersaoApp)$extra"
    Start-Process -FilePath $PsExe -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -Modo Instalar -Silencioso{1}' -f $ps1, $extra)
    return $true
}

function Add-TextoNotas($Rt, $Notas, [string]$Destaque = '') {
    $fTit = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $fTxt = New-Object System.Drawing.Font('Segoe UI', 9.5)
    foreach ($v in @($Notas.Keys)) {
        $Rt.SelectionFont = $fTit; $Rt.SelectionColor = $(if ($v -eq $Destaque) { $Cor.Ok } else { $Cor.Titulo })
        $Rt.AppendText("Versão $v`n")
        $Rt.SelectionFont = $fTxt; $Rt.SelectionColor = $Cor.Texto
        $Rt.SelectionIndent = D 4; $Rt.SelectionHangingIndent = D 14
        foreach ($n in @($Notas[$v])) { $Rt.AppendText([string][char]0x2022 + '  ' + $n + "`n") }
        $Rt.SelectionIndent = 0; $Rt.SelectionHangingIndent = 0
        $Rt.AppendText("`n")
    }
    $Rt.Select(0, 0)
}

function Show-AtualizacaoDisponivel($Manifesto, [string]$Canal, [string]$Origem = 'Painel') {
    <#
      Mostra as notas e deixa escolher: Atualizar agora / Na próxima inicialização / Lembrar amanhã / Pular esta versão.
      Baixa e valida dentro da própria janela. Devolve 'Agora', 'Inicializacao', 'Adiar', 'Pular' ou '' (fechou).
    #>
    $nova = [string]$Manifesto.Versao
    $notas = Get-NotasManifesto $Manifesto
    $a = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $W = [math]::Min((D 600), $a.Width - (D 40)); $P = D 26; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 16; $f.Width = $W; $f.Height = D 500; $f.TopMost = $true; $f.ShowInTaskbar = $true
    $f.AlturaTitulo = D 70; $f.Text = 'Atualização do Senha AD'
    $f.Controls.Add((New-Icone 1 $P (D 24) 32))
    $tit = New-Rotulo "Nova versão disponível: $nova" ($P + (D 46)) (D 22) ($Larg - (D 46)) 13.5 'Bold' $Cor.Titulo
    $tam = if ($Manifesto.Tamanho) { ' · {0:N1} MB' -f ([double]$Manifesto.Tamanho / 1MB) } else { '' }
    $sub = New-Rotulo ("Você está na $VersaoApp$tam" + $(if ($Manifesto.Data) { " · publicada em $($Manifesto.Data)" } else { '' })) ($P + (D 46)) ($tit.Bottom + (D 2)) ($Larg - (D 46)) 9.25 'Regular' $Cor.Suave
    $f.Controls.AddRange(@($tit, $sub))
    $y0 = [math]::Max($sub.Bottom, (D 60)) + (D 16)
    $sec = New-Rotulo 'O QUE MUDA' $P $y0 $Larg 8.25 'Bold' $Cor.Suave
    $f.Controls.Add($sec)
    $rt = New-Object System.Windows.Forms.RichTextBox
    $rt.ReadOnly = $true; $rt.BorderStyle = 'None'; $rt.DetectUrls = $false; $rt.TabStop = $false
    $rt.BackColor = $Cor.Cartao; $rt.ForeColor = $Cor.Texto; $rt.ScrollBars = 'Vertical'
    $rt.Size = New-Object System.Drawing.Size(($Larg - (D 18)), (D 100)); [void]$rt.Handle
    Add-TextoNotas $rt $notas $nova
    $altTexto = [math]::Min([int]($a.Height * 0.45), [math]::Max((D 110), $rt.GetPositionFromCharIndex([math]::Max(0, $rt.TextLength - 1)).Y + (D 40)))
    $painel = New-Object SenhaAD.RoundPanel
    $painel.Fill = $Cor.Cartao; $painel.BackColor = $f.BackColor; $painel.Radius = D 10
    $painel.Location = New-Object System.Drawing.Point($P, ($sec.Bottom + (D 6)))
    $painel.Size = New-Object System.Drawing.Size($Larg, [int]$altTexto)
    $painel.Padding = New-Object System.Windows.Forms.Padding((D 12), (D 10), (D 6), (D 10))
    $rt.Dock = 'Fill'; $painel.Controls.Add($rt); $f.Controls.Add($painel)
    $ativos = @(Get-MonitoresAtivos).Count
    $avisoTxt = if ($ativos) { "Atualizar agora reinicia $ativos monitor(es). Contas com senha no cofre voltam sozinhas (a chave mestra, se houver, é pedida uma vez)." }
                else { 'A atualização leva alguns segundos; um backup da versão atual fica guardado.' }
    $aviso = New-Rotulo $avisoTxt $P ($painel.Bottom + (D 12)) $Larg 9 'Regular' $Cor.Suave
    $estado = New-Rotulo ' ' $P ($aviso.Bottom + (D 6)) $Larg 9 'Regular' $Cor.Texto
    $estado.Visible = $false
    $f.Controls.AddRange(@($aviso, $estado))
    $meia = [int](($Larg - (D 10)) / 2)
    $bDepois = New-Botao 'Na próxima inicialização' $P 0 $meia
    $bAgora = New-Botao 'Atualizar agora' ($P + $meia + (D 10)) 0 $meia -Primario
    $lnk = New-Object System.Windows.Forms.FlowLayoutPanel
    $lnk.BackColor = $f.BackColor; $lnk.AutoSize = $true; $lnk.WrapContents = $false
    $novoLink = {
        param($Texto, $Acao)
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $Texto; $l.AutoSize = $true; $l.ForeColor = $Cor.Suave; $l.Cursor = [System.Windows.Forms.Cursors]::Hand
        $l.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Underline)
        $l.Margin = New-Object System.Windows.Forms.Padding(0, 0, (D 18), 0)
        $l.Tag = $Acao
        $l.add_MouseEnter({ $this.ForeColor = [System.Drawing.Color]::White }); $l.add_MouseLeave({ $this.ForeColor = $Cor.Suave })
        $l.add_Click({ $script:DlgAtu.Resultado = $this.Tag; $script:DlgAtu.Form.Close() })
        $l
    }
    $lnk.Controls.Add((& $novoLink 'Lembrar amanhã' 'Adiar'))
    $lnk.Controls.Add((& $novoLink 'Pular esta versão' 'Pular'))
    $f.Controls.AddRange(@($bDepois, $bAgora, $lnk))

    $script:DlgAtu = @{ Form = $f; Manifesto = $Manifesto; Canal = $Canal; Resultado = ''; Escolha = ''; Busca = $null; Zip = ''
                        Agora = $bAgora; Depois = $bDepois; Links = $lnk; Estado = $estado; Aviso = $aviso; P = $P; Larg = $Larg; Timer = $null }
    # 3.16.0: o rodapé (botões + links) é reposicionado a partir da altura REAL do texto de estado, em vez de um
    # Y fixo calculado uma única vez. Antes, quando o texto de "Baixando…"/erro aparecia ou crescia, ele ficava
    # por cima do botão "Atualizar agora" (layout quebrado). Chamado sempre que Estado muda de texto ou visibilidade.
    $reposicionar = {
        $k = $script:DlgAtu; $f2 = $k.Form
        $f2.SuspendLayout()
        $baseY = if ($k.Estado.Visible) { $k.Estado.Bottom } else { $k.Aviso.Bottom }
        $y = $baseY + (D 16)
        $k.Depois.Top = $y; $k.Agora.Top = $y
        $k.Links.Visible = $k.Agora.Enabled
        $k.Links.Location = New-Object System.Drawing.Point($k.P, ($k.Agora.Bottom + (D 14)))
        $rodape = if ($k.Links.Visible) { $k.Links.Bottom } else { $k.Agora.Bottom }
        $f2.Height = $rodape + (D 22) + $k.P
        $f2.ResumeLayout()
    }
    $script:DlgAtu.Reposicionar = $reposicionar
    & $reposicionar
    $timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 500
    $script:DlgAtu.Timer = $timer
    $timer.add_Tick({
        $k = $script:DlgAtu
        $r = Receive-BuscaAtualizacao $k.Busca
        if ($null -eq $r) { $s = [int]((Get-Date) - $k.Busca.Inicio).TotalSeconds; Set-TextoRotulo $k.Estado "Baixando a versão $($k.Manifesto.Versao)…  $s s" $k.Larg; & $k.Reposicionar; return }
        $this.Stop()
        try {
            if (-not $r.Ok) { throw $r.Erro }
            Set-TextoRotulo $k.Estado 'Conferindo o pacote (SHA-256)…' $k.Larg; & $k.Reposicionar; $k.Estado.Refresh()
            [void](Save-PacoteBaixado $k.Zip $k.Manifesto)
            $k.Resultado = $k.Escolha
            $k.Form.Close()
        } catch {
            Write-Log ('Atualização: falha ao baixar/validar: ' + $_.Exception.Message) 'AVISO'
            $k.Estado.ForeColor = $Cor.Erro
            Set-TextoRotulo $k.Estado ("Não foi possível baixar a atualização: $($_.Exception.Message)") $k.Larg
            $k.Agora.Enabled = $true; $k.Depois.Enabled = $true; $k.Agora.Text = 'Tentar de novo'
            & $k.Reposicionar
        }
    })
    $iniciarDownload = {
        param($Escolha)
        $k = $script:DlgAtu
        $k.Escolha = $Escolha
        $pend = Get-AtualizacaoPendenteSegura
        if ($pend -and $pend.Versao -eq [string]$k.Manifesto.Versao) { $k.Resultado = $Escolha; $k.Form.Close(); return }   # já baixada
        $k.Agora.Enabled = $false; $k.Depois.Enabled = $false
        $k.Estado.Visible = $true; $k.Estado.ForeColor = $Cor.Texto
        Set-TextoRotulo $k.Estado 'Conectando ao canal…' $k.Larg
        & $k.Reposicionar
        if (-not (Test-Path $DirAtualizacoes)) { New-Item -ItemType Directory $DirAtualizacoes -Force | Out-Null }
        $k.Zip = Join-Path $DirAtualizacoes ([string]$k.Manifesto.Pacote)
        $k.Busca = Start-BuscaAtualizacao $k.Canal 'Pacote' ([string]$k.Manifesto.Pacote) $k.Zip
        $k.Timer.Start()
    }
    $script:DlgAtu.IniciarDownload = $iniciarDownload
    $bAgora.add_Click({ & $script:DlgAtu.IniciarDownload 'Agora' })
    $bDepois.add_Click({ & $script:DlgAtu.IniciarDownload 'Inicializacao' })
    $f.add_FormClosing({ if ($script:DlgAtu.Busca -and $script:DlgAtu.Timer.Enabled) { $_.Cancel = $true } })   # não fecha no meio do download
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    Set-Centro $f
    [void]$f.ShowDialog()
    $timer.Dispose()
    $res = $script:DlgAtu.Resultado
    $f.Dispose(); $script:DlgAtu = $null
    switch ($res) {
        'Adiar' { Set-ConfigAtualizacao @{ AdiarAte = (Get-Date).AddDays(1).ToString('o') }; Write-Log "Atualização $nova adiada por 1 dia" }
        'Pular' { Set-ConfigAtualizacao @{ VersaoPulada = $nova }; Write-Log "Atualização $nova pulada pelo usuário" }
    }
    return $res
}

function Get-AtualizacaoPendenteSegura { try { Get-AtualizacaoPendente } catch { $null } }

function Invoke-VerificacaoAtualizacao([switch]$Manual, [string]$Origem = 'Bandeja') {
    <#
      Inicia a verificação assíncrona. O resultado é tratado por Complete-VerificacaoAtualizacao (via timer).
      Manual = ignora "pular" e "lembrar amanhã" e informa também quando não há novidade.
    #>
    $cfg = Get-ConfigAtualizacao
    if (-not $cfg.Canal) { return @{ Erro = 'Nenhum canal de atualização configurado.' } }
    if ($script:BuscaAtu) { return $null }   # já verificando
    $script:BuscaAtu = Start-BuscaAtualizacao $cfg.Canal 'Manifesto'
    $script:BuscaAtu.Manual = [bool]$Manual; $script:BuscaAtu.Origem = $Origem; $script:BuscaAtu.Canal = $cfg.Canal
    return $null
}

function Complete-VerificacaoAtualizacao {
    <# Chamado pelo timer; devolve $null enquanto a verificação não termina, senão @{ Estado; Mensagem; Manifesto }. #>
    $b = $script:BuscaAtu
    if (-not $b) { return $null }
    if ($b.Fase -eq 'Manifesto') {
        $r = Receive-BuscaAtualizacao $b
        if ($null -eq $r) { return $null }
        $script:BuscaAtu = $null
        $agora = Get-Date
        if (-not $r.Ok) {
            Set-ConfigAtualizacao @{ UltimaVerificacao = $agora.ToString('o'); UltimoResultado = "Erro: $($r.Erro)" }
            Write-Log "Atualização: canal inacessível: $($r.Erro)" 'AVISO'
            return @{ Estado = 'Erro'; Mensagem = $r.Erro; Manual = $b.Manual; Origem = $b.Origem }
        }
        try { $m = ConvertFrom-ManifestoCanal $r.Texto }
        catch {
            Set-ConfigAtualizacao @{ UltimaVerificacao = $agora.ToString('o'); UltimoResultado = "Erro: $($_.Exception.Message)" }
            return @{ Estado = 'Erro'; Mensagem = $_.Exception.Message; Manual = $b.Manual; Origem = $b.Origem }
        }
        $v = [string]$m.Versao
        Set-ConfigAtualizacao @{ UltimaVerificacao = $agora.ToString('o'); VersaoCanal = $v
                                 UltimoResultado = $(if ((ConvertTo-Versao $v) -gt (ConvertTo-Versao $VersaoApp)) { "Nova versão $v disponível" } else { 'Em dia' }) }
        if ((ConvertTo-Versao $v) -le (ConvertTo-Versao $VersaoApp)) { return @{ Estado = 'EmDia'; Mensagem = "Você já está na versão mais recente ($VersaoApp)."; Manual = $b.Manual; Origem = $b.Origem } }
        $cfg = Get-ConfigAtualizacao
        if (-not $b.Manual) {
            if ($cfg.VersaoPulada -eq $v) { return @{ Estado = 'Pulada'; Manifesto = $m; Manual = $false; Origem = $b.Origem } }
            if ($cfg.AdiarAte) { try { if ([datetime]$cfg.AdiarAte -gt $agora) { return @{ Estado = 'Adiada'; Manifesto = $m; Manual = $false; Origem = $b.Origem } } } catch { } }
        }
        Write-Log "Atualização: versão $v disponível no canal (instalada: $VersaoApp)"
        return @{ Estado = 'Nova'; Manifesto = $m; Canal = $b.Canal; Manual = $b.Manual; Origem = $b.Origem }
    }
    return $null
}

function Start-DownloadSilencioso($Manifesto, [string]$Canal) {
    # modo automático: baixa sem perguntar; o timer chama Complete-DownloadSilencioso
    if ($script:DownAtu) { return }
    $pend = Get-AtualizacaoPendenteSegura
    if ($pend -and $pend.Versao -eq [string]$Manifesto.Versao) { return }
    if (-not (Test-Path $DirAtualizacoes)) { New-Item -ItemType Directory $DirAtualizacoes -Force | Out-Null }
    $zip = Join-Path $DirAtualizacoes ([string]$Manifesto.Pacote)
    $script:DownAtu = Start-BuscaAtualizacao $Canal 'Pacote' ([string]$Manifesto.Pacote) $zip
    $script:DownAtu.Manifesto = $Manifesto; $script:DownAtu.Zip = $zip
    Write-Log "Atualização: baixando $($Manifesto.Versao) em segundo plano"
}

function Complete-DownloadSilencioso {
    $d = $script:DownAtu
    if (-not $d) { return $null }
    $r = Receive-BuscaAtualizacao $d
    if ($null -eq $r) { return $null }
    $script:DownAtu = $null
    try {
        if (-not $r.Ok) { throw $r.Erro }
        [void](Save-PacoteBaixado $d.Zip $d.Manifesto)
        return @{ Ok = $true; Versao = [string]$d.Manifesto.Versao }
    } catch {
        Write-Log ('Atualização automática: falha: ' + $_.Exception.Message) 'AVISO'
        return @{ Ok = $false; Erro = $_.Exception.Message }
    }
}

function Show-ConfigAtualizacao {
    <# Canal, modo e frequência; mostra o estado e permite verificar na hora. #>
    $cfg = Get-ConfigAtualizacao
    $a = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $W = [math]::Min((D 560), $a.Width - (D 40)); $P = D 26; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 16; $f.Width = $W; $f.Height = D 560; $f.TopMost = $true; $f.ShowInTaskbar = $true
    $f.AlturaTitulo = D 70; $f.Text = 'Atualizações'
    $f.Controls.Add((New-Icone 1 $P (D 24) 32))
    $tit = New-Rotulo 'Atualizações automáticas' ($P + (D 46)) (D 22) ($Larg - (D 46)) 13.5 'Bold' $Cor.Titulo
    $sub = New-Rotulo "Versão instalada: $VersaoApp. Novas versões vêm do canal abaixo, sempre com as notas do que mudou." ($P + (D 46)) ($tit.Bottom + (D 2)) ($Larg - (D 46)) 9.25 'Regular' $Cor.Suave
    $f.Controls.AddRange(@($tit, $sub))
    $y = [math]::Max($sub.Bottom, (D 60)) + (D 20)

    $cCanal = New-CampoIcone 'Canal de atualização' 'servidor' $f -Dica 'pasta (\\servidor\SenhaAD, OneDrive) ou https://…' `
                  -Ajuda 'Pasta ou endereço onde o Gerar-Pacote.ps1 publica o ultima.json e o .zip. Vazio = sem atualização automática.' -Valor $cfg.Canal
    $bPasta = New-Botao 'Pasta…' 0 0 (D 84)
    $f.Controls.Add($bPasta)
    $y = Set-PosCampo $cCanal $P $y ($Larg - (D 94))
    $bPasta.Location = New-Object System.Drawing.Point(($P + $Larg - (D 84)), $cCanal.Painel.Top)
    $bPasta.Height = $cCanal.Painel.Height
    $y += D 18

    $segmentos = {
        param($Titulo, $Opcoes, $Atual, $Y)
        $l = New-Rotulo $Titulo $P $Y $Larg 9 'Bold' $Cor.Texto
        $f.Controls.Add($l)
        $yy = $l.Bottom + (D 6)
        $n = $Opcoes.Count; $gap = D 8; $w = [int](($Larg - ($n - 1) * $gap) / $n)
        $botoes = @()
        for ($i = 0; $i -lt $n; $i++) {
            $b = New-Botao $Opcoes[$i][1] ($P + $i * ($w + $gap)) $yy $w
            $f.Controls.Add($b); $botoes += $b
        }
        $grupo = @{ Botoes = $botoes; Valor = $Atual }
        for ($i = 0; $i -lt $n; $i++) {
            $botoes[$i].Tag = @{ Valor = [string]$Opcoes[$i][0]; Grupo = $grupo }
            $botoes[$i].add_Click({ Set-SegmentoAtivo $this.Tag.Grupo $this.Tag.Valor; if ($script:DlgCfgAtu) { & $script:DlgCfgAtu.Explicar } })
        }
        Set-SegmentoAtivo $grupo $Atual
        @{ Grupo = $grupo; Fim = $botoes[0].Bottom }
    }
    $sm = & $segmentos 'Ao encontrar uma versão nova' @(@('Perguntar', 'Perguntar'), @('Automatico', 'Automático'), @('Desligado', 'Desligado')) $cfg.Modo $y
    $explica = New-Rotulo ' ' $P ($sm.Fim + (D 6)) $Larg 8.75 'Regular' $Cor.Suave
    $f.Controls.Add($explica)
    $altExp = 0   # altura fixa = a do texto mais longo, para nada pular ao trocar o modo
    foreach ($m in @('Perguntar', 'Automatico', 'Desligado')) { Set-TextoRotulo $explica (Get-TextoModoAtualizacao $m) $Larg; $altExp = [math]::Max($altExp, $explica.Height) }
    $explica.Height = $altExp; $explica.Text = Get-TextoModoAtualizacao $cfg.Modo
    $si = & $segmentos 'Verificar a cada' @(@('0.0333', '2 min'), @('0.25', '15 min'), @('1', '1 hora'), @('6', '6 horas')) ([string]$cfg.IntervaloHoras) ($explica.Bottom + (D 16))

    $quando = if ($cfg.UltimaVerificacao) { try { ([datetime]$cfg.UltimaVerificacao).ToString('dd/MM/yyyy HH:mm') } catch { '—' } } else { 'nunca' }
    $pend = Get-AtualizacaoPendenteSegura
    $txtEstado = "Última verificação: $quando" + $(if ($cfg.UltimoResultado) { " · $($cfg.UltimoResultado)" } else { '' }) +
                 $(if ($pend) { "`r`nVersão $($pend.Versao) baixada e pronta: será instalada na próxima inicialização do Windows." } else { '' }) +
                 $(if ($cfg.VersaoPulada) { "`r`nVersão pulada: $($cfg.VersaoPulada)." } else { '' })
    $estado = New-Rotulo $txtEstado $P ($si.Fim + (D 18)) $Larg 9 'Regular' $Cor.Texto
    $f.Controls.Add($estado)
    $y = $estado.Bottom + (D 20)
    $terco = [int](($Larg - (D 20)) / 3)
    $bVerif = New-Botao 'Verificar agora' $P $y $terco
    $bInst = New-Botao 'Instalar agora' ($P + $terco + (D 10)) $y $terco
    $bInst.Enabled = [bool]$pend
    $bSalvar = New-Botao 'Salvar' ($P + 2 * ($terco + (D 10))) $y $terco -Primario
    $f.Controls.AddRange(@($bVerif, $bInst, $bSalvar))
    $f.Height = $bSalvar.Bottom + $P

    $script:DlgCfgAtu = @{ Form = $f; Canal = $cCanal; Modo = $sm.Grupo; Intervalo = $si.Grupo; Estado = $estado; Explica = $explica; Larg = $Larg
                           Verif = $bVerif; Timer = $null; Resultado = $null }
    $script:DlgCfgAtu.Explicar = { $k = $script:DlgCfgAtu; $k.Explica.Text = Get-TextoModoAtualizacao $k.Modo.Valor }
    $salvar = {
        $k = $script:DlgCfgAtu
        $canal = $k.Canal.Caixa.Text.Trim().Trim('"')
        Set-ConfigAtualizacao @{ Canal = $canal; Modo = $k.Modo.Valor; IntervaloHoras = $k.Intervalo.Valor }
        Write-Log "Atualização: configuração salva (modo=$($k.Modo.Valor), a cada $($k.Intervalo.Valor) h, canal=$(if ($canal) { $canal } else { 'nenhum' }))"
        [void](Send-SinalBandeja 'Atualizar')
    }
    $script:DlgCfgAtu.Salvar = $salvar
    $bPasta.add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Pasta do canal de atualização (onde ficam o ultima.json e o .zip)'
        if ($dlg.ShowDialog() -eq 'OK') { $script:DlgCfgAtu.Canal.Caixa.Text = $dlg.SelectedPath }
    })
    $bSalvar.add_Click({ & $script:DlgCfgAtu.Salvar; $script:DlgCfgAtu.Form.Close() })
    $bInst.add_Click({
        & $script:DlgCfgAtu.Salvar
        $script:DlgCfgAtu.Resultado = 'Instalar'; $script:DlgCfgAtu.Form.Close()
    })
    $timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 400
    $script:DlgCfgAtu.Timer = $timer
    $timer.add_Tick({
        $k = $script:DlgCfgAtu
        $r = Complete-VerificacaoAtualizacao
        if ($null -eq $r) { return }
        $this.Stop()
        $k.Verif.Enabled = $true; $k.Verif.Text = 'Verificar agora'
        if ($r.Estado -eq 'Nova') { $k.Resultado = $r; $k.Form.Close(); return }
        $k.Estado.ForeColor = $(if ($r.Estado -eq 'Erro') { $Cor.Erro } else { $Cor.Ok })
        Set-TextoRotulo $k.Estado $(if ($r.Estado -eq 'Erro') { "Não foi possível consultar o canal: $($r.Mensagem)" } else { $r.Mensagem }) $k.Larg
    })
    $bVerif.add_Click({
        $k = $script:DlgCfgAtu
        & $k.Salvar
        $e = Invoke-VerificacaoAtualizacao -Manual -Origem 'Painel'
        if ($e -and $e.Erro) { $k.Estado.ForeColor = $Cor.Alerta; Set-TextoRotulo $k.Estado $e.Erro $k.Larg; return }
        $k.Verif.Enabled = $false; $k.Verif.Text = 'Verificando…'
        $k.Estado.ForeColor = $Cor.Texto; Set-TextoRotulo $k.Estado 'Consultando o canal…' $k.Larg
        $k.Timer.Start()
    })
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    Set-Centro $f
    [void]$f.ShowDialog()
    $timer.Stop(); $timer.Dispose()
    $res = $script:DlgCfgAtu.Resultado
    $f.Dispose(); $script:DlgCfgAtu = $null
    # desdobramentos fora do diálogo (um modal por vez)
    if ($res -eq 'Instalar') { Invoke-InstalarAtualizacaoAgora 'Painel'; return }
    if ($res -and $res.Estado -eq 'Nova') {
        $escolha = Show-AtualizacaoDisponivel $res.Manifesto $res.Canal 'Painel'
        if ($escolha -eq 'Agora') { Invoke-InstalarAtualizacaoAgora 'Painel' }
        elseif ($escolha -eq 'Inicializacao' -and $script:Hub) { Set-MensagemHub "Versão $($res.Manifesto.Versao) baixada: será instalada na próxima inicialização do Windows." $Cor.Ok }
    }
}

function Start-VerificacaoFundoHub {
    $h = $script:Hub
    if (-not $h -or $script:BuscaAtu -or $h.FaixaBusca) { return }
    $cfg = Get-ConfigAtualizacao
    if (-not $cfg.Canal -or $cfg.Modo -eq 'Desligado') { return }
    [void](Invoke-VerificacaoAtualizacao -Manual -Origem 'PainelAuto')
    if ($script:BuscaAtu) { $h.TimerVerif.Start() }
}

function Set-FaixaAtualizacao($Manifesto) {
    $h = $script:Hub
    if (-not $h -or -not $h.FaixaAtu) { return }
    if ($Manifesto) {
        $v = [string]$Manifesto.Versao
        $resumo = ''
        try { $resumo = [string](@((Get-NotasManifesto $Manifesto)[$v])[0]) } catch { }
        $resumo = ($resumo -replace '^(Novo|Correção|Melhoria|Segurança|Robustez)( \([^)]*\))?:\s*', '')
        $h.FaixaManifesto = $Manifesto; $h.FaixaVersao = $v
        if (-not $h.FaixaBusca) { $h.FaixaTexto.Text = "Nova versão $v disponível" + $(if ($resumo) { "  ·  $resumo" } else { '' }) }
        $h.Dicas.SetToolTip($h.FaixaTexto, $resumo)
        $mudou = -not $h.FaixaVisivel
        $h.FaixaVisivel = $true
    } else {
        $mudou = [bool]$h.FaixaVisivel
        $h.FaixaVisivel = $false; $h.FaixaManifesto = $null; $h.FaixaVersao = $null
    }
    if ($mudou -and -not $h.Mini) { Invoke-LayoutHub }
}

function Start-AtualizacaoFaixa {
    <# "Atualizar agora" do rodapé: baixa (se preciso), confere o SHA-256 e instala; as notas aparecem ao reabrir. #>
    $h = $script:Hub
    $m = $h.FaixaManifesto
    if (-not $m -or $h.FaixaBusca) { return }
    $pend = Get-AtualizacaoPendenteSegura
    if ($pend -and $pend.Versao -eq [string]$m.Versao) { Invoke-InstalarAtualizacaoAgora 'Painel'; return }
    if (-not (Test-Path $DirAtualizacoes)) { New-Item -ItemType Directory $DirAtualizacoes -Force | Out-Null }
    $h.FaixaZip = Join-Path $DirAtualizacoes ([string]$m.Pacote)
    $h.FaixaBusca = Start-BuscaAtualizacao (Get-ConfigAtualizacao).Canal 'Pacote' ([string]$m.Pacote) $h.FaixaZip
    $h.FaixaBotao.Enabled = $false; $h.FaixaBotao.Text = 'Baixando…'
    $h.FaixaTexto.Text = "Baixando a versão $($m.Versao)…"
    $h.TimerFaixa.Start()
}

function Step-AtualizacaoFaixa {
    $h = $script:Hub
    $r = Receive-BuscaAtualizacao $h.FaixaBusca
    if ($null -eq $r) { $h.FaixaTexto.Text = "Baixando a versão $($h.FaixaManifesto.Versao)…  $([int]((Get-Date) - $h.FaixaBusca.Inicio).TotalSeconds) s"; return }
    $h.TimerFaixa.Stop(); $h.FaixaBusca = $null
    try {
        if (-not $r.Ok) { throw $r.Erro }
        $h.FaixaTexto.Text = 'Conferindo o pacote (SHA-256)…'; $h.FaixaTexto.Refresh()
        [void](Save-PacoteBaixado $h.FaixaZip $h.FaixaManifesto)
        $h.FaixaTexto.Text = "Instalando a versão $($h.FaixaManifesto.Versao)… o painel reabre sozinho com as novidades."
        $h.FaixaTexto.Refresh()
        Invoke-InstalarAtualizacaoAgora 'Painel'
    } catch {
        Write-Log ('Faixa de atualização: falha ao baixar/instalar: ' + $_.Exception.Message) 'ERRO'
        $h.FaixaTexto.Text = "Não foi possível atualizar agora: $($_.Exception.Message)"
        $h.FaixaBotao.Enabled = $true; $h.FaixaBotao.Text = 'Tentar de novo'
    }
}

function Update-BotaoAtualizar {
    <# Ponto no ícone de atualização: verde = versão baixada e pronta; azul = versão nova no canal. #>
    $h = $script:Hub
    if (-not $h -or -not $h.Atualizar) { return }
    try {
        $cfg = Get-ConfigAtualizacao
        $pend = Get-AtualizacaoPendenteSegura
        $nova = ($cfg.VersaoCanal -and (ConvertTo-Versao $cfg.VersaoCanal) -gt (ConvertTo-Versao $VersaoApp) -and $cfg.VersaoCanal -ne $cfg.VersaoPulada)
        $corB = if ($pend) { $Cor.Ok } elseif ($nova) { [SenhaAD.Kit]::NivelCor(1) } else { [System.Drawing.Color]::Empty }
        $dica = if ($pend) { "Versão $($pend.Versao) baixada e pronta: clique para ver as novidades e instalar" }
                elseif ($nova) { "Versão $($cfg.VersaoCanal) disponível: clique para ver as novidades" }
                else { 'Atualizações: procurar agora, instalar ou aplicar um pacote .zip' }
        if ($h.Atualizar.CorBadge -ne $corB) { $h.Atualizar.CorBadge = $corB; $h.Atualizar.Invalidate() }
        $mostrar = [bool]($pend -or $nova)   # o ícone só aparece quando há o que atualizar
        if ([bool]$h.AtualizarVisivel -ne $mostrar) { $h.AtualizarVisivel = $mostrar; if (-not $h.Mini) { Invoke-LayoutHub } }
        if ($h.DicaAtu -ne $dica) { $h.Dicas.SetToolTip($h.Atualizar, $dica); $h.DicaAtu = $dica }
    } catch { }
}

function Show-MenuAtualizar {
    <# Menu do ícone de atualização (cabeçalho do painel). #>
    $h = $script:Hub
    $cfg = Get-ConfigAtualizacao
    $pend = Get-AtualizacaoPendenteSegura
    $m = New-Object System.Windows.Forms.ContextMenuStrip
    $i = $m.Items.Add("Versão instalada: $VersaoApp"); $i.Enabled = $false
    $quando = if ($cfg.UltimaVerificacao) { try { ([datetime]$cfg.UltimaVerificacao).ToString('dd/MM HH:mm') } catch { '' } } else { '' }
    $estado = if (-not $cfg.Canal) { 'Atualização automática: canal não configurado' }
              elseif ($script:BuscaAtu) { 'Procurando atualizações…' }
              elseif ($quando) { "Verificado em $quando" + $(if ($cfg.UltimoResultado) { " · $($cfg.UltimoResultado)" } else { '' }) }
              else { 'Ainda não verificado' }
    $i = $m.Items.Add($estado); $i.Enabled = $false
    [void]$m.Items.Add('-')
    $tamIc = D 16
    if ($pend) {
        $it = $m.Items.Add("Instalar a versão $($pend.Versao) agora (ver novidades)…", [SenhaAD.Kit]::IconeCampo('atualizar', $tamIc, $Cor.Ok), {
            $p = Get-AtualizacaoPendenteSegura; if ($p) { Show-NotasPendente $p 'Painel' }; Update-BotaoAtualizar })
        $it.Font = New-Object System.Drawing.Font($it.Font, [System.Drawing.FontStyle]::Bold)
    }
    $it = $m.Items.Add('Procurar atualizações agora', [SenhaAD.Kit]::IconeCampo('monitor', $tamIc, $Cor.Texto), { Start-VerificacaoHub })
    $it.Enabled = ([bool]$cfg.Canal -and -not $script:BuscaAtu)
    [void]$m.Items.Add('Atualizar a partir de um arquivo .zip…', [SenhaAD.Kit]::IconeCampo('atualizar', $tamIc, $Cor.Texto), { Invoke-AtualizacaoHub })
    [void]$m.Items.Add('-')
    [void]$m.Items.Add('Configurar atualizações automáticas…', [SenhaAD.Kit]::IconeCampo('servidor', $tamIc, $Cor.Texto), { Show-ConfigAtualizacao; Update-BotaoAtualizar })
    # sem versão nova o ícone fica oculto: abre a partir da engrenagem
    Show-MenuTitulo $m $(if ($h.AtualizarVisivel) { $h.Atualizar } else { $h.Engrenagem })
}

function Start-VerificacaoHub {
    $e = Invoke-VerificacaoAtualizacao -Manual -Origem 'Painel'
    if ($e -and $e.Erro) { Set-MensagemHub ($e.Erro + ' Defina o canal em Configurar atualizações automáticas.') $Cor.Alerta; return }
    Set-MensagemHub 'Procurando atualizações…' $Cor.Texto
    $script:Hub.TimerVerif.Start()
}

function Get-TextoModoAtualizacao([string]$Modo) {
    switch ($Modo) {
        'Automatico' { 'Baixa sozinho em segundo plano e instala na próxima inicialização do Windows, antes de os monitores subirem. As notas aparecem num aviso da bandeja e ao abrir o painel.' }
        'Desligado'  { 'Não verifica sozinho. "Verificar agora" continua funcionando.' }
        default      { 'Mostra as notas da nova versão e você escolhe: atualizar agora, na próxima inicialização, lembrar amanhã ou pular a versão.' }
    }
}

function Set-SegmentoAtivo($Grupo, [string]$Valor) {
    $Grupo.Valor = $Valor
    foreach ($b in $Grupo.Botoes) {
        if ([string]$b.Tag.Valor -eq $Valor) { $b.Fill = [System.Drawing.Color]::FromArgb(240, 240, 240); $b.FillHover = [System.Drawing.Color]::White; $b.TextColor = [System.Drawing.Color]::FromArgb(26, 26, 26) }
        else { $b.Fill = [System.Drawing.Color]::FromArgb(58, 58, 58); $b.FillHover = [System.Drawing.Color]::FromArgb(78, 78, 78); $b.TextColor = $Cor.Texto }
        $b.Invalidate()
    }
}

function Invoke-InstalarAtualizacaoAgora([string]$Origem = 'Painel') {
    $reabrir = ($Origem -eq 'Painel')
    if (-not (Install-AtualizacaoPendente -Reabrir:$reabrir)) {
        [void](Show-Confirmacao 'Atualização' 'Não há atualização baixada e válida para instalar.' 2 'OK' -SemCancelar); return
    }
    if ($script:Hub -and $script:Hub.Form) { $script:Hub.Form.Close() }
}

function Test-NovidadesNaoVistas {
    # só consulta (não marca como vista): usada pela bandeja para avisar depois de uma atualização
    try {
        $vista = (Get-ItemProperty $ChaveReg -Name UltimaVersaoVista -ErrorAction SilentlyContinue).UltimaVersaoVista
        return ($vista -and $vista -ne $VersaoApp)
    } catch { return $false }
}

function Start-AtualizacaoBandeja {
    <# Liga a verificação periódica no ícone da bandeja. #>
    $script:ProximaVerifAtu = (Get-Date).AddMinutes(2)   # dá tempo do logon terminar
    $script:TimerAtu = New-Object System.Windows.Forms.Timer
    $script:TimerAtu.Interval = 15000
    $script:TimerAtu.add_Tick({ Step-AtualizacaoBandeja })
    $script:TimerAtu.Start()
    $script:Tray.add_BalloonTipClicked({ if ($script:AcaoBalao) { $acao = $script:AcaoBalao; $script:AcaoBalao = $null; & $acao } })
    if (Test-NovidadesNaoVistas) {
        $script:AcaoBalao = { $desde = Test-NovidadesPendentes; if ($desde) { Show-Novidades $desde } }
        $script:Tray.ShowBalloonTip(10000, "Senha AD atualizado para $VersaoApp", 'Clique aqui para ver o que mudou.', 'Info')
    }
}

function Step-AtualizacaoBandeja {
    try {
        if ($script:DownAtu) {
            $d = Complete-DownloadSilencioso
            if ($d) {
                if ($d.Ok) {
                    $v = $d.Versao
                    $script:AcaoBalao = { $p = Get-AtualizacaoPendenteSegura; if ($p) { Show-NotasPendente $p } }
                    $script:Tray.ShowBalloonTip(10000, "Senha AD $v pronto para instalar", 'Será instalado na próxima inicialização do Windows. Clique para ver as novidades.', 'Info')
                }
            }
            return
        }
        if ($script:BuscaAtu) {
            $r = Complete-VerificacaoAtualizacao
            if (-not $r -or $r.Estado -ne 'Nova') { return }
            # versão nova: guarda para o menu/clique e avisa com uma notificação do Windows
            $script:UltimaNova = @{ Manifesto = $r.Manifesto; Canal = $r.Canal }
            $cfg = Get-ConfigAtualizacao
            if ($cfg.Modo -eq 'Automatico') { Start-DownloadSilencioso $r.Manifesto $r.Canal }
            Send-AvisoNovaVersao $r.Manifesto ($cfg.Modo -eq 'Automatico')
            return
        }
        $cfg = Get-ConfigAtualizacao
        if ($cfg.Modo -eq 'Desligado' -or -not $cfg.Canal) { return }
        if ((Get-Date) -lt $script:ProximaVerifAtu) { return }
        $ult = [datetime]::MinValue
        if ($cfg.UltimaVerificacao) { try { $ult = [datetime]$cfg.UltimaVerificacao } catch { } }
        if (((Get-Date) - $ult).TotalHours -lt $cfg.IntervaloHoras) { return }
        [void](Invoke-VerificacaoAtualizacao -Origem 'Bandeja')
    } catch { Write-Log ('Atualização (bandeja): ' + (Format-ErroLog $_)) 'AVISO'; $script:BuscaAtu = $null; $script:DownAtu = $null }
}

function Send-AvisoNovaVersao($Manifesto, [bool]$Baixando = $false) {
    <#
      Notificação do Windows (balão/toast da bandeja) quando o canal anuncia uma versão nova.
      Avisa uma vez por versão e lembra de novo a cada 24 h enquanto ela não for instalada
      (versão pulada ou "lembrar amanhã" não chegam aqui). Clique = notas + escolha de quando atualizar.
    #>
    $v = [string]$Manifesto.Versao
    $cfg = Get-ConfigAtualizacao
    $ultima = [datetime]::MinValue
    if ($cfg.NotificadaEm) { try { $ultima = [datetime]$cfg.NotificadaEm } catch { } }
    if ($cfg.NotificadaVersao -eq $v -and ((Get-Date) - $ultima).TotalHours -lt 24) { return }
    $resumo = ''
    try { $resumo = [string](@((Get-NotasManifesto $Manifesto)[$v])[0]) } catch { }
    if ($resumo.Length -gt 110) { $resumo = $resumo.Substring(0, 107) + '...' }
    $pend = Get-AtualizacaoPendenteSegura
    $texto = if ($pend -and $pend.Versao -eq $v) { 'Já baixada: será instalada na próxima inicialização. Clique para ver as novidades ou instalar agora.' }
             elseif ($Baixando) { 'Baixando em segundo plano; será instalada na próxima inicialização. Clique para ver as novidades.' }
             else { $(if ($resumo) { "$resumo`n" } else { '' }) + 'Clique para ver as novidades e escolher quando atualizar.' }
    if ($texto.Length -gt 250) { $texto = $texto.Substring(0, 247) + '...' }
    $script:AcaoBalao = { Show-AtualizacaoDaBandeja }
    $script:Tray.ShowBalloonTip(15000, "Senha AD $v disponível", $texto, 'Info')
    Set-ConfigAtualizacao @{ NotificadaVersao = $v; NotificadaEm = (Get-Date).ToString('o') }
    Write-Log "Atualização: notificação de nova versão $v exibida"
    Add-NotificacaoVersao $Manifesto
}

function Show-AtualizacaoDaBandeja {
    # clique na notificação ou no item do menu da bandeja
    $p = Get-AtualizacaoPendenteSegura
    if ($p) { Show-NotasPendente $p; return }
    if ($script:DownAtu) { $script:Tray.ShowBalloonTip(5000, 'Senha AD', 'A versão nova ainda está sendo baixada. Você será avisado quando estiver pronta.', 'Info'); return }
    $n = $script:UltimaNova
    if (-not $n) { $script:ProximaVerifAtu = Get-Date; Set-ConfigAtualizacao @{ NotificadaEm = '' }; [void](Invoke-VerificacaoAtualizacao -Manual -Origem 'Bandeja'); return }
    if ($script:DialogoAberto) { return }
    $script:DialogoAberto = $true; if ($script:TimerAtu) { $script:TimerAtu.Stop() }
    try { $escolha = Show-AtualizacaoDisponivel $n.Manifesto $n.Canal 'Bandeja' } finally { $script:DialogoAberto = $false; if ($script:TimerAtu) { $script:TimerAtu.Start() } }
    if ($escolha -eq 'Agora') { [void](Install-AtualizacaoPendente) }
    elseif ($escolha -eq 'Inicializacao') { $script:Tray.ShowBalloonTip(6000, 'Senha AD', "A versão $($n.Manifesto.Versao) será instalada na próxima inicialização do Windows.", 'Info') }
    elseif ($escolha -in @('Pular', 'Adiar')) { $script:UltimaNova = $null }
}

function Show-NotasPendente($Pendente, [string]$Origem = 'Bandeja') {
    # notas guardadas junto do pacote baixado (sem precisar do canal)
    $arq = Join-Path $Pendente.Pasta 'notas-canal.json'
    $notas = [ordered]@{}
    try { $j = Get-Content -LiteralPath $arq -Raw -Encoding UTF8 | ConvertFrom-Json; foreach ($p in $j.PSObject.Properties) { $notas[$p.Name] = @($p.Value) } } catch { }
    if (-not $notas.Count) { $notas[$Pendente.Versao] = @('Sem notas disponíveis.') }
    $m = [pscustomobject]@{ Versao = $Pendente.Versao; Notas = [pscustomobject]$notas; Pacote = ''; Sha256 = '' }
    $script:DialogoAberto = $true; if ($script:TimerAtu) { $script:TimerAtu.Stop() }
    try { $escolha = Show-AtualizacaoDisponivel $m '' $Origem } finally { $script:DialogoAberto = $false; if ($script:TimerAtu) { $script:TimerAtu.Start() } }
    if ($escolha -eq 'Agora') { if ($Origem -eq 'Painel') { Invoke-InstalarAtualizacaoAgora 'Painel' } else { [void](Install-AtualizacaoPendente) } }
}
#endregion

function Show-Novidades([string]$Desde = '') {
    <# Notas de versão no visual escuro. Com -Desde, mostra só o que veio depois dessa versão. #>
    $versoes = @($NotasVersao.Keys)
    if ($Desde) {
        $novas = @($versoes | Where-Object { try { [version]$_ -gt [version]$Desde } catch { $true } })
        if ($novas.Count) { $versoes = $novas }
    }
    $a = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    $W = [math]::Min((D 600), $a.Width - (D 40)); $P = D 22; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Text = 'Novidades do Senha AD'
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.AlturaTitulo = D 56
    $f.Controls.Add((New-Icone 1 $P ($P - (D 2))))
    $titTxt = if ($Desde) { "Senha AD atualizado para $VersaoApp" } else { 'Notas de versão' }
    $tit = New-Rotulo $titTxt ($P + (D 38)) ($P + (D 1)) ($Larg - (D 38)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $y0 = [math]::Max($tit.Bottom, $P + (D 28)) + (D 12)

    $rt = New-Object System.Windows.Forms.RichTextBox
    $rt.ReadOnly = $true; $rt.BorderStyle = 'None'; $rt.DetectUrls = $false; $rt.TabStop = $false
    $rt.BackColor = $Cor.Cartao; $rt.ForeColor = $Cor.Texto
    $rt.ScrollBars = 'Vertical'; $rt.WordWrap = $true
    $rt.Size = New-Object System.Drawing.Size(($Larg - (D 18)), (D 100))
    [void]$rt.Handle   # cria a janela do controle já na largura final, para medir a altura do texto
    $fTit = New-Object System.Drawing.Font('Segoe UI', 10.5, [System.Drawing.FontStyle]::Bold)
    $fTxt = New-Object System.Drawing.Font('Segoe UI', 9.5)
    foreach ($v in $versoes) {
        $rt.SelectionFont = $fTit; $rt.SelectionColor = $(if ($v -eq $VersaoApp) { $Cor.Ok } else { $Cor.Titulo })
        $rt.AppendText($(if ($v -eq $VersaoApp) { "Versão $v (atual)`n" } else { "Versão $v`n" }))
        $rt.SelectionFont = $fTxt; $rt.SelectionColor = $Cor.Texto
        $rt.SelectionIndent = D 4; $rt.SelectionHangingIndent = D 14
        foreach ($n in $NotasVersao[$v]) { $rt.AppendText([string][char]0x2022 + '  ' + $n + "`n") }
        $rt.SelectionIndent = 0; $rt.SelectionHangingIndent = 0
        $rt.AppendText("`n")
    }
    $rt.Select(0, 0)
    # altura: cabe o texto, até 70% da tela (o resto rola)
    $altTexto = [math]::Min([int]($a.Height * 0.70) - $y0 - (D 80), [math]::Max((D 120), $rt.GetPositionFromCharIndex([math]::Max(0, $rt.TextLength - 1)).Y + (D 40)))
    $painel = New-Object SenhaAD.RoundPanel
    $painel.Fill = $Cor.Cartao; $painel.BackColor = $f.BackColor; $painel.Radius = D 10
    $painel.Location = New-Object System.Drawing.Point($P, $y0)
    $painel.Size = New-Object System.Drawing.Size($Larg, [int]$altTexto)
    $painel.Padding = New-Object System.Windows.Forms.Padding((D 12), (D 10), (D 6), (D 10))
    $rt.Dock = 'Fill'
    $painel.Controls.Add($rt)
    $f.Controls.Add($painel)
    $y = $painel.Bottom + (D 14)
    $bTodas = $null
    if ($Desde -and $versoes.Count -lt $NotasVersao.Count) {
        $meia = [int](($Larg - (D 8)) / 2)
        $bTodas = New-Botao 'Ver todas as versões' $P $y $meia
        $bTodas.add_Click({ $this.FindForm().Tag = 'todas'; $this.FindForm().Close() })
        $f.Controls.Add($bTodas)
        $bOk = New-Botao 'Entendi' ($P + $meia + (D 8)) $y $meia -Primario
    } else { $bOk = New-Botao 'Fechar' $P $y $Larg -Primario }
    $bOk.add_Click({ $this.FindForm().Close() })
    $f.Controls.Add($bOk)
    $f.AcceptButton = $bOk
    $f.Height = $bOk.Bottom + $P
    Set-Centro $f
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    [void]$f.ShowDialog()
    $mais = ($f.Tag -eq 'todas')
    $f.Dispose(); $fTit.Dispose(); $fTxt.Dispose()
    if ($mais) { Show-Novidades }
}

function Test-NovidadesPendentes {
    # true uma única vez depois de cada atualização (guarda a última versão cujas notas foram vistas)
    $k = $ChaveReg
    try {
        if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null }
        $vista = (Get-ItemProperty $k -Name UltimaVersaoVista -ErrorAction SilentlyContinue).UltimaVersaoVista
        if ($vista -eq $VersaoApp) { return $null }
        Set-ItemProperty $k -Name UltimaVersaoVista -Value $VersaoApp
        if ($vista) { Add-Notificacao 'atualizacao' "Senha AD atualizado para $VersaoApp" 'Clique para ver as novidades desta versão.' 0 'novidades' }
        if (-not $vista) { return '3.8.0' }   # quem vem de versões sem este registro vê a partir da 3.9
        return [string]$vista
    } catch { return $null }
}

function Show-MenuTitulo($Menu, $Botao) {
    # menus da barra de título abrem alinhados pela direita, logo abaixo do ícone
    $Menu.Show($Botao, (New-Object System.Drawing.Point($Botao.Width, ($Botao.Height + (D 2)))), [System.Windows.Forms.ToolStripDropDownDirection]::BelowLeft)
}

function Limpar-PainelConteudo($Painel) {
    foreach ($c in @($Painel.Controls)) { $c.Dispose() }
    $Painel.Controls.Clear()
}

function Select-CategoriaConfig($Linha) {
    # realça a categoria clicada na barra lateral e troca o conteúdo pelo da sua categoria.
    if ($script:ConfigAoSair) { try { & $script:ConfigAoSair } catch { }; $script:ConfigAoSair = $null }
    foreach ($o in $script:ConfigLinhas.Values) {
        $o.Tag.Selecionado = $false; $o.BackColor = $Cor.Cartao
        $o.Tag.TextoLbl.Font = New-Object System.Drawing.Font($o.Tag.TextoLbl.Font, [System.Drawing.FontStyle]::Regular)
    }
    $Linha.Tag.Selecionado = $true; $Linha.BackColor = $Cor.CampoSelecionado
    $Linha.Tag.TextoLbl.Font = New-Object System.Drawing.Font($Linha.Tag.TextoLbl.Font, [System.Drawing.FontStyle]::Bold)
    Limpar-PainelConteudo $script:ConfigPainelConteudo
    & $Linha.Tag.Builder $script:ConfigPainelConteudo
}

function Get-LargConfig($Painel) {
    # 3.19.0: margem fixa (16 de cada lado + 16 reservados pra barra de rolagem) em vez de $Painel.Width - 32 —
    # era isso que cortava o conteúdo quando a lista ficava alta e a barra de rolagem aparecia (margens "bugadas").
    return $Painel.Width - (D 48)
}

function Invoke-PainelConfigNotificacoes($Painel) {
    # 3.19.0: conteúdo de verdade embutido aqui (antes era só um resumo + botão "Abrir" que chamava Show-Configuracoes).
    $pref = Get-Preferencias
    $larg = Get-LargConfig $Painel
    $ctrls = [System.Collections.Generic.List[object]]::new()
    $t = New-Rotulo 'Notificações' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $d = New-Rotulo 'Defina quando e como os avisos de vencimento aparecem. Vale para todas as contas monitoradas.' (D 16) ($t.Bottom + (D 8)) $larg 9.5 'Regular' $Cor.Texto
    $ctrls.Add($t); $ctrls.Add($d)
    $y = $d.Bottom + (D 14)
    $passos = [ordered]@{}
    $linhas = @(
        @{ Secao = 'Avisos' }
        @{ Chave = 'ValidadeDias';      Texto = 'Validade da senha (dias)';              Min = 1; Max = 365 }
        @{ Chave = 'IntervaloDias';     Texto = 'Avisar de quantos em quantos dias';     Min = 1; Max = 90 }
        @{ Chave = 'DiarioUltimosDias'; Texto = 'Aviso diário nos últimos (dias)';       Min = 0; Max = 30 }
        @{ Chave = 'AdiarHoras';        Texto = '"Lembrar mais tarde" adia por (horas)'; Min = 1; Max = 72 }
        @{ Secao = 'Ícones de atenção' }
        @{ Chave = 'AtencaoDias';       Texto = 'Âmbar a partir de (dias restantes)';    Min = 0; Max = 90; Nivel = 2 }
        @{ Chave = 'UrgenteDias';       Texto = 'Vermelho a partir de (dias restantes)'; Min = 0; Max = 30; Nivel = 3 }
        @{ Secao = 'Funcionamento' }
        @{ Chave = 'ConsultaMinutos';   Texto = 'Consultar o AD a cada (minutos)';       Min = 5; Max = 720 }
    )
    foreach ($ln in $linhas) {
        if ($ln.Secao) {
            $y += D 14
            $s = New-Rotulo $ln.Secao.ToUpper() (D 16) $y $larg 8.25 'Bold' $Cor.Suave
            $ctrls.Add($s); $y = $s.Bottom + (D 4)
            continue
        }
        $xTexto = D 16
        if ($ln.Nivel) { $ctrls.Add((New-Icone $ln.Nivel (D 16) ($y + (D 7)) 18)); $xTexto = D 42 }
        $rot = New-Rotulo $ln.Texto $xTexto ($y + (D 6)) ($larg - (D 126) - ($xTexto - (D 16))) 9.75 'Regular' $Cor.Texto
        $ctrls.Add($rot)
        $pas = New-Passo $ln.Min $ln.Max ([int]$pref[$ln.Chave]) ((D 16) + $larg - (D 116)) $y
        $ctrls.Add($pas)
        $passos[$ln.Chave] = $pas
        $y += D 40
    }
    $som = New-Object SenhaAD.Toggle
    $som.Text = 'Tocar som nos avisos'; $som.Checked = [bool]$pref.Som
    $som.Location = New-Object System.Drawing.Point((D 16), $y); $som.Size = New-Object System.Drawing.Size($larg, (D 28))
    $ctrls.Add($som); $y += D 34
    $vencAD = New-Object SenhaAD.Toggle
    $vencAD.Text = 'Usar o vencimento informado pelo AD (quando disponível)'; $vencAD.Checked = [bool]$pref.UsarVencimentoAD
    $vencAD.Location = New-Object System.Drawing.Point((D 16), $y); $vencAD.Size = New-Object System.Drawing.Size($larg, (D 28))
    $ctrls.Add($vencAD); $y += D 34
    $inicio = New-Object SenhaAD.Toggle
    $inicio.Text = 'Iniciar com o Windows'; $inicio.Checked = Test-Path (Get-CaminhoAtalhoInicio)
    $inicio.Location = New-Object System.Drawing.Point((D 16), $y); $inicio.Size = New-Object System.Drawing.Size($larg, (D 28))
    $ctrls.Add($inicio); $y += D 40

    $previaPn = New-Object SenhaAD.RoundPanel
    $previaPn.Radius = D 10; $previaPn.Fill = $Cor.Campo; $previaPn.BackColor = $Cor.Campo
    $previaPn.Location = New-Object System.Drawing.Point((D 16), $y)
    $previaPn.Width = $larg
    $previa = New-Rotulo ' ' (D 12) (D 10) ($larg - (D 24)) 9 'Regular' $Cor.Texto
    $previa.BackColor = $Cor.Campo
    $previaPn.Controls.Add($previa)
    $ctrls.Add($previaPn)

    $terco = [int](($larg - (D 16)) / 3)
    $bTestar = New-Botao 'Testar aviso' (D 16) 0 $terco
    $bPadrao = New-Botao 'Restaurar padrão' ((D 16) + $terco + (D 8)) 0 $terco
    $bSalvar = New-Botao 'Salvar' ((D 16) + 2 * ($terco + (D 8))) 0 $terco -Primario
    $ctrls.Add($bTestar); $ctrls.Add($bPadrao); $ctrls.Add($bSalvar)

    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange($ctrls.ToArray())

    $script:Cfg = @{ Passos = $passos; Som = $som; VencAD = $vencAD; SomInterface = @{ Checked = [bool]$pref.SomInterface }
                     Previa = $previa; PreviaPn = $previaPn; Larg = $larg - (D 24); Botoes = @($bTestar, $bPadrao, $bSalvar) }
    $script:Cfg.Posicionar = {
        # sem GetNewClosure: Update-PreviaConfig chama isto bem depois de a função que criou os botões já ter
        # retornado, então tudo aqui vem de $script:Cfg (escopo dinâmico), nunca de uma variável local daquela função.
        $cf = $script:Cfg
        $cf.PreviaPn.Height = $cf.Previa.Bottom + (D 14)
        $yb = $cf.PreviaPn.Bottom + (D 24)
        foreach ($b in $cf.Botoes) { $b.Top = $yb }
    }
    $som.add_CheckedChanged({ Update-PreviaConfig })
    $vencAD.add_CheckedChanged({ Update-PreviaConfig })
    Update-PreviaConfig

    $bPadrao.add_Click({
        foreach ($k in $script:Cfg.Passos.Keys) { Set-Passo $script:Cfg.Passos[$k] ([int]$PrefPadrao[$k]) }
        $script:Cfg.Som.Checked = [bool]$PrefPadrao.Som
        $script:Cfg.VencAD.Checked = [bool]$PrefPadrao.UsarVencimentoAD
        Update-PreviaConfig
    })
    $bTestar.add_Click({
        $p = Get-PrefDaTela
        $antes = $script:Pref; $script:Pref = $p
        $antesNome = $script:NomeConta
        if (-not $script:NomeConta) { $script:NomeConta = 'conta.exemplo (dominio.local)' }
        $marcos = @(Get-Marcos $p)
        $d = if ($marcos.Count) { $marcos[0] } else { [math]::Max(1, $p.DiarioUltimosDias) }
        $agora = Get-Date
        $info = [pscustomobject]@{
            UltimaTroca = $agora.AddDays(-($p.ValidadeDias - $d)); Chave = ''; Expira = $agora.AddDays($d).AddHours(1)
            DiasRestantes = $d; Expirada = $false; TrocaObrigatoria = $false; NuncaExpira = $false
            Nivel = Get-Nivel $d $false $p; Pct = 0; DN = ''; Servidor = 'teste'; ConsultadoEm = $agora
        }
        $c = Get-ConteudoAviso $info
        $c.Titulo = "$($c.Titulo) (teste)"; $c.Acao = 'Fechar'; $c.AcaoSec = 'Fechar'
        $fm = $this.FindForm(); $fm.TopMost = $false
        Show-Aviso $c
        $fm.TopMost = $true; $fm.Activate()
        $script:Pref = $antes; $script:NomeConta = $antesNome
    })
    $bSalvar.add_Click({
        $p = Get-PrefDaTela
        $p.SomInterface = [int](Get-Preferencias).SomInterface   # a categoria "Sons" cuida desse campo; preserva o valor atual
        if ($p.UrgenteDias -gt $p.AtencaoDias) { $p.UrgenteDias = $p.AtencaoDias }
        if ($p.IntervaloDias -ge $p.ValidadeDias) { $p.IntervaloDias = [math]::Max(1, $p.ValidadeDias - 1) }
        Save-Preferencias $p
        try { Set-InicioAutomatico $inicio.Checked } catch { }
        $script:Pref = Get-Preferencias
        foreach ($cc in Get-Contas) { [void](Send-Sinal $cc.Id 'Config') }
        Set-MensagemHub 'Notificações salvas.' $Cor.Ok
    }.GetNewClosure())
    & $script:Cfg.Posicionar
    $script:ConfigAoSair = { $script:Cfg = $null }
}

function Invoke-PainelConfigSons($Painel) {
    # 3.18.0: categoria própria para os sons da interface — antes só existia escondido dentro de Notificações.
    $larg = Get-LargConfig $Painel
    $t = New-Rotulo 'Sons' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $d = New-Rotulo 'Sons curtos e discretos ao usar os ícones de ação da tabela (play, pausar, renovar, excluir, copiar, revelar).' (D 16) ($t.Bottom + (D 8)) $larg 9.5 'Regular' $Cor.Texto
    $tg = New-Object SenhaAD.Toggle
    $tg.Text = 'Sons minimalistas ao usar os ícones'
    $tg.Checked = [bool](Get-Preferencias).SomInterface
    $tg.Location = New-Object System.Drawing.Point((D 16), ($d.Bottom + (D 16))); $tg.Size = New-Object System.Drawing.Size($larg, (D 28))
    $tg.add_CheckedChanged({
        $p = Get-Preferencias; $p.SomInterface = [int]$this.Checked; Save-Preferencias $p; $script:Pref = Get-Preferencias
        if ($this.Checked) { Invoke-SomInterface }
    })
    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange(@($t, $d, $tg))
}

function Invoke-PainelConfigEtiquetas($Painel) {
    # 3.20.0: além de trocar a cor das etiquetas já existentes, dá para cadastrar uma etiqueta nova aqui mesmo
    # (nome + cor da paleta ou personalizada), sem precisar aplicá-la a uma conta primeiro.
    $larg = Get-LargConfig $Painel
    $ctrls = [System.Collections.Generic.List[object]]::new()
    $t = New-Rotulo 'Etiquetas' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $d = New-Rotulo 'Crie etiquetas novas ou escolha outra cor para as já existentes. Vale para todas as contas com a mesma etiqueta.' (D 16) ($t.Bottom + (D 8)) $larg 9.5 'Regular' $Cor.Texto
    $ctrls.Add($t); $ctrls.Add($d)
    $y = $d.Bottom + (D 16)

    # --- cartão "nova etiqueta": nome + cor (paleta ou personalizada) ---
    $cartao = New-Object SenhaAD.RoundPanel
    $cartao.Radius = D 10; $cartao.Fill = $Cor.Campo; $cartao.BackColor = $Cor.Campo
    $cartao.Location = New-Object System.Drawing.Point((D 16), $y)
    $cartao.Width = $larg

    $rotNova = New-Rotulo 'NOVA ETIQUETA' (D 14) (D 14) ($larg - (D 28)) 8 'Bold' $Cor.Suave
    $cartao.Controls.Add($rotNova)
    $campoNome = New-Campo 'Nome' (D 14) ($rotNova.Bottom + (D 4)) ($larg - (D 28)) $cartao
    $yc = $campoNome.Fim + (D 14)

    $rotCor = New-Rotulo 'COR' (D 14) $yc ($larg - (D 28)) 8 'Bold' $Cor.Suave
    $cartao.Controls.Add($rotCor)
    $yc = $rotCor.Bottom + (D 6)

    $tamSlot = D 30; $tamBola = D 22; $gapSlot = D 6
    $slots = [System.Collections.Generic.List[object]]::new()
    $novo = @{ Cor = $PaletaEtiquetas[0] }
    $xs = D 14
    foreach ($corPal in $PaletaEtiquetas) {
        $slot = New-Object SenhaAD.RoundPanel
        $slot.Radius = [int]($tamSlot / 2); $slot.Fill = $Cor.Campo; $slot.BackColor = $Cor.Campo
        $slot.Size = New-Object System.Drawing.Size($tamSlot, $tamSlot)
        $slot.Location = New-Object System.Drawing.Point($xs, $yc)
        $slot.Cursor = [System.Windows.Forms.Cursors]::Hand
        $slot.Tag = $corPal
        $bola = New-Object System.Windows.Forms.PictureBox
        $bola.Size = New-Object System.Drawing.Size($tamBola, $tamBola)
        $bola.Location = New-Object System.Drawing.Point(([int](($tamSlot - $tamBola) / 2)), [int](($tamSlot - $tamBola) / 2))
        $bola.Image = New-ImagemCor $corPal $tamBola
        $bola.BackColor = [System.Drawing.Color]::Transparent
        $bola.Cursor = [System.Windows.Forms.Cursors]::Hand
        $slot.Controls.Add($bola)
        $cartao.Controls.Add($slot)
        $slots.Add($slot)
        $xs += $tamSlot + $gapSlot
    }
    # slot "cor personalizada": abre o seletor de cor do Windows
    $slotPers = New-Object SenhaAD.RoundPanel
    $slotPers.Radius = [int]($tamSlot / 2); $slotPers.Fill = $Cor.Campo; $slotPers.BackColor = $Cor.Campo
    $slotPers.Size = New-Object System.Drawing.Size($tamSlot, $tamSlot)
    $slotPers.Location = New-Object System.Drawing.Point($xs, $yc)
    $slotPers.Cursor = [System.Windows.Forms.Cursors]::Hand
    $icPers = New-Object System.Windows.Forms.PictureBox
    $icPers.Size = New-Object System.Drawing.Size($tamBola, $tamBola)
    $icPers.Location = New-Object System.Drawing.Point(([int](($tamSlot - $tamBola) / 2)), [int](($tamSlot - $tamBola) / 2))
    try { $icPers.Image = [SenhaAD.Kit]::IconeCampo('mais', $tamBola, $Cor.Suave) } catch { }
    $icPers.BackColor = [System.Drawing.Color]::Transparent
    $icPers.Cursor = [System.Windows.Forms.Cursors]::Hand
    $slotPers.Controls.Add($icPers)
    $cartao.Controls.Add($slotPers)

    $marcar = {
        param($CorSel, $SlotSel)
        $novo.Cor = $CorSel
        foreach ($s in $slots) { $s.Fill = $Cor.Campo; $s.Invalidate() }
        $slotPers.Fill = $Cor.Campo; $slotPers.Invalidate()
        $SlotSel.Fill = $Cor.Foco; $SlotSel.Invalidate()
    }.GetNewClosure()
    foreach ($slot in $slots) {
        $alvo = $slot
        $acao = { & $marcar $alvo.Tag $alvo }.GetNewClosure()
        $slot.add_Click($acao); $slot.Controls[0].add_Click($acao)
    }
    $acaoPers = {
        $cd = New-Object System.Windows.Forms.ColorDialog
        $cd.Color = $novo.Cor; $cd.FullOpen = $true
        if ($cd.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $icPers.Image = New-ImagemCor $cd.Color $tamBola
        & $marcar $cd.Color $slotPers
    }.GetNewClosure()
    $slotPers.add_Click($acaoPers); $icPers.add_Click($acaoPers)
    & $marcar $novo.Cor $slots[0]

    $yc2 = $yc + $tamSlot + (D 16)
    $bCriar = New-Botao 'Criar etiqueta' (D 14) $yc2 ($larg - (D 28)) -Primario
    $bCriar.add_Click({
        $nome = $campoNome.Caixa.Text.Trim()
        if (-not $nome) { Set-MensagemHub 'Digite um nome para a etiqueta.' $Cor.Alerta; return }
        Set-CorEtiqueta $nome $novo.Cor
        $campoNome.Caixa.Text = ''
        Set-MensagemHub "Etiqueta ""$nome"" cadastrada." $Cor.Ok
        Invoke-PainelConfigEtiquetas $Painel
    }.GetNewClosure())
    $cartao.Controls.Add($bCriar)
    $cartao.Height = $bCriar.Bottom + (D 14)
    $ctrls.Add($cartao)
    $y = $cartao.Bottom + (D 18)

    # --- lista das etiquetas já existentes ---
    $rotExist = New-Rotulo 'ETIQUETAS CADASTRADAS' (D 16) $y $larg 8 'Bold' $Cor.Suave
    $ctrls.Add($rotExist); $y = $rotExist.Bottom + (D 8)
    $lista = Get-Etiquetas
    if (-not $lista.Count) {
        $vazio = New-Rotulo 'Nenhuma etiqueta ainda — cadastre a primeira acima.' (D 16) $y $larg 9.5 'Regular' $Cor.Suave
        $ctrls.Add($vazio)
    } else {
        foreach ($e in $lista) {
            $sw = New-Object System.Windows.Forms.PictureBox
            $sw.Size = New-Object System.Drawing.Size((D 20), (D 20)); $sw.Location = New-Object System.Drawing.Point((D 16), $y)
            $sw.Image = New-ImagemCor (Get-CorEtiqueta $e) 20; $sw.Cursor = [System.Windows.Forms.Cursors]::Hand
            $sw.BackColor = [System.Drawing.Color]::Transparent
            $sw.Tag = $e
            $sw.add_Click({ Show-EscolherCorEtiqueta $this.Tag; Invoke-PainelConfigEtiquetas $Painel }.GetNewClosure())
            $qtd = Get-ContagemEtiqueta $e
            $largRemover = if ($qtd -eq 0) { D 70 } else { 0 }
            $txtNome = "$e" + $(if ($qtd) { "   ·   $qtd conta$(if ($qtd -ne 1) { 's' })" })
            $nomeRot = New-Rotulo $txtNome ($sw.Right + (D 10)) ($y - (D 1)) ($larg - $sw.Width - (D 10) - $largRemover - (D 8)) 9.75 'Regular' $Cor.Texto
            $ctrls.Add($sw); $ctrls.Add($nomeRot)
            if ($qtd -eq 0) {
                $bRem = New-Rotulo 'Remover' ((D 16) + $larg - $largRemover) ($y - (D 1)) $largRemover 9 'Regular' ([System.Drawing.Color]::FromArgb(196, 43, 28))
                $bRem.Cursor = [System.Windows.Forms.Cursors]::Hand
                $bRem.Tag = $e
                $bRem.add_Click({ [void](Remove-EtiquetaCatalogo $this.Tag); Invoke-PainelConfigEtiquetas $Painel }.GetNewClosure())
                $ctrls.Add($bRem)
            }
            $y += D 30
        }
    }

    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange($ctrls.ToArray())
}

function Invoke-PainelConfigAtualizacoes($Painel) {
    # 3.19.0: antes era só um resumo + botão "Abrir" que chamava Show-ConfigAtualizacao numa janela à parte.
    $cfg = Get-ConfigAtualizacao
    $larg = Get-LargConfig $Painel
    $ctrls = [System.Collections.Generic.List[object]]::new()
    $t = New-Rotulo 'Atualizações automáticas' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $d = New-Rotulo "Versão instalada: $VersaoApp. Novas versões vêm do canal abaixo, sempre com as notas do que mudou." (D 16) ($t.Bottom + (D 8)) $larg 9.5 'Regular' $Cor.Texto
    $ctrls.Add($t); $ctrls.Add($d)
    $y = $d.Bottom + (D 16)

    $cCanal = New-CampoIcone 'Canal de atualização' 'servidor' $Painel -Dica 'pasta (\\servidor\SenhaAD, OneDrive) ou https://…' `
                  -Ajuda 'Pasta ou endereço onde o Gerar-Pacote.ps1 publica o ultima.json e o .zip. Vazio = sem atualização automática.' -Valor $cfg.Canal
    $bPasta = New-Botao 'Pasta…' 0 0 (D 84)
    $ctrls.Add($bPasta)
    $y = Set-PosCampo $cCanal (D 16) $y ($larg - (D 94))
    $bPasta.Location = New-Object System.Drawing.Point(((D 16) + $larg - (D 84)), $cCanal.Painel.Top)
    $bPasta.Height = $cCanal.Painel.Height
    $y += D 18

    $segmentos = {
        param($Titulo, $Opcoes, $Atual, $Y)
        $l = New-Rotulo $Titulo (D 16) $Y $larg 9 'Bold' $Cor.Texto
        $ctrls.Add($l)
        $yy = $l.Bottom + (D 6)
        $n = $Opcoes.Count; $gap = D 8; $w = [int](($larg - ($n - 1) * $gap) / $n)
        $botoes = @()
        for ($i = 0; $i -lt $n; $i++) {
            $b = New-Botao $Opcoes[$i][1] ((D 16) + $i * ($w + $gap)) $yy $w
            $ctrls.Add($b); $botoes += $b
        }
        $grupo = @{ Botoes = $botoes; Valor = $Atual }
        for ($i = 0; $i -lt $n; $i++) {
            $botoes[$i].Tag = @{ Valor = [string]$Opcoes[$i][0]; Grupo = $grupo }
            $botoes[$i].add_Click({ Set-SegmentoAtivo $this.Tag.Grupo $this.Tag.Valor; if ($script:DlgCfgAtu) { & $script:DlgCfgAtu.Explicar } })
        }
        Set-SegmentoAtivo $grupo $Atual
        @{ Grupo = $grupo; Fim = $botoes[0].Bottom }
    }.GetNewClosure()
    $sm = & $segmentos 'Ao encontrar uma versão nova' @(@('Perguntar', 'Perguntar'), @('Automatico', 'Automático'), @('Desligado', 'Desligado')) $cfg.Modo $y
    $explica = New-Rotulo ' ' (D 16) ($sm.Fim + (D 6)) $larg 8.75 'Regular' $Cor.Suave
    $ctrls.Add($explica)
    $altExp = 0
    foreach ($m in @('Perguntar', 'Automatico', 'Desligado')) { Set-TextoRotulo $explica (Get-TextoModoAtualizacao $m) $larg; $altExp = [math]::Max($altExp, $explica.Height) }
    $explica.Height = $altExp; $explica.Text = Get-TextoModoAtualizacao $cfg.Modo
    $si = & $segmentos 'Verificar a cada' @(@('0.0333', '2 min'), @('0.25', '15 min'), @('1', '1 hora'), @('6', '6 horas')) ([string]$cfg.IntervaloHoras) ($explica.Bottom + (D 16))

    $quando = if ($cfg.UltimaVerificacao) { try { ([datetime]$cfg.UltimaVerificacao).ToString('dd/MM/yyyy HH:mm') } catch { '—' } } else { 'nunca' }
    $pend = Get-AtualizacaoPendenteSegura
    $txtEstado = "Última verificação: $quando" + $(if ($cfg.UltimoResultado) { " · $($cfg.UltimoResultado)" } else { '' }) +
                 $(if ($pend) { "`r`nVersão $($pend.Versao) baixada e pronta: será instalada na próxima inicialização do Windows." } else { '' }) +
                 $(if ($cfg.VersaoPulada) { "`r`nVersão pulada: $($cfg.VersaoPulada)." } else { '' })
    $estado = New-Rotulo $txtEstado (D 16) ($si.Fim + (D 18)) $larg 9 'Regular' $Cor.Texto
    $ctrls.Add($estado)
    $y = $estado.Bottom + (D 20)
    $terco = [int](($larg - (D 20)) / 3)
    $bVerif = New-Botao 'Verificar agora' (D 16) $y $terco
    $bInst = New-Botao 'Instalar agora' ((D 16) + $terco + (D 10)) $y $terco
    $bInst.Enabled = [bool]$pend
    $bSalvar = New-Botao 'Salvar' ((D 16) + 2 * ($terco + (D 10))) $y $terco -Primario
    $ctrls.Add($bVerif); $ctrls.Add($bInst); $ctrls.Add($bSalvar)

    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange($ctrls.ToArray())

    $script:DlgCfgAtu = @{ Canal = $cCanal; Modo = $sm.Grupo; Intervalo = $si.Grupo; Estado = $estado; Explica = $explica; Larg = $larg; Verif = $bVerif; Timer = $null; Resultado = $null }
    $script:DlgCfgAtu.Explicar = { $k = $script:DlgCfgAtu; $k.Explica.Text = Get-TextoModoAtualizacao $k.Modo.Valor }
    $salvar = {
        $k = $script:DlgCfgAtu
        $canal = $k.Canal.Caixa.Text.Trim().Trim('"')
        Set-ConfigAtualizacao @{ Canal = $canal; Modo = $k.Modo.Valor; IntervaloHoras = $k.Intervalo.Valor }
        Write-Log "Atualização: configuração salva (modo=$($k.Modo.Valor), a cada $($k.Intervalo.Valor) h, canal=$(if ($canal) { $canal } else { 'nenhum' }))"
        [void](Send-SinalBandeja 'Atualizar')
    }
    $script:DlgCfgAtu.Salvar = $salvar
    $bPasta.add_Click({
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        $dlg.Description = 'Pasta do canal de atualização (onde ficam o ultima.json e o .zip)'
        if ($dlg.ShowDialog() -eq 'OK') { $script:DlgCfgAtu.Canal.Caixa.Text = $dlg.SelectedPath }
    })
    $bSalvar.add_Click({ & $script:DlgCfgAtu.Salvar; Set-MensagemHub 'Atualizações: configuração salva.' $Cor.Ok })
    $bInst.add_Click({ & $script:DlgCfgAtu.Salvar; $this.FindForm().Close(); Invoke-InstalarAtualizacaoAgora 'Painel' })
    $timer = New-Object System.Windows.Forms.Timer; $timer.Interval = 400
    $script:DlgCfgAtu.Timer = $timer
    $timer.add_Tick({
        $k = $script:DlgCfgAtu
        $r = Complete-VerificacaoAtualizacao
        if ($null -eq $r) { return }
        $this.Stop()
        $k.Verif.Enabled = $true; $k.Verif.Text = 'Verificar agora'
        if ($r.Estado -eq 'Nova') { $k.Resultado = $r; $k.Verif.FindForm().Close(); return }
        $k.Estado.ForeColor = $(if ($r.Estado -eq 'Erro') { $Cor.Erro } else { $Cor.Ok })
        Set-TextoRotulo $k.Estado $(if ($r.Estado -eq 'Erro') { "Não foi possível consultar o canal: $($r.Mensagem)" } else { $r.Mensagem }) $k.Larg
    })
    $bVerif.add_Click({
        $k = $script:DlgCfgAtu
        & $k.Salvar
        $e = Invoke-VerificacaoAtualizacao -Manual -Origem 'Painel'
        if ($e -and $e.Erro) { $k.Estado.ForeColor = $Cor.Alerta; Set-TextoRotulo $k.Estado $e.Erro $k.Larg; return }
        $k.Verif.Enabled = $false; $k.Verif.Text = 'Verificando…'
        $k.Estado.ForeColor = $Cor.Texto; Set-TextoRotulo $k.Estado 'Consultando o canal…' $k.Larg
        $k.Timer.Start()
    })
    $script:ConfigAoSair = { if ($script:DlgCfgAtu -and $script:DlgCfgAtu.Timer) { $script:DlgCfgAtu.Timer.Stop(); $script:DlgCfgAtu.Timer.Dispose() } }
}

function Invoke-PainelConfigCofre($Painel) {
    # 3.19.0: antes era só um resumo + botão "Abrir" que chamava Show-ProtecaoCofre numa janela à parte.
    $cfg = Get-ConfigCofre
    $larg = Get-LargConfig $Painel
    $ctrls = [System.Collections.Generic.List[object]]::new()
    $t = New-Rotulo 'Proteção do cofre' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $d = New-Rotulo 'Defina o que é pedido antes de revelar, copiar, exportar ou guardar senhas. As senhas continuam sempre criptografadas pelo Windows.' (D 16) ($t.Bottom + (D 8)) $larg 9.5 'Regular' $Cor.Texto
    $ctrls.Add($t); $ctrls.Add($d)
    $y = $d.Bottom + (D 14)
    $opcoes = @(
        @{ Modo = 'Windows'; T = 'Somente o Windows';  D = 'Sem pedir nada. Protege contra outros usuários e outros computadores.' }
        @{ Modo = 'Hello';   T = 'Windows Hello';      D = 'Pede PIN, digital ou rosto antes de revelar ou copiar. Prático; é uma barreira de presença sobre a proteção do Windows.' }
        @{ Modo = 'Mestra';  T = 'Senha mestra';       D = 'Cifra cada senha também com uma chave derivada da senha mestra. Mais forte: nem um programa rodando com o seu usuário consegue ler. Gera um código de recuperação para o caso de esquecer a senha ou trocar de máquina.' }
    )
    $toggles = @()
    foreach ($o in $opcoes) {
        $tg = New-Object SenhaAD.Toggle
        $tg.Text = $o.T; $tg.Tag = $o.Modo; $tg.Checked = ($cfg.Modo -eq $o.Modo)
        $tg.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold); $tg.ForeColor = $Cor.Titulo
        $tg.Location = New-Object System.Drawing.Point((D 16), $y); $tg.Size = New-Object System.Drawing.Size($larg, (D 28))
        $ctrls.Add($tg); $toggles += $tg
        $dsc = New-Rotulo $o.D ((D 16) + (D 46)) ($tg.Bottom) ($larg - (D 46)) 8.75 'Regular' $Cor.Suave
        $ctrls.Add($dsc)
        $y = $dsc.Bottom + (D 10)
    }
    $rot = New-Rotulo 'Bloquear automaticamente após (minutos)' (D 16) ($y + (D 8)) ($larg - (D 126)) 9.75 'Regular' $Cor.Texto
    $ctrls.Add($rot)
    $passo = New-Passo 1 60 $cfg.BloqueioMin ((D 16) + $larg - (D 116)) ($y + (D 2))
    $ctrls.Add($passo)
    $y = $passo.Bottom + (D 10)
    $rot2 = New-Rotulo 'Lembrar a senha mestra entre aberturas (horas)' (D 16) ($y + (D 8)) ($larg - (D 126)) 9.75 'Regular' $Cor.Texto
    $ctrls.Add($rot2)
    $passoLembrar = New-Passo 0 24 $cfg.LembrarHoras ((D 16) + $larg - (D 116)) ($y + (D 2))
    $ctrls.Add($passoLembrar)
    $y = $passoLembrar.Bottom + (D 6)
    $obs = New-Rotulo 'O cofre se bloqueia na hora quando você bloqueia o Windows (Win+L) ou minimiza o programa; fechar e reabrir o painel não pede a senha de novo dentro do tempo acima (0 = sempre pedir).' (D 16) $y $larg 8.75 'Regular' $Cor.Suave
    $ctrls.Add($obs)
    $y = $obs.Bottom + (D 14)
    if ($cfg.Modo -eq 'Mestra') {
        $meiaT = [int](($larg - (D 8)) / 2)
        $bTrocar = New-Botao 'Trocar a senha mestra' (D 16) $y $meiaT
        $bTrocar.add_Click({ $fm = $this.FindForm(); $fm.TopMost = $false; if (Set-ModoCofre 'Mestra' -TrocarMestra) { [void](Show-Confirmacao 'Senha mestra' 'Senha mestra trocada.' 0 'OK' -SemCancelar) }; $fm.TopMost = $true; $fm.Activate() })
        $ctrls.Add($bTrocar)
        $bEsqueci = New-Botao 'Esqueci a senha mestra' ((D 16) + $meiaT + (D 8)) $y $meiaT
        $bEsqueci.add_Click({ $fm = $this.FindForm(); $fm.TopMost = $false; Show-RecuperarSenhaMestra; $fm.Close() })
        $ctrls.Add($bEsqueci)
        $y = $bTrocar.Bottom + (D 10)
    }
    $bSalvar = New-Botao 'Salvar' (D 16) $y $larg -Primario
    $ctrls.Add($bSalvar)

    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange($ctrls.ToArray())

    $script:Prot = @{ Toggles = $toggles; Passo = $passo; PassoLembrar = $passoLembrar; Mudando = $false }
    foreach ($tg in $toggles) {
        $tg.add_CheckedChanged({
            $pr = $script:Prot
            if (-not $pr -or $pr.Mudando) { return }
            $pr.Mudando = $true
            if ($this.Checked) { foreach ($o in $pr.Toggles) { if ($o -ne $this) { $o.Checked = $false } } }
            elseif (-not ($pr.Toggles | Where-Object { $_.Checked })) { $this.Checked = $true }
            $pr.Mudando = $false
        })
    }
    $bSalvar.add_Click({
        $pr = $script:Prot
        $novo = ($pr.Toggles | Where-Object { $_.Checked } | Select-Object -First 1).Tag
        $fm = $this.FindForm()
        Save-ConfigCofre @{ BloqueioMin = [int]$pr.Passo.Tag.Valor; LembrarHoras = [int]$pr.PassoLembrar.Tag.Valor }
        if ([int]$pr.PassoLembrar.Tag.Valor -le 0) { Clear-CacheChaveCofre }
        $fm.TopMost = $false
        if (Set-ModoCofre $novo) { Update-TabelaHub -Forcar; Set-MensagemHub 'Proteção do cofre salva.' $Cor.Ok; Invoke-PainelConfigCofre $Painel }
        $fm.TopMost = $true
    }.GetNewClosure())
    $script:ConfigAoSair = { $script:Prot = $null }
}

function Invoke-PainelConfigColunas($Painel) {
    # 3.19.0: antes era só um resumo + botão "Abrir" que mostrava o menu de clique direito das colunas.
    $h = $script:Hub; $g = $h.Grade
    $larg = Get-LargConfig $Painel
    $ctrls = [System.Collections.Generic.List[object]]::new()
    $t = New-Rotulo 'Colunas da tabela' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $d = New-Rotulo 'Escolha quais colunas aparecem na lista de contas.' (D 16) ($t.Bottom + (D 8)) $larg 9.5 'Regular' $Cor.Texto
    $ctrls.Add($t); $ctrls.Add($d)
    $y = $d.Bottom + (D 14)
    foreach ($col in @($g.Columns | Sort-Object DisplayIndex)) {
        if ($col.Name -in $ColunasFixas) { continue }
        $tg = New-Object SenhaAD.Toggle
        $tg.Text = $col.HeaderText; $tg.Tag = $col.Name; $tg.Checked = [bool]$h.ColunasUsuario[$col.Name]
        $tg.Location = New-Object System.Drawing.Point((D 16), $y); $tg.Size = New-Object System.Drawing.Size($larg, (D 28))
        $tg.add_CheckedChanged({ $script:Hub.ColunasUsuario[$this.Tag] = $this.Checked; Update-LayoutHub; Save-ConfigColunas })
        $ctrls.Add($tg)
        $y += D 32
    }
    $y += D 10
    $bPadrao = New-Botao 'Restaurar colunas padrão' (D 16) $y $larg
    $bPadrao.add_Click({ Restore-ColunasHub -Padrao; Update-LayoutHub; Set-MensagemHub 'Colunas restauradas ao padrão.' $Cor.Ok; Invoke-PainelConfigColunas $Painel }.GetNewClosure())
    $ctrls.Add($bPadrao)

    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange($ctrls.ToArray())
}

function Invoke-PainelConfigRsat($Painel) {
    # 3.19.0: antes era só um resumo + botão "Abrir" que chamava Show-InstalarRsat numa janela à parte.
    $larg = Get-LargConfig $Painel
    $ctrls = [System.Collections.Generic.List[object]]::new()
    $instalado = Test-RsatInstalado
    $emAndamento = [bool]($script:RsatInst -and -not $script:RsatInst.Fim)
    $t = New-Rotulo 'RSAT' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $sub = New-Rotulo 'Ferramentas de Administração de Servidor Remoto (Active Directory)' (D 16) ($t.Bottom + (D 4)) $larg 9 'Regular' $Cor.Suave
    $txt = New-Rotulo ("O Senha AD funciona sem o RSAT, pelo modo nativo do Windows (.NET). Com o RSAT, ele usa os mesmos comandos do seu método manual (Get-ADUser e Set-ADAccountPassword).`r`n`r`n" +
                       "A instalação é um recurso do Windows: precisa de permissão de administrador (o Windows vai perguntar), baixa os arquivos pelo Windows Update e costuma levar de 5 a 20 minutos.") `
                      (D 16) ($sub.Bottom + (D 10)) $larg 9.5 'Regular' $Cor.Texto
    $ctrls.Add($t); $ctrls.Add($sub); $ctrls.Add($txt)
    $y = $txt.Bottom + (D 16)

    $barra = New-Object System.Windows.Forms.ProgressBar
    $barra.Style = 'Marquee'; $barra.MarqueeAnimationSpeed = 30
    $barra.Location = New-Object System.Drawing.Point((D 16), $y); $barra.Size = New-Object System.Drawing.Size($larg, (D 8))
    $barra.Visible = $emAndamento
    $ctrls.Add($barra)
    $estado = New-Rotulo ' ' (D 16) ($y + (D 16)) $larg 9 'Regular' $Cor.Suave
    $estado.Visible = $emAndamento -or $instalado
    if ($instalado) { $estado.ForeColor = $Cor.Ok; $estado.Text = 'RSAT já está instalado.' }
    $ctrls.Add($estado)
    $yb = if ($emAndamento -or $instalado) { $estado.Bottom + (D 16) } else { $y }

    $bAcao = New-Botao $(if ($instalado) { 'Instalado' } elseif ($emAndamento) { 'Instalando…' } else { 'Instalar (administrador)' }) (D 16) $yb $larg -Primario
    $bAcao.Enabled = (-not $instalado -and -not $emAndamento)
    $ctrls.Add($bAcao)

    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange($ctrls.ToArray())

    $script:ConfigRsat = @{ Barra = $barra; Estado = $estado; Botao = $bAcao; Larg = $larg; Painel = $Painel }
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 1000
    $script:ConfigRsat.Timer = $timer
    $timer.add_Tick({
        $k = $script:ConfigRsat
        $and = Get-AndamentoRsat
        if (-not $and) { return }
        $min = [int][math]::Floor($and.Tempo.TotalMinutes); $seg = $and.Tempo.Seconds
        Set-TextoRotulo $k.Estado ('{0}  ·  {1}:{2:00}' -f $and.Linha, $min, $seg) $k.Larg
        if (-not $and.Fim) { return }
        $this.Stop()
        $t = Complete-InstalacaoRsat
        if (-not $t) { $t = Get-TextoResultadoRsat ([int]$and.Codigo) $and.Linha }
        $k.Barra.Visible = $false
        Set-TextoRotulo $k.Estado $t[2] $k.Larg
        $k.Estado.ForeColor = $(if ($and.Codigo -eq 0) { $Cor.Ok } else { $Cor.Texto })
        $k.Botao.Text = 'Fechar aviso'; $k.Botao.Enabled = $true; $k.Botao.Tag = 'Fim'
    })
    $bAcao.add_Click({
        $k = $script:ConfigRsat
        if ($this.Tag -eq 'Fim') { Invoke-PainelConfigRsat $k.Painel; return }
        $this.Enabled = $false; $this.Text = 'Aguardando permissão...'
        if (-not (Start-InstalacaoRsat)) {
            $this.Enabled = $true; $this.Text = 'Tentar de novo'
            $k.Estado.Visible = $true; $k.Estado.ForeColor = $Cor.Alerta
            Set-TextoRotulo $k.Estado 'A permissão de administrador foi negada ou cancelada. Sem ela o Windows não instala o RSAT; se você não tem acesso de administrador, peça à TI.' $k.Larg
            return
        }
        $this.Text = 'Instalando…'
        $k.Barra.Visible = $true; $k.Estado.Visible = $true; $k.Estado.ForeColor = $Cor.Suave
        Set-TextoRotulo $k.Estado 'Iniciando...' $k.Larg
        $k.Timer.Start()
    }.GetNewClosure())
    $script:ConfigAoSair = {
        if ($script:ConfigRsat -and $script:ConfigRsat.Timer) {
            $script:ConfigRsat.Timer.Stop(); $script:ConfigRsat.Timer.Dispose()
            # continua instalando em segundo plano: o painel principal acompanha e avisa no fim (igual ao fluxo antigo)
            if ($script:RsatInst -and -not $script:RsatInst.Fim -and $script:Hub -and $script:Hub.TimerRsat) {
                Set-MensagemHub 'Instalando o RSAT em segundo plano. Você será avisado ao terminar.' $Cor.Texto
                $script:Hub.TimerRsat.Start()
            }
        }
        $script:ConfigRsat = $null
    }
}

function Invoke-PainelConfigFerramentas($Painel) {
    # 3.18.0: as mesmas ações do menu ⋯ "Mais", também aqui dentro (o menu ⋯ continua existindo como estava).
    $larg = Get-LargConfig $Painel
    $t = New-Rotulo 'Ferramentas' (D 16) (D 16) $larg 11 'Bold' $Cor.Titulo
    $y = $t.Bottom + (D 14)
    $ctrls = [System.Collections.Generic.List[object]]::new(); $ctrls.Add($t)
    $modo = Get-ModoCofre
    $itens = [System.Collections.Generic.List[object]]::new()
    if ($modo -ne 'Windows') {
        if (Test-CofreAberto) { $itens.Add(@{ Nome = 'senha'; Texto = 'Bloquear o cofre agora'; Botao = 'Bloquear'; Acao = { Lock-Cofre 'manual'; Set-MensagemHub 'Cofre bloqueado.' } }) }
        else { $itens.Add(@{ Nome = 'senha'; Texto = 'Desbloquear o cofre'; Botao = 'Desbloquear'; Acao = { if (Unlock-Cofre 'usar o cofre') { Set-MensagemHub 'Cofre desbloqueado.' $Cor.Ok } } }) }
    }
    $itens.Add(@{ Nome = 'senha'; Texto = 'Exportar backup criptografado'; Botao = 'Exportar'; Acao = { Export-BackupCofre } })
    $itens.Add(@{ Nome = 'senha'; Texto = 'Importar backup'; Botao = 'Importar'; Acao = { Import-BackupCofre } })
    $txtFiltro = if ($script:Hub.FiltroEtiqueta) { "Filtrar por etiqueta (atual: $($script:Hub.FiltroEtiqueta))" } else { 'Filtrar por etiqueta' }
    $itens.Add(@{ Nome = 'etiqueta'; Texto = $txtFiltro; Botao = 'Filtrar'; Acao = { Show-MenuFiltroEtiqueta } })
    $itens.Add(@{ Nome = 'atualizar'; Texto = 'Atualizar a partir de um arquivo .zip'; Botao = 'Escolher…'; Acao = { Invoke-AtualizacaoHub } })
    $itens.Add(@{ Nome = 'mais'; Texto = "Novidades (notas da versão $VersaoApp)"; Botao = 'Ver'; Acao = { Show-Novidades } })
    $itens.Add(@{ Nome = 'terminal'; Texto = 'Exportar diagnóstico'; Botao = 'Exportar'; Acao = { Export-Diagnostico } })
    $itens.Add(@{ Nome = 'terminal'; Texto = 'Pasta de registros'; Botao = 'Abrir'; Acao = { if (-not (Test-Path $DirLogs)) { New-Item -ItemType Directory $DirLogs -Force | Out-Null }; Start-Process explorer.exe $DirLogs } })
    $itens.Add(@{ Nome = 'usuario'; Texto = 'Conta Microsoft (Entra ID)'; Botao = 'Abrir'; Acao = { Show-ContaMicrosoft } })
    foreach ($it in $itens) {
        try { $ic = New-Object System.Windows.Forms.PictureBox; $ic.BackColor = $Cor.Cartao; $ic.Size = New-Object System.Drawing.Size((D 18), (D 18)); $ic.Location = New-Object System.Drawing.Point((D 16), $y); $ic.Image = [SenhaAD.Kit]::IconeCampo($it.Nome, (D 18), $Cor.Suave); $ctrls.Add($ic) } catch { }
        $largBotao = D 110
        $rot = New-Rotulo $it.Texto (D 42) ($y + (D 1)) ($larg - (D 26) - $largBotao - (D 10)) 9.75 'Regular' $Cor.Texto
        $b = New-Botao $it.Botao ((D 16) + $larg - $largBotao) ($y - (D 6)) $largBotao
        $b.Height = D 30
        $b.add_Click({ $fm = $this.FindForm(); $fm.TopMost = $false; & $it.Acao; $fm.TopMost = $true; $fm.Activate() }.GetNewClosure())
        $ctrls.Add($rot); $ctrls.Add($b)
        $y += D 38
    }
    Limpar-PainelConteudo $Painel
    $Painel.Controls.AddRange($ctrls.ToArray())
}

function Show-MenuConfiguracoes {
    <#
      3.19.0: remap completo — cada categoria mostra seu conteúdo de verdade diretamente na aba (sem nenhum botão
      "Abrir" chamando uma janela à parte); a navegação entre categorias chama $script:ConfigAoSair da anterior
      (pára timers que ficaram rodando, ex.: verificação de atualização ou instalação do RSAT) antes de montar a
      próxima. Margem de cada painel reservada para a barra de rolagem (Get-LargConfig), corrigindo o corte que
      aparecia quando a lista de uma categoria ficava alta o bastante para precisar rolar.
    #>
    $W = D 760; $H = D 560; $P = D 20; $LargSide = D 190
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = $H
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = 'Configurações'
    $f.Controls.Add((New-Icone 1 $P ($P - (D 2))))
    $tit = New-Rotulo 'Configurações' ($P + (D 38)) ($P + (D 1)) ($W - 2 * $P - (D 38)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit); $f.Controls.Add((New-Fechar $W $P))

    $yTopo = $tit.Bottom + (D 14)
    $painelSide = New-Object SenhaAD.RoundPanel
    $painelSide.Radius = D 10; $painelSide.Fill = $Cor.Cartao; $painelSide.BackColor = $Cor.Cartao
    $painelSide.Location = New-Object System.Drawing.Point($P, $yTopo)
    $painelSide.Size = New-Object System.Drawing.Size($LargSide, ($H - $yTopo - $P))
    $f.Controls.Add($painelSide)

    $painelConteudo = New-Object SenhaAD.RoundPanel
    $painelConteudo.Radius = D 10; $painelConteudo.Fill = $Cor.Cartao; $painelConteudo.BackColor = $Cor.Cartao
    $painelConteudo.Location = New-Object System.Drawing.Point(($painelSide.Right + (D 14)), $yTopo)
    $painelConteudo.Size = New-Object System.Drawing.Size(($W - $painelSide.Right - (D 14) - $P), $painelSide.Height)
    $painelConteudo.AutoScroll = $true
    $f.Controls.Add($painelConteudo)

    $itens = @(
        @{ Chave = 'notificacoes'; Nome = 'sino';       Texto = 'Notificações';            Builder = ${function:Invoke-PainelConfigNotificacoes} }
        @{ Chave = 'sons';         Nome = 'som';        Texto = 'Sons';                     Builder = ${function:Invoke-PainelConfigSons} }
        @{ Chave = 'etiquetas';    Nome = 'etiqueta';    Texto = 'Etiquetas';                Builder = ${function:Invoke-PainelConfigEtiquetas} }
        @{ Chave = 'atualizacoes'; Nome = 'atualizar';  Texto = 'Atualizações automáticas'; Builder = ${function:Invoke-PainelConfigAtualizacoes} }
        @{ Chave = 'cofre';        Nome = 'senha';      Texto = 'Proteção do cofre';        Builder = ${function:Invoke-PainelConfigCofre} }
        @{ Chave = 'colunas';      Nome = 'terminal';   Texto = 'Colunas da tabela';        Builder = ${function:Invoke-PainelConfigColunas} }
        @{ Chave = 'rsat';         Nome = 'ferramenta'; Texto = 'RSAT';                     Builder = ${function:Invoke-PainelConfigRsat} }
        @{ Chave = 'ferramentas';  Nome = 'mais';       Texto = 'Ferramentas';              Builder = ${function:Invoke-PainelConfigFerramentas} }
    )
    $linhas = @{}
    $y = D 6
    foreach ($it in $itens) {
        # 3.20.0: ícone e texto viram controles separados (Label.Image+Text não respeita padding entre os dois,
        # o que deixava tudo colado) — a linha inteira (painel + ícone + texto) reage ao mesmo clique/hover.
        $linha = New-Object System.Windows.Forms.Panel
        $linha.Size = New-Object System.Drawing.Size(($painelSide.Width - (D 12)), (D 34))
        $linha.Location = New-Object System.Drawing.Point((D 6), $y)
        $linha.BackColor = $Cor.Cartao
        $linha.Cursor = [System.Windows.Forms.Cursors]::Hand

        $pic = New-Object System.Windows.Forms.PictureBox
        $pic.Size = New-Object System.Drawing.Size((D 16), (D 16))
        $pic.Location = New-Object System.Drawing.Point((D 12), (D 9))
        $pic.BackColor = [System.Drawing.Color]::Transparent
        try { $pic.Image = [SenhaAD.Kit]::IconeCampo($it.Nome, (D 16), $Cor.Texto) } catch { }
        $pic.Cursor = [System.Windows.Forms.Cursors]::Hand

        $txt = New-Object System.Windows.Forms.Label
        $txt.Text = $it.Texto
        $txt.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
        $txt.ForeColor = $Cor.Titulo; $txt.BackColor = [System.Drawing.Color]::Transparent
        $txt.TextAlign = 'MiddleLeft'
        $txt.Location = New-Object System.Drawing.Point(($pic.Right + (D 10)), 0)
        $txt.Size = New-Object System.Drawing.Size(($linha.Width - $pic.Right - (D 10) - (D 6)), $linha.Height)
        $txt.Cursor = [System.Windows.Forms.Cursors]::Hand
        $linha.Controls.AddRange(@($pic, $txt))

        $it.TextoLbl = $txt
        $linha.Tag = $it
        $entrar = { if (-not $linha.Tag.Selecionado) { $linha.BackColor = $Cor.CampoH } }.GetNewClosure()
        $sair = { if (-not $linha.Tag.Selecionado) { $linha.BackColor = $Cor.Cartao } }.GetNewClosure()
        $clicar = { Select-CategoriaConfig $linha }.GetNewClosure()
        foreach ($ctrl in @($linha, $pic, $txt)) { $ctrl.add_MouseEnter($entrar); $ctrl.add_MouseLeave($sair); $ctrl.add_Click($clicar) }

        $painelSide.Controls.Add($linha)
        $linhas[$it.Chave] = $linha
        $y = $linha.Bottom + (D 2)
    }
    $script:ConfigLinhas = $linhas
    $script:ConfigPainelConteudo = $painelConteudo
    $script:ConfigAoSair = $null

    Set-Centro $f
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate(); Select-CategoriaConfig $script:ConfigLinhas['notificacoes'] })
    [void]$f.ShowDialog()
    $resAtu = if ($script:DlgCfgAtu) { $script:DlgCfgAtu.Resultado } else { $null }
    if ($script:ConfigAoSair) { try { & $script:ConfigAoSair } catch { } }
    $script:ConfigAoSair = $null; $script:ConfigLinhas = $null; $script:ConfigPainelConteudo = $null; $script:DlgCfgAtu = $null
    $f.Dispose()
    # desdobramento fora da janela de Configurações: versão nova encontrada enquanto a aba de Atualizações estava aberta
    if ($resAtu -and $resAtu.Estado -eq 'Nova') {
        $escolha = Show-AtualizacaoDisponivel $resAtu.Manifesto $resAtu.Canal 'Painel'
        if ($escolha -eq 'Agora') { Invoke-InstalarAtualizacaoAgora 'Painel' }
        elseif ($escolha -eq 'Inicializacao' -and $script:Hub) { Set-MensagemHub "Versão $($resAtu.Manifesto.Versao) baixada: será instalada na próxima inicialização do Windows." $Cor.Ok }
    }
}

function Show-MenuFerramentas {
    <# ⋯ (Mais): ações ocasionais — cofre, backup, pacote manual, novidades e diagnóstico. #>
    $m = New-Object System.Windows.Forms.ContextMenuStrip
    $ic = { param($n) [SenhaAD.Kit]::IconeCampo($n, (D 16), $Cor.Texto) }
    $modo = Get-ModoCofre
    $estado = switch ($modo) {
        'Windows' { 'Cofre: protegido pelo Windows' }
        default   { if (Test-CofreAberto) { "Cofre: desbloqueado até $($script:Cofre.AbertoAte.ToString('HH:mm'))" } else { 'Cofre: bloqueado' } }
    }
    $i = $m.Items.Add($estado); $i.Enabled = $false
    if ($modo -ne 'Windows') {
        if (Test-CofreAberto) { [void]$m.Items.Add('Bloquear o cofre agora', (& $ic 'senha'), { Lock-Cofre 'manual'; Set-MensagemHub 'Cofre bloqueado.' }) }
        else { [void]$m.Items.Add('Desbloquear o cofre', (& $ic 'senha'), { if (Unlock-Cofre 'usar o cofre') { Set-MensagemHub 'Cofre desbloqueado.' $Cor.Ok } }) }
    }
    [void]$m.Items.Add('Exportar backup criptografado…', $null, { Export-BackupCofre })
    [void]$m.Items.Add('Importar backup…', $null, { Import-BackupCofre })
    [void]$m.Items.Add('-')
    # 3.17.0: o botão "Etiquetas" saiu da barra de busca (a coluna Etiqueta já filtra com um clique); o filtro
    # geral por etiqueta (ou "ver todas") continua aqui.
    $txtFiltro = if ($script:Hub.FiltroEtiqueta) { "Filtrar por etiqueta (atual: $($script:Hub.FiltroEtiqueta))…" } else { 'Filtrar por etiqueta…' }
    [void]$m.Items.Add($txtFiltro, (& $ic 'etiqueta'), { Show-MenuFiltroEtiqueta })
    [void]$m.Items.Add('-')
    [void]$m.Items.Add('Atualizar a partir de um arquivo .zip…', (& $ic 'atualizar'), { Invoke-AtualizacaoHub })
    [void]$m.Items.Add("Novidades (notas da versão $VersaoApp)…", $null, { Show-Novidades })
    [void]$m.Items.Add('-')
    [void]$m.Items.Add('Exportar diagnóstico…', $null, { Export-Diagnostico })
    [void]$m.Items.Add('Abrir pasta de registros', $null, { if (-not (Test-Path $DirLogs)) { New-Item -ItemType Directory $DirLogs -Force | Out-Null }; Start-Process explorer.exe $DirLogs })
    [void]$m.Items.Add('-')
    [void]$m.Items.Add('Conta Microsoft (Entra ID)…', (& $ic 'usuario'), { Show-ContaMicrosoft })
    Show-MenuTitulo $m $script:Hub.Ferramentas
}
#endregion

#region ============================ Conta Microsoft (Entra ID) ============================
<#
  3.15.0: troca da senha da conta Microsoft (Entra ID / Microsoft 365) da pessoa logada no Windows.
  Dois caminhos, escolhidos conforme o tipo da conta:
    - Conta SINCRONIZADA do AD (identidade híbrida): a senha "de verdade" mora no AD. Trocar a senha da conta
      do AD correspondente (fluxo normal do Senha AD) já muda a senha Microsoft; a sincronização da TI
      (Entra Connect) leva alguns minutos. Esse é o caminho recomendado e não depende de nada novo.
    - Página oficial da Microsoft (mysignins): troca direto na nuvem, com o login único do Windows.
      Em conta sincronizada só funciona se a TI tiver habilitado o write-back de senha (SSPR).
  Troca via API (Microsoft Graph /me/changePassword) exigiria um registro de aplicativo no tenant com
  consentimento de administrador (Directory.AccessAsUser.All); por isso não é feita aqui.
#>
$UrlTrocaMicrosoft = 'https://mysignins.microsoft.com/security-info/password/change'
$UrlRedefinirMicrosoft = 'https://passwordreset.microsoftonline.com/'

function Get-IdentidadeWindows {
    <# Rápido (sem dsregcmd): quem está logado e se é uma conta de nuvem sincronizada de um domínio AD. #>
    $id = [System.Security.Principal.WindowsIdentity]::GetCurrent()
    $r = @{ Nome = $id.Name; Nuvem = ($id.User.Value -like 'S-1-12-1-*'); NetBIOS = ''; Sam = ''; Sincronizada = $false }
    if ($id.Name -match '^([^\\]+)\\(.+)$') { $r.NetBIOS = $Matches[1]; $r.Sam = $Matches[2] }
    # conta só de nuvem aparece como AzureAD\Nome; sincronizada aparece como DOMINIO\usuario
    $r.Sincronizada = $r.Nuvem -and $r.NetBIOS -and $r.NetBIOS -ne 'AzureAD'
    return $r
}

function Get-ContaEntraVinculada($Ident = $null) {
    <# Conta cadastrada no painel que é a origem (no AD) da conta Microsoft logada, se houver. #>
    if (-not $Ident) { $Ident = Get-IdentidadeWindows }
    if (-not $Ident.Sincronizada) { return $null }
    Get-Contas | Where-Object {
        $_.Usuario -ieq $Ident.Sam -and ($_.Dominio -ieq $Ident.NetBIOS -or ($_.Dominio -split '\.')[0] -ieq $Ident.NetBIOS)
    } | Select-Object -First 1
}

function Test-ContaVinculadaEntra($C) {
    try { $v = Get-ContaEntraVinculada; return [bool]($v -and $v.Id -eq $C.Id) } catch { return $false }
}

function Get-InfoEntra {
    <# Completo: identidade + dados do ingresso no Entra (dsregcmd) + UPN. #>
    $i = Get-IdentidadeWindows
    $i.Ingressada = $false; $i.Tenant = ''; $i.Prt = $false; $i.Upn = ''
    try {
        foreach ($l in @(& dsregcmd.exe /status)) {
            if ($l -match '^\s*AzureAdJoined\s*:\s*(\w+)') { $i.Ingressada = ($Matches[1] -eq 'YES') }
            elseif ($l -match '^\s*TenantName\s*:\s*(.+?)\s*$') { $i.Tenant = $Matches[1] }
            elseif ($l -match '^\s*AzureAdPrt\s*:\s*(\w+)') { $i.Prt = ($Matches[1] -eq 'YES') }
        }
    } catch { Write-Log ('dsregcmd indisponível: ' + $_.Exception.Message) 'AVISO' }
    try { $u = [string](@(& whoami.exe /upn) -join ''); if ($u -match '@') { $i.Upn = $u.Trim() } } catch { }
    $i.Vinculada = Get-ContaEntraVinculada $i
    return $i
}

function Open-PaginaMicrosoft([string]$Url, [string]$Motivo) {
    Write-Log "Conta Microsoft: abrindo página oficial ($Motivo)"
    try { Start-Process $Url } catch {
        Write-Log ('Falha ao abrir o navegador: ' + (Format-ErroLog $_)) 'ERRO'
        [System.Windows.Forms.Clipboard]::SetText($Url)
        [void](Show-Confirmacao 'Navegador indisponível' "Não consegui abrir o navegador. O endereço foi copiado:`r`n$Url" 2 'OK' -SemCancelar)
    }
}

# ---------- Contas Microsoft cadastradas (ex.: admin @empresa.onmicrosoft.com): navegador separado por conta ----------
# A ativação do PIM e a troca de senha só podem ser feitas no portal (o tenant não libera a API Graph para isso).
# Cada conta ganha um Edge com pasta de dados própria: a sessão (login + MFA) fica guardada ali, sem se misturar
# com a conta principal do Windows nem com o navegador do dia a dia.
$UrlPimFuncoes = 'https://portal.azure.com/?feature.msaljs=true#view/Microsoft_Azure_PIMCommon/ActivationMenuBlade/~/aadmigratedroles/provider/aadroles'

function Get-CaminhoEdge {
    foreach ($raiz in 'HKCU:', 'HKLM:') {
        try { $p = (Get-ItemProperty "$raiz\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe" -ErrorAction Stop).'(default)'; if ($p -and (Test-Path $p)) { return $p } } catch { }
    }
    foreach ($p in @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe")) { if (Test-Path $p) { return $p } }
    return $null
}

function Get-PastaNavegadorConta($C) { Join-Path (Join-Path $env:LOCALAPPDATA 'SenhaAD\navegador') ($C.Id -replace '[^\w.@-]', '_') }

function Get-UpnConta($C) { "$($C.Usuario)@$($C.Dominio)" }

function Open-NavegadorConta($C, [string]$Url, [string]$Motivo) {
    if (-not $C) { return }
    $upn = Get-UpnConta $C
    $edge = Get-CaminhoEdge
    if (-not $edge) {
        Write-Log "Conta Microsoft ${upn}: Edge não encontrado; abrindo no navegador padrão ($Motivo)" 'AVISO'
        Open-PaginaMicrosoft $Url $Motivo
        if ($script:Hub) { Set-MensagemHub "Edge não encontrado: abri no navegador padrão. Se entrar com a conta principal, troque para $upn." $Cor.Alerta }
        return
    }
    $pasta = Get-PastaNavegadorConta $C
    $primeira = -not (Test-Path $pasta)
    if ($primeira) { New-Item -ItemType Directory $pasta -Force | Out-Null }
    try {
        Start-Process -FilePath $edge -ArgumentList @("--user-data-dir=`"$pasta`"", '--no-first-run', '--no-default-browser-check', '--new-window', "`"$Url`"")
        Write-Log "Conta Microsoft ${upn}: navegador próprio aberto ($Motivo)$(if ($primeira) { ', primeira vez' })"
    } catch {
        Write-Log ("Falha ao abrir o Edge da conta ${upn}: " + (Format-ErroLog $_)) 'ERRO'
        Open-PaginaMicrosoft $Url $Motivo
        return
    }
    if ($script:Hub) {
        if ($primeira) {
            try { [System.Windows.Forms.Clipboard]::SetText($upn) } catch { }
            Set-MensagemHub "Navegador próprio de $upn aberto. Na primeira vez, entre com essa conta (o usuário já foi copiado) e faça o MFA: o login fica guardado só nesse navegador." $Cor.Ok
        } else {
            Set-MensagemHub "Abrindo $Motivo no navegador de $upn." $Cor.Texto
        }
    }
}

function Open-PimConta($C) { Open-NavegadorConta $C $UrlPimFuncoes 'as funções do PIM' }

function Open-TrocaSenhaMicrosoft($C) { Open-NavegadorConta $C $UrlTrocaMicrosoft 'a troca de senha' }

function Clear-NavegadorConta($C, [switch]$Silencioso) {
    <# Apaga a pasta do navegador da conta (sessão, cookies). Fecha antes as janelas abertas por ela. #>
    if (-not $C) { return }
    $pasta = Get-PastaNavegadorConta $C
    if (-not (Test-Path $pasta)) { if (-not $Silencioso) { Set-MensagemHub 'Este navegador ainda não tem login guardado.' }; return }
    if (-not $Silencioso -and -not (Show-Confirmacao 'Limpar login guardado' "Apagar a sessão guardada no navegador de $(Get-UpnConta $C)? As janelas dele serão fechadas e no próximo uso será preciso entrar de novo (com MFA)." 2 'Limpar')) { return }
    try {
        Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" -ErrorAction Stop |
            Where-Object { $_.CommandLine -and $_.CommandLine.IndexOf($pasta, [StringComparison]::OrdinalIgnoreCase) -ge 0 } |
            ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    } catch { }
    Start-Sleep -Milliseconds 800
    try {
        Remove-Item -LiteralPath $pasta -Recurse -Force -ErrorAction Stop
        Write-Log "Conta Microsoft $($C.Id): login guardado do navegador apagado"
        if (-not $Silencioso) { Set-MensagemHub "Login guardado de $(Get-UpnConta $C) apagado." $Cor.Ok }
    } catch {
        Write-Log ("Falha ao apagar a pasta do navegador de $($C.Id): " + (Format-ErroLog $_)) 'AVISO'
        if (-not $Silencioso) { Set-MensagemHub 'Não consegui apagar tudo (alguma janela ainda aberta?). Feche o navegador desta conta e tente de novo.' $Cor.Alerta }
    }
}

function Show-ContaMicrosoft {
    $info = Get-InfoEntra
    $v = $info.Vinculada
    Write-Log "Conta Microsoft: ingressada=$($info.Ingressada) nuvem=$($info.Nuvem) sincronizada=$($info.Sincronizada) vinculada=$(if ($v) { $v.Id } else { '-' })"

    $W = D 460; $P = D 22; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 300
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = 'Conta Microsoft'
    $f.Controls.Add((New-Fechar $W $P))
    $tit = New-Rotulo 'Conta Microsoft (Entra ID)' $P $P ($Larg - (D 24)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)

    $tipo = if (-not $info.Nuvem) { 'conta local ou de domínio (não é uma conta Microsoft)' }
            elseif ($info.Sincronizada) { "sincronizada do AD ($($info.NetBIOS)\$($info.Sam))" }
            else { 'somente na nuvem' }
    $dados = "Conta: $(if ($info.Upn) { $info.Upn } else { $info.Nome })`r`n" +
             "Organização: $(if ($info.Tenant) { $info.Tenant } else { '—' })`r`n" +
             "Tipo: $tipo"
    $lDados = New-Rotulo $dados $P ($tit.Bottom + (D 10)) $Larg 9.25 'Regular' $Cor.Suave
    $f.Controls.Add($lDados)

    if ($v) {
        $expl = "A senha desta conta Microsoft é a mesma da conta do AD $($v.Usuario) ($($v.Dominio)), que já está no painel. " +
                'Troque por ela: a nova senha passa a valer no Microsoft 365 (Outlook, Teams, OneDrive) em alguns minutos, ' +
                'quando a sincronização da TI rodar. Até lá, alguns apps podem ainda pedir a senha antiga.'
    } elseif ($info.Sincronizada) {
        $expl = "A senha desta conta Microsoft vem da conta do AD $($info.Sam) (domínio $($info.NetBIOS)), que ainda não está no painel. " +
                'Cadastre essa conta (botão +) e use "Alterar senha" nela: é o caminho mais garantido. ' +
                'A página da Microsoft só troca conta sincronizada se a TI tiver habilitado o write-back de senha.'
    } elseif ($info.Nuvem) {
        $expl = 'Esta conta existe só na nuvem: a troca é feita na página oficial da Microsoft, já entrando com o login do Windows.'
    } else {
        $expl = 'O Windows não está conectado com uma conta Microsoft (Entra ID). Use a página oficial da Microsoft e entre com sua conta corporativa.'
    }
    $lExpl = New-Rotulo $expl $P ($lDados.Bottom + (D 12)) $Larg 9.75 'Regular' $Cor.Texto
    $f.Controls.Add($lExpl)

    $y = $lExpl.Bottom + (D 18)
    if ($v) {
        $bAD = New-Botao "Trocar a senha (pela conta do AD $($v.Usuario))" $P $y $Larg -Primario
        $bAD.Tag = $v.Id
        $bAD.add_Click({ $id = $this.Tag; $this.FindForm().Close(); Write-Log "Conta Microsoft: troca pela conta do AD $id"; Invoke-AcaoHub 'Trocar' $id })
        $f.Controls.Add($bAD); $y = $bAD.Bottom + (D 8)
    }
    $bSite = New-Botao 'Trocar no site da Microsoft' $P $y $Larg -Primario:(-not $v)
    $bSite.add_Click({ Open-PaginaMicrosoft $UrlTrocaMicrosoft 'trocar senha' })
    $f.Controls.Add($bSite); $y = $bSite.Bottom + (D 8)
    $bEsq = New-Botao 'Esqueci a senha / conta bloqueada' $P $y $Larg
    $bEsq.add_Click({ Open-PaginaMicrosoft $UrlRedefinirMicrosoft 'redefinir senha' })
    $f.Controls.Add($bEsq)

    $nota = New-Rotulo 'Nenhuma senha é enviada pelo Senha AD para a Microsoft: as páginas oficiais abrem no seu navegador.' $P ($bEsq.Bottom + (D 12)) $Larg 8.25 'Regular' $Cor.Suave
    $f.Controls.Add($nota)
    $f.Height = $nota.Bottom + $P
    Set-Centro $f
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    [void]$f.ShowDialog()
    $f.Dispose()
}
#endregion

#region ============================ Senha guardada (DPAPI) e colunas do painel ============================
# A senha de cada conta fica no HKCU criptografada com a DPAPI do Windows (escopo CurrentUser):
# só o seu usuário, nesta máquina, consegue decifrar. A "entropia" amarra cada cifra à sua conta.
function Get-EntropiaConta([string]$Id) { [System.Text.Encoding]::UTF8.GetBytes("SenhaAD|cofre|v1|$Id") }

function Get-HashTexto([string]$t) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { [Convert]::ToBase64String($sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($t))) } finally { $sha.Dispose() }
}

function Set-RevelacaoSenha([string]$Id, [bool]$Revelar) {
    $h = $script:Hub
    Invoke-SomInterface
    if ($Revelar) {
        if (-not (Unlock-Cofre 'revelar a senha')) { return }
        $h.Reveladas[$Id] = (Get-Date).AddSeconds(15)
        Write-Log "Senha revelada: $Id"
    } else { [void]$h.Reveladas.Remove($Id) }
    # enquanto houver senha à mostra, a janela fica fora de prints e gravações de tela
    [SenhaAD.Kit]::ProtegerCaptura($h.Form.Handle, ($h.Reveladas.Count -gt 0))
    Update-TabelaHub -Forcar
}

function Copy-SenhaConta([string]$Id) {
    $txt = $null
    $c = Get-Conta $Id
    if (-not $c -or -not ($c.SenhaCifrada -or $c.SenhaPendente)) { Set-MensagemHub 'Nenhuma senha guardada para esta conta. Informe-a no cadastro.' $Cor.Alerta; return }
    if (-not (Unlock-Cofre 'copiar a senha')) { return }
    try { $txt = Get-SenhaConta $Id } catch {
        Write-Log ("Falha ao decifrar senha de ${Id}: " + (Format-ErroLog $_)) 'ERRO'
        Set-MensagemHub 'Não foi possível decifrar a senha guardada (cofre bloqueado, outro usuário ou outra máquina?).' $Cor.Erro; return
    }
    if (-not $txt) { Set-MensagemHub 'Nenhuma senha guardada para esta conta. Informe-a no cadastro.' $Cor.Alerta; return }
    [System.Windows.Forms.Clipboard]::SetText($txt)
    $script:Hub.Area = @{ Hash = (Get-HashTexto $txt); Ate = (Get-Date).AddSeconds(30) }
    $txt = $null
    Write-Log "Senha copiada: $Id"
    Set-MensagemHub 'Senha copiada. A área de transferência será limpa em 30 segundos.' $Cor.Ok
    $h = $script:Hub
    if ($h.BotaoCopiar) { $h.BotaoCopiar.Text = 'Copiado ' + [char]0x2713; $h.CopiadoAte = (Get-Date).AddSeconds(2) }
}

function Update-SegurancaHub {
    # chamado a cada 1 s: esconde senhas reveladas há mais de 15 s e limpa a área de transferência após 30 s
    $h = $script:Hub
    if (-not $h) { return }
    $agora = Get-Date
    if ((Get-ModoCofre) -ne 'Windows' -and $script:Cofre.AbertoAte -ne [datetime]::MinValue -and $agora -ge $script:Cofre.AbertoAte) { Lock-Cofre 'tempo de inatividade' }
    $vencidas = @($h.Reveladas.Keys | Where-Object { $h.Reveladas[$_] -lt $agora })
    if ($vencidas.Count) { foreach ($id in $vencidas) { [void]$h.Reveladas.Remove($id) }; Set-RevelacaoSenha '' $false }
    if ($h.Area -and $agora -ge $h.Area.Ate) {
        try {
            if ([System.Windows.Forms.Clipboard]::ContainsText() -and (Get-HashTexto ([System.Windows.Forms.Clipboard]::GetText())) -eq $h.Area.Hash) {
                [System.Windows.Forms.Clipboard]::Clear()
            }
        } catch { }
        $h.Area = $null
    }
    if ($h.CopiadoAte -and $agora -ge $h.CopiadoAte) { $h.BotaoCopiar.Text = 'Copiar senha'; $h.CopiadoAte = $null }
    if ($h.TituloAte -and $agora -ge $h.TituloAte) {
        $h.Titulo.Text = if ($h.Mini) { 'Senha AD' } else { $h.TituloNormal }
        $h.Titulo.ForeColor = $Cor.Titulo; $h.TituloAte = $null
    }
}

function Copy-UsuarioConta([string]$Id) {
    $c = Get-Conta $Id
    if (-not $c) { return }
    [System.Windows.Forms.Clipboard]::SetText([string]$c.Usuario)
    Set-MensagemHub "Usuário $($c.Usuario) copiado."
}

function Invoke-CliqueSenha([string]$Id, [int]$Zona) {
    $c = Get-Conta $Id
    if (-not $c) { return }
    if (-not ($c.SenhaCifrada -or $c.SenhaPendente)) { Set-MensagemHub "Nenhuma senha guardada para $($c.Usuario). Selecione a conta, informe a senha no cadastro e clique em ""Adicionar / atualizar""." $Cor.Alerta; return }
    switch ($Zona) {
        2 { Set-RevelacaoSenha $Id (-not $script:Hub.Reveladas.ContainsKey($Id)) }
        1 { Copy-SenhaConta $Id }
    }
}

function Show-MenuLinhaHub([string]$Id) {
    $c = Get-Conta $Id
    if (-not $c) { return }
    $m = New-Object System.Windows.Forms.ContextMenuStrip
    $ativo = Test-MonitorAtivo $Id
    $cab = $m.Items.Add("$($c.Usuario) ($($c.Dominio))"); $cab.Enabled = $false
    $ehMs = ($c.Tipo -eq 'Microsoft')
    if ($ehMs) {
        foreach ($op in @(@('Ativar funções (PIM)…', 'Pim'), @('Trocar senha (página da Microsoft)…', 'Trocar'))) {
            $it = $m.Items.Add($op[0]); $it.Tag = "$Id|$($op[1])"
            $it.add_Click({ $pp = $this.Tag -split '\|', 2; Invoke-AcaoHub $pp[1] $pp[0] })
        }
        $nv = $m.Items.Add('Abrir o navegador desta conta'); $nv.Tag = $Id
        $nv.add_Click({ Open-NavegadorConta (Get-Conta $this.Tag) 'https://myaccount.microsoft.com/' 'minha conta' })
        $lp = $m.Items.Add('Limpar o login guardado deste navegador…'); $lp.Tag = $Id
        $lp.add_Click({ Clear-NavegadorConta (Get-Conta $this.Tag) })
    }
    $opsAD = if ($ehMs) { @() } else { @(
        @($(if ($ativo) { 'Verificar agora' } else { 'Iniciar monitor e verificar' }), 'Verificar'),
        @('Parar monitor', 'Parar'), @('Alterar senha', 'Trocar')) }
    foreach ($op in $opsAD) {
        $it = $m.Items.Add($op[0]); $it.Tag = "$Id|$($op[1])"
        if ($op[1] -eq 'Parar' -and -not $ativo) { $it.Enabled = $false }
        $it.add_Click({ $pp = $this.Tag -split '\|', 2; Invoke-AcaoHub $pp[1] $pp[0] })
    }
    $ed = $m.Items.Add($(if ($ehMs) { 'Editar detalhes (senha, etiqueta)…' } else { 'Editar detalhes (controlador, runas, senha, etiqueta)…' })); $ed.Tag = $Id; $ed.add_Click({ Open-Cadastro $this.Tag })
    Add-MenuEtiqueta $m $Id
    $rm = $m.Items.Add('Remover conta'); $rm.Tag = $Id; $rm.add_Click({ Invoke-AcaoHub 'Remover' $this.Tag })
    [void]$m.Items.Add('-')
    if ($c.SenhaCifrada -or $c.SenhaPendente) {
        $rev = $script:Hub.Reveladas.ContainsKey($Id)
        $i1 = $m.Items.Add($(if ($rev) { 'Ocultar senha' } else { 'Revelar senha (15 s)' })); $i1.Tag = $Id
        $i1.add_Click({ Set-RevelacaoSenha $this.Tag (-not $script:Hub.Reveladas.ContainsKey($this.Tag)) })
        $i2 = $m.Items.Add('Copiar senha  (Ctrl+C)'); $i2.Tag = $Id; $i2.add_Click({ Copy-SenhaConta $this.Tag })
        $i4 = $m.Items.Add('Copiar usuário  (Ctrl+B)'); $i4.Tag = $Id; $i4.add_Click({ Copy-UsuarioConta $this.Tag })
        [void]$m.Items.Add('-')
        $i3 = $m.Items.Add('Remover senha guardada'); $i3.Tag = $Id
        $i3.add_Click({
            $cc = Get-Conta $this.Tag
            if (Show-Confirmacao 'Remover senha guardada' "Apagar a senha guardada de $($cc.Usuario)? A conta continua cadastrada e monitorada." 2 'Remover') {
                Save-SenhaConta $this.Tag $null; [void]$script:Hub.Reveladas.Remove($this.Tag)
                Set-MensagemHub "Senha guardada de $($cc.Usuario) removida."
                Update-TabelaHub -Forcar
            }
        })
    } else {
        $v = $m.Items.Add('Nenhuma senha guardada (informe no cadastro)'); $v.Enabled = $false
    }
    $m.Show([System.Windows.Forms.Cursor]::Position)
}

# ---------- Colunas: largura, ordem e visibilidade, lembradas entre aberturas ----------
$ColunasFixas = 'Monitorar', 'Usuario', 'Acoes'

function Get-ConfigColunas {
    $k = Join-Path $ChaveReg 'Colunas'
    $r = @{}
    if (-not (Test-Path $k)) { return $r }
    foreach ($p in (Get-ItemProperty $k).PSObject.Properties) {
        if ($p.Name -like 'PS*') { continue }
        if ("$($p.Value)" -match '^(\d+);(\d+);([01])$') { $r[$p.Name] = @{ Indice = [int]$Matches[1]; Peso = [int]$Matches[2] / 10.0; Visivel = ($Matches[3] -eq '1') } }
    }
    return $r
}

function Save-ConfigColunas {
    $h = $script:Hub
    if (-not $h -or -not $h.Grade) { return }
    $k = Join-Path $ChaveReg 'Colunas'
    if (-not (Test-Path $k)) { New-Item $k -Force | Out-Null }
    foreach ($col in $h.Grade.Columns) {
        $vis = if ($h.ColunasUsuario.ContainsKey($col.Name)) { [bool]$h.ColunasUsuario[$col.Name] } else { $true }
        Set-ItemProperty $k -Name $col.Name -Value ('{0};{1};{2}' -f $col.DisplayIndex, [int][math]::Round($col.FillWeight * 10), [int]$vis)
    }
}

function Restore-ColunasHub([switch]$Padrao) {
    $h = $script:Hub; $g = $h.Grade
    $cfg = if ($Padrao) { @{} } else { Get-ConfigColunas }
    foreach ($col in $g.Columns) {
        $col.FillWeight = if ($cfg.ContainsKey($col.Name) -and $cfg[$col.Name].Peso -ge 5) { $cfg[$col.Name].Peso } else { $h.PesosPadrao[$col.Name] }
        $h.ColunasUsuario[$col.Name] = if ($col.Name -in $ColunasFixas) { $true } elseif ($cfg.ContainsKey($col.Name)) { $cfg[$col.Name].Visivel } else { $true }
    }
    # ordem: aplica do menor para o maior índice salvo; colunas novas vão para o fim
    $ordem = @($g.Columns | Sort-Object { if ($cfg.ContainsKey($_.Name)) { $cfg[$_.Name].Indice } else { 1000 + $_.Index } })
    for ($i = 0; $i -lt $ordem.Count; $i++) { $ordem[$i].DisplayIndex = $i }
    if ($Padrao) { Remove-Item (Join-Path $ChaveReg 'Colunas') -Recurse -Force -ErrorAction SilentlyContinue }
    $a = $g.Columns['Acoes']; if ($a) { $a.DisplayIndex = $g.Columns.Count - 1 }   # ações sempre à direita
}

function Show-MenuColunas {
    $h = $script:Hub; $g = $h.Grade
    $m = New-Object System.Windows.Forms.ContextMenuStrip
    $t = $m.Items.Add('Colunas visíveis'); $t.Enabled = $false
    foreach ($col in @($g.Columns | Sort-Object DisplayIndex)) {
        if ($col.Name -in $ColunasFixas) { continue }
        $it = New-Object System.Windows.Forms.ToolStripMenuItem($col.HeaderText)
        $it.Checked = [bool]$h.ColunasUsuario[$col.Name]
        $it.Tag = $col.Name
        $it.add_Click({ $script:Hub.ColunasUsuario[$this.Tag] = -not [bool]$script:Hub.ColunasUsuario[$this.Tag]; Update-LayoutHub; Save-ConfigColunas })
        [void]$m.Items.Add($it)
    }
    [void]$m.Items.Add('-')
    [void]$m.Items.Add('Restaurar colunas padrão', $null, { Restore-ColunasHub -Padrao; Update-LayoutHub; Set-MensagemHub 'Colunas restauradas ao padrão.' })
    $m.Show([System.Windows.Forms.Cursor]::Position)
}
#endregion

function Show-Hub {
    Initialize-Contas
    Start-Bandeja
    $script:Pref = Get-Preferencias
    $script:DialogoAberto = $true    # no painel, o link "aqui" do aviso de teste não abre outra janela

    # Ícones da barra de título (Segoe MDL2 Assets no Windows 10/11; texto simples como reserva)
    $script:FonteGlifos = $null
    $fg = New-Object System.Drawing.Font('Segoe MDL2 Assets', 9)
    if ($fg.Name -eq 'Segoe MDL2 Assets') { $script:FonteGlifos = $fg }

    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 16
    $f.Redimensionavel = $true; $f.Composto = $false   # pintura em lote (WM_SETREDRAW) é mais fluida que WS_EX_COMPOSITED
    $f.Grip = D 7; $f.AlturaTitulo = D 46
    $f.ShowInTaskbar = $true; $f.Text = 'Senha AD - Contas'
    try { $f.Icon = [SenhaAD.Kit]::ToIcon([SenhaAD.Kit]::Simbolo(1, 32)) } catch { }

    # Tamanho: o último usado (se ainda couber em algum monitor) ou proporcional à tela atual.
    $wa = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Cursor]::Position).WorkingArea
    # 3.16.0: altura mínima bem menor (antes 580) — com poucas contas, o usuário consegue encolher a janela
    # de verdade, em vez de ficar preso a uma altura fixa com espaço vazio sobrando abaixo da tabela.
    $f.MinimumSize = New-Object System.Drawing.Size([math]::Min((D 440), $wa.Width - (D 20)), [math]::Min((D 300), $wa.Height - (D 20)))
    $geo = Get-GeometriaHub
    if ($geo) {
        $f.Bounds = $geo.Ret
    } else {
        $lw = [int][math]::Min($wa.Width - (D 40), [math]::Max((D 680), [math]::Min((D 1120), $wa.Width * 0.62)))
        $lh = [int][math]::Min($wa.Height - (D 40), [math]::Max((D 620), [math]::Min((D 920), $wa.Height * 0.84)))
        $f.Size = New-Object System.Drawing.Size($lw, $lh)
        $f.Location = New-Object System.Drawing.Point(($wa.Left + [int](($wa.Width - $lw) / 2)), ($wa.Top + [int](($wa.Height - $lh) / 2)))
    }

    $h = @{ Form = $f; Montando = $true; Assinatura = $null; Carregando = $false; Selecionado = $null }
    $script:Hub = $h

    # Cabeçalho
    $ico = New-Object SenhaAD.IconePassante
    $ico.Size = New-Object System.Drawing.Size((D 30), (D 30)); $ico.SizeMode = 'Zoom'; $ico.BackColor = [System.Drawing.Color]::Transparent
    $ico.Image = [SenhaAD.Kit]::Simbolo(1, (D 60))
    $tit = New-Object SenhaAD.RotuloPassante
    $tit.Text = 'Senha AD · Contas monitoradas'; $tit.AutoEllipsis = $true
    $tit.Font = New-Object System.Drawing.Font('Segoe UI', 12.5, [System.Drawing.FontStyle]::Bold)
    $tit.ForeColor = $Cor.Titulo; $tit.BackColor = [System.Drawing.Color]::Transparent
    $h.TituloAltura = [System.Windows.Forms.TextRenderer]::MeasureText('Ag', $tit.Font).Height + (D 2)
    $h.GlifoMaximizar = if ($script:FonteGlifos) { [string][char]0xE922 } else { [string][char]0x25A1 }
    $h.GlifoRestaurar = if ($script:FonteGlifos) { [string][char]0xE923 } else { [string][char]0x2750 }
    $bFechar = New-BotaoJanela ([string][char]0xE8BB) ([string][char]0x00D7) 'Fechar'
    $bMax    = New-BotaoJanela $h.GlifoMaximizar $h.GlifoMaximizar 'Maximizar'
    $bMin    = New-BotaoJanela ([string][char]0xE921) ([string][char]0x2013) 'Minimizar'
    $h.GlifoMini   = if ($script:FonteGlifos) { [string][char]0xE73F } else { [string][char]0x25AB }   # "voltar à janela" = encolher
    $h.GlifoNormal = if ($script:FonteGlifos) { [string][char]0xE740 } else { [string][char]0x25A2 }   # "tela cheia" = expandir
    $bMini   = New-BotaoJanela $h.GlifoMini $h.GlifoMini 'Mini'
    $tip = New-Object System.Windows.Forms.ToolTip
    $tip.SetToolTip($bMini, 'Miniatura / painel completo'); $tip.SetToolTip($bMin, 'Minimizar'); $tip.SetToolTip($bMax, 'Maximizar / restaurar'); $tip.SetToolTip($bFechar, 'Fechar')
    $bNova = New-Botao '+  Nova conta' 0 0 (D 136) -Primario
    $bNova.add_Click({ Open-Cadastro })
    # Barra de título (padrão Teams/VS Code/GitHub Desktop): ícones discretos à direita, perto dos botões da janela.
    # Ordem: [atualizar, só quando há versão] [sino] [configurações] [mais] | [miniatura] [–] [□] [×]
    $novoIcone = {
        param($Nome)
        $b = New-Object SenhaAD.IconButton
        $b.Icone = $Nome; $b.Radius = D 6; $b.Size = New-Object System.Drawing.Size((D 36), (D 30))
        $b.Fill = $Cor.Fundo; $b.FillHover = [System.Drawing.Color]::FromArgb(62, 62, 62); $b.CorIcone = [System.Drawing.Color]::FromArgb(205, 205, 205)
        $b
    }
    $bEngr = & $novoIcone 'engrenagem'
    $bEngr.add_Click({ Show-MenuConfiguracoes })
    $bMais = & $novoIcone 'mais'
    $bMais.add_Click({ Show-MenuFerramentas })
    $bAtu = & $novoIcone 'atualizar'
    $bAtu.CorIcone = [System.Drawing.Color]::FromArgb(150, 190, 255)
    $bAtu.add_Click({ Show-MenuAtualizar })
    $bSino = & $novoIcone 'sino'
    $bSino.add_Click({ Show-CentralNotificacoes })
    $sepJanela = New-Object System.Windows.Forms.Panel
    $sepJanela.Size = New-Object System.Drawing.Size(1, (D 18)); $sepJanela.BackColor = $Cor.Linha
    $f.Controls.Add($sepJanela)
    $tip.SetToolTip($bNova, 'Cadastrar uma nova conta'); $tip.SetToolTip($bEngr, 'Configurações: avisos, atualizações, cofre')
    $tip.SetToolTip($bMais, 'Mais: cofre, backup, diagnóstico e novidades')
    $tip.SetToolTip($bAtu, 'Atualizações: procurar agora, instalar ou aplicar um pacote .zip')
    $tip.SetToolTip($bSino, 'Notificações')
    $h.NovaConta = $bNova; $h.Engrenagem = $bEngr; $h.Ferramentas = $bMais; $h.Dicas = $tip; $h.Atualizar = $bAtu; $h.Sino = $bSino; $h.SepJanela = $sepJanela; $h.AtualizarVisivel = $false
    $f.Controls.AddRange(@($ico, $tit, $bFechar, $bMax, $bMin, $bMini, $bNova, $bEngr, $bAtu, $bSino, $bMais))
    $h.SubTexto = 'Cadastre usuários e domínios do Active Directory e escolha quais o sistema deve verificar. Cada conta ligada em "Monitorar" abre sua própria sessão runas /netonly.'
    $sub = New-Rotulo $h.SubTexto 0 0 (D 400) 9.75 'Regular' $Cor.Texto
    $f.Controls.Add($sub)

    # Cadastro
    $sec1 = New-Rotulo 'NOVA CONTA' 0 0 (D 300) 8.25 'Bold' $Cor.Suave
    $f.Controls.Add($sec1)
    $cU = New-Campo 'Usuário' 0 0 (D 160) $f
    $cD = New-Campo 'Domínio' 0 0 (D 160) $f
    $cC = New-Campo 'Controlador (opcional)' 0 0 (D 160) $f
    $cR = New-Campo 'Usuário no runas (opcional)' 0 0 (D 160) $f
    $cS = New-Campo 'Senha (opcional, criptografada)' 0 0 (D 160) $f -Senha
    $cE = New-Campo 'Etiqueta (opcional)' 0 0 (D 160) $f
    foreach ($c in $cU, $cD, $cE, $cC, $cR, $cS) { $c.Rotulo.AutoEllipsis = $true }
    $h.AlturaCampo = $cU.Rotulo.Height + (D 4) + (D 36)
    $bSalvarConta = New-Botao 'Adicionar conta' 0 0 (D 170) -Primario
    $bLimpar = New-Botao 'Cancelar' 0 0 (D 110)
    $msg = New-Rotulo ' ' 0 0 (D 200) 9 'Regular' $Cor.Suave
    $msg.AutoEllipsis = $true
    $f.Controls.AddRange(@($bSalvarConta, $bLimpar, $msg))

    # Tabela
    $sec2 = New-Rotulo 'CONTAS' 0 0 (D 170) 8.25 'Bold' $Cor.Suave
    $f.Controls.Add($sec2)
    $pnBusca = New-Object SenhaAD.RoundPanel
    $pnBusca.Radius = D 8; $pnBusca.Fill = $Cor.Campo; $pnBusca.BackColor = $Cor.Campo
    $pnBusca.Size = New-Object System.Drawing.Size((D 230), (D 32))
    $tbBusca = New-Object System.Windows.Forms.TextBox
    $tbBusca.BorderStyle = 'None'; $tbBusca.BackColor = $Cor.Campo; $tbBusca.ForeColor = $Cor.Titulo
    $tbBusca.Font = New-Object System.Drawing.Font('Segoe UI', 9.75)
    $tbBusca.Location = New-Object System.Drawing.Point((D 30), [int](((D 32) - $tbBusca.PreferredHeight) / 2)); $tbBusca.Width = (D 230) - (D 40)
    $lupa = New-Object System.Windows.Forms.Label
    $lupa.Text = $(if ($script:FonteGlifos) { [string][char]0xE721 } else { [string][char]0x2315 })
    $lupa.Font = $(if ($script:FonteGlifos) { New-Object System.Drawing.Font('Segoe MDL2 Assets', 9) } else { New-Object System.Drawing.Font('Segoe UI Symbol', 9) })
    $lupa.ForeColor = $Cor.Suave; $lupa.BackColor = $Cor.Campo; $lupa.TextAlign = 'MiddleCenter'
    $lupa.Location = New-Object System.Drawing.Point((D 6), 0); $lupa.Size = New-Object System.Drawing.Size((D 22), (D 32))
    $lupa.Cursor = [System.Windows.Forms.Cursors]::Hand
    # 3.17.0: a lupa agora abre o histórico de buscas e filtros rápidos (status:/etiqueta:).
    $lupa.add_Click({ Show-MenuBusca })
    $dicaBusca = New-Object System.Windows.Forms.Label
    $dicaBusca.Text = 'Buscar  (Ctrl+F)'; $dicaBusca.ForeColor = [System.Drawing.Color]::FromArgb(120, 120, 120); $dicaBusca.BackColor = $Cor.Campo
    $dicaBusca.Font = $tbBusca.Font; $dicaBusca.AutoSize = $true
    $dicaBusca.Location = New-Object System.Drawing.Point(($tbBusca.Left - (D 2)), $tbBusca.Top)
    $dicaBusca.add_Click({ $script:Hub.CaixaBusca.Focus() })
    $pnBusca.Controls.AddRange(@($lupa, $tbBusca, $dicaBusca)); $dicaBusca.BringToFront()
    $tbBusca.add_TextChanged({ $script:Hub.DicaBusca.Visible = -not $this.Text; Update-TabelaHub -Forcar })
    $tbBusca.add_Enter({ $this.Parent.Borda = $Cor.Foco; $this.Parent.Invalidate(); $script:Hub.DicaBusca.Visible = $false })
    $tbBusca.add_Leave({ $this.Parent.Borda = [System.Drawing.Color]::Empty; $this.Parent.Invalidate(); $script:Hub.DicaBusca.Visible = -not $this.Text; Add-HistoricoBusca $this.Text })
    $tbBusca.add_KeyDown({ if ($_.KeyCode -eq 'Enter') { Add-HistoricoBusca $this.Text; $_.Handled = $true; $_.SuppressKeyPress = $true } })
    # 3.17.0: não é mais um botão na barra — fica fora da tela, só como estado/âncora para Show-MenuFiltroEtiqueta.
    $bFiltro = New-Botao ('Etiquetas ' + [char]0x25BE) (D -500) (D -500) (D 150)
    $bFiltro.Height = D 32; $bFiltro.TabStop = $false
    $f.Controls.AddRange(@($pnBusca, $bFiltro))
    $h.Busca = $pnBusca; $h.CaixaBusca = $tbBusca; $h.DicaBusca = $dicaBusca; $h.Filtro = $bFiltro; $h.FiltroEtiqueta = ''
    $h.Ordem = Get-OrdemHub
    $caixa = New-Object SenhaAD.RoundPanel
    $caixa.Radius = D 12; $caixa.Fill = $Cor.Cartao; $caixa.BackColor = $Cor.Cartao
    $caixa.Padding = New-Object System.Windows.Forms.Padding((D 8))
    $f.Controls.Add($caixa)

    $g = New-Object System.Windows.Forms.DataGridView
    $g.Dock = 'Fill'
    $g.BackgroundColor = $Cor.Cartao; $g.BorderStyle = 'None'; $g.GridColor = $Cor.Linha
    $g.CellBorderStyle = 'SingleHorizontal'
    $g.EnableHeadersVisualStyles = $false
    $g.ColumnHeadersBorderStyle = 'None'
    $g.ColumnHeadersHeightSizeMode = 'DisableResizing'
    $g.ColumnHeadersHeight = D 34
    $g.ColumnHeadersDefaultCellStyle.BackColor = $Cor.Cartao
    $g.ColumnHeadersDefaultCellStyle.ForeColor = $Cor.Suave
    $g.ColumnHeadersDefaultCellStyle.SelectionBackColor = $Cor.Cartao
    $g.ColumnHeadersDefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 8.75, [System.Drawing.FontStyle]::Bold)
    $g.ColumnHeadersDefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding((D 6), 0, 0, 0)
    $g.DefaultCellStyle.BackColor = $Cor.Cartao
    $g.DefaultCellStyle.ForeColor = $Cor.Texto
    $g.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(68, 68, 68)
    $g.DefaultCellStyle.SelectionForeColor = $Cor.Titulo
    $g.DefaultCellStyle.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
    $g.DefaultCellStyle.Padding = New-Object System.Windows.Forms.Padding((D 6), 0, 0, 0)
    $g.DefaultCellStyle.WrapMode = 'False'
    $g.RowTemplate.Height = D 40
    $g.RowHeadersVisible = $false
    $g.AllowUserToAddRows = $false; $g.AllowUserToDeleteRows = $false
    $g.AllowUserToResizeRows = $false
    $g.AllowUserToResizeColumns = $true    # arraste a divisória entre os títulos
    $g.AllowUserToOrderColumns = $true     # arraste um título para reordenar
    [SenhaAD.SenhaCell]::Botao = D 26
    $g.SelectionMode = 'FullRowSelect'; $g.MultiSelect = $false
    $g.AutoSizeColumnsMode = 'Fill'
    $g.ScrollBars = 'Both'   # rolagem horizontal só aparece se nem as colunas fixas couberem
    $g.ClipboardCopyMode = 'Disable'   # Ctrl+C é tratado abaixo (copia a senha, não o texto da célula)

    $colMon = New-Object SenhaAD.ToggleColumn
    $colMon.Name = 'Monitorar'; $colMon.HeaderText = 'Monitorar'; $colMon.FillWeight = 62; $colMon.ReadOnly = $true; $colMon.MinimumWidth = D 60
    [void]$g.Columns.Add($colMon)
    foreach ($def in @(@('Usuario', 'Usuário', 105, 80), @('Dominio', 'Domínio', 105, 90))) {
        $i = $g.Columns.Add($def[0], $def[1]); $g.Columns[$i].FillWeight = $def[2]; $g.Columns[$i].MinimumWidth = D $def[3]
        $g.Columns[$i].ReadOnly = $false   # edição direta: clique no usuário ou no domínio
    }
    $colEt = New-Object SenhaAD.EtiquetaColumn
    $colEt.Name = 'Etiqueta'; $colEt.HeaderText = 'Etiqueta'; $colEt.FillWeight = 80; $colEt.MinimumWidth = D 90; $colEt.ReadOnly = $true
    [void]$g.Columns.Add($colEt)
    $colSenha = New-Object SenhaAD.SenhaColumn
    $colSenha.Name = 'Senha'; $colSenha.HeaderText = 'Senha'; $colSenha.FillWeight = 120; $colSenha.MinimumWidth = D 140; $colSenha.ReadOnly = $true
    [void]$g.Columns.Add($colSenha)
    foreach ($def in @(@('UltimaTroca', 'Última troca', 82, 88), @('Vencimento', 'Vencimento', 82, 88))) {
        $i = $g.Columns.Add($def[0], $def[1]); $g.Columns[$i].FillWeight = $def[2]; $g.Columns[$i].MinimumWidth = D $def[3]; $g.Columns[$i].ReadOnly = $true
    }
    $colPro = New-Object SenhaAD.ProgressColumn
    $colPro.Name = 'Validade'; $colPro.HeaderText = 'Validade restante'; $colPro.FillWeight = 175; $colPro.MinimumWidth = D 112; $colPro.ReadOnly = $true
    [void]$g.Columns.Add($colPro)
    $i = $g.Columns.Add('Situacao', 'Situação'); $g.Columns[$i].FillWeight = 130; $g.Columns[$i].MinimumWidth = D 100; $g.Columns[$i].ReadOnly = $true
    [SenhaAD.AcoesCell]::Slot = D 30
    $colAc = New-Object SenhaAD.AcoesColumn
    $colAc.Name = 'Acoes'; $colAc.HeaderText = 'Ações'; $colAc.ReadOnly = $true
    $colAc.AutoSizeMode = 'None'; $colAc.Resizable = 'False'                     # largura exata dos 4 ícones
    $colAc.MinimumWidth = [SenhaAD.AcoesCell]::Largura(); $colAc.Width = [SenhaAD.AcoesCell]::Largura()
    $colAc.HeaderCell.Style.Alignment = 'MiddleCenter'
    $colAc.HeaderCell.Style.Padding = New-Object System.Windows.Forms.Padding(0)
    [void]$g.Columns.Add($colAc)
    $g.EditMode = 'EditProgrammatically'
    $g.ShowCellToolTips = $true
    # nenhuma falha de formatação de célula derruba a tabela nem abre a caixa padrão do .NET
    $g.add_DataError({ $_.ThrowException = $false; Write-Log ("Tabela: erro de dados na coluna $($_.ColumnIndex), linha $($_.RowIndex): " + $_.Exception.Message) 'AVISO' })
    foreach ($col in $g.Columns) { $col.SortMode = $(if ($col.Name -in $ColunasOrdenaveis) { 'Programmatic' } else { 'NotSortable' }) }
    $caixa.Controls.Add($g)
    $h.Grade = $g
    $h.PesosPadrao = @{}; foreach ($col in $g.Columns) { $h.PesosPadrao[$col.Name] = $col.FillWeight }
    $h.ColunasUsuario = @{}; $h.Reveladas = @{}; $h.Area = $null
    Restore-ColunasHub

    $vazio = New-Rotulo 'Nenhuma conta cadastrada. Clique em "+ Nova conta" para começar.' 0 0 (D 400) 9.75 'Regular' $Cor.Suave
    $vazio.BackColor = $Cor.Cartao; $vazio.TextAlign = 'MiddleCenter'
    $caixa.Controls.Add($vazio); $vazio.BringToFront(); $vazio.Visible = $false

    $botoesAcao = @()
    $h.LegendaTexto = 'Clique no usuário ou no domínio para editar; no título de uma coluna para ordenar. Ações de cada conta: play = verificar agora (ou iniciar o monitor), pause = parar, cadeado com seta = renovar a senha, X = remover. * no vencimento = o AD informa outra data (passe o mouse). Senha: o olho revela por 15 s; o ícone ao lado copia (também Ctrl+C ou duplo clique). Botão direito na linha: mais opções; no cabeçalho da tabela: colunas. Barra de validade: verde = sadia, âmbar = atenção, vermelho = urgente.'
    $leg = New-Rotulo $h.LegendaTexto 0 0 (D 400) 8.75 'Regular' $Cor.Suave
    $h.VersaoTexto = "Senha AD $VersaoApp  ·  arraste as bordas para redimensionar; duplo clique no título maximiza; o botão ao lado do minimizar alterna a miniatura"
    $verLbl = New-Rotulo $h.VersaoTexto 0 0 (D 400) 8.25 'Regular' ([System.Drawing.Color]::FromArgb(110, 110, 110))
    $f.Controls.AddRange(@($leg, $verLbl))

    # 3.18.0: barra de progresso grande no rodapé, no lugar da faixa de pontos (achada confusa/poluída). Acompanha
    # a largura da janela; cinza e parada quando não há nada em andamento, preenche de forma previsível durante
    # uma operação (iniciar monitor, verificar, trocar senha), como o indicador de uma transferência do Windows.
    $trilhoProg = New-Object SenhaAD.RoundPanel
    $trilhoProg.Radius = D 5; $trilhoProg.Fill = [System.Drawing.Color]::FromArgb(55, 55, 58); $trilhoProg.BackColor = $f.BackColor
    $trilhoProg.Height = D 10
    $barraProg = New-Object SenhaAD.RoundPanel
    $barraProg.Radius = D 5; $barraProg.Fill = [System.Drawing.Color]::FromArgb(96, 165, 250); $barraProg.BackColor = $trilhoProg.Fill
    $barraProg.Location = New-Object System.Drawing.Point(0, 0); $barraProg.Height = D 10; $barraProg.Width = 0
    $trilhoProg.Controls.Add($barraProg)
    $f.Controls.Add($trilhoProg)
    $h.BarraProgresso = $trilhoProg; $h.BarraProgressoPreench = $barraProg
    $h.ProgPct = 0.0; $h.ProgOperacao = $false
    $h.TimerProgresso = New-Object System.Windows.Forms.Timer
    $h.TimerProgresso.Interval = 60
    $h.TimerProgresso.add_Tick({
        $hh = $script:Hub
        if ($hh.ProgOperacao) {
            $decorrido = ((Get-Date) - $hh.ProgInicio).TotalSeconds
            if ($decorrido -ge $hh.ProgDuracaoEstimada) {
                $hh.ProgOperacao = $false; $hh.ProgPct = 1.0; $hh.ProgFimEm = (Get-Date).AddMilliseconds(500)
            } else {
                $hh.ProgPct = [math]::Min(0.97, $decorrido / $hh.ProgDuracaoEstimada)
                $hh.Mensagem.Text = '{0}  {1}%' -f $hh.ProgTextoBase, [int]([math]::Round($hh.ProgPct * 100))
            }
            Update-BarraProgresso
        } elseif ($hh.ProgFimEm -and (Get-Date) -lt $hh.ProgFimEm) {
            # segura em 100% por um instante antes de recolher
        } elseif ($hh.ProgPct -gt 0.001) {
            $hh.ProgPct = [math]::Max(0.0, $hh.ProgPct - 0.1)
            Update-BarraProgresso
        } else {
            $hh.ProgPct = 0.0
            $this.Stop()
        }
    })

    # Faixa do rodapé: "nova versão disponível" em tempo real + Atualizar agora
    $faixa = New-Object SenhaAD.RoundPanel
    $faixa.Radius = D 10; $faixa.Fill = [System.Drawing.Color]::FromArgb(28, 44, 70); $faixa.Borda = [System.Drawing.Color]::FromArgb(59, 130, 246)
    $faixa.BackColor = $f.BackColor; $faixa.Visible = $false
    $icF = New-Object System.Windows.Forms.PictureBox
    $icF.Size = New-Object System.Drawing.Size((D 20), (D 20)); $icF.BackColor = $faixa.Fill
    $icF.Image = [SenhaAD.Kit]::IconeCampo('atualizar', (D 20), [System.Drawing.Color]::FromArgb(150, 190, 255))
    $txF = New-Object System.Windows.Forms.Label
    $txF.AutoSize = $false; $txF.AutoEllipsis = $true; $txF.TextAlign = 'MiddleLeft'; $txF.BackColor = $faixa.Fill
    $txF.ForeColor = [System.Drawing.Color]::White; $txF.Font = New-Object System.Drawing.Font('Segoe UI', 9.25, [System.Drawing.FontStyle]::Bold)
    $lkF = New-Object System.Windows.Forms.Label
    $lkF.Text = 'Ver novidades'; $lkF.AutoSize = $true; $lkF.BackColor = $faixa.Fill; $lkF.Cursor = [System.Windows.Forms.Cursors]::Hand
    $lkF.ForeColor = [System.Drawing.Color]::FromArgb(150, 190, 255); $lkF.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Underline)
    $btF = New-Botao 'Atualizar agora' 0 0 (D 140) -Primario
    $btF.Height = D 30
    $faixa.Controls.AddRange(@($icF, $txF, $lkF, $btF))
    $f.Controls.Add($faixa)
    $h.FaixaAtu = $faixa; $h.FaixaIcone = $icF; $h.FaixaTexto = $txF; $h.FaixaLink = $lkF; $h.FaixaBotao = $btF; $h.FaixaVisivel = $false
    $lkF.add_Click({ $m = $script:Hub.FaixaManifesto; if ($m) { $e = Show-AtualizacaoDisponivel $m (Get-ConfigAtualizacao).Canal 'Painel'; if ($e -eq 'Agora') { Invoke-InstalarAtualizacaoAgora 'Painel' } elseif ($e -in 'Pular', 'Adiar') { Set-FaixaAtualizacao $null } } })
    $btF.add_Click({ Start-AtualizacaoFaixa })

    $h.Icone = $ico; $h.Titulo = $tit; $h.BotoesJanela = @($bFechar, $bMax, $bMin, $bMini); $h.Maximizar = $bMax
    $h.BotaoMini = $bMini; $h.TituloNormal = $tit.Text; $h.MinimoNormal = $f.MinimumSize; $h.Mini = $false
    [SenhaAD.Kit]::DuploBuffer($g)
    $h.Sub = $sub; $h.Sec1 = $sec1; $h.Campos = @($cU, $cD, $cE, $cC, $cR, $cS)
    $h.Usuario = $cU.Caixa; $h.Dominio = $cD.Caixa; $h.Controlador = $cC.Caixa; $h.Runas = $cR.Caixa; $h.Senha = $cS.Caixa; $h.EtiquetaCampo = $cE.Caixa
    $h.Salvar = $bSalvarConta; $h.Limpar = $bLimpar; $h.Mensagem = $msg; $h.Sec2 = $sec2
    $h.Caixa = $caixa; $h.Grade = $g; $h.Vazio = $vazio; $h.Acoes = $botoesAcao; $h.Legenda = $leg; $h.Versao = $verLbl
    # controles que só existem no painel completo (somem na miniatura)
    $h.SoNormal = @($bNova, $bEngr, $bSino, $bMais, $sepJanela, $pnBusca, $bFiltro, $sub, $sec1, $bSalvarConta, $bLimpar, $msg, $sec2, $leg, $verLbl, $trilhoProg) + $botoesAcao +
                  @($h.Campos | ForEach-Object { $_.Rotulo; $_.Painel })

    # Toggle "Monitorar": liga = inicia o monitor (pede a senha no runas); desliga = para o monitor.
    $g.add_CellClick({
        if ($_.RowIndex -lt 0) { return }
        $nome = $this.Columns[$_.ColumnIndex].Name
        if ($_.ColumnIndex -eq 0) { $cel = $this.Rows[$_.RowIndex].Cells[0]; $cel.Value = -not [bool]$cel.Value }   # dispara CellValueChanged
        elseif ($nome -in 'Usuario', 'Dominio' -and -not $script:Hub.Mini) { [void]$this.BeginEdit($true) }       # edição direta
    })
    # Edição direta do usuário/domínio
    $h.TimerRefresh = New-Object System.Windows.Forms.Timer
    $h.TimerRefresh.Interval = 30
    $h.TimerRefresh.add_Tick({ $this.Stop(); Update-TabelaHub -Forcar })
    $g.add_EditingControlShowing({
        $_.Control.BackColor = $Cor.Campo; $_.Control.ForeColor = $Cor.Titulo
        if ($_.Control -is [System.Windows.Forms.TextBox]) { $_.Control.BorderStyle = 'None' }
    })
    $g.add_CellBeginEdit({ $script:Hub.EdicaoOriginal = [string]$this.Rows[$_.RowIndex].Cells[$_.ColumnIndex].Value })
    $g.add_CellEndEdit({
        $hh = $script:Hub
        $nome = $this.Columns[$_.ColumnIndex].Name
        if ($nome -notin 'Usuario', 'Dominio') { return }
        $row = $this.Rows[$_.RowIndex]
        $novo = ([string]$row.Cells[$_.ColumnIndex].Value).Trim()
        if ($novo -ceq $hh.EdicaoOriginal) { return }
        $c = Get-Conta $row.Tag
        if (-not $c) { return }
        $u = if ($nome -eq 'Usuario') { $novo } else { $c.Usuario }
        $d = if ($nome -eq 'Dominio') { $novo } else { $c.Dominio }
        $r = Rename-Conta $c.Id $u $d
        if ($r.Ok) { $hh.Selecionado = $r.NovoId; Set-MensagemHub $r.Msg $Cor.Ok } else { Set-MensagemHub $r.Msg $Cor.Erro }
        $hh.Assinatura = $null
        $hh.TimerRefresh.Start()   # recarrega fora do evento (evita reentrada na grade)
    })
    # Coluna Senha: olho = revelar/ocultar (15 s), dois quadrados = copiar; botão direito na linha = menu
    $g.add_CellMouseClick({
        if ($_.RowIndex -lt 0) { return }
        $id = $this.Rows[$_.RowIndex].Tag
        if ($_.Button -eq 'Right') { Show-MenuLinhaHub $id; return }
        if ($this.Columns[$_.ColumnIndex].Name -eq 'Acoes') {
            $z = [SenhaAD.AcoesCell]::Zona($_.X, $this.Columns[$_.ColumnIndex].Width)
            if ($z -gt 0) { Invoke-AcaoLinha $id $z }
            return
        }
        if ($this.Columns[$_.ColumnIndex].Name -eq 'Senha') {
            $zona = [SenhaAD.SenhaCell]::Zona($_.X, $this.Columns[$_.ColumnIndex].Width)
            if ($zona -gt 0) { Invoke-CliqueSenha $id $zona }
            return
        }
        if ($this.Columns[$_.ColumnIndex].Name -eq 'Etiqueta') { Show-MenuEtiquetaLinha $id }
    })
    $g.add_CellMouseMove({
        $ev = $_
        $cur = [System.Windows.Forms.Cursors]::Default
        $hl = -1; $hz = 0
        if ($ev.RowIndex -ge 0) {
            $nome = $this.Columns[$ev.ColumnIndex].Name
            if ($nome -eq 'Senha') { if ([SenhaAD.SenhaCell]::Zona($ev.X, $this.Columns[$ev.ColumnIndex].Width) -gt 0) { $cur = [System.Windows.Forms.Cursors]::Hand } }
            elseif ($nome -eq 'Monitorar') { $cur = [System.Windows.Forms.Cursors]::Hand }
            elseif ($nome -eq 'Etiqueta') { $cur = [System.Windows.Forms.Cursors]::Hand }
            elseif ($nome -eq 'Acoes') { $hz = [SenhaAD.AcoesCell]::Zona($ev.X, $this.Columns[$ev.ColumnIndex].Width); if ($hz -gt 0) { $cur = [System.Windows.Forms.Cursors]::Hand; $hl = $ev.RowIndex } }
            elseif ($nome -in 'Usuario', 'Dominio' -and -not $script:Hub.Mini) { $cur = [System.Windows.Forms.Cursors]::IBeam }
        }
        if ([SenhaAD.AcoesCell]::HoverLinha -ne $hl -or [SenhaAD.AcoesCell]::HoverZona -ne $hz) {
            # 3.18.0: só muda o alvo da animação (desliza/pop); quem redesenha, quadro a quadro, é o timer abaixo
            [SenhaAD.AcoesCell]::HoverLinha = $hl; [SenhaAD.AcoesCell]::HoverZona = $hz
            if ($script:Hub.TimerAnimAcoes -and -not $script:Hub.TimerAnimAcoes.Enabled) { $script:Hub.TimerAnimAcoes.Start() }
        }
        $this.Cursor = $cur
    })
    $g.add_CellMouseLeave({
        $r = [SenhaAD.AcoesCell]::HoverLinha
        if ($r -ge 0) {
            [SenhaAD.AcoesCell]::HoverLinha = -1; [SenhaAD.AcoesCell]::HoverZona = 0
            if ($script:Hub.TimerAnimAcoes -and -not $script:Hub.TimerAnimAcoes.Enabled) { $script:Hub.TimerAnimAcoes.Start() }
        }
    })
    $g.add_CellToolTipTextNeeded({
        if ($_.RowIndex -lt 0) { return }
        $nome = $this.Columns[$_.ColumnIndex].Name
        if ($nome -eq 'Acoes') {
            $ac = $this.Rows[$_.RowIndex].Cells[$_.ColumnIndex].Value
            $_.ToolTipText = Get-DicaAcao ([SenhaAD.AcoesCell]::HoverZona) ([bool]$ac.Ativo) ([bool]$ac.Microsoft)
        } elseif ($nome -in 'Usuario', 'Dominio' -and -not $script:Hub.Mini) { $_.ToolTipText = 'Clique para editar (Enter confirma, Esc cancela)' }
        elseif ($nome -eq 'Etiqueta') { $_.ToolTipText = 'Clique para filtrar, trocar ou criar uma etiqueta' }
        elseif ($nome -eq 'Vencimento') { $id = $this.Rows[$_.RowIndex].Tag; if ($script:Hub.DicasVenc -and $script:Hub.DicasVenc.ContainsKey($id)) { $_.ToolTipText = $script:Hub.DicasVenc[$id] } }
        elseif ($nome -eq 'Situacao') {
            $contaDica = Get-Conta $this.Rows[$_.RowIndex].Tag
            if ($contaDica -and $contaDica.Tentativas -gt 0) { $_.ToolTipText = "Tentativas com senha errada registradas no AD: $($contaDica.Tentativas)$(if ($contaDica.UltimaTentativa) { " (última $($contaDica.UltimaTentativa.ToString('dd/MM HH:mm')))" }). Algum serviço pode estar usando a senha antiga." }
        }
    })
    $g.add_ColumnHeaderMouseClick({
        if ($_.Button -eq 'Right') { Show-MenuColunas; return }
        $nome = $this.Columns[$_.ColumnIndex].Name
        if ($nome -in $ColunasOrdenaveis) { Set-OrdemHub $nome }
    })
    # 3.18.0: animação do hover na coluna Ações (desliza o X, "pop" no ícone); roda só enquanto algo se move
    $h.TimerAnimAcoes = New-Object System.Windows.Forms.Timer
    $h.TimerAnimAcoes.Interval = 16
    $h.TimerAnimAcoes.add_Tick({
        $continuar = [SenhaAD.AcoesCell]::Avancar(0.18)
        $grade = $script:Hub.Grade
        if ($grade -and $grade.Columns['Acoes']) { $grade.InvalidateColumn($grade.Columns['Acoes'].Index) }
        if (-not $continuar) { $this.Stop() }
    })
    $h.TimerColunas = New-Object System.Windows.Forms.Timer
    $h.TimerColunas.Interval = 20
    $h.TimerColunas.add_Tick({ $this.Stop(); $a = $script:Hub.Grade.Columns['Acoes']; $a.DisplayIndex = $script:Hub.Grade.Columns.Count - 1 })
    $g.add_ColumnDisplayIndexChanged({
        $a = $this.Columns['Acoes']
        if ($a -and $a.DisplayIndex -ne $this.Columns.Count - 1 -and -not $script:Hub.TimerColunas.Enabled) { $script:Hub.TimerColunas.Start() }
    })
    # Atalhos de cofre: Ctrl+C copia a senha, Ctrl+B copia o usuário, duplo clique na senha copia
    $g.add_KeyDown({
        if (-not $_.Control -or -not $this.CurrentRow -or -not $this.CurrentRow.Selected) { return }
        $id = $this.CurrentRow.Tag
        if ($_.KeyCode -eq 'C') { Copy-SenhaConta $id; $_.Handled = $true; $_.SuppressKeyPress = $true }
        elseif ($_.KeyCode -eq 'B') { Copy-UsuarioConta $id; $_.Handled = $true; $_.SuppressKeyPress = $true }
    })
    $g.add_CellDoubleClick({
        if ($_.RowIndex -lt 0) { return }
        if ($this.Columns[$_.ColumnIndex].Name -eq 'Senha') { Copy-SenhaConta $this.Rows[$_.RowIndex].Tag }
        elseif ($script:Hub.Mini) { Set-ModoMini $false }   # na miniatura, duplo clique na linha abre o painel completo
    })
    $g.add_CellValueChanged({
        if ($script:Hub.Carregando -or $_.RowIndex -lt 0 -or $_.ColumnIndex -ne 0) { return }
        $row = $this.Rows[$_.RowIndex]
        $c = Get-Conta $row.Tag
        if (-not $c) { return }
        if ($c.Tipo -eq 'Microsoft') {
            # conta Microsoft não tem monitor do AD: volta o interruptor e explica
            if ([bool]$row.Cells[0].Value) {
                $script:Hub.Carregando = $true; try { $row.Cells[0].Value = $false } finally { $script:Hub.Carregando = $false }
                Set-MensagemHub "$($c.Usuario) é uma conta Microsoft (só nuvem): não há monitor do AD. Use o escudo para ativar as funções (PIM)." $Cor.Alerta
            }
            return
        }
        $c.Monitorar = [bool]$row.Cells[0].Value
        Save-Conta $c
        if ($c.Monitorar) { Start-ProgressoHub "Iniciando o monitor de $($c.Usuario)…" 6; [void](Start-ViaRunas $c) }
        else { [void](Send-Sinal $c.Id 'Sair'); Set-MensagemHub "Monitor de $($c.Usuario) desligado."; Add-Notificacao 'parada' "Monitor de $($c.Usuario) desligado" 'O monitoramento foi desligado no painel.' 2 "conta:$($c.Id)" }
        Update-TabelaHub -Forcar
    })
    $g.add_SelectionChanged({
        $hh = $script:Hub
        if ($hh.Carregando -or -not $this.CurrentRow -or -not $this.CurrentRow.Selected) { return }
        $c = Get-Conta $this.CurrentRow.Tag
        if (-not $c) { return }
        $hh.Selecionado = $c.Id
    })

    $bLimpar.add_Click({ Close-Cadastro; Set-MensagemHub ' ' })
    $bSalvarConta.add_Click({
        $hh = $script:Hub
        $u = $hh.Usuario.Text.Trim(); $d = $hh.Dominio.Text.Trim()
        if (-not $u -or -not $d) { Set-MensagemHub 'Informe usuário e domínio.' $Cor.Erro; return }
        if ($u -match '[\\@\s]') { Set-MensagemHub 'Informe só o login (ex.: nome.sobrenome), sem domínio. O domínio vai no campo ao lado.' $Cor.Erro; return }
        $id = Get-IdConta $u $d
        $msgs = @()
        if ($hh.EditandoId) {
            if ($id -ne $hh.EditandoId) {
                $r = Rename-Conta $hh.EditandoId $u $d
                if (-not $r.Ok) { Set-MensagemHub $r.Msg $Cor.Erro; return }
                $msgs += $r.Msg
            }
            $c = Get-Conta $id
            $nova = $false
        } else {
            if (Get-Conta $id) { Set-MensagemHub "A conta $u ($d) já está cadastrada. Use o botão direito nela > Editar detalhes." $Cor.Alerta; return }
            $c = [ordered]@{ Id = $id; Monitorar = $false }
            $nova = $true
        }
        $c.Usuario = $u; $c.Dominio = $d
        $c.Controlador = $hh.Controlador.Text.Trim()
        $c.RunasUsuario = if ($hh.Runas.Text.Trim()) { $hh.Runas.Text.Trim() } else { $u }
        $c.Etiqueta = $hh.EtiquetaCampo.Text.Trim()
        Save-Conta $c
        if ($hh.Senha.Text) {
            if (Unlock-Cofre 'guardar a senha') {
                try { Save-SenhaConta $id $hh.Senha.Text; $msgs += 'Senha guardada (criptografada).'; Write-Log "Senha guardada no cofre: $id" }
                catch { Write-Log ('Falha ao guardar senha: ' + (Format-ErroLog $_)) 'ERRO' }
            }
            $hh.Senha.Text = ''
        }
        $hh.Selecionado = $id
        $txtMsg = if ($nova) { "Conta $u ($d) cadastrada. Ligue ""Monitorar"" para o sistema verificá-la." } elseif (-not $msgs.Count) { "Conta $u ($d) atualizada." } else { '' }
        Set-MensagemHub (($txtMsg, ($msgs -join ' ')) -join ' ').Trim() $Cor.Ok
        Close-Cadastro
        Update-TabelaHub -Forcar
    })

    <#
      Redimensionamento sem engasgos (3.13.4):
        - durante o arraste, quem acompanha a borda é o próprio Windows (Anchor): botões do topo, busca,
          tabela e rodapé se movem nativamente, sem rodar PowerShell a cada passo do mouse;
        - o layout completo (quebra de textos, colunas que cabem) roda só quando o mouse para por ~120 ms
          e ao soltar a borda;
        - a janela fica sem cantos arredondados só enquanto a borda é arrastada.
    #>
    Set-AncorasHub
    $h.TimerLayout = New-Object System.Windows.Forms.Timer
    $h.TimerLayout.Interval = 120
    $h.TimerLayout.add_Tick({ $this.Stop(); Invoke-LayoutHub })
    $f.add_ResizeBegin({ $script:Hub.Redimensionando = $true })
    $f.add_ResizeEnd({ $hh = $script:Hub; $hh.Redimensionando = $false; $hh.TimerLayout.Stop(); Invoke-LayoutHub })
    $f.add_Resize({
        $hh = $script:Hub
        # 3.16.0: minimizar para a barra de tarefas bloqueia o cofre (gatilho de risco, igual ao Win+L).
        if ($this.WindowState -eq 'Minimized') {
            if (-not $hh.MinimizadoBloqueou) { $hh.MinimizadoBloqueou = $true; try { Lock-Cofre 'programa minimizado' } catch { } }
        } else { $hh.MinimizadoBloqueou = $false }
        if ($hh.Redimensionando) { $hh.TimerLayout.Stop(); $hh.TimerLayout.Start() }   # reinicia: só roda quando o mouse para
        else { Invoke-LayoutHub }   # maximizar/restaurar/miniatura: na hora
    })
    $f.add_FormClosing({
        # nada no fechamento pode virar "erro fatal": cada passo registra a falha no log e segue
        try { Save-GeometriaHub $this } catch { Write-Log ('Fechamento: posição da janela não salva: ' + (Format-ErroLog $_)) 'AVISO' }
        try { Save-ConfigColunas } catch { Write-Log ('Fechamento: colunas não salvas: ' + (Format-ErroLog $_)) 'AVISO' }
        $hh = $script:Hub
        try { if ($hh.Area) { $hh.Area.Ate = Get-Date; Update-SegurancaHub } } catch { Write-Log ('Fechamento: limpeza da área de transferência: ' + (Format-ErroLog $_)) 'AVISO' }   # não deixa senha copiada para trás
        # 3.16.0: fechar o painel não some mais com a chave lembrada (ver Save-CacheChaveCofre) — só bloqueia de
        # verdade quem já tinha chave mestra; reabrir o programa não pede a senha de novo sem motivo.
        try { Lock-Cofre 'painel fechado' -ManterLembranca } catch { Write-Log ('Fechamento: bloqueio do cofre: ' + (Format-ErroLog $_)) 'AVISO' }
        try { if ($hh.EventoSessao) { [Microsoft.Win32.SystemEvents]::remove_SessionSwitch($hh.EventoSessao) } } catch { }
        try { foreach ($t in @($hh.TimerLayout, $hh.TimerInicio, $hh.TimerRsat, $hh.TimerVerif, $hh.TimerCanal, $hh.TimerFaixa)) { if ($t) { $t.Stop() } } } catch { }
        try { if ($hh.PainelSino -and -not $hh.PainelSino.IsDisposed) { $hh.PainelSino.Close() } } catch { }
    })
    # Win+L / troca de usuário: bloqueia o cofre na hora
    $h.EventoSessao = [Microsoft.Win32.SessionSwitchEventHandler]{
        param($origem, $evento)
        if ($evento.Reason -in 'SessionLock', 'ConsoleDisconnect', 'RemoteDisconnect') { Lock-Cofre 'Windows bloqueado' }
    }
    [Microsoft.Win32.SystemEvents]::add_SessionSwitch($h.EventoSessao)
    $timerSeg = New-Object System.Windows.Forms.Timer
    $timerSeg.Interval = 1000
    $timerSeg.add_Tick({ Update-SegurancaHub })
    $timerSeg.Start()
    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 3000
    $timer.add_Tick({
        Update-TabelaHub
        $hh = $script:Hub
        $hh.TickAtu = [int]$hh.TickAtu + 1
        Update-SinoHub   # barato: só relê o arquivo quando ele muda
        if ($hh.TickAtu % 5 -eq 1) { Update-BotaoAtualizar }   # ~15 s: estado das atualizações no ícone
    })
    $f.add_Shown({
        $hh = $script:Hub
        $hh.Montando = $false
        Update-LayoutHub
        Update-TabelaHub -Forcar
        $hh.Carregando = $true; $hh.Grade.ClearSelection(); $hh.Carregando = $false
        $semContas = (@(Get-Contas).Count -eq 0)
        if (-not $semContas -and $geo -and $geo.Mini) { $hh.BoundsMini = $geo.RetMini; Set-ModoMini $true }   # reabre como foi fechado
        $this.Activate()
        Update-BotaoAtualizar
        Update-SinoHub
        $hh.TimerCanal.Start()
        Start-VerificacaoFundoHub   # já confere o canal ao abrir
        # fila de abertura: uma janela de cada vez, depois que o painel já apareceu
        $hh.NovidadesDesde = Test-NovidadesPendentes
        $hh.FilaInicio = New-Object System.Collections.Queue
        # 3.16.0: cofre nunca configurado (chave 'Cofre' nunca existiu) — decide a proteção antes de tudo o mais.
        if (-not (Test-Path (Join-Path $ChaveReg 'Cofre'))) { $hh.FilaInicio.Enqueue('SenhaMestra') }
        if ($semContas) { $hh.FilaInicio.Enqueue('Cadastro') }      # primeira vez: já abre o cadastro
        if ($hh.NovidadesDesde) { $hh.FilaInicio.Enqueue('Novidades') }
        if (Test-RsatPerguntar) { $hh.FilaInicio.Enqueue('Rsat') }  # RSAT ausente: oferece instalar
        if ($hh.FilaInicio.Count) { $hh.TimerInicio.Start() }
    })
    $h.TimerInicio = New-Object System.Windows.Forms.Timer
    $h.TimerInicio.Interval = 450
    $h.TimerInicio.add_Tick({
        $this.Stop()
        $hh = $script:Hub
        if (-not $hh.FilaInicio -or -not $hh.FilaInicio.Count) { return }
        $passo = $hh.FilaInicio.Dequeue()
        try {
            switch ($passo) {
                'SenhaMestra' { Show-ExigirSenhaMestra }
                'Cadastro'  { Open-Cadastro }
                'Novidades' { Show-Novidades $hh.NovidadesDesde }
                'Rsat'      { Show-InstalarRsat -Automatico }
            }
        } catch { Write-Log ("Abertura ($passo): " + (Format-ErroLog $_)) 'AVISO' }
        if ($hh.FilaInicio.Count) { $this.Start() }
    })
    $h.TimerNovidades = $null
    # "Procurar atualizações agora" pelo ícone do cabeçalho
    $h.TimerVerif = New-Object System.Windows.Forms.Timer
    $h.TimerVerif.Interval = 400
    $h.TimerVerif.add_Tick({
        $r = Complete-VerificacaoAtualizacao
        if ($null -eq $r) { return }
        $this.Stop()
        if ($r.Origem -eq 'PainelAuto') {
            # verificação de fundo (a cada 60 s com o painel aberto): só a faixa do rodapé e o sino, sem janelas
            $cfgA = Get-ConfigAtualizacao
            if ($r.Estado -eq 'Nova' -and [string]$r.Manifesto.Versao -ne $cfgA.VersaoPulada) {
                $novaV = [string]$r.Manifesto.Versao
                if ($script:Hub.FaixaVersao -ne $novaV) { Add-NotificacaoVersao $r.Manifesto; Write-Log "Painel: versão $novaV detectada no canal" }
                Set-FaixaAtualizacao $r.Manifesto
            } elseif ($r.Estado -eq 'EmDia') { Set-FaixaAtualizacao $null }
            Update-BotaoAtualizar
            return
        }
        switch ($r.Estado) {
            'Nova' {
                Set-MensagemHub "Versão $($r.Manifesto.Versao) disponível." $Cor.Texto
                $escolha = Show-AtualizacaoDisponivel $r.Manifesto $r.Canal 'Painel'
                if ($escolha -eq 'Agora') { Invoke-InstalarAtualizacaoAgora 'Painel'; return }
                if ($escolha -eq 'Inicializacao') { Set-MensagemHub "Versão $($r.Manifesto.Versao) baixada: será instalada na próxima inicialização do Windows." $Cor.Ok }
            }
            'EmDia' { Set-MensagemHub $r.Mensagem $Cor.Ok }
            default { Set-MensagemHub ("Não foi possível consultar o canal: $($r.Mensagem)") $Cor.Erro }
        }
        Update-BotaoAtualizar
    })
    # canal de atualização consultado a cada 60 s enquanto o painel está aberto ("tempo real")
    $h.TimerCanal = New-Object System.Windows.Forms.Timer
    $h.TimerCanal.Interval = 60000
    $h.TimerCanal.add_Tick({ Start-VerificacaoFundoHub })
    # download do "Atualizar agora" da faixa
    $h.TimerFaixa = New-Object System.Windows.Forms.Timer
    $h.TimerFaixa.Interval = 500
    $h.TimerFaixa.add_Tick({ Step-AtualizacaoFaixa })
    # instalação do RSAT seguindo em segundo plano: avisa quando terminar
    $h.TimerRsat = New-Object System.Windows.Forms.Timer
    $h.TimerRsat.Interval = 3000
    $h.TimerRsat.add_Tick({
        $and = Get-AndamentoRsat
        if (-not $and) { $this.Stop(); return }
        if (-not $and.Fim) { return }
        $this.Stop()
        $t = Complete-InstalacaoRsat
        if ($t) { [void](Show-Confirmacao $t[1] $t[2] $t[0] 'OK' -SemCancelar) }
    })
    $f.add_Load({ if ($geo -and $geo.Max -and -not $geo.Mini) { $this.AlternarMaximizar() } })
    $f.add_KeyDown({
        $hh = $script:Hub
        if ($_.Control -and $_.KeyCode -eq 'F' -and -not $hh.Mini) { $hh.CaixaBusca.Focus(); $hh.CaixaBusca.SelectAll(); $_.Handled = $true; $_.SuppressKeyPress = $true; return }
        if ($_.KeyCode -ne 'Escape') { return }
        if ($hh.CaixaBusca.Focused -and $hh.CaixaBusca.Text) { $hh.CaixaBusca.Text = ''; return }   # Esc limpa a busca
        if ($hh.Grade.IsCurrentCellInEditMode) { return }        # Esc cancela a edição da célula
        if ($hh.CadastroAberto) { Close-Cadastro; return }       # Esc fecha o cadastro
        $this.Close()
    })
    $timer.Start()
    [void]$f.ShowDialog()
    $timer.Stop(); $timer.Dispose(); $timerSeg.Stop(); $timerSeg.Dispose()
    $f.Dispose()
}

function Invoke-AcaoHub([string]$AcaoHub, [string]$Id = '') {
    if ($AcaoHub -eq 'Config') { [void](Show-Configuracoes); Update-TabelaHub -Forcar; return }
    if ($AcaoHub -in 'Iniciar', 'Parar', 'Verificar', 'Trocar', 'Remover', 'Copiar') { Invoke-SomInterface }
    $c = if ($Id) { Get-Conta $Id } else { Get-ContaSelecionada }
    if (-not $c) { return }
    if ($AcaoHub -eq 'Copiar') { Copy-SenhaConta $c.Id; return }
    if ($c.Tipo -eq 'Microsoft' -and $AcaoHub -ne 'Remover') {
        # conta Microsoft (Entra ID, só nuvem): nada passa pelo AD nem pelo monitor
        switch ($AcaoHub) {
            { $_ -in 'Iniciar', 'Verificar', 'Pim' } { Open-PimConta $c }
            'Trocar' { Open-TrocaSenhaMicrosoft $c }
            'Parar' { Set-MensagemHub "$($c.Usuario) é uma conta Microsoft: não há monitor para parar." }
        }
        return
    }
    $ativo = Test-MonitorAtivo $c.Id
    switch ($AcaoHub) {
        'Iniciar' {
            if ($ativo) { Set-MensagemHub "O monitor de $($c.Usuario) já está em execução." ; return }
            if (-not $c.Monitorar) { $c.Monitorar = $true; Save-Conta $c }
            Start-ProgressoHub "Iniciando o monitor de $($c.Usuario)…" 6
            Start-ViaRunas $c
        }
        'Verificar' {
            if ($ativo) { [void](Send-Sinal $c.Id 'Status'); Start-ProgressoHub "Consultando o AD para $($c.Usuario)..." 4 }
            else { Start-ProgressoHub "Iniciando o monitor de $($c.Usuario) para consultar o AD…" 7; [void](Start-ViaRunas $c 'Status') }
        }
        'Trocar' {
            if ($ativo) { [void](Send-Sinal $c.Id 'Trocar'); Start-ProgressoHub "Abrindo a troca de senha de $($c.Usuario)..." 4 }
            else { Start-ProgressoHub "Abrindo a troca de senha de $($c.Usuario)…" 7; [void](Start-ViaRunas $c 'Trocar') }
        }
        'Parar' {
            if ($ativo) { [void](Send-Sinal $c.Id 'Sair'); Set-MensagemHub "Monitor de $($c.Usuario) encerrado."; Add-Notificacao 'parada' "Monitor de $($c.Usuario) parado" 'Parado pelo painel.' 2 "conta:$($c.Id)" } else { Set-MensagemHub "O monitor de $($c.Usuario) não está em execução." }
        }
        'Remover' {
            if (-not (Show-Confirmacao 'Remover conta' "Remover a conta $($c.Usuario) ($($c.Dominio)) do painel? O monitor dela será encerrado." 2 'Remover')) { return }
            if ($ativo) { [void](Send-Sinal $c.Id 'Sair'); Start-Sleep -Milliseconds 1200 }
            if ($c.Tipo -eq 'Microsoft') { Clear-NavegadorConta $c -Silencioso }   # a sessão guardada sai junto com a conta
            Remove-Conta $c.Id
            Add-Notificacao 'exclusao' "Conta removida: $($c.Usuario)" "$($c.Usuario) ($($c.Dominio)) saiu do painel." 2
            $script:Hub.Selecionado = $null
            Set-MensagemHub "Conta $($c.Usuario) removida."
        }
    }
    [void](Send-SinalBandeja 'Atualizar')
    Update-TabelaHub -Forcar
}
#endregion

#region ============================ Monitor (bandeja, uma conta) ============================
function Set-IconeBandeja([int]$Nivel, [string]$Dica) {
    $tam = [System.Windows.Forms.SystemInformation]::SmallIconSize.Width
    $novo = [SenhaAD.Kit]::ToIcon([SenhaAD.Kit]::Simbolo($Nivel, $tam))
    $velho = $script:Tray.Icon
    $script:Tray.Icon = $novo
    if ($velho) { $velho.Dispose() }
    if ($Dica.Length -gt 63) { $Dica = $Dica.Substring(0, 63) }
    $script:Tray.Text = $Dica
}

function Update-Bandeja($Info) {
    $dica = if ($Info.Expirada) { "$($Config.Usuario): senha EXPIRADA" } else { "$($Config.Usuario): $(Format-Dias $Info.DiasRestantes) (vence $($Info.Expira.ToString('dd/MM')))" }
    Set-IconeBandeja $Info.Nivel $dica
}

function Show-AvisoPausado([string]$Motivo) {
    $tituloN = switch ($Motivo) { 'Trocada' { "Monitor de $($Config.Usuario) aguardando reautenticação" } 'Expirada' { "Senha de $($Config.Usuario) expirada" } 'Bloqueada' { "Conta $($Config.Usuario) bloqueada" } default { "Monitor de $($Config.Usuario) pausado" } }
    Add-Notificacao 'parada' $tituloN $(if ($Motivo -eq 'Credencial') { 'O AD recusou a senha da sessão. Use Reautenticar.' } else { "Motivo: $Motivo." }) $(if ($Motivo -eq 'Trocada') { 1 } else { 3 }) "conta:$($Config.Id)"
    $textos = @{
        Credencial = "O AD recusou a senha da sessão de rede de $NomeConta (incorreta, ou alterada depois que o monitor iniciou). As consultas foram pausadas para não bloquear a conta."
        Bloqueada  = "O AD informou que a conta $NomeConta está bloqueada. As consultas foram pausadas. Procure o suporte de TI e depois reautentique o monitor."
        Trocada    = "A senha de $NomeConta foi alterada. O monitor ainda usa a senha antiga na sessão de rede; clique em Reautenticar (a senha nova do cofre é usada automaticamente, se estiver guardada)."
        Expirada   = "O Active Directory informou que a senha da conta $NomeConta expirou. Sem privilégio administrativo não é possível renová-la por aqui: procure o suporte de TI."
    }
    $c = @{
        Nivel      = switch ($Motivo) { 'Trocada' { 0 } 'Expirada' { 4 } default { 5 } }
        Titulo     = switch ($Motivo) { 'Trocada' { 'Senha renovada' } 'Expirada' { 'Senha expirada' } default { 'Monitor pausado' } }
        Texto      = $textos[$Motivo]
        Detalhes   = "Conta: $NomeConta`r`nServidor: $Alvo`r`n'Reautenticar' usa a senha do cofre (ou pede a senha ATUAL numa janela do programa)."
        Secundario = 'Agora não'; AcaoSec = 'Fechar'
        Primario   = 'Reautenticar'; Acao = 'Reautenticar'
    }
    Show-Aviso $c
}

function Invoke-Ciclo {
    <# Consulta o AD e avalia os avisos. #>
    param([switch]$Manual)
    if ($script:DialogoAberto) { return }
    $script:Pref = Get-Preferencias

    if ($script:Pausa) {
        Set-IconeBandeja $(if ($script:Pausa -eq 'Expirada') { 4 } else { 5 }) "$($Config.Usuario): monitor pausado (reautenticar)"
        if ($Manual) { Show-AvisoPausado $script:Pausa }
        return
    }

    try {
        $info = Get-InfoSenha
    } catch {
        $tipo = Get-TipoErro $_.Exception
        $detalhe = $_.Exception.Message
        Write-Log ("Consulta ao AD falhou ($tipo): " + (Format-ErroLog $_)) $(if ($tipo -eq 'Rede') { 'AVISO' } else { 'ERRO' })
        Save-StatusConta $tipo
        if ($tipo -in 'Credencial', 'Bloqueada', 'Expirada') {
            $script:Pausa = $tipo   # para de consultar: evita somar tentativas inválidas e bloquear a conta
            Set-IconeBandeja $(if ($tipo -eq 'Expirada') { 4 } else { 5 }) "$($Config.Usuario): monitor pausado (reautenticar)"
            Show-AvisoPausado $tipo
        } else {
            Set-IconeBandeja 5 "$($Config.Usuario): AD indisponível (VPN/rede?)"
            if ($Manual -or -not $script:AvisouRede) {
                if ($script:Tray.Visible) { $script:Tray.ShowBalloonTip(8000, 'Senha AD', "Não foi possível consultar o AD ($Alvo) para $($Config.Usuario). Nova tentativa em 15 min.`n$detalhe", 'Warning') }
                $script:AvisouRede = $true
                Add-Notificacao 'aviso' "AD indisponível para $($Config.Usuario)" "Não foi possível consultar $Alvo (VPN/rede?). O monitor tenta de novo em 15 min." 2 "conta:$($Config.Id)"
            }
        }
        return
    }

    $antes = Get-Conta $Config.Id
    $script:UltimaInfo = $info
    $script:UltimaConsulta = Get-Date
    Write-Log ("Consulta OK: última troca {0}, vence {1} ({2} dias, nível {3}), servidor {4}" -f $(if ($info.UltimaTroca) { $info.UltimaTroca.ToString('yyyy-MM-dd HH:mm') } else { 'obrigatória' }), $info.Expira.ToString('yyyy-MM-dd HH:mm'), $info.DiasRestantes, $info.Nivel, $info.Servidor)
    $script:AvisouRede = $false
    Save-StatusConta 'OK' $info
    # Bloqueio ou novas tentativas com senha errada: avisa antes do vencimento (o aviso de vencimento volta no próximo ciclo)
    if ($info.Bloqueada -and -not ($antes -and $antes.Bloqueada)) {
        Write-Log 'Conta bloqueada detectada no AD' 'AVISO'
        Add-Notificacao 'erro' "Conta $($Config.Usuario) bloqueada no AD" 'Excesso de tentativas com senha errada. Aguarde o desbloqueio ou procure a TI.' 3 "conta:$($Config.Id)"
        Show-Aviso @{ Nivel = 4; Titulo = 'Conta bloqueada no AD'; Acao = 'Fechar'; Primario = 'Entendi'; AcaoSec = 'Fechar'; Secundario = 'Fechar'
                      Texto = "A conta $NomeConta está bloqueada por excesso de tentativas com senha errada. Aguarde o desbloqueio automático ou procure o suporte de TI."
                      Detalhes = (Get-ConteudoAviso $info).Detalhes }
        return
    }
    if ($info.Tentativas -gt 0 -and $info.Tentativas -gt [int]$(if ($antes) { $antes.Tentativas } else { 0 })) {
        Write-Log "Novas tentativas com senha errada: $($info.Tentativas)" 'AVISO'
        Add-Notificacao 'aviso' "Tentativas com senha errada: $($Config.Usuario)" "O AD registrou $($info.Tentativas) tentativa(s). Algum serviço ou celular pode estar com a senha antiga." 2 "conta:$($Config.Id)"
        $quando = if ($info.UltimaTentativa) { ", a última às $($info.UltimaTentativa.ToString('HH:mm')) de $($info.UltimaTentativa.ToString('dd/MM'))" } else { '' }
        Show-Aviso @{ Nivel = 2; Titulo = 'Tentativas com senha errada'; Acao = 'Trocar'; Primario = 'Alterar senha'; AcaoSec = 'Fechar'; Secundario = 'Entendi'
                      Texto = "O AD registrou $($info.Tentativas) tentativa(s) de login com senha errada para $NomeConta$quando. Se não foi você, algum serviço, mapeamento de rede ou celular pode estar usando a senha antiga."
                      Detalhes = (Get-ConteudoAviso $info).Detalhes }
        return
    }
    Invoke-Avaliacao -Manual:$Manual
}

function Invoke-Avaliacao {
    <# Decide se mostra aviso, usando a última leitura do AD (sem nova consulta). #>
    param([switch]$Manual)
    if ($script:DialogoAberto -or $script:Pausa -or -not $script:UltimaInfo) { return }
    $info = $script:UltimaInfo
    Update-InfoCalculo $info
    Update-Bandeja $info

    # Estado amarrado ao pwdLastSet: senha trocada por qualquer meio => recomeça o ciclo de avisos.
    $est = Get-Estado
    if ($est.Senha -ne $info.Chave) {
        $est = @{ Senha = $info.Chave; Marco = $null; AdiadoAte = [datetime]::MinValue; AdiadoMarco = $null }
        Save-Estado $est
    }

    $c = Get-ConteudoAviso $info
    if ($Manual) { Show-Aviso $c; return }

    $marco = Get-MarcoAtual $info.DiasRestantes ($info.Expirada -or $info.TrocaObrigatoria) $script:Pref
    if ($null -eq $marco) { return }                                             # ainda fora da janela de avisos
    if ($null -ne $est.Marco -and $marco -ge $est.Marco) { return }               # este marco já foi visto
    if ($null -ne $est.AdiadoMarco -and $marco -ge $est.AdiadoMarco -and (Get-Date) -lt $est.AdiadoAte) { return }   # adiado
    if ($script:Pop -and $script:Pop.Form -and -not $script:Pop.Form.IsDisposed -and $script:Pop.Form.Tag.Marco -eq $marco) { return }   # já na tela

    $c.Marco = $marco; $c.Chave = $info.Chave
    Write-Log "Aviso exibido: marco $marco ($($info.DiasRestantes) dias restantes)"
    Add-Notificacao 'aviso' $(if ($info.Expirada) { "Senha de $($Config.Usuario) expirada" } else { "Senha de $($Config.Usuario) vence em $($info.DiasRestantes) dia(s)" }) "Vencimento: $($info.Expira.ToString('dd/MM/yyyy HH:mm'))." $(if ($info.DiasRestantes -le 3) { 3 } else { 2 }) "conta:$($Config.Id)"
    Show-Aviso $c
}

function Invoke-Tick {
    # A cada 15 min: consulta o AD só quando vence o intervalo (em minutos); senão só reavalia os avisos.
    # 3.16.0: era em dias (mínimo 1) — uma troca de senha feita por outro meio podia ficar até 24h sem refletir no painel.
    $script:Pref = Get-Preferencias
    if (-not $script:UltimaConsulta -or ((Get-Date) - $script:UltimaConsulta).TotalMinutes -ge $script:Pref.ConsultaMinutos) { Invoke-Ciclo }
    else { Invoke-Avaliacao }
}

function Invoke-FluxoTroca {
    if ($script:DialogoAberto) { return }
    $script:DialogoAberto = $true
    try { $ok = Show-TrocaSenha } finally { $script:DialogoAberto = $false }
    if ($ok -and $script:Tray) {
        # A sessão runas /netonly ficou com a senha antiga: pausa para não gerar tentativas inválidas.
        $script:Pausa = 'Trocada'
        if ($script:UltimaInfo) { Update-Bandeja $script:UltimaInfo }
        Show-AvisoPausado 'Trocada'
    }
}

function Invoke-FluxoConfig {
    if ($script:DialogoAberto) { return }
    $script:DialogoAberto = $true
    try { [void](Show-Configuracoes) } finally { $script:DialogoAberto = $false }
    $script:Pref = Get-Preferencias
    Invoke-Avaliacao
}

function Restart-Monitor {
    Write-Log 'Reautenticação do monitor solicitada'
    $script:Tray.Visible = $false
    $script:Mutex.ReleaseMutex(); $script:Mutex.Dispose(); $script:Mutex = $null
    # senha recusada: pede a senha na janela própria; senha trocada: usa a do cofre (já atualizada pela troca)
    $cmd = Get-AutoComando 'Iniciar' ("-Conta $($Config.Id)" + $(if ($script:Pausa -eq 'Credencial') { ' -PedirSenha' } else { '' }))
    Start-Process -FilePath $cmd.Arquivo -ArgumentList $cmd.Args
    $script:Contexto.ExitThread()
}

function Start-Monitor {
    $c = Get-ContaPadrao
    if (-not $c) { [System.Windows.Forms.MessageBox]::Show("Conta '$Conta' não cadastrada no painel.", 'Senha AD', 'OK', 'Error') | Out-Null; return }
    Set-ContaAtual $c

    $criado = $false
    $script:Mutex = New-Object System.Threading.Mutex($true, $NomeMutex, [ref]$criado)
    if (-not $criado) { return }

    [void](Import-ModuloAD)   # RSAT se instalado; senão modo nativo (.NET)
    Write-Log "Monitor iniciado. Acesso ao AD: $(Get-DescricaoModoAD). Servidor: $Alvo"
    $script:Pref = Get-Preferencias
    Save-StatusConta 'Iniciando'

    $mk = { param($n) New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, "$Prefixo-$n") }
    $script:Eventos = @{}
    foreach ($n in 'Trocada', 'Status', 'Trocar', 'Config', 'Sair') { $script:Eventos[$n] = & $mk $n }

    $script:Tray = New-Object System.Windows.Forms.NotifyIcon
    Set-IconeBandeja 5 "$($Config.Usuario): consultando o AD..."
    $script:Tray.Visible = $false   # sem ícone próprio: o ícone único da bandeja (agente) representa todas as contas
    Start-Bandeja

    $menu = New-Object System.Windows.Forms.ContextMenuStrip
    $cab = $menu.Items.Add($NomeConta); $cab.Enabled = $false
    [void]$menu.Items.Add('-')
    [void]$menu.Items.Add('Status da senha', $null, { Invoke-Ciclo -Manual })
    [void]$menu.Items.Add('Alterar senha agora', $null, { Invoke-FluxoTroca })
    [void]$menu.Items.Add('Configurar notificações', $null, { Invoke-FluxoConfig })
    [void]$menu.Items.Add('Abrir painel de contas', $null, { $cmd = Get-AutoComando 'Hub'; Start-Process -FilePath $cmd.Arquivo -ArgumentList $cmd.Args })
    [void]$menu.Items.Add('Reautenticar monitor', $null, { Restart-Monitor })
    [void]$menu.Items.Add('-')
    [void]$menu.Items.Add('Sair', $null, { $script:Contexto.ExitThread() })
    $script:Tray.ContextMenuStrip = $menu
    $script:Tray.add_MouseClick({ if ($_.Button -eq 'Left') { Invoke-Ciclo -Manual } })

    # Relógio leve de 5 min (3.16.0, era 15): reavalia avisos/adiamentos; o AD só é consultado a cada N minutos
    # (ConsultaMinutos, mínimo 5) — é esse intervalo pequeno que torna o teto de atualização "quase em tempo real".
    $script:Timer = New-Object System.Windows.Forms.Timer
    $script:Timer.Interval = 5 * 60000
    $script:Timer.add_Tick({ Invoke-Tick })

    $script:AcaoInicial = $Acao
    $script:TimerInicial = New-Object System.Windows.Forms.Timer
    $script:TimerInicial.Interval = 6000
    $script:TimerInicial.add_Tick({
        $this.Stop()
        switch ($script:AcaoInicial) {
            'Trocar' { Invoke-Ciclo; Invoke-FluxoTroca }
            'Status' { Invoke-Ciclo -Manual }
            default  { Invoke-Ciclo }
        }
        $script:Timer.Start()
    })

    # Sinais de outros processos (painel, atalhos).
    $script:TimerSinais = New-Object System.Windows.Forms.Timer
    $script:TimerSinais.Interval = 1000
    $script:TimerSinais.add_Tick({
        $ev = $script:Eventos
        if ($ev.Sair.WaitOne(0))    { $script:Contexto.ExitThread(); return }
        if ($ev.Config.WaitOne(0))  { $script:Pref = Get-Preferencias; Invoke-Avaliacao }
        if ($ev.Status.WaitOne(0))  { Invoke-Ciclo -Manual }
        if ($ev.Trocar.WaitOne(0))  { Invoke-FluxoTroca }
        if ($ev.Trocada.WaitOne(0)) { $script:Pausa = 'Trocada'; Save-StatusConta 'Trocada'; Show-AvisoPausado 'Trocada' }
    })

    $script:TimerInicial.Start()
    $script:TimerSinais.Start()

    $script:Contexto = New-Object System.Windows.Forms.ApplicationContext
    try {
        [System.Windows.Forms.Application]::Run($script:Contexto)
    } finally {
        $script:Timer.Stop(); $script:TimerSinais.Stop()
        if ($script:Tray) { $script:Tray.Visible = $false; $script:Tray.Dispose() }
        if ($script:Mutex) { try { $script:Mutex.ReleaseMutex() } catch { }; $script:Mutex.Dispose() }
        [void](Send-SinalBandeja 'Atualizar')
    }
}
#endregion

#region ============================ Diálogo de confirmação ============================
function Show-Confirmacao {
    <# Diálogo modal no visual escuro. Retorna $true se confirmado. #>
    param([string]$Titulo, [string]$Texto, [int]$Nivel = 1, [string]$Ok = 'Confirmar', [string]$Cancelar = 'Cancelar', [switch]$SemCancelar)
    $W = D 420; $P = D 22; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 14; $f.Width = $W; $f.Height = D 200
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = $Titulo
    $f.Controls.Add((New-Icone $Nivel $P ($P - (D 2))))
    $tit = New-Rotulo $Titulo ($P + (D 38)) ($P + (D 1)) ($Larg - (D 38)) 11.25 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $txt = New-Rotulo $Texto $P ([math]::Max($tit.Bottom, $P + (D 28)) + (D 12)) $Larg 9.75 'Regular' $Cor.Texto
    $f.Controls.Add($txt)
    $y = $txt.Bottom + (D 18)
    $f.Tag = $false
    if ($SemCancelar) {
        $bOk = New-Botao $Ok $P $y $Larg -Primario
    } else {
        $meia = [int](($Larg - (D 8)) / 2)
        $bNao = New-Botao $Cancelar $P $y $meia
        $bNao.add_Click({ $this.FindForm().Close() })
        $f.Controls.Add($bNao)
        $bOk = New-Botao $Ok ($P + $meia + (D 8)) $y $meia -Primario
    }
    $bOk.add_Click({ $fm = $this.FindForm(); $fm.Tag = $true; $fm.Close() })
    $f.Controls.Add($bOk)
    $f.Height = $bOk.Bottom + $P
    Set-Centro $f
    $f.add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $this.Close() } })
    $f.add_Shown({ $this.Activate() })
    [void]$f.ShowDialog()
    $r = [bool]$f.Tag
    $f.Dispose()
    return $r
}
#endregion

#region ============================ Instalação, atualização e desinstalação ============================
$DirApp           = Join-Path $env:LOCALAPPDATA 'SenhaAD'
$ChaveDesinstalar = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\SenhaAD'
$ArquivosApp      = 'AD-SenhaMonitor.ps1', 'Instalar.ps1', 'Instalar.cmd', 'Gerar-Pacote.ps1', 'SenhaAD.ico', 'versao.json'
$PsExe            = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$AtalhosAntigos   = 'Alterar senha AD.lnk', 'Status senha AD.lnk', 'Configurar avisos senha AD.lnk'

function Get-AtalhosApp {
    @{
        Inicio  = Join-Path ([Environment]::GetFolderPath('Startup')) $NomeAtalhoInicio
        Desktop = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Senha AD.lnk'
        Menu    = Join-Path ([Environment]::GetFolderPath('Programs')) 'Senha AD.lnk'
    }
}

function Get-VersaoInstalada {
    if (Test-Path $ChaveDesinstalar) { return [string](Get-ItemProperty $ChaveDesinstalar).DisplayVersion }
    $m = Get-Manifesto $DirApp
    if ($m) { return [string]$m.Versao }
    return $null
}

function Get-Manifesto([string]$Pasta) {
    $m = Join-Path $Pasta 'versao.json'
    if (Test-Path -LiteralPath $m) { try { return (Get-Content -LiteralPath $m -Raw -Encoding UTF8 | ConvertFrom-Json) } catch { } }
    return $null
}

function ConvertTo-Versao([string]$v) { try { [version]$v } catch { [version]'0.0' } }

function Test-Pacote([string]$Pasta) {
    <# Confere manifesto, arquivos obrigatórios e SHA-256 de cada arquivo listado. #>
    $falha = { param($m) [pscustomobject]@{ Ok = $false; Mensagem = $m; Manifesto = $null } }
    $man = Get-Manifesto $Pasta
    if (-not $man -or -not $man.Versao) { return (& $falha 'O pacote não tem um versao.json válido. Use um pacote gerado pelo Gerar-Pacote.ps1.') }
    if (-not (Test-Path -LiteralPath (Join-Path $Pasta 'AD-SenhaMonitor.ps1'))) { return (& $falha 'O pacote não contém o AD-SenhaMonitor.ps1.') }
    if ($man.Arquivos) {
        foreach ($p in $man.Arquivos.PSObject.Properties) {
            if ($p.Name -notmatch '^[\w .()-]+$') { return (& $falha "Nome de arquivo inválido no manifesto: $($p.Name)") }
            $arq = Join-Path $Pasta $p.Name
            if (-not (Test-Path -LiteralPath $arq)) { return (& $falha "Arquivo ausente no pacote: $($p.Name)") }
            $h = (Get-FileHash -LiteralPath $arq -Algorithm SHA256).Hash
            if ($h -ne [string]$p.Value) { return (& $falha "Arquivo corrompido ou alterado: $($p.Name) (SHA-256 não confere).") }
        }
    }
    [pscustomobject]@{ Ok = $true; Mensagem = 'OK'; Manifesto = $man }
}

function Get-MonitoresAtivos { @(Get-Contas | Where-Object { Test-MonitorAtivo $_.Id } | ForEach-Object { $_.Id }) }

function Stop-TodosMonitores([int]$Segundos = 15) {
    foreach ($c in Get-Contas) { [void](Send-Sinal $c.Id 'Sair') }
    $limite = (Get-Date).AddSeconds($Segundos)
    while ((Get-MonitoresAtivos).Count -gt 0 -and (Get-Date) -lt $limite) {
        [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 300
    }
}

function Wait-ArquivoLivre([string]$Caminho, [int]$Segundos = 20) {
    if (-not (Test-Path -LiteralPath $Caminho)) { return $true }
    $limite = (Get-Date).AddSeconds($Segundos)
    do {
        try { $fs = [System.IO.File]::Open($Caminho, 'Open', 'ReadWrite', 'None'); $fs.Close(); return $true } catch { }
        [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 400
    } while ((Get-Date) -lt $limite)
    return $false
}

function Start-AppInstalada([string]$ModoAlvo, [string]$Extra = '') {
    $exe = Join-Path $DirApp 'SenhaAD.exe'
    if (Test-Path $exe) { Start-Process -FilePath $exe -ArgumentList ("-Modo $ModoAlvo $Extra").Trim() }
    else {
        $ps1 = Join-Path $DirApp 'AD-SenhaMonitor.ps1'
        Start-Process -FilePath $PsExe -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -Modo {1} {2}' -f $ps1, $ModoAlvo, $Extra).Trim()
    }
}

function New-AtalhoApp([string]$Caminho, [string]$ModoAlvo, [string]$Descricao) {
    $exe = Join-Path $DirApp 'SenhaAD.exe'
    $ico = Join-Path $DirApp 'SenhaAD.ico'
    $wsh = New-Object -ComObject WScript.Shell
    $lnk = $wsh.CreateShortcut($Caminho)
    if (Test-Path $exe) { $lnk.TargetPath = $exe; $lnk.Arguments = "-Modo $ModoAlvo" }
    else {
        $lnk.TargetPath = $PsExe
        $lnk.Arguments = '-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -Modo {1}' -f (Join-Path $DirApp 'AD-SenhaMonitor.ps1'), $ModoAlvo
    }
    $lnk.WorkingDirectory = $DirApp
    $lnk.WindowStyle = 7
    $lnk.Description = $Descricao
    if (Test-Path $ico) { $lnk.IconLocation = "$ico,0" }
    $lnk.Save()
}

function Build-ExeApp {
    <# Gera SenhaAD.exe com ps2exe (instala o módulo se preciso). Roda em job para não travar a janela. #>
    $exe = Join-Path $DirApp 'SenhaAD.exe'
    $job = Start-Job -ArgumentList (Join-Path $DirApp 'AD-SenhaMonitor.ps1'), $exe, (Join-Path $DirApp 'SenhaAD.ico') -ScriptBlock {
        param($entrada, $saida, $icone)
        $ErrorActionPreference = 'Stop'
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        if (-not (Get-Module -ListAvailable ps2exe)) {
            if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue)) {
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
            }
            Install-Module ps2exe -Scope CurrentUser -Force -AllowClobber
        }
        Import-Module ps2exe
        $p = @{ inputFile = $entrada; outputFile = $saida; noConsole = $true; STA = $true; title = 'Senha AD'; description = 'Painel, monitor e renovação de senha do Active Directory' }
        if (Test-Path $icone) { $p.iconFile = $icone }
        Invoke-ps2exe @p | Out-Null
        Test-Path $saida
    }
    $limite = (Get-Date).AddSeconds(240)
    while ($job.State -eq 'Running' -and (Get-Date) -lt $limite) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 250 }
    $ok = $false
    if ($job.State -eq 'Completed') { try { $ok = [bool](Receive-Job $job -ErrorAction Stop | Select-Object -Last 1) } catch { $ok = $false } }
    Remove-Job $job -Force -ErrorAction SilentlyContinue
    return ($ok -and (Test-Path $exe))
}

function Set-ProgressoInst([int]$Pct, [string]$Texto, $CorBarra = $null) {
    $i = $script:Inst
    if (-not $i) { return }
    $i.Barra.Width = [math]::Max((D 10), [int]($i.Trilho.Width * [math]::Min(100, $Pct) / 100))
    if ($CorBarra) { $i.Barra.Fill = $CorBarra }
    $i.Barra.Invalidate()
    Write-Log "Instalação [$Pct%]: $Texto"
    Set-TextoRotulo $i.Status $Texto $i.Larg
    [System.Windows.Forms.Application]::DoEvents()
}

function Install-SenhaAD([string]$Origem, [hashtable]$Opcoes) {
    $avisos = @()
    $mesmaPasta = ((Resolve-Path $Origem).Path.TrimEnd('\') -eq $DirApp.TrimEnd('\'))

    Set-ProgressoInst 5 'Encerrando monitores em execução...'
    $ativos = Get-MonitoresAtivos
    $tinhaBandeja = Test-BandejaAtiva
    Stop-ProcessosApp

    $exe = Join-Path $DirApp 'SenhaAD.exe'
    Set-ProgressoInst 12 'Aguardando o painel e os monitores liberarem os arquivos...'
    if (-not (Wait-ArquivoLivre $exe 25)) { throw 'O SenhaAD.exe ainda está em uso. Feche o painel Senha AD e os ícones da bandeja e tente de novo.' }

    if ((Test-Path (Join-Path $DirApp 'AD-SenhaMonitor.ps1')) -and -not $mesmaPasta) {
        Set-ProgressoInst 20 'Fazendo backup da versão atual...'
        $v = Get-VersaoInstalada; if (-not $v) { $v = 'anterior' }
        $bk = Join-Path $DirApp ('backup\{0}_{1}' -f $v, (Get-Date -Format 'yyyyMMdd-HHmmss'))
        New-Item -ItemType Directory -Path $bk -Force | Out-Null
        Get-ChildItem $DirApp -File | Copy-Item -Destination $bk -Force
        Get-ChildItem (Join-Path $DirApp 'backup') -Directory | Sort-Object LastWriteTime -Descending | Select-Object -Skip 3 | Remove-Item -Recurse -Force
    }

    Set-ProgressoInst 32 'Copiando arquivos...'
    New-Item -ItemType Directory -Path $DirApp -Force | Out-Null
    if (-not $mesmaPasta) {
        foreach ($arq in $ArquivosApp) {
            $src = Join-Path $Origem $arq
            if (Test-Path -LiteralPath $src) { Copy-Item -LiteralPath $src -Destination $DirApp -Force }
        }
    }
    Get-ChildItem $DirApp -File | Unblock-File

    if (Test-Path $exe) { Remove-Item $exe -Force }   # nunca deixar um EXE de versão antiga
    if ($Opcoes.Exe) {
        Set-ProgressoInst 45 'Gerando o executável (pode baixar o módulo ps2exe; até 1-2 min)...'
        if (-not (Build-ExeApp)) { $avisos += 'Não foi possível gerar o .exe (ps2exe indisponível ou sem internet). Os atalhos usam o PowerShell oculto, com o mesmo funcionamento.' }
    }

    Set-ProgressoInst 72 'Criando atalhos...'
    $at = Get-AtalhosApp
    foreach ($velho in $AtalhosAntigos) { $p = Join-Path ([Environment]::GetFolderPath('Desktop')) $velho; if (Test-Path $p) { Remove-Item $p -Force } }
    New-AtalhoApp $at.Menu 'Hub' 'Painel de contas, status e troca de senha do AD'
    if ($Opcoes.Desktop) { New-AtalhoApp $at.Desktop 'Hub' 'Painel de contas, status e troca de senha do AD' } elseif (Test-Path $at.Desktop) { Remove-Item $at.Desktop -Force }
    if ($Opcoes.Inicio) { New-AtalhoApp $at.Inicio 'Iniciar' 'Inicia o monitor de cada conta marcada (runas /netonly) no logon' } elseif (Test-Path $at.Inicio) { Remove-Item $at.Inicio -Force }

    Set-ProgressoInst 86 'Registrando em Aplicativos instalados...'
    $man = Get-Manifesto $DirApp
    $versao = if ($man) { [string]$man.Versao } else { $VersaoApp }
    if (-not (Test-Path $ChaveDesinstalar)) { New-Item $ChaveDesinstalar -Force | Out-Null }
    $tam = [int]((Get-ChildItem $DirApp -File | Measure-Object Length -Sum).Sum / 1KB)
    $valores = [ordered]@{
        DisplayName     = 'Senha AD'
        DisplayVersion  = $versao
        Publisher       = 'Senha AD (uso interno)'
        DisplayIcon     = (Join-Path $DirApp 'SenhaAD.ico')
        InstallLocation = $DirApp
        InstallDate     = (Get-Date -Format 'yyyyMMdd')
        UninstallString = ('"{0}" -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{1}" -Modo Desinstalar' -f $PsExe, (Join-Path $DirApp 'AD-SenhaMonitor.ps1'))
    }
    foreach ($k in $valores.Keys) { Set-ItemProperty $ChaveDesinstalar -Name $k -Value $valores[$k] }
    Set-ItemProperty $ChaveDesinstalar -Name NoModify -Value 1 -Type DWord
    Set-ItemProperty $ChaveDesinstalar -Name NoRepair -Value 1 -Type DWord
    Set-ItemProperty $ChaveDesinstalar -Name EstimatedSize -Value $tam -Type DWord

    return [pscustomobject]@{ Versao = $versao; Ativos = $ativos; Avisos = $avisos; Bandeja = $tinhaBandeja }
}

function New-ToggleInst([string]$Texto, [bool]$Valor, [int]$X, [int]$Y, [int]$Larg) {
    $t = New-Object SenhaAD.Toggle
    $t.Text = $Texto; $t.Checked = $Valor
    $t.Location = New-Object System.Drawing.Point($X, $Y); $t.Size = New-Object System.Drawing.Size($Larg, (D 28))
    return $t
}

function Show-Instalador([switch]$Silencioso, [switch]$Reabrir) {
    $origem = if ($PSCommandPath) { Split-Path $PSCommandPath } else { Split-Path ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) }
    $man = Get-Manifesto $origem
    $versaoNova = if ($man) { [string]$man.Versao } else { $VersaoApp }
    $instalada = Get-VersaoInstalada
    $jaInstalado = Test-Path (Join-Path $DirApp 'AD-SenhaMonitor.ps1')
    $at = Get-AtalhosApp

    $W = D 470; $P = D 24; $Larg = $W - 2 * $P
    $f = New-Object SenhaAD.DarkForm
    $f.Radius = D 16; $f.Width = $W; $f.Height = D 560
    $f.ShowInTaskbar = $true; $f.TopMost = $true
    $f.Text = if ($jaInstalado) { 'Atualizar Senha AD' } else { 'Instalar Senha AD' }
    try { $f.Icon = [SenhaAD.Kit]::ToIcon([SenhaAD.Kit]::Simbolo(1, 32)) } catch { }

    $f.Controls.Add((New-Icone 1 $P ($P - (D 2)) 30))
    $tit = New-Rotulo $f.Text ($P + (D 42)) ($P + (D 2)) ($Larg - (D 70)) 12.5 'Bold' $Cor.Titulo
    $f.Controls.Add($tit)
    $fechar = New-Fechar $W $P
    $f.Controls.Add($fechar)
    $verTxt = "Versão $versaoNova" + $(if ($instalada) { "  ·  instalada: $instalada" } else { '' })
    $ver = New-Rotulo $verTxt $P ($tit.Bottom + (D 8)) $Larg 9 'Regular' $Cor.Suave
    $f.Controls.Add($ver)
    $desc = New-Rotulo "Instala para o seu usuário em $DirApp, sem precisar de administrador. As contas cadastradas e as configurações de avisos são mantidas." $P ($ver.Bottom + (D 10)) $Larg 9.75 'Regular' $Cor.Texto
    $f.Controls.Add($desc)

    $y = $desc.Bottom + (D 14)
    $temAD = [bool](Get-Module -ListAvailable ActiveDirectory)
    $f.Controls.Add((New-Icone $(if ($temAD) { 0 } else { 1 }) $P ($y + (D 1)) 18))
    $txtAD = if ($temAD) { 'RSAT encontrado: o acesso ao AD usará Get-ADUser / Set-ADAccountPassword.' }
             else { 'RSAT não encontrado: será usado o modo nativo do Windows (.NET/LDAP), com o mesmo funcionamento. Ao abrir o painel, o Senha AD oferece instalar o RSAT (pede permissão de administrador); depois ele passa a ser usado automaticamente.' }
    $req = New-Rotulo $txtAD ($P + (D 26)) $y ($Larg - (D 26)) 9 'Regular' $(if ($temAD) { $Cor.Ok } else { $Cor.Texto })
    $f.Controls.Add($req)

    $y = $req.Bottom + (D 14)
    $sec = New-Rotulo 'OPÇÕES' $P $y $Larg 8.25 'Bold' $Cor.Suave
    $f.Controls.Add($sec); $y = $sec.Bottom + (D 4)
    $tExe  = New-ToggleInst 'Gerar executável (.exe, sem janela de console)' $(if ($jaInstalado) { Test-Path (Join-Path $DirApp 'SenhaAD.exe') } else { $true }) $P $y $Larg; $y += D 32
    $tIni  = New-ToggleInst 'Iniciar os monitores com o Windows' $(if ($jaInstalado) { Test-Path $at.Inicio } else { $true }) $P $y $Larg; $y += D 32
    $tDesk = New-ToggleInst 'Atalho "Senha AD" na área de trabalho' $(if ($jaInstalado) { Test-Path $at.Desktop } else { $true }) $P $y $Larg; $y += D 32
    $tAbrir = New-ToggleInst 'Abrir o painel ao concluir' $true $P $y $Larg; $y += D 40
    $f.Controls.AddRange(@($tExe, $tIni, $tDesk, $tAbrir))

    $trilho = New-Object SenhaAD.RoundPanel
    $trilho.Radius = D 4; $trilho.Fill = $Cor.Campo; $trilho.BackColor = $Cor.Campo
    $trilho.Location = New-Object System.Drawing.Point($P, $y); $trilho.Size = New-Object System.Drawing.Size($Larg, (D 8))
    $barra = New-Object SenhaAD.RoundPanel
    $barra.Radius = D 4; $barra.Fill = [SenhaAD.Kit]::NivelCor(1); $barra.BackColor = $Cor.Campo
    $barra.Location = New-Object System.Drawing.Point(0, 0); $barra.Size = New-Object System.Drawing.Size((D 10), (D 8))
    $trilho.Controls.Add($barra)
    $f.Controls.Add($trilho)
    $status = New-Rotulo 'Pronto para instalar.' $P ($trilho.Bottom + (D 8)) $Larg 9 'Regular' $Cor.Suave
    $f.Controls.Add($status)

    $meia = [int](($Larg - (D 8)) / 2)
    $bCancelar = New-Botao 'Cancelar' $P 0 $meia
    $bOk = New-Botao $(if ($jaInstalado) { 'Atualizar' } else { 'Instalar' }) ($P + $meia + (D 8)) 0 $meia -Primario
    $f.Controls.AddRange(@($bCancelar, $bOk))

    $script:Inst = @{
        Form = $f; Trilho = $trilho; Barra = $barra; Status = $status; Larg = $Larg; Margem = $P
        Ok = $bOk; Cancelar = $bCancelar; Fechar = $fechar; Toggles = @($tExe, $tIni, $tDesk, $tAbrir)
        Origem = $origem; Silencioso = [bool]$Silencioso; Reabrir = [bool]$Reabrir; Abrir = $tAbrir
        Estado = 'Pronto'; Resultado = $null
    }
    $script:Inst.Posicionar = {
        $i = $script:Inst
        $y = $i.Status.Bottom + (D 16)
        $i.Ok.Top = $y; $i.Cancelar.Top = $y
        $i.Form.Height = $y + (D 34) + $i.Margem
        Set-Centro $i.Form
    }
    & $script:Inst.Posicionar

    $script:Inst.Executar = {
        $i = $script:Inst
        $i.Estado = 'Executando'
        foreach ($t in $i.Toggles) { $t.Enabled = $false }
        $i.Ok.Enabled = $false; $i.Cancelar.Enabled = $false; $i.Fechar.Visible = $false
        try {
            $r = Install-SenhaAD -Origem $i.Origem -Opcoes @{ Exe = $i.Toggles[0].Checked; Inicio = $i.Toggles[1].Checked; Desktop = $i.Toggles[2].Checked }
            $i.Resultado = $r
            $txt = "Senha AD $($r.Versao) instalado com sucesso."
            if ($r.Ativos.Count) { $txt += ' Os monitores serão reiniciados: contas com senha no cofre voltam sozinhas.' }
            if ($r.Avisos.Count) { $txt += "`r`n" + ($r.Avisos -join "`r`n") }
            Set-ProgressoInst 100 $txt ([SenhaAD.Kit]::NivelCor(0))
            $i.Status.ForeColor = if ($r.Avisos.Count) { $Cor.Alerta } else { $Cor.Ok }
            $i.Estado = 'Concluido'
            $i.Ok.Text = 'Concluir'; $i.Ok.Enabled = $true
            $i.Cancelar.Visible = $false; $i.Ok.Left = $i.Cancelar.Left; $i.Ok.Width = $i.Larg
        } catch {
            Write-Log ('Falha na instalação: ' + (Format-ErroLog $_)) 'ERRO'
            Set-ProgressoInst 100 "Falha na instalação: $($_.Exception.Message)" ([SenhaAD.Kit]::NivelCor(3))
            $i.Status.ForeColor = $Cor.Erro
            $i.Estado = 'Erro'
            $i.Ok.Text = 'Tentar de novo'; $i.Ok.Enabled = $true; $i.Cancelar.Enabled = $true; $i.Cancelar.Text = 'Fechar'
            foreach ($t in $i.Toggles) { $t.Enabled = $true }
        }
        & $i.Posicionar
        if ($i.Estado -eq 'Concluido' -and $i.Silencioso -and -not $i.Resultado.Avisos.Count) {
            $tm = New-Object System.Windows.Forms.Timer; $tm.Interval = 1800
            $tm.add_Tick({ $this.Stop(); $this.Dispose(); $script:Inst.Form.Close() })
            $tm.Start()
        }
    }

    $bOk.add_Click({
        $i = $script:Inst
        if ($i.Estado -eq 'Concluido') { $i.Form.Close() } else { & $i.Executar }
    })
    $bCancelar.add_Click({ $this.FindForm().Close() })
    $f.add_FormClosing({ if ($script:Inst.Estado -eq 'Executando') { $_.Cancel = $true } })
    $f.add_Shown({ $this.Activate(); if ($script:Inst.Silencioso) { & $script:Inst.Executar } })
    [void]$f.ShowDialog()

    $i = $script:Inst
    $f.Dispose()
    if ($i.Estado -eq 'Concluido') {
        if ($RetomarInicio -or $i.Resultado.Ativos.Count) { Start-AppInstalada 'Iniciar' }   # reabre os monitores (e a bandeja)
        elseif ($i.Resultado.Bandeja) { Start-AppInstalada 'Bandeja' }                     # sem monitores: só o ícone da bandeja
        if ($i.Reabrir -or $i.Abrir.Checked) { Start-AppInstalada 'Hub' }
    }
    elseif ($RetomarInicio) { Start-AppInstalada 'Iniciar' }   # atualização no logon falhou: sobe a versão instalada mesmo assim
}

function Invoke-Desinstalar {
    if (-not (Show-Confirmacao 'Desinstalar Senha AD' 'Os monitores serão encerrados e os atalhos e arquivos do programa serão removidos.' 2 'Desinstalar')) { return }
    $apagarDados = Show-Confirmacao 'Contas e configurações' 'Remover também as contas cadastradas e as configurações de avisos? Escolha "Manter" se pretende reinstalar.' 1 'Remover tudo' 'Manter'
    Stop-ProcessosApp
    $at = Get-AtalhosApp
    foreach ($p in @($at.Inicio, $at.Desktop, $at.Menu) + @($AtalhosAntigos | ForEach-Object { Join-Path ([Environment]::GetFolderPath('Desktop')) $_ })) {
        if (Test-Path $p) { Remove-Item $p -Force }
    }
    if (Test-Path $ChaveDesinstalar) { Remove-Item $ChaveDesinstalar -Recurse -Force }
    if ($apagarDados -and (Test-Path $ChaveReg)) { Remove-Item $ChaveReg -Recurse -Force }
    [void](Wait-ArquivoLivre (Join-Path $DirApp 'SenhaAD.exe') 15)
    try { if (Test-Path $DirApp) { Remove-Item $DirApp -Recurse -Force } } catch { }
    [void](Show-Confirmacao 'Senha AD removido' 'A desinstalação foi concluída.' 0 'OK' -SemCancelar)
}

function Invoke-AtualizacaoHub {
    <# Botão "Atualizar" do painel: escolhe o .zip do patch, valida e aplica. #>
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Title = 'Selecione o pacote de atualização do Senha AD'
    $dlg.Filter = 'Pacote Senha AD (*.zip)|*.zip'
    if ($dlg.ShowDialog() -ne 'OK') { return }

    $temp = Join-Path $env:TEMP ('SenhaAD-update-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
    try {
        Expand-Archive -LiteralPath $dlg.FileName -DestinationPath $temp -Force
    } catch {
        [void](Show-Confirmacao 'Pacote inválido' "Não foi possível abrir o arquivo: $($_.Exception.Message)" 3 'OK' -SemCancelar); return
    }
    # aceita o zip com os arquivos na raiz ou dentro de uma pasta
    $raiz = $temp
    if (-not (Test-Path (Join-Path $temp 'versao.json'))) {
        $sub = Get-ChildItem $temp -Directory | Where-Object { Test-Path (Join-Path $_.FullName 'versao.json') } | Select-Object -First 1
        if ($sub) { $raiz = $sub.FullName }
    }
    $t = Test-Pacote $raiz
    Write-Log "Pacote de atualização $([IO.Path]::GetFileName($dlg.FileName)): $(if ($t.Ok) { "válido, versão $($t.Manifesto.Versao)" } else { "recusado - $($t.Mensagem)" })"
    if (-not $t.Ok) { [void](Show-Confirmacao 'Pacote inválido' $t.Mensagem 3 'OK' -SemCancelar); Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue; return }

    $nova = [string]$t.Manifesto.Versao
    $atual = $VersaoApp
    $cmp = (ConvertTo-Versao $nova).CompareTo((ConvertTo-Versao $atual))
    $notas = if ($t.Manifesto.Notas) { "`r`n`r`nNovidades: $($t.Manifesto.Notas)" } else { '' }
    $texto = switch ([math]::Sign($cmp)) {
        1       { "Atualizar da versão $atual para $nova?$notas`r`n`r`nOs monitores serão reiniciados (o runas pedirá a senha de cada conta) e um backup da versão atual ficará em $DirApp\backup." }
        0       { "A versão $nova já está instalada. Reinstalar mesmo assim?" }
        default { "Atenção: o pacote é de uma versão ANTERIOR ($nova) à instalada ($atual). Instalar mesmo assim?" }
    }
    $nivel = if ($cmp -lt 0) { 2 } else { 1 }
    if (-not (Show-Confirmacao 'Atualizar Senha AD' $texto $nivel 'Atualizar agora')) { Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue; return }

    # O instalador da NOVA versão faz a troca; o painel fecha para liberar os arquivos.
    $ps1 = Join-Path $raiz 'AD-SenhaMonitor.ps1'
    Start-Process -FilePath $PsExe -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "{0}" -Modo Instalar -Silencioso -Reabrir' -f $ps1)
    if ($script:Hub -and $script:Hub.Form) { $script:Hub.Form.Close() }
}
#endregion

#region ============================ Ícone único na bandeja (agente) ============================
# Um só ícone para todas as contas. Os monitores (um por conta, em runas /netonly) rodam sem ícone
# e gravam o status no HKCU; o agente lê esse status e mostra o pior caso.
$NomeBandeja = 'Local\SenhaAD-Bandeja'

function Test-BandejaAtiva {
    $m = $null
    if ([System.Threading.Mutex]::TryOpenExisting("$NomeBandeja-Mutex", [ref]$m)) { $m.Dispose(); return $true }
    return $false
}

function Send-SinalBandeja([string]$Nome) {
    $ev = $null
    if ([System.Threading.EventWaitHandle]::TryOpenExisting("$NomeBandeja-$Nome", [ref]$ev)) { [void]$ev.Set(); $ev.Dispose(); return $true }
    return $false
}

function Start-Bandeja {
    if (Test-BandejaAtiva) { return }
    $cmd = Get-AutoComando 'Bandeja'
    Start-Process -FilePath $cmd.Arquivo -ArgumentList $cmd.Args
}

function Get-ResumoContas {
    $pref = Get-Preferencias
    $itens = foreach ($c in @(Get-Contas | Where-Object { $_.Monitorar })) {
        $ativo = Test-MonitorAtivo $c.Id
        $nivel = 5; $txt = 'sem leitura'
        if (-not $ativo) { $txt = 'monitor parado' }
        elseif ($c.Situacao -in 'Credencial', 'Bloqueada', 'Trocada') { $txt = 'reautenticar' }
        elseif ($c.Situacao -eq 'Expirada') { $nivel = 4; $txt = 'expirada' }
        elseif ($c.PwdLastSet) {
            $calc = Get-CalculoSenha ([int64]$c.PwdLastSet) $pref ([int64]$c.ExpiraAD)
            $nivel = $calc.Nivel
            $txt = if ($calc.Expirada) { 'expirada' } else { Format-Dias $calc.Dias }
            if ($c.Situacao -eq 'Rede') { $txt += ' (AD indisponível)' }
            if ($c.Bloqueada) { $nivel = 4; $txt = 'conta bloqueada' }
            elseif ($c.Tentativas -gt 0) { $nivel = [math]::Max($nivel, 2); $txt += " · $($c.Tentativas) tentativa(s) inválida(s)" }
        }
        [pscustomobject]@{ Conta = $c; Nivel = $nivel; Texto = $txt; Ativo = $ativo }
    }
    return @($itens)
}

function Get-PesoNivel([int]$n) { switch ($n) { 4 { 6 } 3 { 5 } 5 { 4 } 2 { 3 } 1 { 2 } default { 1 } } }

function Update-IconeAgente {
    $r = Get-ResumoContas
    if (-not $r.Count) { Set-IconeBandeja 5 'Senha AD: nenhuma conta monitorada'; return }
    $pior = $r | Sort-Object { Get-PesoNivel $_.Nivel } -Descending | Select-Object -First 1
    $dica = if ($r.Count -eq 1) { "Senha AD · $($pior.Conta.Usuario): $($pior.Texto)" }
            else { "Senha AD · $($r.Count) contas · $($pior.Conta.Usuario): $($pior.Texto)" }
    Set-IconeBandeja $pior.Nivel $dica
}

function Open-Painel { $cmd = Get-AutoComando 'Hub'; Start-Process -FilePath $cmd.Arquivo -ArgumentList $cmd.Args }

function Invoke-AcaoConta([string]$Id, [string]$AcaoConta) {
    $c = Get-Conta $Id
    if (-not $c) { return }
    switch ($AcaoConta) {
        'Status'       { if (-not (Send-Sinal $Id 'Status')) { Start-ViaRunas $c 'Status' } }
        'Trocar'       { if (-not (Send-Sinal $Id 'Trocar')) { Start-ViaRunas $c 'Trocar' } }
        'Iniciar'      { Start-ViaRunas $c }
        'Reautenticar' {
            [void](Send-Sinal $Id 'Sair')
            $limite = (Get-Date).AddSeconds(8)
            while ((Test-MonitorAtivo $Id) -and (Get-Date) -lt $limite) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 250 }
            Start-ViaRunas $c
        }
    }
}

function Update-MenuAgente {
    $m = $script:Tray.ContextMenuStrip
    $m.Items.Clear()
    $abrir = $m.Items.Add('Abrir painel de contas', $null, { Open-Painel })
    $abrir.Font = New-Object System.Drawing.Font($abrir.Font, [System.Drawing.FontStyle]::Bold)
    [void]$m.Items.Add('-')
    $resumo = Get-ResumoContas
    if (-not $resumo.Count) { $v = $m.Items.Add('Nenhuma conta monitorada'); $v.Enabled = $false }
    foreach ($r in $resumo) {
        $it = New-Object System.Windows.Forms.ToolStripMenuItem("$($r.Conta.Usuario) ($($r.Conta.Dominio)) · $($r.Texto)")
        $it.Image = [SenhaAD.Kit]::Simbolo($r.Nivel, 32)
        $opcoes = if ($r.Ativo) { @(@('Ver status', 'Status'), @('Alterar senha', 'Trocar'), @('Reautenticar', 'Reautenticar')) }
                  else { @(@('Iniciar monitor', 'Iniciar'), @('Alterar senha', 'Trocar')) }
        foreach ($o in $opcoes) {
            $sub = $it.DropDownItems.Add($o[0])
            $sub.Tag = "$($r.Conta.Id)|$($o[1])"
            $sub.add_Click({ $partes = $this.Tag -split '\|', 2; Invoke-AcaoConta $partes[0] $partes[1] })
        }
        [void]$m.Items.Add($it)
    }
    [void]$m.Items.Add('-')
    [void]$m.Items.Add('Configurar notificações', $null, {
        $script:DialogoAberto = $true
        try { [void](Show-Configuracoes) } finally { $script:DialogoAberto = $false }
        Update-IconeAgente
    })
    $pendAtu = Get-AtualizacaoPendenteSegura
    if ($pendAtu) {
        $ia = $m.Items.Add("Atualização $($pendAtu.Versao) pronta: ver novidades e instalar…", $null, { $p = Get-AtualizacaoPendenteSegura; if ($p) { Show-NotasPendente $p } })
        $ia.Font = New-Object System.Drawing.Font($ia.Font, [System.Drawing.FontStyle]::Bold)
    } elseif ($script:UltimaNova) {
        $ia = $m.Items.Add("Versão $($script:UltimaNova.Manifesto.Versao) disponível: ver novidades e atualizar…", $null, { Show-AtualizacaoDaBandeja })
        $ia.Font = New-Object System.Drawing.Font($ia.Font, [System.Drawing.FontStyle]::Bold)
    }
    [void]$m.Items.Add('Atualizações…', $null, {
        $script:DialogoAberto = $true
        try { Show-ConfigAtualizacao } finally { $script:DialogoAberto = $false }
    })
    [void]$m.Items.Add('Exportar diagnóstico…', $null, { Export-Diagnostico })
    [void]$m.Items.Add('Sair (encerrar todos os monitores)', $null, {
        foreach ($c in Get-Contas) { [void](Send-Sinal $c.Id 'Sair') }
        $script:Contexto.ExitThread()
    })
}

function Start-Agente {
    $criado = $false
    $script:MutexAgente = New-Object System.Threading.Mutex($true, "$NomeBandeja-Mutex", [ref]$criado)
    if (-not $criado) { return }
    $script:Pref = Get-Preferencias
    $script:EvAgente = @{}
    foreach ($n in 'Sair', 'Atualizar') {
        $script:EvAgente[$n] = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, "$NomeBandeja-$n")
    }

    Write-Log 'Ícone da bandeja iniciado'
    $script:Tray = New-Object System.Windows.Forms.NotifyIcon
    $script:Tray.ContextMenuStrip = New-Object System.Windows.Forms.ContextMenuStrip
    $script:Tray.ContextMenuStrip.add_Opening({ Update-MenuAgente })
    $script:Tray.add_MouseClick({ if ($_.Button -eq 'Left') { Open-Painel } })
    Update-IconeAgente
    $script:Tray.Visible = $true
    try { Start-AtualizacaoBandeja } catch { Write-Log ('Atualização: não iniciou na bandeja: ' + (Format-ErroLog $_)) 'AVISO' }

    $script:TimerAgente = New-Object System.Windows.Forms.Timer
    $script:TimerAgente.Interval = 30000
    $script:TimerAgente.add_Tick({ Update-IconeAgente })
    $script:TimerSinaisAgente = New-Object System.Windows.Forms.Timer
    $script:TimerSinaisAgente.Interval = 1000
    $script:TimerSinaisAgente.add_Tick({
        if ($script:EvAgente.Sair.WaitOne(0)) { $script:Contexto.ExitThread(); return }
        if ($script:EvAgente.Atualizar.WaitOne(0)) { Update-IconeAgente }
    })
    $script:TimerAgente.Start(); $script:TimerSinaisAgente.Start()

    $script:Contexto = New-Object System.Windows.Forms.ApplicationContext
    try { [System.Windows.Forms.Application]::Run($script:Contexto) }
    finally {
        $script:TimerAgente.Stop(); $script:TimerSinaisAgente.Stop()
        if ($script:TimerAtu) { $script:TimerAtu.Stop() }
        $script:Tray.Visible = $false; $script:Tray.Dispose()
        try { $script:MutexAgente.ReleaseMutex() } catch { }; $script:MutexAgente.Dispose()
    }
}

function Stop-ProcessosApp {
    <# Encerra o ícone, os monitores e qualquer processo de versões anteriores (que usavam outros nomes de sinal). #>
    [void](Send-SinalBandeja 'Sair')
    Stop-TodosMonitores
    try {
        Get-CimInstance Win32_Process -Filter "Name='powershell.exe' OR Name='SenhaAD.exe'" -ErrorAction Stop | Where-Object {
            $_.ProcessId -ne $PID -and $_.CommandLine -and
            $_.CommandLine -match 'AD-SenhaMonitor\.ps1|SenhaAD\.exe' -and
            $_.CommandLine -notmatch '-Modo\s+(Instalar|Desinstalar)'
        } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    } catch { }
    Start-Sleep -Milliseconds 800
}
#endregion

#region ============================ Entrada ============================
Write-Log ("Início: modo=$Modo versão=$VersaoApp PS=$($PSVersionTable.PSVersion) Windows=$([Environment]::OSVersion.Version) 64bits=$([Environment]::Is64BitProcess)" + $(if ($Conta) { " conta=$Conta" } else { '' }) + $(if ($Acao) { " ação=$Acao" } else { '' }))
try {
switch ($Modo) {
    'Instalar'    { Show-Instalador -Silencioso:$Silencioso -Reabrir:$Reabrir }
    'Desinstalar' { Invoke-Desinstalar }
    'Hub'     { Show-Hub }
    'Bandeja' { Start-Agente }
    'Monitor' { Start-Monitor }
    'Iniciar' {
        # atualização já baixada e validada: instala ANTES de subir os monitores (o instalador retoma o início)
        if (-not $Conta) {
            $instalando = $false
            try { $instalando = Install-AtualizacaoPendente -RetomarInicio } catch { Write-Log ('Atualização na inicialização falhou: ' + (Format-ErroLog $_)) 'AVISO' }
            if ($instalando) { return }
        }
        Initialize-Contas
        if ($Conta) { $alvos = @(Get-Conta $Conta) } else { $alvos = @(Get-Contas | Where-Object { $_.Monitorar }) }
        Start-Bandeja   # ícone único na bandeja
        # Um runas por conta, um de cada vez (cada janela pede a senha da sua conta).
        foreach ($c in $alvos) { if ($c) { [void](Start-ViaRunas $c -PedirSenha:$PedirSenha) } }   # uma janela por vez, sem console
    }
    'Status'  { $c = Get-ContaPadrao; if ($c -and -not (Send-Sinal $c.Id 'Status')) { Start-ViaRunas $c 'Status' } }
    'Trocar'  { $c = Get-ContaPadrao; if ($c -and -not (Send-Sinal $c.Id 'Trocar')) { Start-ViaRunas $c 'Trocar' } }   # a troca usa a sessão runas
    'Config'  { $script:Pref = Get-Preferencias; $script:DialogoAberto = $true; [void](Show-Configuracoes) }
    'Sair'    {
        $alvos = if ($Conta) { @($Conta) } else { @(Get-Contas | ForEach-Object { $_.Id }) }
        foreach ($id in $alvos) { [void](Send-Sinal $id 'Sair') }
        if (-not $Conta) { [void](Send-SinalBandeja 'Sair') }
    }
}
} catch {
    Write-Log ("Erro fatal no modo ${Modo}: " + (Format-ErroLog $_)) 'ERRO'
    try { [void](Show-Confirmacao 'Senha AD: erro' "$($_.Exception.Message)`r`n`r`nOs detalhes foram registrados em $DirLogs." 3 'OK' -SemCancelar) }
    catch { [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, 'Senha AD') | Out-Null }
}
#endregion
