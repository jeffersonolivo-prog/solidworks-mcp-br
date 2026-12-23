# solidworks-mcp-br

Conecta o **Claude** ao **SolidWorks** no Windows. Você descreve a peça em português e o Claude cria o esboço, a feature e confere as medidas no seu SolidWorks.

Feito para projetistas mecânicos, sem precisar programar. Faz parte do minicurso gratuito **Claude + SolidWorks**: https://youtube.com/@jeffersonolivo

## O que você precisa

- Windows 10 ou mais novo
- SolidWorks instalado e com licença
- Aplicativo do Claude para computador: https://claude.ai/download
- Python 3.10 ou mais novo: https://www.python.org/downloads/ (na instalação, marque **Add python.exe to PATH**)

Desenvolvido e testado no **SolidWorks 2023 SP5 em português**. Outras versões ainda não foram testadas. Se você testar, conte em uma *issue*.

## Instalação

1. Nesta página, clique em **Code** e depois em **Download ZIP**.
2. Clique com o botão direito no arquivo baixado e escolha **Extrair tudo**. Use uma pasta fixa, por exemplo `C:\solidworks-mcp-br`.
3. Dentro da pasta, dê dois cliques em **INSTALAR.bat** e siga as mensagens.
4. Abra o SolidWorks e depois o Claude.

O instalador só mexe na conexão `solidworks` do Claude e faz uma cópia de segurança antes. O Windows pode mostrar um aviso por ser um arquivo baixado da internet: leia o conteúdo do arquivo, se quiser, antes de permitir.

## Primeiro teste

Cole no Claude:

> Verifique a conexão com o SolidWorks. Qual é a versão e qual documento está aberto?

Depois:

> Crie uma peça nova com um bloco de 50 x 30 x 20 mm, com o esboço centrado na origem e totalmente definido. Informe o volume e não salve.

O volume certo é **30 cm³**.

## Segurança: leia antes de usar

- O servidor roda no seu computador, **com as suas permissões**. Ele pode criar, alterar e salvar arquivos.
- O Claude pede autorização para usar as ferramentas. Leia antes de permitir.
- Treine em peça nova ou em cópia, nunca direto no projeto do cliente.
- O que o Claude lê do modelo (nomes, medidas, imagens) vai para a conversa. Confira se a sua empresa e o contrato permitem.
- No computador da empresa, fale antes com o setor de TI.
- **Confira sempre o resultado.** O Claude erra, e a responsabilidade pelo projeto continua sendo sua.

### Execução livre

Vem **desligada**. Ligada, ela acrescenta duas ferramentas: `run_python`, que executa qualquer código Python escrito pelo Claude, e `run_macro`, que roda macros VBA. É muito poderosa e, por isso mesmo, pode afetar qualquer arquivo seu. Para ligar ou desligar, rode o `INSTALAR.bat` de novo.

## O que ele faz

| Área | Ferramentas |
|---|---|
| Modelar | `modelar`: esboços, extrusão, corte, revolução, furos, filetes, chanfros, padrões, chapa metálica, montagem, desenho |
| Documentos | abrir, criar, salvar, fechar, cópia de segurança, exportar (PDF, DWG, DXF, STEP, STL...) |
| Conferir | imagem do modelo, medidas, massa, erros de reconstrução, seleção atual |
| Parâmetros | cotas, variáveis globais, equações, propriedades, configurações |
| Janelas | lê e responde diálogos do SolidWorks |
| Documentação | busca na ajuda da API instalada com o SolidWorks (preparada no primeiro uso, ocupa cerca de 230 MB) |

## Se não funcionar

1. O SolidWorks está aberto? Rode o **TESTAR.bat**.
2. O Claude foi fechado por completo? Botão direito no ícone perto do relógio, **Sair**, e abra de novo.
3. O nome `solidworks` aparece em **+ > Conectores**, na caixa de mensagem do Claude?
4. Há alguma janela do SolidWorks esperando resposta?
5. SolidWorks e Claude precisam rodar com o mesmo usuário. Não abra só um deles como administrador.

Registros de erro: `%LOCALAPPDATA%\Claude\logs` ou `%APPDATA%\Claude\logs`.

## Desinstalar

Feche o Claude, rode o **DESINSTALAR.bat** e apague a pasta.

## Licença e créditos

Licença [MIT](LICENSE): uso livre, sem garantia. Veja os projetos que ajudaram este em [CREDITOS.md](CREDITOS.md).

Projeto independente, sem vínculo com a Dassault Systèmes ou com a Anthropic. SOLIDWORKS e Claude são marcas dos respectivos donos.
