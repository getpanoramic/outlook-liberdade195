# Outlook Liberdade195

Suplementos COM para o Outlook clássico no Windows.

## Componentes

- `src/Arquivar-Liberdade195` contém o suplemento que propõe pastas para arquivar mensagens selecionadas.
- `src/Enviar-para-chat` contém o suplemento que guarda uma mensagem como ficheiro `.msg` e abre o ChatGPT para o utilizador a anexar.

## Privacidade e configuração

As configurações individuais, certificados, palavras-passe, histórico, exemplos de arquivo, aprendizagem, emails e ficheiros `.msg` ficam fora deste repositório. O certificado localhost é criado durante a instalação de cada utilizador.

O suplemento de arquivo usa Node.js e Windows PowerShell localmente. A integração com Outlook depende do perfil e da árvore de pastas configurados em cada PC.

## Instalação

Cada componente ainda precisa de instruções de instalação individuais. Não executar os scripts das pastas `src` antes de confirmar os requisitos e o processo de instalação.
