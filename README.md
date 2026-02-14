# Notificador de Agenda com Voz

Utilitário diário para monitoramento do Google Agenda com alertas visuais e sonoros. Desenvolvido para técnicos e equipes evitarem perder compromissos importantes durante o fluxo de trabalho intenso.

## Funcionalidades

- **Monitoramento Multi-Agenda**: Verifica simultaneamente todas as agendas conectadas à sua conta Google.
- **Alertas de Voz**: Utiliza síntese de voz (TTS) para anunciar os próximos eventos, mantendo você informado sem precisar olhar para a tela.
- **Notificações Não-Bloqueantes**: Alertas visuais aparecem empilhados no canto direito da tela, garantindo que não interrompam seu trabalho atual.
- **Função Soneca**: Adie lembretes rapidamente por 5 minutos com um único clique.
- **Otimizado para Equipes**: Trata eventos compartilhados de forma inteligente, garantindo que todas as partes relevantes sejam notificadas, mesmo se os eventos forem duplicados entre agendas.

## Requisitos

- Windows 10/11
- Python 3.10+
- Projeto no Google Cloud com a API do Calendar habilitada

## Instalação

1. Clone este repositório.
2. Instale as dependências necessárias:
   ```bash
   pip install google-api-python-client google-auth-oauthlib google-auth-httplib2 pyttsx3 pywin32
   ```
3. Coloque seu arquivo `credentials.json` (do Console do Google Cloud) no diretório raiz.

## Como Usar

Execute o script diretamente:

```bash
python agenda_notificador.py
```

Na primeira execução, uma janela do navegador será aberta para autenticar com sua conta Google. Um arquivo `token.json` será gerado localmente para manter a sessão ativa.

## Configuração

- **Tempo de Alerta**: Defina quantos minutos antes de um evento você deseja receber a notificação (Padrão: 15 minutos).
- **Velocidade da Voz**: Ajustada para clareza (150wpm), mas pode ser alterada no código se desejar uma fala mais rápida.

## Executável (Portátil)

Este projeto inclui uma versão compilada na pasta `dist/`. Você pode usar este executável para rodar o programa em qualquer computador Windows sem precisar instalar Python ou bibliotecas.

**Nota**: Mesmo usando o executável, você ainda precisará do arquivo `credentials.json` na mesma pasta para a primeira autenticação.
