# Distribuir Tarefas entre a Equipe (VBA)

Macro que divide uma lista de tarefas entre as pessoas da equipe sem sobrecarregar ninguém e respeitando quem sabe fazer o quê.

## Como funciona

Na aba **Equipe**, os nomes ficam na coluna A e os tipos de tarefa na linha 1. No cruzamento você coloca:

- `1` para quem é a primeira opção naquele tipo, `2` para a segunda, `3` para a terceira;
- `X` para quem sabe fazer, sem preferência (conta como 3);
- vazio para quem não faz aquele tipo.

Na aba **Tarefas**, coluna A é a tarefa e coluna B é o tipo. A macro preenche quem ficou com cada tarefa, a prioridade usada e um resumo de quantas tarefas cada pessoa recebeu.

A escolha soma a quantidade de tarefas que a pessoa já recebeu com a prioridade dela. Assim, quem é prioridade 1 recebe primeiro, mas quando acumula demais o trabalho passa para o próximo. No topo do código, a constante `PESO_PRIORIDADE` regula isso: aumente para respeitar mais a prioridade, diminua para igualar mais a quantidade.

## Como instalar a macro

1. Baixe o arquivo `.bas` deste repositório.
2. No Excel, aperte **Alt + F11** para abrir o editor do VBA.
3. Menu **Arquivo > Importar arquivo** e escolha o `.bas`.
4. Feche o editor, aperte **Alt + F8**, escolha a macro e clique em **Executar**.

Para usar sempre, salve a planilha como **Pasta de Trabalho Habilitada para Macro (.xlsm)** ou importe o módulo na sua *Pasta de Macros Pessoal*.

## Testando

O arquivo `Exemplo_Distribuir_Tarefas.xlsx` já vem com uma equipe de quatro pessoas e 20 tarefas. Importe a macro nele e rode.

Esta macro nasceu de uma dúvida respondida no fórum Clube do Hardware e foi generalizada para servir a qualquer equipe.

## Licença

MIT. Pode usar, copiar e adaptar à vontade, inclusive em trabalho comercial.

---

Feito por **Rafael Maciel**, analista de dados. Se isso te ajudou, deixa uma ⭐ no repositório. Precisa de uma versão sob medida? Me chama no [LinkedIn](https://www.linkedin.com/in/rafaelmaciel-dados/).
