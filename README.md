# VOS 2.0

Controle operacional portuário: navios, ternos, ocorrências e cópia de valores para Excel.

Site estático, sem login e sem servidor de dados. Os registros são armazenados no navegador de cada usuário.

O preenchimento inclui conferência de pendências, contexto fixo de navio/terno/horário, saldo de tampas por bay e cópia em dois blocos para Excel, evitando a coluna GUT protegida.

Os tempos calculados guardam as regras usadas em cada hora. Para aplicar configurações novas a um registro existente, use Recalcular hora. Os ajustes manuais ficam identificados e podem voltar ao automático.

Em **Navios**, use **Importar operação do Excel** para continuar os lançamentos de um VOS 4.0 salvo em `.xlsm` ou `.xlsx`. Confira a primeira data e escala de cada terno, selecione os horários e escolha onde continuar. Ao completar um navio cadastrado, os horários já preenchidos são preservados.

O navegador lê o arquivo localmente, sem executar macros nem enviar a planilha. Os registros não sincronizam entre PCs. O arquivo modelo e os registros dos usuários ficam fora deste repositório.

Em **Análise operacional**, confira os registros dos ternos, os saldos de tampas e gearboxes e as possíveis inconsistências por horário. Os saldos dependem das frases reconhecidas. Informe saldos anteriores ao primeiro registro em **Critérios**.

Na **Visão geral**, acompanhe a produção por horário, inclusive de ternos encerrados, as posições estimadas e os lançamentos no Excel. Quando houver informações contraditórias, confira a bay manualmente.

Depois de colar os movimentos, as paradas e as frases no Excel, confirme cada bloco. A **Conferência final** indica os lançamentos pendentes e permite voltar ao horário correspondente. Ao continuar uma hora importada, confira o acréscimo das novas ocorrências aos valores originais.

Em [Aprendizado](https://ricartt-galdino.github.io/vos-operacional/#aprendizado), selecione ou arraste vários arquivos VOS 4.0 em `.xlsx` ou `.xlsm`. Compare tempos por equipamento, consulte frases frequentes e filtre os registros que precisam de revisão. O histórico fica no navegador, separado da operação. As configurações continuam sob seu controle.

O CSV de tempos contém dados agregados. Os arquivos de frases e registros podem incluir texto original da equipe. Confira o conteúdo antes de compartilhar.

Hospedagem pelo GitHub Pages na branch `main`, diretório raiz. O arquivo `index.html` referencia os estilos e scripts necessários.
