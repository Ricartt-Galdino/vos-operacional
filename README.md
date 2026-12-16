# VOS 2.0

Controle operacional portuário: navios, ternos, ocorrências e cópia de valores para Excel.

Site estático, sem login e sem servidor de dados. Os registros são armazenados no navegador de cada usuário.

O preenchimento inclui conferência de pendências, contexto fixo de navio/terno/horário, saldo de tampas por bay e cópia em dois blocos para Excel, evitando a coluna GUT protegida.

Os tempos calculados guardam as regras usadas em cada hora. Para aplicar configurações novas a um registro existente, use Recalcular hora. Os ajustes manuais ficam identificados e podem voltar ao automático.

Não há envio direto ao Excel nem transferência de dados na interface atual. Os registros permanecem no navegador e não sincronizam entre PCs. O arquivo modelo e os registros dos usuários não fazem parte deste repositório.

Hospedagem pelo GitHub Pages na branch `main`, diretório raiz. Os arquivos ativos são `index.html`, `site.css`, `excel-row.js`, `phrases.js`, `navigation.js` e `auto-vos.js`.
