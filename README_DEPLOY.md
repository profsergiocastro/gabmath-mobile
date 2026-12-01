# GabMath Mobile — publicação e correção

A pasta mobile_web contém a versão estática. Publique somente seus arquivos estáticos em hospedagem HTTPS, como GitHub Pages ou Netlify. Nunca publique o banco SQLite, PDFs de provas, gabaritos, nomes de alunos, resultados ou arquivos de teste.

## Uso
1. Leia o QR Code da prova. O payload GABMATH1 continua compatível.
2. Alinhe os quatro quadrados pretos do cartão com o guia verde, ajustado à quantidade de questões.
3. A câmera detecta os marcadores, corrige a perspectiva, valida a grade impressa e aguarda concordância entre dois quadros válidos.
4. Se necessário, use **Usar foto do cartão**. O modo diagnóstico permanece disponível.
5. Confira a imagem e toque nas letras para adicionar/remover marcações antes de confirmar e salvar. Não há salvamento automático.
6. Exporte os resultados regularmente. Os dados permanecem no armazenamento local do navegador, por origem.

## OMR atualizado em 30/11/2026
O leitor calibra as posições das bolhas a partir da geometria vetorial dos PDFs reais do GabMath, usa contraste local e amostras elípticas, valida a grade e combina detecção rápida com recuperação adaptativa/multiescala. O cartão impresso não foi alterado. A captura usa até 1.600 px no maior lado e a detecção em tempo real até 800 px. Cartões curtos têm critério de foco condicionado à evidência da grade. A classificação de branco, múltipla marcação e ambiguidade não é inferida a partir do gabarito.

Validação controlada no Chrome/OpenCV.js 4.9: 36/36 verificações comparativas (7/36 anteriormente), 24/24 cenários de câmera simulada com recuperação e teste de interface por foto, revisão, recálculo e armazenamento local. Foram usados cartões derivados de PDFs reais com marcas simuladas, não folhas preenchidas à mão ou uma câmera física de celular. Validar em Android/iOS antes da publicação definitiva. Os resultados não representam uma taxa universal de precisão.

OpenCV.js e jsQR são carregados de CDN; a primeira abertura pode exigir internet. O navegador exige HTTPS ou localhost para acesso à câmera. A correção pelo QR funciona no cliente, sem depender do servidor de provas.

## Publicação e reversão
A fonte local é mobile_web. Compare com o clone de publicação arquivado em GabMath_Arquivo/publicacao_mobile/_publish_gabmath_mobile. Não faça push/deploy automaticamente. Preserve a mesma origem para manter os resultados locais; exporte-os antes da atualização.

Backup anterior: GabMath_Arquivo/mobile_backups/20261130_232147_antes_OMR/mobile_web. Para reverter, preserve a versão nova e restaure os arquivos do backup verificado. A reversão de código não deve limpar o armazenamento local.
