# Comercial 360

Pacote de produção para Railway com os dados operacionais no Supabase. O pacote contém apenas o código, as imagens da interface e o Dockerfile.

Configure no serviço as variáveis privadas COMERCIAL360_SUPABASE_URL, COMERCIAL360_SUPABASE_SECRET_KEY, COMERCIAL360_ADMIN_USER e COMERCIAL360_ADMIN_PASSWORD. Se usar um domínio próprio, configure também COMERCIAL360_ORIGIN com o endereço HTTPS completo e sem barra no fim. Com o domínio do Railway, o endereço é detectado automaticamente.

Abra /admin e entre com as credenciais da plataforma. Em Transferências, conecte a implantação /exec do Apps Script existente. Importe Pendentes, Faturadas ou Rupturas pelo formulário de espelhos. Após mudar status ou manifesto na planilha, use Sincronizar para atualizar a plataforma e a carteira.

Valide com dados fictícios o envio em cada aba e a leitura das alterações da planilha. Confira, após reiniciar o serviço, se a carteira, o estoque, os históricos e a conexão continuam disponíveis.
