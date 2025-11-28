NewPed backend (FastAPI) - Recebe Excel + parâmetros e devolve ZIP com PEDIDOS, MTRIX e relatório.

Build Docker:
  docker build -t newped-backend:latest .

Run local:
  docker run -p 8000:8000 newped-backend:latest

Endpoint:
  POST /api/process
  Form fields:
    - company (string)  (informacional, não altera lógica)
    - meta_total (float)
    - limite_pedidos (int)
    - numero_nota_inicial (int)
    - produtos_prioritarios (string) e.g. "8903,8091,8093"
    - file (file) -> Excel (.xlsx) with sheets "Clientes" and "Produtos"

Retorna:
  - zip com os arquivos gerados
