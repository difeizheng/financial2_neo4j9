# Financial Knowledge Graph System - Quick Start

## Prerequisites

- Docker Desktop installed
- At least 4GB RAM available for containers

## Quick Start

### 1. Clone and navigate

```bash
cd financial_kg_system
```

### 2. Set environment variables (optional)

Create `.env` file:

```bash
# Optional: For LLM features
ANTHROPIC_API_KEY=your_api_key_here

# Neo4j credentials (default)
NEO4J_USERNAME=neo4j
NEO4J_PASSWORD=password
```

### 3. Start services

```bash
# Start Neo4j and the application
docker-compose up -d

# Wait for Neo4j to be ready (about 30 seconds)
sleep 30
```

### 4. Access services

- **Neo4j Browser**: http://localhost:7474
  - Username: `neo4j`
  - Password: `password`
  
- **Streamlit Frontend**: http://localhost:8501

- **FastAPI Docs**: http://localhost:8000/docs (when API is enabled)

### 5. Stop services

```bash
docker-compose down

# To also remove volumes (deletes all data):
docker-compose down -v
```

## Development Mode

```bash
# Build with development stage
docker-compose build --build-arg TARGET=development

# Run with live reload
docker-compose up
```

## Data Persistence

Data is persisted in Docker volumes:
- `neo4j_data`: Graph database
- `neo4j_logs`: Neo4j logs
- `./uploads`: Uploaded Excel files
- `./data`: Application data

## Troubleshooting

### Neo4j won't start

Check if ports are already in use:
```bash
# Check port usage
netstat -an | grep 7474
netstat -an | grep 7687

# Stop any existing Neo4j instances
docker stop neo4j-financial
docker rm neo4j-financial
```

### Reset everything

```bash
# Stop and remove everything including volumes
docker-compose down -v

# Remove images
docker-compose down --rmi all

# Start fresh
docker-compose up -d
```

### Check logs

```bash
# Neo4j logs
docker logs neo4j-financial

# Application logs
docker logs financial-kg-app

# Follow logs
docker-compose logs -f
```

## Production Deployment

For production deployment:

1. Change default passwords in `docker-compose.yml`
2. Use environment variables for sensitive data
3. Enable SSL/TLS for Neo4j
4. Set up proper backup procedures
5. Use a reverse proxy (nginx/traefik)

Example production `.env`:

```bash
NEO4J_AUTH=neo4j/secure_random_password
ANTHROPIC_API_KEY=sk-ant-...
NEO4J_dbms_memory_heap_max__size=4G
```
