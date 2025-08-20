# Excel Reader API - Docker Setup

This document explains how to build and run the Excel Reader API using Docker.

## 🐳 Docker Setup

### Prerequisites
- Docker installed on your system
- Docker Compose (usually comes with Docker Desktop)

### Quick Start

#### Option 1: Using Docker Compose (Recommended)
```bash
# Build and run the application
docker-compose up --build

# Run in background
docker-compose up -d --build

# Stop the application
docker-compose down
```

#### Option 2: Using Docker Commands
```bash
# Build the Docker image
docker build -t excelreader-api .

# Run the container
docker run -d -p 8080:80 --name excelreader-container excelreader-api

# Stop and remove the container
docker stop excelreader-container
docker rm excelreader-container
```

## 🌐 Accessing the API

Once running, your API will be available at:
- **Local**: http://localhost:8080
- **Health Check**: http://localhost:8080/health
- **API Endpoint**: http://localhost:8080/api/exceldata/read-json?filePath=your-file.xlsx

## 📁 File Access

The Docker container can access Excel files in several ways:

### Option 1: Volume Mount (Recommended)
```bash
# Create a directory for Excel files
mkdir excel-files

# Copy your Excel files there
cp G32-Sites-3.xlsx excel-files/

# Run with volume mount
docker-compose up --build
```

### Option 2: Copy Files into Container
```bash
# Copy files during build (modify Dockerfile)
COPY excel-files/ /app/excel-files/
```

### Option 3: HTTP Upload
Use the API to upload files via HTTP requests.

## 🔧 Configuration

### Environment Variables
- `ASPNETCORE_ENVIRONMENT`: Set to `Production` in Docker
- `ASPNETCORE_URLS`: Set to `http://+:80` for container networking

### Port Mapping
- **Container Port**: 80 (internal)
- **Host Port**: 8080 (external)
- **Change Port**: Modify `docker-compose.yml` or `-p` flag

## 🚀 Production Deployment

### Build for Production
```bash
# Build optimized production image
docker build --target runtime -t excelreader-api:prod .

# Run production container
docker run -d -p 80:80 --name excelreader-prod excelreader-api:prod
```

### Docker Compose Production
```bash
# Use production compose file
docker-compose -f docker-compose.prod.yml up -d
```

## 📊 Monitoring

### Health Checks
The container includes health checks:
- **Endpoint**: `/health`
- **Interval**: 30 seconds
- **Timeout**: 10 seconds
- **Retries**: 3

### Logs
```bash
# View container logs
docker-compose logs -f

# View specific service logs
docker-compose logs -f excelreader-api
```

## 🛠️ Troubleshooting

### Common Issues

1. **Port Already in Use**
   ```bash
   # Change port in docker-compose.yml
   ports:
     - "8081:80"  # Use different host port
   ```

2. **File Access Issues**
   ```bash
   # Check volume mounts
   docker inspect excelreader-container
   ```

3. **Build Failures**
   ```bash
   # Clean build
   docker-compose down
   docker system prune -f
   docker-compose up --build
   ```

### Debug Mode
```bash
# Run with interactive shell
docker run -it --rm -p 8080:80 excelreader-api /bin/bash
```

## 📝 Docker Commands Reference

```bash
# List running containers
docker ps

# List all containers
docker ps -a

# View container logs
docker logs <container-id>

# Execute commands in running container
docker exec -it <container-id> /bin/bash

# Remove all stopped containers
docker container prune

# Remove unused images
docker image prune

# Full system cleanup
docker system prune -a
```

## 🔒 Security Notes

- Container runs as non-root user (`appuser`)
- Only necessary ports are exposed
- Production environment variables are set
- Health checks prevent unhealthy containers from running

## 📚 Additional Resources

- [Docker Documentation](https://docs.docker.com/)
- [.NET Docker Images](https://hub.docker.com/_/microsoft-dotnet)
- [Docker Compose Reference](https://docs.docker.com/compose/) 