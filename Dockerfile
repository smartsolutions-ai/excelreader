# Multi-stage build for .NET Excel Reader API
FROM mcr.microsoft.com/dotnet/sdk:8.0 AS build

# Set working directory
WORKDIR /src

# Copy project file and restore dependencies
COPY ["excelreader.csproj", "./"]
RUN dotnet restore "excelreader.csproj"

# Copy source code
COPY . .

# Build the application
RUN dotnet build "excelreader.csproj" -c Release -o /app/build

# Publish the application
RUN dotnet publish "excelreader.csproj" -c Release -o /app/publish /p:UseAppHost=false

# Runtime stage
FROM mcr.microsoft.com/dotnet/aspnet:8.0 AS runtime

# Set working directory
WORKDIR /app

# Copy published application from build stage
COPY --from=build /app/publish .

# Expose port 80 (Docker default)
EXPOSE 80

# Set environment variables
ENV ASPNETCORE_URLS=http://+:80
ENV ASPNETCORE_ENVIRONMENT=Production

# Create a non-root user for security
RUN adduser --disabled-password --gecos "" appuser && chown -R appuser /app
USER appuser

# Start the application
ENTRYPOINT ["dotnet", "excelreader.dll"] 