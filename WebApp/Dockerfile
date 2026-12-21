FROM mcr.microsoft.com/dotnet/sdk:8.0 AS build
WORKDIR /src
COPY WebApp/CurrencyRecognitionWeb.csproj ./WebApp/
RUN dotnet restore ./WebApp/CurrencyRecognitionWeb.csproj
COPY WebApp/ ./WebApp/
RUN dotnet publish ./WebApp/CurrencyRecognitionWeb.csproj -c Release -o /app/publish --no-restore

FROM mcr.microsoft.com/dotnet/aspnet:8.0
WORKDIR /app
COPY --from=build /app/publish .
RUN mkdir -p App_Data wwwroot/uploads
EXPOSE 8080
CMD ["sh", "-c", "ASPNETCORE_URLS=http://0.0.0.0:${PORT:-8080} dotnet CurrencyRecognitionWeb.dll"]
