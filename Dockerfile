FROM mcr.microsoft.com/dotnet/sdk:10.0
WORKDIR /site
COPY . .
RUN dotnet build TMSSYS.csproj -c Release
ENV ASPNETCORE_HTTP_PORTS=8080
EXPOSE 8080
ENTRYPOINT ["dotnet", "bin_dotnet/TMSSYS.dll"]
