FROM mcr.microsoft.com/dotnet/framework/aspnet:4.8.1-windowsservercore-ltsc2022

WORKDIR C:/inetpub/wwwroot
COPY . .

EXPOSE 80
