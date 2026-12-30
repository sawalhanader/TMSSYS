# TMSSYS

## Azure App Service (Windows container)

This is an ASP.NET Web Forms website targeting .NET Framework 4.8. The `Dockerfile`
packages the site for IIS using Microsoft's .NET Framework 4.8.1 ASP.NET image on
Windows Server Core 2022. .NET Framework 4.8.1 is an in-place, backward-compatible
update for applications targeting 4.8. The site is copied as-is because this
Web Site project compiles its ASP.NET and VB files dynamically under IIS.

This deployment uses a **Windows App Service plan with a custom Windows container**.
It is not an Azure Functions Flex Consumption deployment or an Azure Container Apps
deployment.

### GitHub Actions publishing

The workflow in `.github/workflows/publish-container.yml` builds on a Windows Server
2022 runner. Add these values in the repository's **Settings > Secrets and variables
> Actions**:

- Repository variable `DOCKERHUB_REPOSITORY`: full image name, such as
  `dockerhub-user/tmssys`.
- Repository secret `DOCKERHUB_USERNAME`: Docker Hub username.
- Repository secret `DOCKERHUB_TOKEN`: Docker Hub access token with permission to
  push to that repository.

Pushes and manually started runs publish a branch/tag image and a commit-SHA image;
the default branch also updates `latest`. Pull requests build the image without
logging in or publishing it.

### Build and test locally

Build the image on a Windows machine with Docker configured for Windows containers:

```powershell
docker build -t tmssys:local .
docker run --rm -p 8080:80 tmssys:local
```

Open `http://localhost:8080`. IIS listens on port 80 inside the container.
This only verifies that IIS serves the site; because the app requires secure
cookies, test sign-in over HTTPS.

### Deploy

1. Create an Azure App Service Web App using a **Windows** App Service plan and
   configure its custom container to use the image and tag published by GitHub
   Actions. Configure Docker Hub pull access in App Service without committing
   registry credentials.
2. In the App Service's **Configuration** settings, add the `constr` SQL Azure
   connection string with the production credentials. Also set `TmsLiveGpsToken`
   as an application setting if GPS live-token functionality is enabled.
3. Enable HTTPS and verify the App Service can reach the SQL server (including
   its firewall/network rules).
4. Rebuild and redeploy periodically to pick up updates to the Microsoft base image.

The application currently uses in-process ASP.NET session state, so sessions are
not preserved when the container restarts or the app is moved to another instance.

