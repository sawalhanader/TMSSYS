# TMSSYS on .NET 10 (WebFormsForCore)

All pages, handlers, App_Code, scripts and images are included. They run through WebFormsForCore, a community port of System.Web. This is **not** a rewrite into Razor Pages or MVC.

**Status:** see VERIFICATION.md.

## Deploy to Azure Container Apps (not Functions Flex Consumption)
Linux container. `TMS.aspx.vb` uses System.Drawing, which fails on Linux: that code needs replacing.
Create the Container App once: external ingress, target port 8080, min and max replicas 1 (sessions are in memory), secret-backed env var `ConnectionStrings__constr`, and pull access to your registry.
GitHub: secrets `DOCKERHUB_USERNAME`, `DOCKERHUB_TOKEN`, `AZURE_CREDENTIALS`; variables `DOCKERHUB_REPOSITORY`, `AZURE_CONTAINERAPP`, `AZURE_RESOURCE_GROUP`.

Set `ConnectionStrings__constr` (and `TmsLiveGpsToken` if used). These are written into web.config at startup, so don't commit that file afterwards.

Test first: sign-in and session, TMS.aspx (UpdatePanels, page methods), Excel/PDF exports and images (the libraries in lib/ are old .NET Framework builds), AjaxControlToolkit pages.

The old .NET Framework workflows are replaced by `.github/workflows/deploy.yml`.
