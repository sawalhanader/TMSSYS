# TMSSYS on .NET 10 (WebFormsForCore)

All pages, handlers, App_Code, scripts and images are included. They run through WebFormsForCore, a community port of System.Web. This is **not** a rewrite into Razor Pages or MVC.

**Status:** see VERIFICATION.md.

## Deploy to Azure Container Apps (not Functions Flex Consumption)
Linux container. `TMS.aspx.vb` uses System.Drawing, which fails on Linux: that code needs replacing.
Create the Container App once: external ingress, target port 8080, min and max replicas 1 (sessions are in memory), secret-backed env var `ConnectionStrings__constr`, and pull access to your registry.
GitHub: secrets `DOCKERHUB_USERNAME`, `DOCKERHUB_TOKEN`, `AZURE_CREDENTIALS`; variables `DOCKERHUB_REPOSITORY`, `AZURE_CONTAINERAPP`, `AZURE_RESOURCE_GROUP`.

Set `ConnectionStrings__constr` (and `TmsLiveGpsToken` if used). These are written into web.config at startup, so don't commit that file afterwards.

## Routico mobile API

The mobile API is hosted by this application at `/api/*`; the Flutter app uses `https://tmsys.app`. It authenticates through `dbo.userr` and uses the existing `constr` connection string. It does not read or write `dbo.users`.

Configure `JWT_SECRET` as a deployment secret and retain the current mobile API's signing key during migration if existing cached mobile tokens must remain valid. Configure `ROUTICO_MOBILE_MAP_TOKEN` as a deployment secret for the map SDK token returned from `/psdjt197648.txt`; do not commit either value. API request examples are in [MobileApi.http](./MobileApi.http). OpenAPI is available at `/openapi/v1.json` in Development.

Only `dbo.userr` accounts with permission `6` (Mobile Driver) can obtain or use mobile API tokens. Create each driver under User Management with that role; it does not permit TMS website sign-in. In Bus & Driver Management, administrators link one Mobile Driver account to each bus. This link is stored separately from the bus's normal driver assignment: adding or changing the mobile account does not alter `dbo.Bus.Driver`. The mobile API uses this link to find the bus's orders.

An administrator can issue a three-minute, one-use code through `/api/generatelogincode` using their TMS username/password and the driver's user ID. Give the returned code to the driver through a trusted channel; no SMS or email provider is configured. The driver signs in with `POST /api/login` and `{ "code": 123456 }`. Password sign-in remains available only to Mobile Driver accounts. See [MobileApi.http](./MobileApi.http) for request examples.

The mobile API reads movement orders and crew from the existing `ORDERinfo`, `ORDERPICKUP`, `ORDERARRIVAL`, `userr`, and `Employee` tables. For API-managed one-time login codes, push-device registrations, in-app notifications, and the separate bus/mobile-account links, have a DBA review and run [CreateMobileApiSupportTables.sql](./MobileApi/Sql/CreateMobileApiSupportTables.sql) against the shared database. The application does not create database tables automatically.

To send push notifications when a new movement order is saved for a linked bus, configure `ONESIGNAL_APP_ID` to the same OneSignal app used by Flutter and `ONESIGNAL_REST_API_KEY` as deployment secrets. The registered mobile device receives a `dispatch` notification with the order ID; an in-app notification is saved in the shared database as part of the order transaction. Push delivery happens after commit, so a OneSignal outage does not undo the order.

Test first: sign-in and session, TMS.aspx (UpdatePanels, page methods), Excel/PDF exports and images (the libraries in lib/ are old .NET Framework builds), AjaxControlToolkit pages.

The old .NET Framework workflows are replaced by `.github/workflows/deploy.yml`.
