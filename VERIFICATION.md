# Verification
Runs on .NET 10 through WebFormsForCore. Not a native Razor/MVC rewrite.

Checked without NuGet access or a database, using the binaries of an earlier build and a
test-only stand-in for DocumentFormat.OpenXml 2.20.0 (the old 2.7.2 DLL).

Untested: package restore, `docker build`, sign-in, database queries, Excel/PDF export, photos.

- Five pages reference /site/bin_dotnet (the Dockerfile folder). Change CompilerOptions if hosting elsewhere.
- System.Drawing does not work on Linux; crew photos are sent unresized if under 350 KB.
- userr.Password appears to be plain text.
