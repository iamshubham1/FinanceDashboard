# FinanceDashboard --- AWS CI/CD Deployment Guide

A step-by-step project README describing how the **FinanceDashboard
Excel VSTO add-in** is built with GitHub Actions, published as a VSTO
package, stored in a private Amazon S3 bucket, downloaded with AWS CLI,
and installed on Windows.

> **Project status:** The GitHub OIDC test passed, the VSTO
> build/publish workflow passed, the package was uploaded to and
> downloaded from S3, and the add-in was installed and verified in
> Excel. Versioned release folders and production-grade code signing are
> future improvements, not confirmed completed work.

------------------------------------------------------------------------

## 1. Project overview

### Objective

Create a deployment pipeline for a Windows-based Microsoft Excel VSTO
add-in:

1.  Store source code in GitHub.
2.  Build and publish the VSTO add-in on a Windows GitHub Actions
    runner.
3.  Authenticate GitHub Actions to AWS without storing long-lived AWS
    access keys.
4.  Upload the complete VSTO publish package to a private S3 bucket.
5.  Download the package from Windows using AWS IAM Identity Center (AWS
    SSO) and AWS CLI.
6.  Install and verify the add-in in Microsoft Excel.

### Architecture

``` text
Developer
   |
   | git push / manually run workflow
   v
GitHub repository
   |
   +--> GitHub Actions: test-aws-oidc.yml
   |       |
   |       +--> GitHub OIDC token
   |               |
   |               v
   |         AWS IAM role
   |               |
   |               v
   |         Verify AWS identity
   |
   +--> GitHub Actions: test-vsto-build.yml
           |
           +--> Windows runner
           +--> NuGet restore
           +--> MSBuild Release build
           +--> VSTO Publish
           +--> Verify .vsto and Application Files
           +--> GitHub OIDC authentication
           +--> Upload complete package
                    |
                    v
             Private Amazon S3
                    |
                    | AWS CLI + AWS SSO
                    v
             Windows developer machine
                    |
                    +--> Download package
                    +--> VSTO installation
                    +--> Microsoft Excel verification
```

### Technology used

-   C# and .NET Framework 4.8
-   Visual Studio MSBuild
-   VSTO / ClickOnce deployment manifests
-   NuGet
-   GitHub Actions
-   GitHub OpenID Connect (OIDC)
-   AWS IAM
-   Amazon S3
-   AWS CLI and AWS IAM Identity Center (SSO)
-   Windows PowerShell / Command Prompt

------------------------------------------------------------------------

## 2. Repository workflow files

The repository keeps two separate workflow files:

``` text
.github/
└── workflows/
    ├── test-aws-oidc.yml
    └── test-vsto-build.yml
```

  -----------------------------------------------------------------------
  Workflow                            Purpose
  ----------------------------------- -----------------------------------
  `test-aws-oidc.yml`                 Independently tests GitHub Actions
                                      authentication to AWS using OIDC.
                                      This workflow passed.

  `test-vsto-build.yml`               Builds, publishes, verifies, and
                                      deploys the VSTO package to S3.
  -----------------------------------------------------------------------

The OIDC test workflow is intentionally retained as a separate manual
diagnostic workflow.

------------------------------------------------------------------------

## 3. AWS resources configured

The AWS resources used by this deployment are:

  Setting                 Configured value
  ----------------------- ------------------------------------
  AWS account             `000476135841`
  AWS Region for S3       `ap-south-1` (Mumbai)
  S3 bucket               `finance-dashboard-release-v1`
  IAM role                `GitHubFinanceDashboardDeployRole`
  S3 destination prefix   `releases/latest/`
  S3 encryption           SSE-S3 (AES256)
  S3 public access        Blocked

No EC2 instance, API Gateway, database, or CloudFront distribution is
required for this package-storage approach.

### 3.1 Create the S3 bucket

The bucket was created in the Mumbai region (`ap-south-1`).

If creating an equivalent bucket using AWS CLI, the command is:

``` powershell
aws s3api create-bucket `
  --bucket finance-dashboard-release-v1 `
  --region ap-south-1 `
  --create-bucket-configuration LocationConstraint=ap-south-1
```

The bucket name must be globally unique. Do not run this command against
an already existing bucket.

### 3.2 Block public access

All four S3 Block Public Access settings were enabled:

-   Block public ACLs
-   Ignore public ACLs
-   Block public bucket policies
-   Restrict public bucket policies

The package is intended to be accessed by authenticated AWS principals
only.

### 3.3 Enable default encryption

The bucket uses S3-managed encryption (SSE-S3 / AES256).

Example command:

``` powershell
aws s3api put-bucket-encryption `
  --bucket finance-dashboard-release-v1 `
  --server-side-encryption-configuration '{"Rules":[{"ApplyServerSideEncryptionByDefault":{"SSEAlgorithm":"AES256"}}]}' `
  --region ap-south-1
```

------------------------------------------------------------------------

## 4. Configure GitHub-to-AWS authentication using OIDC

The pipeline uses GitHub OIDC to assume an AWS IAM role. This avoids
saving permanent AWS access keys in GitHub.

### 4.1 OIDC provider

The configured identity provider is:

``` text
Provider URL: https://token.actions.githubusercontent.com
Audience:     sts.amazonaws.com
```

The AWS IAM OIDC provider must trust the GitHub Actions token issuer and
the `sts.amazonaws.com` audience.

### 4.2 IAM role

Role name:

``` text
GitHubFinanceDashboardDeployRole
```

Role ARN:

``` text
arn:aws:iam::000476135841:role/GitHubFinanceDashboardDeployRole
```

The role trust policy must restrict assumption to the intended GitHub
repository and subject. The configured subject in this project was:

``` text
repo:iamshubham1@80004290/FinanceDashboard@1476420057:ref:refs/heads/main
```

**Important:** This is a customized subject value recorded for this
project. If the GitHub OIDC subject template or repository settings
change, update the AWS role trust policy to match the actual token
claims. Do not replace it with a guessed subject.

The role also trusts the audience:

``` text
sts.amazonaws.com
```

### 4.3 IAM permissions for S3 deployment

The deployment role needs permission to list the bucket and upload
objects to the deployment prefix.

Example least-privilege identity policy:

``` json
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Sid": "ListDeploymentBucket",
      "Effect": "Allow",
      "Action": "s3:ListBucket",
      "Resource": "arn:aws:s3:::finance-dashboard-release-v1"
    },
    {
      "Sid": "UploadFinanceDashboardRelease",
      "Effect": "Allow",
      "Action": "s3:PutObject",
      "Resource": "arn:aws:s3:::finance-dashboard-release-v1/releases/latest/*"
    }
  ]
}
```

This example intentionally does not grant `s3:DeleteObject`. The
workflow does not use `aws s3 sync --delete`.

If a future workflow uploads to a version-specific prefix, the policy
resource must also allow that prefix.

------------------------------------------------------------------------

## 5. Configure GitHub repository variables

In GitHub:

**Repository → Settings → Secrets and variables → Actions → Variables**

Create or verify these repository variables:

  -------------------------------------------------------------------------------------------------------
  Variable                            Value
  ----------------------------------- -------------------------------------------------------------------
  `AWS_ROLE_ARN`                      `arn:aws:iam::000476135841:role/GitHubFinanceDashboardDeployRole`

  `AWS_REGION`                        `ap-south-1`

  `S3_BUCKET`                         `finance-dashboard-release-v1`
  -------------------------------------------------------------------------------------------------------

These are configuration values, not AWS access keys. No long-lived AWS
access key or secret key is needed for the OIDC workflow.

------------------------------------------------------------------------

## 6. GitHub Actions workflow: VSTO build and deployment

Workflow file:

``` text
.github/workflows/test-vsto-build.yml
```

The workflow uses a Windows runner because the project requires Visual
Studio MSBuild and VSTO build targets.

### Workflow stages

1.  Checkout repository.
2.  Set up NuGet.
3.  Locate Visual Studio MSBuild using `vswhere.exe`.
4.  Restore legacy NuGet packages.
5.  Generate a temporary signing certificate.
6.  Build the VSTO project in Release configuration.
7.  Verify the compiled DLL.
8.  Publish the VSTO package.
9.  Verify `FinanceDashboard.vsto` and `Application Files`.
10. Authenticate to AWS using GitHub OIDC.
11. Verify the assumed AWS identity.
12. Upload the publish directory to S3.
13. Upload a GitHub Actions artifact for inspection.
14. Upload diagnostic build logs.
15. Remove the temporary certificate from the runner.

### Required GitHub Actions permissions

The workflow uses:

``` yaml
permissions:
  contents: read
  id-token: write
```

`contents: read` permits repository checkout. `id-token: write` allows
the workflow to request an OIDC token.

### MSBuild commands used

Build:

``` powershell
& $env:MSBUILD_PATH FinanceDashboard/FinanceDashboard.csproj `
  /restore `
  /t:Build `
  /p:Configuration=Release `
  /p:Platform=AnyCPU `
  /p:BootstrapperEnabled=false `
  /p:SignManifests=true `
  "/p:ManifestKeyFile=$env:VSTO_CERT_PATH" `
  "/p:ManifestCertificateThumbprint=$env:VSTO_CERT_THUMBPRINT" `
  "/p:ManifestKeyPassword=$env:VSTO_CERT_PASSWORD"
```

Publish:

``` powershell
& $env:MSBUILD_PATH FinanceDashboard/FinanceDashboard.csproj `
  /t:Publish `
  /p:Configuration=Release `
  /p:Platform=AnyCPU `
  /p:BootstrapperEnabled=false `
  "/p:PublishDir=$publishDir\" `
  "/p:PublishUrl=$publishDir\" `
  /p:SignManifests=true `
  "/p:ManifestKeyFile=$env:VSTO_CERT_PATH" `
  "/p:ManifestCertificateThumbprint=$env:VSTO_CERT_THUMBPRINT" `
  "/p:ManifestKeyPassword=$env:VSTO_CERT_PASSWORD"
```

The workflow uses a temporary self-signed certificate generated on the
GitHub runner. The PFX file and certificate are removed during cleanup.

### Publish output verification

The workflow checks for:

``` text
publish/
├── FinanceDashboard.vsto
└── Application Files/
    └── FinanceDashboard_1_0_0_0/
        └── ...
```

It also uploads the publish folder as a GitHub Actions artifact named:

``` text
FinanceDashboard-VSTO-Publish
```

A diagnostic artifact named `vsto-build-diagnostic` is also uploaded
when available.

### S3 upload command

The deployment command used by the workflow is:

``` powershell
aws s3 sync "$publishDir/" "s3://$bucket/releases/latest/" `
  --region $region `
  --only-show-errors
```

The command uploads the complete publish folder, not only the main DLL.

It intentionally does not use `--delete`.

------------------------------------------------------------------------

## 7. Local AWS CLI setup using IAM Identity Center (SSO)

The developer machine uses AWS IAM Identity Center authentication, not
IAM user access keys.

The configured CLI profile is:

``` text
FinanceDashboard
```

The configured SSO start URL is:

``` text
https://identitycenter.amazonaws.com/sso-ins-825923d4f8ed6837
```

The SSO Region is:

``` text
ap-southeast-2
```

Note that the Identity Center SSO Region (`ap-southeast-2`) is different
from the S3 bucket Region (`ap-south-1`).

The account used is:

``` text
000476135841
```

The configured permission set is:

``` text
AdministratorAccess
```

### 7.1 Authenticate

Run in PowerShell or CMD:

``` powershell
aws sso login --profile FinanceDashboard
```

A browser window opens for authentication.

### 7.2 Verify the caller identity

``` powershell
aws sts get-caller-identity --profile FinanceDashboard
```

Verify that the returned account is:

``` text
000476135841
```

### 7.3 List S3 package files

``` powershell
aws s3 ls s3://finance-dashboard-release-v1/releases/latest/ `
  --recursive `
  --profile FinanceDashboard
```

### 7.4 Download the package

Create a local destination directory:

``` powershell
New-Item -ItemType Directory -Force -Path ".\FinanceDashboard-Publish"
```

Download the complete package:

``` powershell
aws s3 sync `
  s3://finance-dashboard-release-v1/releases/latest/ `
  .\FinanceDashboard-Publish\ `
  --profile FinanceDashboard
```

### 7.5 Verify the manifest

``` powershell
Test-Path ".\FinanceDashboard-Publish\FinanceDashboard.vsto"
```

Expected output:

``` text
True
```

------------------------------------------------------------------------

## 8. Install the VSTO add-in on Windows

### 8.1 Check VSTO Runtime installer

The user initially ran PowerShell syntax in Command Prompt. PowerShell
variables such as `$vstoInstaller` and commands such as `Test-Path` are
not CMD commands.

In CMD, check the 64-bit Common Files location:

``` cmd
if exist "%CommonProgramFiles%\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe" (echo VSTO Runtime FOUND) else (echo VSTO Runtime NOT FOUND)
```

If needed, check the 32-bit Common Files location:

``` cmd
if exist "%CommonProgramFiles(x86)%\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe" (echo VSTO Runtime FOUND) else (echo VSTO Runtime NOT FOUND)
```

The VSTO installer was found on the test machine.

### 8.2 Locate the manifest

From the project or download directory, search for the manifest:

``` cmd
dir /s /b FinanceDashboard.vsto
```

Use the actual path returned by this command. The manifest must be in
the downloaded publish folder alongside its relative `Application Files`
directory.

### 8.3 Install

Example command (adjust the path to the actual downloaded folder):

``` cmd
"%CommonProgramFiles%\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe" /i "C:\Users\z0053r4n\Source\repos\FinanceDashboard\FinanceDashboard-Publish\FinanceDashboard.vsto"
```

The first attempt failed because the installer was pointed at the
repository root, where the `.vsto` file did not exist. Searching for the
actual manifest and using its correct path resolved the missing-file
issue. Installation then completed successfully.

### 8.4 Verify in Excel

1.  Open Microsoft Excel.
2.  Select **File → Options → Add-ins**.
3.  At the bottom, choose **COM Add-ins**.
4.  Click **Go**.
5.  Confirm FinanceDashboard is listed and enabled.
6.  Open a workbook and test the add-in ribbon and task pane.

The add-in was installed and verified working in Excel on the test
machine.

------------------------------------------------------------------------

## 9. Troubleshooting notes

### PowerShell commands entered in CMD

**Symptom:**

``` text
'$vstoInstaller' is not recognized as an internal or external command
```

**Cause:** PowerShell syntax was entered in Command Prompt.

**Fix:** Either open PowerShell by typing `powershell` in CMD, or use
CMD-compatible commands.

### VSTO manifest not found

**Symptom:**

``` text
Could not find file '...\FinanceDashboard.vsto'
```

**Cause:** The VSTO installer was pointed to the repository root rather
than the downloaded publish directory.

**Fix:**

``` cmd
dir /s /b FinanceDashboard.vsto
```

Then run `VSTOInstaller.exe /i` with the exact manifest path.

### AWS SSO token expired

If AWS CLI reports that the SSO token has expired, authenticate again:

``` powershell
aws sso login --profile FinanceDashboard
```

Then retry the AWS CLI command.

### GitHub OIDC authentication fails

Check:

-   Workflow permission includes `id-token: write`.
-   The repository variables contain the correct role ARN and region.
-   The AWS IAM role trust policy matches the actual GitHub OIDC `sub`
    and `aud` claims.
-   The role has the required S3 permissions.

### Build or publish fails

Download the `vsto-build-diagnostic` artifact from the GitHub Actions
run and inspect the MSBuild diagnostic log.

------------------------------------------------------------------------

## 10. Security and production considerations

### Temporary signing certificate

The current CI workflow generates a new self-signed certificate on each
run and removes it from the runner after the workflow.

This proved that the CI build and publish process can sign the
manifests, but it is **not a production-ready signing strategy**.

For production distribution:

-   Use a stable code-signing certificate trusted by the target Windows
    machines.
-   Protect the private key.
-   Configure the certificate securely in the build environment.
-   Establish the appropriate publisher trust on target machines.
-   Test installation and upgrade behavior on a clean Windows machine.

Do not commit the PFX file or its password to the repository.

### S3 security

-   Keep S3 Block Public Access enabled.
-   Keep the bucket private.
-   Use IAM roles and SSO for authenticated access.
-   Avoid permanent AWS access keys in GitHub.
-   Grant only the S3 permissions required by the deployment.
-   Do not grant delete permissions unless a future deployment
    requirement needs them.

### VSTO deployment behavior

The published manifest in the tested package used a relative
`Application Files` path and did not contain a deployment-provider URL.
The package was installed from a local downloaded folder.

This project currently uses S3 as private package storage, not as a
configured public ClickOnce update endpoint.

------------------------------------------------------------------------

## 11. Completed work and next improvements

### Completed and tested

-   [x] Created the private S3 bucket in `ap-south-1`.
-   [x] Enabled S3 Block Public Access.
-   [x] Enabled SSE-S3 encryption.
-   [x] Configured GitHub OIDC provider and IAM deployment role.
-   [x] Configured GitHub repository variables.
-   [x] Created and passed the separate AWS OIDC test workflow.
-   [x] Built the VSTO project on a Windows GitHub Actions runner.
-   [x] Generated a temporary CI signing certificate.
-   [x] Published the complete VSTO package.
-   [x] Verified the `.vsto` manifest and `Application Files` directory.
-   [x] Uploaded the package to private S3.
-   [x] Authenticated locally using AWS SSO.
-   [x] Downloaded the package using AWS CLI.
-   [x] Installed the VSTO add-in using VSTOInstaller.
-   [x] Verified the add-in works in Excel.

### Planned improvements --- not yet completed

-   [ ] Add immutable/versioned release folders such as
    `releases/v1.0.0/`.
-   [ ] Update a `latest` release pointer or prefix after a successful
    versioned upload.
-   [ ] Replace the temporary self-signed certificate with a stable
    trusted code-signing certificate.
-   [ ] Consider automatic deployment on merge to `main`, after deciding
    the release and approval policy.
-   [ ] Add a documented rollback procedure and test it.
-   [ ] Test installation and upgrade on a clean Windows machine.

------------------------------------------------------------------------

## 12. Interview explanation

### Short project explanation

"I implemented a CI/CD deployment pipeline for a C# Excel VSTO add-in
using GitHub Actions and AWS. The application is built and published on
a Windows GitHub Actions runner using Visual Studio MSBuild. GitHub
Actions authenticates to AWS through OpenID Connect and assumes a
restricted IAM role, avoiding long-lived AWS access keys. The complete
VSTO publish package is uploaded to a private S3 bucket with public
access blocked and server-side encryption enabled. Developers
authenticate using AWS IAM Identity Center and AWS CLI to download the
package and install it using the VSTO Installer. I also created a
separate OIDC test workflow to validate GitHub-to-AWS authentication
independently."

### Likely interviewer questions

**1. Why did you use GitHub OIDC instead of AWS access keys?**

OIDC provides short-lived role credentials through AWS STS. It avoids
storing long-lived IAM access keys in GitHub repository secrets.

**2. Why does the build run on Windows?**

The project is a Windows Excel VSTO add-in and depends on Visual Studio
MSBuild and Office/VSTO build targets.

**3. Why store the package in S3?**

S3 provides durable, private, encrypted object storage for distributing
build artifacts without hosting an application server.

**4. Why use `aws s3 sync`?**

It copies the contents of the local publish directory to the S3 prefix
and transfers new or changed files. We do not use `--delete`, so the
command does not intentionally remove remote objects.

**5. What does `id-token: write` do?**

It allows GitHub Actions to request an OIDC identity token. AWS
validates the token against the configured identity provider and role
trust policy.

**6. What is the purpose of the IAM role?**

It defines which GitHub workflow identity can assume the role and which
AWS actions that workflow can perform.

**7. Why is the S3 bucket private?**

The deployment package is intended for authenticated developers or
users, not public distribution.

**8. What is the difference between build and publish?**

Build compiles the application assemblies. VSTO publish generates the
deployment manifest and the complete set of application files required
for deployment.

**9. Why is a stable signing certificate needed?**

A stable trusted signing identity helps Windows users verify the
publisher and supports a consistent trust and upgrade experience. The
temporary CI certificate is only a pipeline-testing solution.

**10. How would you implement rollback?**

Keep immutable versioned release packages in S3, identify the last known
good version, and download or redeploy that package.

------------------------------------------------------------------------

## 13. Useful command reference

  -------------------------------------------------------------------------------------------------------------------------------------------------------------
  Task                                Command
  ----------------------------------- -------------------------------------------------------------------------------------------------------------------------
  Login to AWS SSO                    `aws sso login --profile FinanceDashboard`

  Verify AWS identity                 `aws sts get-caller-identity --profile FinanceDashboard`

  List S3 package                     `aws s3 ls s3://finance-dashboard-release-v1/releases/latest/ --recursive --profile FinanceDashboard`

  Download package                    `aws s3 sync s3://finance-dashboard-release-v1/releases/latest/ .\FinanceDashboard-Publish\ --profile FinanceDashboard`

  Search for manifest                 `dir /s /b FinanceDashboard.vsto`

  Check manifest in PowerShell        `Test-Path ".\FinanceDashboard-Publish\FinanceDashboard.vsto"`

  Check VSTO installer in CMD         `if exist "%CommonProgramFiles%\Microsoft Shared\VSTO\10.0\VSTOInstaller.exe" (echo FOUND) else (echo NOT FOUND)`
  -------------------------------------------------------------------------------------------------------------------------------------------------------------

------------------------------------------------------------------------

## Final project summary

**Project:** FinanceDashboard --- AWS CI/CD Deployment for Excel VSTO
Add-in

**Outcome:** Successfully built and published the VSTO add-in through
GitHub Actions, authenticated to AWS using OIDC, uploaded the package to
private S3, downloaded it using AWS SSO and AWS CLI, and installed and
verified it in Microsoft Excel.

**Important distinction:** The pipeline and installation flow have been
tested successfully. Versioned releases, stable production signing, and
automated release-on-merge are future improvements.
