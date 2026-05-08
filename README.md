# msal-azure-schematic

An Angular `ng add` schematic that automatically wires Microsoft Azure AD authentication (via [MSAL Angular v5](https://github.com/AzureAD/microsoft-authentication-library-for-js/tree/dev/lib/msal-angular)) into any existing Angular 15+ project - both **module-based** and **standalone**.

---

## What the schematic does

Running `ng add msal-azure-schematic` in your Angular project will:

1. **Detect** whether your project is module-based (`app.module.ts`) or standalone (`app.config.ts`) and apply the correct wiring automatically.
2. **Prompt** for your Azure AD Client ID and Tenant ID interactively.
3. **Install** `@azure/msal-angular` and `@azure/msal-browser` into `package.json` and run `npm install`.
4. **Generate** auth files inside `src/app/auth/` (see tables below).
5. **Patch** the root module or config, environment file, and app component.

### Module-based projects

| Step | What changes |
|------|-------------|
| Generate | `auth/auth.module.ts` -`MsalModule.forRoot()` configuration |
| Generate | `auth/auth.guard.ts` -functional `CanActivateFn` guard |
| Generate | `auth/auth.interceptor.ts` -class-based `HttpInterceptor` wrapper |
| Patch | `app.module.ts` (or `app-module.ts`) -imports `AuthModule`, adds `MsalRedirectComponent` to `bootstrap` |
| Patch | `environment.ts` (or `environment.development.ts`) -adds `msalConfig` block |
| Patch | `app.component.html` (or `app.html`) -prepends login/logout button block |
| Patch | `app.component.ts` (or `app.ts`) -injects `MsalService`, adds `isLoggedIn`, `login()`, `logout()` |

### Standalone projects

| Step | What changes |
|------|-------------|
| Generate | `auth/auth.config.ts` -exports `MSALInstanceFactory`, `msalGuardConfig`, `msalInterceptorConfig` |
| Generate | `auth/auth.guard.ts` -functional `CanActivateFn` guard (same as module-based) |
| Generate | `auth/auth.interceptor.ts` -functional `HttpInterceptorFn` wrapper around `MsalInterceptor` |
| Patch | `app.config.ts` -adds `importProvidersFrom(MsalModule.forRoot(...))` and `provideHttpClient(withInterceptors([msalInterceptor]))` |
| Patch | `environment.ts` (or `environment.development.ts`) -adds `msalConfig` block |
| Patch | `app.component.html` (or `app.html`) -prepends login/logout button block (uses `@if` control flow) |
| Patch | `app.component.ts` (or `app.ts`) -injects `MsalService`, adds `isLoggedIn`, `login()`, `logout()` |

---

## Prerequisites

1. **Node.js** >= 18 and **npm** >= 9.
2. **Angular CLI** >= 15: `npm install -g @angular/cli`.
3. An **Azure AD App Registration** in the [Azure Portal](https://portal.azure.com) with:
   - A **Redirect URI** of type *Single-page application (SPA)* set to `http://localhost:4200`.
   - Your **Application (client) ID** and **Directory (tenant) ID** noted from the *Overview* page.

---

## Installation & usage

### Option A - install from GitHub

```bash
cd your-angular-project
ng add git+https://github.com/Stupy18/msal-azure-schematic.git
```

### Option B - install locally from a packed tarball

```bash
# 1. Build and pack the schematic
cd msal-azure-schematic
npm run build
npm pack
# Produces msal-azure-schematic-1.0.0.tgz

# 2. Create a test Angular project
#    Module-based:
ng new test-app --routing --style=scss --no-standalone
#    Standalone (Angular 17+):
ng new test-app --routing --style=scss
cd test-app

# 3. Add the schematic
ng add ../msal-azure-schematic/msal-azure-schematic-1.0.0.tgz
```

The CLI will prompt:

```
? What is your Azure AD Client ID? <paste your Client ID>
? What is your Azure AD Tenant ID? <paste your Tenant ID>
```

After answering, the schematic installs dependencies, generates auth files, and patches your project automatically.

---

## Generated file structure

### Module-based

```
src/
├── app/
│   ├── auth/
│   │   ├── auth.module.ts        <- MsalModule.forRoot() configuration
│   │   ├── auth.guard.ts         <- Functional CanActivateFn guard
│   │   └── auth.interceptor.ts   <- Class-based HTTP interceptor wrapper
│   ├── app.module.ts             <- Patched: AuthModule + MsalRedirectComponent
│   │   (or app-module.ts)
│   ├── app.component.ts          <- Patched: MsalService injected, login/logout methods
│   │   (or app.ts)
│   └── app.component.html        <- Patched: login/logout button block prepended
│       (or app.html)
└── environments/
    └── environment.ts            <- Patched: msalConfig block added
        (or environment.development.ts)
```

### Standalone

```
src/
├── app/
│   ├── auth/
│   │   ├── auth.config.ts        <- MSALInstanceFactory + guard/interceptor config
│   │   ├── auth.guard.ts         <- Functional CanActivateFn guard
│   │   └── auth.interceptor.ts   <- Functional HttpInterceptorFn wrapper
│   ├── app.config.ts             <- Patched: MsalModule providers + provideHttpClient
│   ├── app.component.ts          <- Patched: MsalService injected, login/logout methods
│   │   (or app.ts)
│   └── app.component.html        <- Patched: login/logout button block prepended
│       (or app.html)
└── environments/
    └── environment.ts            <- Patched: msalConfig block added
        (or environment.development.ts)
```

---

## Protecting a route with authGuard

The generated `authGuard` is a functional `CanActivateFn` that works in both module-based and standalone projects.

### Module-based (`app-routing.module.ts` or `app-routing-module.ts`)

```typescript
import { NgModule } from '@angular/core';
import { RouterModule, Routes } from '@angular/router';
import { authGuard } from './auth/auth.guard';
import { DashboardComponent } from './dashboard/dashboard.component';

const routes: Routes = [
  {
    path: 'dashboard',
    component: DashboardComponent,
    canActivate: [authGuard],   // protected route
  },
];

@NgModule({
  imports: [RouterModule.forRoot(routes)],
  exports: [RouterModule],
})
export class AppRoutingModule {}
```

### Standalone (`app.routes.ts`)

```typescript
import { Routes } from '@angular/router';
import { authGuard } from './auth/auth.guard';
import { DashboardComponent } from './dashboard/dashboard.component';

export const routes: Routes = [
  {
    path: 'dashboard',
    component: DashboardComponent,
    canActivate: [authGuard],   // protected route
  },
];
```

Any unauthenticated user visiting `/dashboard` is automatically redirected to the Microsoft login page.

---

## Protecting API calls with the interceptor

### Module-based

`MsalInterceptor` is registered in `AuthModule` and attaches Bearer tokens automatically. Add your API URLs inside `src/app/auth/auth.module.ts`:

```typescript
protectedResourceMap: new Map([
  ['https://graph.microsoft.com/', ['user.read']],
  ['https://api.myapp.com', ['api://MY_API_CLIENT_ID/access_as_user']],
]),
```

### Standalone

`msalInterceptor` is a functional `HttpInterceptorFn` registered via `provideHttpClient(withInterceptors([msalInterceptor]))` in `app.config.ts`. Add your API URLs inside `src/app/auth/auth.config.ts`:

```typescript
export const msalInterceptorConfig: MsalInterceptorConfiguration = {
  interactionType: InteractionType.Redirect,
  protectedResourceMap: new Map([
    ['https://graph.microsoft.com/', ['user.read']],
    ['https://api.myapp.com', ['api://MY_API_CLIENT_ID/access_as_user']],
  ]),
};
```

---

## How it works internally

| Step | API used |
|------|----------|
| Project-type detection | `tree.exists()` on `app.module.ts` / `app.config.ts` |
| Interactive prompts | `x-prompt` in `schema.json` (Angular CLI built-in) |
| Dependency installation | `NodePackageInstallTask` from `@angular-devkit/schematics/tasks` |
| File generation | `url()` + `apply()` + `filter()` + `template()` + `move()` from `@angular-devkit/schematics` |
| NgModule patching | `addImportToModule` + `addSymbolToNgModuleMetadata` from `@schematics/angular/utility/ast-utils` |
| app.config.ts patching | Bracket-depth parser + regex import injection |
| File patching | `Tree.beginUpdate()` / `applyToUpdateRecorder()` / `Tree.commitUpdate()` |



## Troubleshooting

| Symptom | Fix |
|---------|-----|
| `Could not detect Angular project type` | Ensure either `src/app/app.module.ts` (module-based) or `src/app/app.config.ts` (standalone) exists. |
| `Could not find any of the following files: src/app/app.module.ts, src/app/app-module.ts` | Use `--no-standalone` when creating a module-based project. |
| `BrowserAuthError: interaction_in_progress` | Only one MSAL interaction can be active at a time; check you are not triggering login on app startup without handling in-progress state. |
| Blank page after login redirect | **Module-based:** ensure `MsalRedirectComponent` is in the `bootstrap` array and `<app-redirect></app-redirect>` is in `app.component.html`. **Standalone:** ensure `MsalModule.forRoot()` is provided via `importProvidersFrom`. |
| Token not attached to requests | **Module-based:** add your API URL to `protectedResourceMap` in `auth.module.ts`. **Standalone:** add it to `msalInterceptorConfig` in `auth.config.ts`. |
| `*ngIf` not working in standalone component | The standalone login block uses Angular 17+ `@if` control flow. If you are on Angular 14–16 standalone, add `NgIf` to your component's `imports` array and replace `@if` with `*ngIf`. |
