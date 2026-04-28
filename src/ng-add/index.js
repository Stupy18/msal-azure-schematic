"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.ngAdd = ngAdd;
const schematics_1 = require("@angular-devkit/schematics");
const tasks_1 = require("@angular-devkit/schematics/tasks");
const ts = require("typescript");
const ast_utils_1 = require("@schematics/angular/utility/ast-utils");
const change_1 = require("@schematics/angular/utility/change");
// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
function findFile(tree, ...paths) {
    for (const p of paths) {
        if (tree.exists(p))
            return p;
    }
    throw new Error(`Could not find any of the following files:\n` +
        paths.map((p) => `  - ${p}`).join('\n'));
}
function detectProjectType(tree) {
    if (tree.exists('src/app/app.module.ts') ||
        tree.exists('src/app/app-module.ts')) {
        return 'module';
    }
    if (tree.exists('src/app/app.config.ts')) {
        return 'standalone';
    }
    throw new Error('Could not detect Angular project type.\n' +
        'Expected one of:\n' +
        '  - src/app/app.module.ts  (module-based project)\n' +
        '  - src/app/app.config.ts  (standalone project)');
}
// ---------------------------------------------------------------------------
// Entry point
// ---------------------------------------------------------------------------
function ngAdd(options) {
    return (tree, context) => {
        const projectType = detectProjectType(tree);
        if (projectType === 'module') {
            console.log('Detected module-based Angular project');
            return (0, schematics_1.chain)([
                addDependencies(),
                generateModuleFiles(options),
                patchAppModule(),
                patchEnvironment(options),
                patchAppComponent(MODULE_LOGIN_BLOCK),
            ])(tree, context);
        }
        console.log('Detected standalone Angular project');
        return (0, schematics_1.chain)([
            addDependencies(),
            generateStandaloneFiles(options),
            patchAppConfig(),
            patchEnvironment(options),
            patchAppComponent(STANDALONE_LOGIN_BLOCK),
        ])(tree, context);
    };
}
// ---------------------------------------------------------------------------
// Shared step: install dependencies
// ---------------------------------------------------------------------------
function addDependencies() {
    return (tree, context) => {
        var _a;
        const pkgPath = 'package.json';
        const buffer = tree.read(pkgPath);
        if (!buffer) {
            throw new Error('Could not read package.json — is this an Angular project?');
        }
        const pkg = JSON.parse(buffer.toString('utf-8'));
        pkg.dependencies = (_a = pkg.dependencies) !== null && _a !== void 0 ? _a : {};
        pkg.dependencies['@azure/msal-angular'] = '^5.2.1';
        pkg.dependencies['@azure/msal-browser'] = '^5.8.0';
        tree.overwrite(pkgPath, JSON.stringify(pkg, null, 2) + '\n');
        context.addTask(new tasks_1.NodePackageInstallTask());
        return tree;
    };
}
// ---------------------------------------------------------------------------
// File generation
// ---------------------------------------------------------------------------
function generateModuleFiles(options) {
    return (0, schematics_1.mergeWith)((0, schematics_1.apply)((0, schematics_1.url)('./files'), [
        (0, schematics_1.filter)((path) => !path.includes('auth.config.ts')),
        (0, schematics_1.template)({
            clientId: options.clientId,
            tenantId: options.tenantId,
            isStandalone: false,
        }),
        (0, schematics_1.renameTemplateFiles)(),
        (0, schematics_1.move)('src/app'),
    ]));
}
function generateStandaloneFiles(options) {
    return (0, schematics_1.mergeWith)((0, schematics_1.apply)((0, schematics_1.url)('./files'), [
        (0, schematics_1.filter)((path) => !path.includes('auth.module.ts')),
        (0, schematics_1.template)({
            clientId: options.clientId,
            tenantId: options.tenantId,
            isStandalone: true,
        }),
        (0, schematics_1.renameTemplateFiles)(),
        (0, schematics_1.move)('src/app'),
    ]));
}
// ---------------------------------------------------------------------------
// Module-based patching
// ---------------------------------------------------------------------------
function patchAppModule() {
    return (tree, _context) => {
        const modulePath = findFile(tree, 'src/app/app.module.ts', 'src/app/app-module.ts');
        const content = tree.read(modulePath).toString('utf-8');
        const source = ts.createSourceFile(modulePath, content, ts.ScriptTarget.Latest, true);
        const recorder = tree.beginUpdate(modulePath);
        const changes = [
            // Adds AuthModule to imports[] and adds the ES6 import statement
            ...(0, ast_utils_1.addImportToModule)(source, modulePath, 'AuthModule', './auth/auth.module'),
            // Adds MsalRedirectComponent to bootstrap[] and adds the ES6 import statement
            ...(0, ast_utils_1.addSymbolToNgModuleMetadata)(source, modulePath, 'bootstrap', 'MsalRedirectComponent', '@azure/msal-angular'),
        ];
        (0, change_1.applyToUpdateRecorder)(recorder, changes);
        tree.commitUpdate(recorder);
        return tree;
    };
}
// ---------------------------------------------------------------------------
// Standalone patching: app.config.ts
// ---------------------------------------------------------------------------
function patchAppConfig() {
    return (tree, _context) => {
        var _a;
        const configPath = 'src/app/app.config.ts';
        if (!tree.exists(configPath)) {
            throw new Error('Could not find src/app/app.config.ts');
        }
        let content = tree.read(configPath).toString('utf-8');
        if (content.includes('MsalModule')) {
            return tree; // already patched
        }
        const newImports = [
            `import { importProvidersFrom } from '@angular/core';`,
            `import { provideHttpClient, withInterceptors } from '@angular/common/http';`,
            `import { MsalModule, MsalInterceptor } from '@azure/msal-angular';`,
            `import { MSALInstanceFactory, msalGuardConfig, msalInterceptorConfig } from './auth/auth.config';`,
            `import { msalInterceptor } from './auth/auth.interceptor';`,
        ];
        // Insert the new import block after the last existing import line
        const importRegex = /^import .+ from .+;$/gm;
        const allImports = [...content.matchAll(importRegex)];
        if (allImports.length > 0) {
            const last = allImports[allImports.length - 1];
            const insertPos = ((_a = last.index) !== null && _a !== void 0 ? _a : 0) + last[0].length;
            content =
                content.slice(0, insertPos) +
                    '\n' +
                    newImports.join('\n') +
                    content.slice(insertPos);
        }
        // Inject new providers into the providers array
        const newProviders = [
            `MsalInterceptor`,
            `importProvidersFrom(MsalModule.forRoot(MSALInstanceFactory(), msalGuardConfig, msalInterceptorConfig))`,
            `provideHttpClient(withInterceptors([msalInterceptor]))`,
        ];
        content = insertIntoProvidersArray(content, newProviders);
        tree.overwrite(configPath, content);
        return tree;
    };
}
/**
 * Finds the providers array in app.config.ts and appends newItems before its
 * closing bracket. Handles arbitrary nesting and string literals.
 */
function insertIntoProvidersArray(content, newItems) {
    const providersMatch = /providers\s*:\s*\[/.exec(content);
    if (!providersMatch) {
        throw new Error('Could not find providers array in src/app/app.config.ts');
    }
    // Index of the '[' that opens the providers array
    const startIdx = providersMatch.index + providersMatch[0].length - 1;
    let depth = 0;
    let inString = false;
    let stringChar = '';
    for (let i = startIdx; i < content.length; i++) {
        const ch = content[i];
        if (inString) {
            if (ch === '\\') {
                i++;
                continue;
            }
            if (ch === stringChar)
                inString = false;
            continue;
        }
        if (ch === '"' || ch === "'" || ch === '`') {
            inString = true;
            stringChar = ch;
            continue;
        }
        if (ch === '[' || ch === '(' || ch === '{')
            depth++;
        else if (ch === ']' || ch === ')' || ch === '}') {
            depth--;
            if (depth === 0) {
                const before = content.slice(0, i).trimEnd();
                const after = content.slice(i);
                // No separator needed if array was empty or already ends with a comma
                const sep = before.endsWith('[') || before.endsWith(',') ? '' : ',';
                const indented = newItems.map((item) => `    ${item}`).join(',\n');
                return `${before}${sep}\n${indented},\n  ${after}`;
            }
        }
    }
    throw new Error('Could not find closing bracket of providers array in src/app/app.config.ts');
}
// ---------------------------------------------------------------------------
// Shared patching: environment file
// ---------------------------------------------------------------------------
function patchEnvironment(options) {
    return (tree, _context) => {
        const msalBlock = `  msalConfig: {\n` +
            `    clientId: '${options.clientId}',\n` +
            `    tenantId: '${options.tenantId}',\n` +
            `  },`;
        let envPath;
        try {
            envPath = findFile(tree, 'src/environments/environment.ts', 'src/environments/environment.development.ts');
        }
        catch (_e) {
            // Neither candidate exists — create the canonical file
            envPath = 'src/environments/environment.ts';
            tree.create(envPath, `export const environment = {\n  production: false,\n${msalBlock}\n};\n`);
            return tree;
        }
        const content = tree.read(envPath).toString('utf-8');
        const closingIdx = content.lastIndexOf('}');
        if (closingIdx === -1) {
            throw new Error(`Could not parse ${envPath}`);
        }
        const before = content.slice(0, closingIdx).trimEnd();
        const after = content.slice(closingIdx);
        const separator = before.endsWith(',') ? '' : ',';
        tree.overwrite(envPath, `${before}${separator}\n${msalBlock}\n${after}`);
        return tree;
    };
}
// ---------------------------------------------------------------------------
// Shared patching: app component HTML + TS
// ---------------------------------------------------------------------------
const MODULE_LOGIN_BLOCK = `<!-- MSAL: login/logout controls -->\n` +
    `<div class="auth-container">\n` +
    `  <button *ngIf="!isLoggedIn" (click)="login()">Login with Microsoft</button>\n` +
    `  <button *ngIf="isLoggedIn" (click)="logout()">Logout</button>\n` +
    `  <span *ngIf="isLoggedIn" class="user-info">Welcome!</span>\n` +
    `</div>\n\n`;
// Uses Angular 17+ built-in control flow (@if) — no NgIf import needed
const STANDALONE_LOGIN_BLOCK = `<!-- MSAL: login/logout controls -->\n` +
    `<div class="auth-container">\n` +
    `  @if (!isLoggedIn) {\n` +
    `    <button (click)="login()">Login with Microsoft</button>\n` +
    `  }\n` +
    `  @if (isLoggedIn) {\n` +
    `    <button (click)="logout()">Logout</button>\n` +
    `    <span class="user-info">Welcome!</span>\n` +
    `  }\n` +
    `</div>\n\n`;
function patchAppComponent(loginBlock) {
    return (tree, _context) => {
        const htmlPath = findFile(tree, 'src/app/app.component.html', 'src/app/app.html');
        const tsPath = findFile(tree, 'src/app/app.component.ts', 'src/app/app.ts');
        const existing = tree.read(htmlPath).toString('utf-8');
        tree.overwrite(htmlPath, loginBlock + existing);
        patchAppComponentTs(tree, tsPath);
        return tree;
    };
}
function patchAppComponentTs(tree, tsPath) {
    var _a;
    let content = tree.read(tsPath).toString('utf-8');
    // Skip if already patched to avoid duplicate injections
    if (content.includes('MsalService')) {
        return;
    }
    // Add OnInit to the @angular/core import
    content = content.replace(/import\s*\{([^}]+)\}\s*from\s*'@angular\/core'/, (_match, p1) => {
        const parts = p1
            .split(',')
            .map((s) => s.trim())
            .filter(Boolean);
        if (!parts.includes('OnInit')) {
            parts.push('OnInit');
        }
        return `import { ${parts.join(', ')} } from '@angular/core'`;
    });
    // Add MsalService import after the last import statement
    const importRegex = /^import .+ from .+;$/gm;
    const allImports = [...content.matchAll(importRegex)];
    if (allImports.length > 0) {
        const last = allImports[allImports.length - 1];
        const insertPos = ((_a = last.index) !== null && _a !== void 0 ? _a : 0) + last[0].length;
        const msalImport = `\nimport { MsalService } from '@azure/msal-angular';`;
        content =
            content.slice(0, insertPos) + msalImport + content.slice(insertPos);
    }
    // Add implements OnInit to the class declaration
    content = content.replace(/export class AppComponent\s*\{/, 'export class AppComponent implements OnInit {');
    // Inject auth fields and methods before the closing brace of the class
    const authCode = `\n  isLoggedIn = false;\n` +
        `\n  constructor(private authService: MsalService) {}\n` +
        `\n  ngOnInit(): void {\n` +
        `    this.isLoggedIn = this.authService.instance.getAllAccounts().length > 0;\n` +
        `  }\n` +
        `\n  login(): void {\n` +
        `    this.authService.loginRedirect();\n` +
        `  }\n` +
        `\n  logout(): void {\n` +
        `    this.authService.logoutRedirect();\n` +
        `  }\n`;
    const lastBrace = content.lastIndexOf('}');
    content = content.slice(0, lastBrace) + authCode + '}';
    tree.overwrite(tsPath, content);
}
//# sourceMappingURL=index.js.map