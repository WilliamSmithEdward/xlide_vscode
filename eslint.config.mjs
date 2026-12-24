import js from '@eslint/js';
import eslintConfigPrettier from 'eslint-config-prettier';
import globals from 'globals';
import tseslint from 'typescript-eslint';

const NODE_BUILTINS = [
    'assert',
    'buffer',
    'child_process',
    'crypto',
    'dns',
    'events',
    'fs',
    'http',
    'https',
    'module',
    'net',
    'os',
    'path',
    'perf_hooks',
    'process',
    'readline',
    'stream',
    'string_decoder',
    'timers',
    'tls',
    'url',
    'util',
    'v8',
    'vm',
    'worker_threads',
    'zlib',
];

export default [
    {
        ignores: [
            'out/**',
            'dist/**',
            'node_modules/**',
            'coverage/**',
            'archive/**',
            'reference/**',
            '.vscode-test/**',
            '.vscode-test-web/**',
            '.oracle-sandbox/**',
            'syntax_corpus/**',
            'scripts/benchmarks/**',
            '**/*.sf.css',
            '**/*.sf',
            '**/*.css',
            '**/starfall-env.d.ts',
            'src/analyzer/host/*ObjectModelData.ts',
            'src/analyzer/host/excelReferenceMembers.ts',
            'src/analyzer/host/officeReferenceConstants.ts',
            'src/vba/access/accessDesignTable.ts',
        ],
    },
    js.configs.recommended,
    ...tseslint.configs.recommended.map((cfg) => ({
        ...cfg,
        files: ['src/**/*.ts', 'tests/**/*.ts'],
    })),
    {
        files: ['src/**/*.ts', 'tests/**/*.ts'],
        languageOptions: {
            ecmaVersion: 2022,
            sourceType: 'module',
            globals: {
                ...globals.node,
                ...globals.es2022,
            },
        },
        rules: {
            'no-empty': ['error', { allowEmptyCatch: true }],
            'no-undef': 'off',
            'no-useless-escape': 'off',
            'no-control-regex': 'off',
            'prefer-const': ['error', { destructuring: 'all', ignoreReadBeforeAssign: true }],
            '@typescript-eslint/no-explicit-any': 'off',
            '@typescript-eslint/no-non-null-asserted-optional-chain': 'off',
            '@typescript-eslint/no-unused-vars': [
                'error',
                {
                    argsIgnorePattern: '^_',
                    varsIgnorePattern: '^_',
                    caughtErrorsIgnorePattern: '^_',
                },
            ],
        },
    },
    {
        // Pure shared analyzer boundary: zero vscode and zero Node-builtin imports.
        files: ['src/analyzer/**/*.ts'],
        rules: {
            'no-restricted-imports': [
                'error',
                {
                    paths: [
                        {
                            name: 'vscode',
                            message: 'src/analyzer/ must remain pure TypeScript with zero vscode imports.',
                        },
                        ...NODE_BUILTINS.flatMap((mod) => [
                            {
                                name: mod,
                                message: `src/analyzer/ must remain pure TypeScript with zero Node (${mod}) imports.`,
                            },
                            {
                                name: `node:${mod}`,
                                message: `src/analyzer/ must remain pure TypeScript with zero Node (node:${mod}) imports.`,
                            },
                        ]),
                    ],
                },
            ],
        },
    },
    {
        files: ['assets/webview/**/*.js'],
        languageOptions: {
            ecmaVersion: 2022,
            sourceType: 'script',
            globals: {
                ...globals.browser,
                ...globals.es2022,
                model: 'off',
                acquireVsCodeApi: 'readonly',
                xlideWebview: 'readonly',
            },
        },
        rules: {
            'no-empty': ['error', { allowEmptyCatch: true }],
            'no-unused-vars': [
                'error',
                {
                    argsIgnorePattern: '^_',
                    varsIgnorePattern: '^_',
                    caughtErrorsIgnorePattern: '^_',
                },
            ],
        },
    },
    {
        files: [
            'assets/webview/globalSettings.js',
            'assets/webview/projectAnalysis.js',
            'assets/webview/vbaTestResults.js',
            'assets/webview/vbaTests.js',
        ],
        languageOptions: {
            globals: {
                showToast: 'readonly',
            },
        },
    },
    {
        files: ['assets/webview/moduleSearch.js'],
        languageOptions: {
            globals: {
                searchWorkerSource: 'readonly',
            },
        },
    },
    {
        files: ['assets/webview/moduleSearchWorker.js'],
        languageOptions: {
            globals: {
                ...globals.worker,
                module: 'readonly',
            },
        },
    },
    {
        files: ['*.js', '*.mjs', 'scripts/**/*.mjs', 'tests/**/*.mjs', '.github/scripts/**/*.mjs'],
        languageOptions: {
            ecmaVersion: 2022,
            sourceType: 'module',
            globals: {
                ...globals.node,
                ...globals.es2022,
            },
        },
        rules: {
            'no-empty': ['error', { allowEmptyCatch: true }],
            'no-control-regex': 'off',
            'no-unused-vars': [
                'error',
                {
                    argsIgnorePattern: '^_',
                    varsIgnorePattern: '^_',
                    caughtErrorsIgnorePattern: '^_',
                },
            ],
        },
    },
    eslintConfigPrettier,
];
