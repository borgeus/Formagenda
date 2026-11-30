/**
 * EduAgenda v3 — Sistema Administrativo de Unidades Escolares e Polos
 * Inclui: Login Admin, Gestão e Movimentação Rápida de Polos, Importação/Exportação
 * de Excel com Múltiplas Abas (.xlsx/.xls) e Relatório Geral Detalhado em PDF.
 */

(function () {
  'use strict';

  /* ==========================================================================
     Bulletproof Storage Wrapper (Works on file://, blocked cookies, HTTP)
     ========================================================================== */
  const memoryFallbackStore = {};
  function loadWindowNameStore() {
    try {
      if (window.name && window.name.startsWith('__EDUAGENDA_STORE__:')) {
        return JSON.parse(window.name.slice('__EDUAGENDA_STORE__:'.length)) || {};
      }
    } catch (_) {}
    return {};
  }
  function saveWindowNameStore(obj) {
    try {
      window.name = '__EDUAGENDA_STORE__:' + JSON.stringify(obj);
    } catch (_) {}
  }

  const safeLocal = {
    getItem(key) {
      try {
        const val = window.localStorage.getItem(key);
        if (val !== null) return val;
      } catch (_) {}
      const wn = loadWindowNameStore();
      if (Object.prototype.hasOwnProperty.call(wn, key)) return wn[key];
      return Object.prototype.hasOwnProperty.call(memoryFallbackStore, key) ? memoryFallbackStore[key] : null;
    },
    setItem(key, value) {
      const strVal = String(value);
      memoryFallbackStore[key] = strVal;
      try {
        window.localStorage.setItem(key, strVal);
        return;
      } catch (_) {}
      const wn = loadWindowNameStore();
      wn[key] = strVal;
      saveWindowNameStore(wn);
    },
    removeItem(key) {
      delete memoryFallbackStore[key];
      try {
        window.localStorage.removeItem(key);
      } catch (_) {}
      const wn = loadWindowNameStore();
      if (Object.prototype.hasOwnProperty.call(wn, key)) {
        delete wn[key];
        saveWindowNameStore(wn);
      }
    },
  };

  const safeSession = {
    getItem(key) {
      try {
        const val = window.sessionStorage.getItem(key);
        if (val !== null) return val;
      } catch (_) {}
      return safeLocal.getItem(key);
    },
    setItem(key, value) {
      const strVal = String(value);
      memoryFallbackStore[key] = strVal;
      try {
        window.sessionStorage.setItem(key, strVal);
        return;
      } catch (_) {}
      const wn = loadWindowNameStore();
      wn[key] = strVal;
      saveWindowNameStore(wn);
    },
    removeItem(key) {
      delete memoryFallbackStore[key];
      try {
        window.sessionStorage.removeItem(key);
      } catch (_) {}
      const wn = loadWindowNameStore();
      if (Object.prototype.hasOwnProperty.call(wn, key)) {
        delete wn[key];
        saveWindowNameStore(wn);
      }
    },
  };

  function loadOptionalExternalLibs() {
    try {
      const loadScriptAsync = (primaryUrl, fallbackUrl, onReady) => {
        const s = document.createElement('script');
        s.src = primaryUrl;
        s.async = true;
        if (typeof onReady === 'function') s.onload = onReady;
        s.onerror = () => {
          if (!fallbackUrl) return;
          const fb = document.createElement('script');
          fb.src = fallbackUrl;
          fb.async = true;
          if (typeof onReady === 'function') fb.onload = onReady;
          document.head.appendChild(fb);
        };
        document.head.appendChild(s);
      };

      // Non-blocking Google Font
      const fontLink = document.createElement('link');
      fontLink.rel = 'stylesheet';
      fontLink.href = 'https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap';
      document.head.appendChild(fontLink);

      // Non-blocking SheetJS (Excel .xlsx)
      if (typeof window.XLSX === 'undefined') {
        loadScriptAsync(
          'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js',
          'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js'
        );
      }

      // Non-blocking jsPDF + AutoTable (Direct PDF download; offline already falls back to Print-to-PDF)
      if (!window.jspdf) {
        loadScriptAsync(
          'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',
          'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js',
          () => {
            loadScriptAsync(
              'https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js',
              'https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js'
            );
          }
        );
      }
    } catch (_) {}
  }


  /* ==========================================================================
     Constants & Storage Keys
     ========================================================================== */
  const STORAGE_KEYS = {
    CONTACTS: 'edu_agenda_contacts_v5',
    GROUPS: 'edu_agenda_groups_v5',
    UNIT_CATEGORIES: 'edu_agenda_unit_categories_v4',
    MIGRATED_CAT_SPLIT: 'edu_agenda_cat_polo_split_v4',
    PREFERENCES: 'edu_agenda_prefs_v3',
    ADMIN_AUTH: 'edu_agenda_admin_v3',
    SESSION_LOCAL: 'edu_agenda_session_v3',
    MIGRATED_CLEAN: 'edu_agenda_clean_migrated_v5',
    // Previous keys for migrating only non-sample user records
    PREV_CONTACTS_V2: 'edu_agenda_contacts_v2',
    PREV_GROUPS_V2: 'edu_agenda_groups_v2',
    PREV_PREFS_V2: 'edu_agenda_prefs_v2',
    PREV_CONTACTS_V1: 'nexus_agenda_contacts_v1',
  };

  const UNGROUPED_ID = '__SEM_GRUPO__';
  const NEW_POLO_OPTION = '__CRIAR_NOVO_POLO__';
  const UNCATEGORIZED_UNIT_ID = '__SEM_CATEGORIA__';
  const NEW_UNIT_CAT_OPTION = '__CRIAR_NOVA_CATEGORIA__';

  const DEFAULT_UNIT_CATEGORIES = [
    { id: 'SEMECEL Departamento', name: 'SEMECEL Departamento', description: 'Categoria: Sede / Departamentos da SEMECEL', color: '#7c3aed' },
    { id: 'Ensino Fundamental', name: 'Ensino Fundamental', description: 'Categoria: Escolas de Ensino Fundamental', color: '#2563eb' },
    { id: 'Rural', name: 'Rural', description: 'Categoria: Escolas da Zona Rural / Campo', color: '#16a34a' },
    { id: 'Educação Infantil', name: 'Educação Infantil', description: 'Categoria: CMEIs / Creches / Pré-escola', color: '#ec4899' },
    { id: 'Externo', name: 'Externo', description: 'Categoria: Órgãos Externos / Parceiros', color: '#d97706' },
  ];
    const DEFAULT_POLOS = [
    { id: 'POLO 01 - CIDADE ALTA', name: 'POLO 01 - CIDADE ALTA', description: 'Localidade: Região Cidade Alta', color: '#0284c7' },
    { id: 'POLO 02 - JARDIM ATLÂNTICO', name: 'POLO 02 - JARDIM ATLÂNTICO', description: 'Localidade: Região Jardim Atlântico', color: '#0d9488' },
    { id: 'POLO 03 - VILA OPERÁRIA', name: 'POLO 03 - VILA OPERÁRIA', description: 'Localidade: Região Vila Operária', color: '#e11d48' },
    { id: 'POLO 04 - PARQUE UNIVERSITÁRIO', name: 'POLO 04 - PARQUE UNIVERSITÁRIO', description: 'Localidade: Região Parque Universitário', color: '#f59e0b' },
    { id: 'POLO 05 - VILA SALMEM', name: 'POLO 05 - VILA SALMEM', description: 'Localidade: Região Vila Salmem', color: '#10b981' },
    { id: 'POLO 06 - CONJUNTO SÃO JOSÉ', name: 'POLO 06 - CONJUNTO SÃO JOSÉ', description: 'Localidade: Região Conjunto São José', color: '#8b5cf6' },
    { id: 'POLO 07 - VILA RICA', name: 'POLO 07 - VILA RICA', description: 'Localidade: Região Vila Rica', color: '#6366f1' },
    { id: 'POLO 08 - CAMPO', name: 'POLO 08 - CAMPO', description: 'Localidade: Região do Campo / Escolas Rurais', color: '#ec4899' },
  ];

  const DEFAULT_CONTACTS = [
  {
    "id": "xl-master-1",
    "name": "GABINETE",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0601",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "601",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "gabinete.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000000
  },
  {
    "id": "xl-master-2",
    "name": "ALMOXARIFADO",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0620",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "620",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "almoxarifado.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000001
  },
  {
    "id": "xl-master-3",
    "name": "CONSELHO",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0608",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "608",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "conselho.educacao@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000002
  },
  {
    "id": "xl-master-4",
    "name": "EDUCÃO INCLUSIVA",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0607",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "607",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "educacaoinclusiva.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000003
  },
  {
    "id": "xl-master-5",
    "name": "ENGENHARIA",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0603",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "603",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "engenharia.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000004
  },
  {
    "id": "xl-master-6",
    "name": "FINANCEIRO",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0614",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "614",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "financeiro.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000005
  },
  {
    "id": "xl-master-7",
    "name": "FORMAÇÃO",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0604",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "604",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "formacao.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000006
  },
  {
    "id": "xl-master-8",
    "name": "FUNDAMENTAL",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0605",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "605",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "ensinofundamental.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000007
  },
  {
    "id": "xl-master-9",
    "name": "GESTAO ESCOLAR",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0606",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "606",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "gestaoescolar.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000008
  },
  {
    "id": "xl-master-10",
    "name": "EDUCAÇÃO INFANTIL",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0609",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "609",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "educacaoinfantil.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000009
  },
  {
    "id": "xl-master-11",
    "name": "INFRAESTRUTURA",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "infraestrutura.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000010
  },
  {
    "id": "xl-master-12",
    "name": "JURIDICO",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0602",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "602",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "juridico.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000011
  },
  {
    "id": "xl-master-13",
    "name": "ALIMENTAÇÃO ESCOLAR",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0613",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "613",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "alimentacao.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000012
  },
  {
    "id": "xl-master-14",
    "name": "PROGRAMAS E PROJETOS",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0615",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "615",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "programaseprojetos.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000013
  },
  {
    "id": "xl-master-15",
    "name": "PROJETOS EDUCACIONAIS",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "projetoseducacionais.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000014
  },
  {
    "id": "xl-master-16",
    "name": "TECNOLOGIA",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0640",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "640",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "tecnologia.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000015
  },
  {
    "id": "xl-master-17",
    "name": "TRANSPORTE",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0612",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "612",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "transporte.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000016
  },
  {
    "id": "xl-master-18",
    "name": "PATRIMONIO",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0610",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "610",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "patrimonio.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000017
  },
  {
    "id": "xl-master-19",
    "name": "RH",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3411-5725",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "725",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "rh.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000018
  },
  {
    "id": "xl-master-20",
    "name": "ZUMBI DOS PALMARES",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "zumbipalmares.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000019
  },
  {
    "id": "xl-master-21",
    "name": "AVALIAÇÃO E MONITORAMENTO DA APRENDIZAGEM",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0717",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "717",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "avaliacao.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000020
  },
  {
    "id": "xl-master-22",
    "name": "COMUNICAÇÃO SOCIAL",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "comunicacao.semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000021
  },
  {
    "id": "xl-master-23",
    "name": "RECEPÇÃO",
    "unitCategory": "SEMECEL Departamento",
    "category": "",
    "phone": "(66) 3410-0600",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "600",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "semecel@edu.rondonopolis.mt.gov.br",
    "location": "",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000022
  },
  {
    "id": "xl-master-24",
    "name": "EMEB Prof. Evânia Rodrigues Da Silva (Caic)",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0633",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "633",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.evaniarodrigues@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000023
  },
  {
    "id": "xl-master-25",
    "name": "EMEF Rosalino Antonio Da Silva",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0661",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "661",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.rosalinoantonio@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000024
  },
  {
    "id": "xl-master-26",
    "name": "EMEF Mario De Andrade",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0669",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "669",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.marioandrade@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000025
  },
  {
    "id": "xl-master-27",
    "name": "EMEB Gleba Dom Bosco",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0662",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "662",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.glebadombosco@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000026
  },
  {
    "id": "xl-master-28",
    "name": "EMEF Firmicio Alves Barreto",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0653",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "653",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.firmicioalves@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000027
  },
  {
    "id": "xl-master-29",
    "name": "EMEF Melchiades Figueiredo Miranda",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0667",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "667",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.melchiadesfigueiredo@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000028
  },
  {
    "id": "xl-master-30",
    "name": "EMEF 1º De Maio",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0649",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "649",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.1demaio@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000029
  },
  {
    "id": "xl-master-31",
    "name": "EMEB Celson Antônio De Carvalho",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0627",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "627",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.celsonantonio@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000030
  },
  {
    "id": "xl-master-32",
    "name": "EMEF MARIA URSULINA DE MIRANDA",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0680",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "680",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.mariaursulina@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000031
  },
  {
    "id": "xl-master-33",
    "name": "EMEB Terezinha Silva De Souza",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0665",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "665",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.terezinhasilva@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000032
  },
  {
    "id": "xl-master-34",
    "name": "EMEB Professor Carlos Pereira Barbosa",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0666",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "666",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.carlosbarbosa@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000033
  },
  {
    "id": "xl-master-35",
    "name": "EMEBTI Prof Virgilina de Melo Ferreira",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0616",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "616",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emebti.virgilinamelo@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000034
  },
  {
    "id": "xl-master-36",
    "name": "EMEB Odorico Leocadio Da Rosa",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0676",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "676",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emebti.virgilinamelo@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000035
  },
  {
    "id": "xl-master-37",
    "name": "EMEB Sebastiana Rodrigues de Souza",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0687",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "687",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.sebastianarodrigues@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000036
  },
  {
    "id": "xl-master-38",
    "name": "EMEB Dom Wunibaldo Talleur",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0630",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "630",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.domwunibaldo@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000037
  },
  {
    "id": "xl-master-39",
    "name": "EMEB Antônio Guimarães Balbino",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0643",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "643",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.antoniobalbino@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000038
  },
  {
    "id": "xl-master-40",
    "name": "EMEB Professora Renilda Silva Moraes",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0675",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "675",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.renildamoraes@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000039
  },
  {
    "id": "xl-master-41",
    "name": "EMEF Alfredo De Castro Araujo",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0645",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "645",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.alfredocastro@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000040
  },
  {
    "id": "xl-master-42",
    "name": "EMEF José Antônio Da Silva",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0692",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "692",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.joseantonio@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000041
  },
  {
    "id": "xl-master-43",
    "name": "EMEF Alcides Pereira Dos Santos",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0654",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "654",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.alcidespereira@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000042
  },
  {
    "id": "xl-master-44",
    "name": "EMEB Aparecida De Sousa Vetorasso",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0628",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "628",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.aparecidavetorasso@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000043
  },
  {
    "id": "xl-master-45",
    "name": "EMEB Bernardo Venâncio De Carvalho",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0691",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "691",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.bernardovenancio@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000044
  },
  {
    "id": "xl-master-46",
    "name": "EMEF CPAC - São José",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0660",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "660",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.cpac@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000045
  },
  {
    "id": "xl-master-47",
    "name": "EMEF Frei Milton Marques Da Silva",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0684",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "684",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.freimilton@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000046
  },
  {
    "id": "xl-master-48",
    "name": "EMEB Gisélio Da Nóbrega",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0648",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "648",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.giselionobrega@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000047
  },
  {
    "id": "xl-master-49",
    "name": "EMEB Nossa Senhora Aparecida",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0703",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "703",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.nsaparecida@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000048
  },
  {
    "id": "xl-master-50",
    "name": "EMEB Prof Dulcineia Cascão Barbosa",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0639",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "639",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.dulcineiacascao@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000049
  },
  {
    "id": "xl-master-51",
    "name": "EMEB PROF GILDÁZIA DE SOUZA PIROZZI",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0673",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "673",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.gildaziasouza@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000050
  },
  {
    "id": "xl-master-52",
    "name": "EMEB João Evangelista Porto Femandes",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0655",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "655",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.joaoevangelista@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000051
  },
  {
    "id": "xl-master-53",
    "name": "EMEB Albino Saldanha Dantas",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0619",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "619",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.albinosaldanha@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000052
  },
  {
    "id": "xl-master-54",
    "name": "EMEB Padre João Paulo Nolli",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0674",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "674",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.joaopaulonolli@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000053
  },
  {
    "id": "xl-master-55",
    "name": "EMEB Professora Maria Aparecida De Oliveira",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0686",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "686",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.mariaaparecida@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000054
  },
  {
    "id": "xl-master-56",
    "name": "EMEF Tancredo De Almeida Neves",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0650",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "650",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.tancredoneves@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000055
  },
  {
    "id": "xl-master-57",
    "name": "EMEF Bonifacio Sachetti",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0697",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "697",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.bonifaciosachetti@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000056
  },
  {
    "id": "xl-master-58",
    "name": "EMEF Arão Gomes Bezerra",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0681",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "681",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.araogomes@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000057
  },
  {
    "id": "xl-master-59",
    "name": "EMEF Daniel Paulista Campos",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0629",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "629",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.danielpaulista@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000058
  },
  {
    "id": "xl-master-60",
    "name": "EMEF Edivaldo Zulliani Belo",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0679",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "679",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emef.edivaldozulliani@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000059
  },
  {
    "id": "xl-master-61",
    "name": "EMEB Irmā Eiza Giovanella",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0671",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "671",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.irmaelzagiovanella@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000060
  },
  {
    "id": "xl-master-62",
    "name": "EMEB Princesa Isabel",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0705",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "705",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.princesaisabel@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000061
  },
  {
    "id": "xl-master-63",
    "name": "EMEB Prefeito Fausto de Souza Farias",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0694",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "694",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.princesaisabel@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000062
  },
  {
    "id": "xl-master-64",
    "name": "EMEB Vereador Rozendo Ferreira de Souza",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0621",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "621",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emeb.rozendosouza@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000063
  },
  {
    "id": "xl-master-65",
    "name": "EMEBTI Altamirando de Araújo Miranda",
    "unitCategory": "Ensino Fundamental",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "emebti.altamirando@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000064
  },
  {
    "id": "xl-master-66",
    "name": "EMCEB 14 De Agosto Chico Mendes",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "(66) 3410-0698",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "698",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emceb.14deagosto@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000065
  },
  {
    "id": "xl-master-67",
    "name": "EMCEB Prof Dersi Rodrigues De Almeida - Rio Vermelho",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "emceb.dersialmeida@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000066
  },
  {
    "id": "xl-master-68",
    "name": "EMCEB Padre Dionisio Kuduavizcz-Cascata",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "(66) 3410-0690",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "690",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emceb.padredionisio@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000067
  },
  {
    "id": "xl-master-69",
    "name": "EMCEB Fazenda Carimã",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "(66) 3410-0696",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "696",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emceb.saodomingos@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000068
  },
  {
    "id": "xl-master-70",
    "name": "EMCEB São Domingos Savio - Naboreiro",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "(66) 3410-0644",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "644",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emceb.saodomingos@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000069
  },
  {
    "id": "xl-master-71",
    "name": "EMCEB Maraja",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "emceb.maraja@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000070
  },
  {
    "id": "xl-master-72",
    "name": "EMCEB Rui Barbosa",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "emceb.ruibarbosa@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000071
  },
  {
    "id": "xl-master-73",
    "name": "EIMEB Leosidio Fermau-Aldeia Tadarimana",
    "unitCategory": "Rural",
    "category": "POLO 08 - CAMPO",
    "phone": "(66) 3410-0693",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "693",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emceb.leosidiofermau@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000072
  },
  {
    "id": "xl-master-74",
    "name": "EMCEB HUMBERTO DE CAMPOS TRES PONTES",
    "unitCategory": "Rural",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000073
  },
  {
    "id": "xl-master-75",
    "name": "EMEI Mateus Vinicius Braz",
    "unitCategory": "Educação Infantil",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0618",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "618",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emei.mateusvinicius@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000074
  },
  {
    "id": "xl-master-76",
    "name": "EMEI Selma Doho (Nova Galileia)",
    "unitCategory": "Educação Infantil",
    "category": "POLO 08 - CAMPO",
    "phone": "(66) 3410-0670",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "670",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emei.selmadoho@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000075
  },
  {
    "id": "xl-master-77",
    "name": "EMEI Elaine Aparecida De Oliveira Lopes",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0625",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "625",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emei.elaineaparecida@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000076
  },
  {
    "id": "xl-master-78",
    "name": "CMEI Ely Carlos Silva Nunes",
    "unitCategory": "Educação Infantil",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0626",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "626",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.elycarlos@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000077
  },
  {
    "id": "xl-master-79",
    "name": "UMEI Gabriel De Oliveira Dias",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0624",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "624",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "umei.gabrieldias@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000078
  },
  {
    "id": "xl-master-80",
    "name": "UMEI João De Paula Mendonça de Souza",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0678",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "678",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "umei.joaopaulo@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000079
  },
  {
    "id": "xl-master-81",
    "name": "CMEI Marcia Gleide Ribeiro Clara Souto",
    "unitCategory": "Educação Infantil",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0656",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "656",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.marciagleide@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000080
  },
  {
    "id": "xl-master-82",
    "name": "CMEI Monteiro Lobato",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0647",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "647",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.monteirolobato@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000081
  },
  {
    "id": "xl-master-83",
    "name": "CMEI Natalia Maximo Lima",
    "unitCategory": "Educação Infantil",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0641",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "641",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.nataliamaximo@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000082
  },
  {
    "id": "xl-master-84",
    "name": "CMEI Anterina Miranda De Moras",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0701",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "701",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.anterinamiranda@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000083
  },
  {
    "id": "xl-master-85",
    "name": "CMEI Augustim Alves De Oliveira (Rural)",
    "unitCategory": "Educação Infantil",
    "category": "POLO 08 - CAMPO",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "cmei.augustimalves@edu.rondonopolis.mt.gov.br",
    "location": "POLO 08 - CAMPO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000084
  },
  {
    "id": "xl-master-86",
    "name": "CMEI Celina Fialho Bezerra",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0658",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "658",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.celinafialho@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000085
  },
  {
    "id": "xl-master-87",
    "name": "CMEI João Lopes Da Silva",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "(66) 3410-0635",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "635",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.joaolopes@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000086
  },
  {
    "id": "xl-master-88",
    "name": "CMEI Mäe Margarida.",
    "unitCategory": "Educação Infantil",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0638",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "638",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.maemargarida@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000087
  },
  {
    "id": "xl-master-89",
    "name": "CMEI Widisney Aparecido Pereira Rodrigues",
    "unitCategory": "Educação Infantil",
    "category": "POLO 07 - VILA RICA",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "cmei.widisneyaparecido@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000088
  },
  {
    "id": "xl-master-90",
    "name": "CMEI Professor Geraldo José De Oliveira",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0611",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "611",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.geraldojose@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000089
  },
  {
    "id": "xl-master-91",
    "name": "CMEI Professor Alessandro Gomes De Jesus",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0683",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "683",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.alessandrogomes@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000090
  },
  {
    "id": "xl-master-92",
    "name": "CMEI Jéssica Adriana Lima Ferreira",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0695",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "695",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.jessicaadriana@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000091
  },
  {
    "id": "xl-master-93",
    "name": "CMEI Jonas Nunes Cavalcante",
    "unitCategory": "Educação Infantil",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0702",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "702",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.jonasnunes@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000092
  },
  {
    "id": "xl-master-94",
    "name": "CMEI Professora Ivan Santos Arruda",
    "unitCategory": "Educação Infantil",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0663",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "663",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.ivansantos@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000093
  },
  {
    "id": "xl-master-95",
    "name": "CMEI Leonese De Pinho Carvalho",
    "unitCategory": "Educação Infantil",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0706",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "706",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.leonesecarvalho@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000094
  },
  {
    "id": "xl-master-96",
    "name": "CMEI Maria Amélia De Araújo",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0668",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "668",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.mariaamelia@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000095
  },
  {
    "id": "xl-master-97",
    "name": "CMEI Jose Antonio De Oliveira",
    "unitCategory": "Educação Infantil",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0646",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "646",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.joseantonio@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000096
  },
  {
    "id": "xl-master-98",
    "name": "CMEI Magnolia Angelica Araujo",
    "unitCategory": "Educação Infantil",
    "category": "POLO 07 - VILA RICA",
    "phone": "(66) 3410-0699",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "699",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.magnoliaangelica@edu.rondonopolis.mt.gov.br",
    "location": "POLO 07 - VILA RICA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000097
  },
  {
    "id": "xl-master-99",
    "name": "CMEITI Bruna Cristina Da Silva Santos",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0682",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "682",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmeiti.brunacristina@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000098
  },
  {
    "id": "xl-master-100",
    "name": "CMEI Hildegard Erika Bauchrowitz",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0685",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "685",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.hildegarderika@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000099
  },
  {
    "id": "xl-master-101",
    "name": "CMEI Antonio Vanier De Oliveira",
    "unitCategory": "Educação Infantil",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0636",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "636",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.antoniovanier@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000100
  },
  {
    "id": "xl-master-102",
    "name": "CMEI Joao Cesar Domingos Da Silva",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0688",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "688",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.joaocesar@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000101
  },
  {
    "id": "xl-master-103",
    "name": "CMEI Enézio Machado Vieira",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0617",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "617",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.eneziomachado@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000102
  },
  {
    "id": "xl-master-104",
    "name": "CMEI Professora Liege dos Santos Pereira",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0672",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "672",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.liegesantos@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000103
  },
  {
    "id": "xl-master-105",
    "name": "CMEI Professor Giovanni Gomes Moreira",
    "unitCategory": "Educação Infantil",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0634",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "634",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.giovannigomes@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000104
  },
  {
    "id": "xl-master-106",
    "name": "EMEI Rubens Alves de Souza",
    "unitCategory": "Educação Infantil",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0637",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "637",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emei.rubensalves@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000105
  },
  {
    "id": "xl-master-107",
    "name": "CMEI Iracy Pereira Da Conceição Araújo",
    "unitCategory": "Educação Infantil",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0652",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "652",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.iracypereira@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000106
  },
  {
    "id": "xl-master-108",
    "name": "UMEI Pequenos Brilhantes",
    "unitCategory": "Educação Infantil",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0677",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "677",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "umei.pequenosbrilhantes@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000107
  },
  {
    "id": "xl-master-109",
    "name": "UMEI Luiz Henrique Dias Bulhões",
    "unitCategory": "Educação Infantil",
    "category": "POLO 01 - CIDADE ALTA",
    "phone": "(66) 3410-0689",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "689",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "umei.luizhenrique@edu.rondonopolis.mt.gov.br",
    "location": "POLO 01 - CIDADE ALTA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000108
  },
  {
    "id": "xl-master-110",
    "name": "UMEI Charmene Rosa Da Silva",
    "unitCategory": "Educação Infantil",
    "category": "POLO 03 - VILA OPERÁRIA",
    "phone": "(66) 3410-0657",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "657",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "umei.charmenerosa@edu.rondonopolis.mt.gov.br",
    "location": "POLO 03 - VILA OPERÁRIA",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000109
  },
  {
    "id": "xl-master-111",
    "name": "CMEI Agton Kayro Leite Dos Santos",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0704",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "704",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.agtonkayro@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000110
  },
  {
    "id": "xl-master-112",
    "name": "UMEI José Dos Reis Sales",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0623",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "623",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "umei.josesales@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000111
  },
  {
    "id": "xl-master-113",
    "name": "CMEI Joana Mana Dos Anjos Meireles",
    "unitCategory": "Educação Infantil",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0651",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "651",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.joanamaria@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000112
  },
  {
    "id": "xl-master-114",
    "name": "CMEI Maria Severina Da Silva",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0622",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "622",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.mariaseverina@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000113
  },
  {
    "id": "xl-master-115",
    "name": "CMEI Professora Vilma Moreira Dos Santos",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0631",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "631",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.vilmamoreira@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000114
  },
  {
    "id": "xl-master-116",
    "name": "CMEI Rita Maria Correia",
    "unitCategory": "Educação Infantil",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0659",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "659",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.ritamaria@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000115
  },
  {
    "id": "xl-master-117",
    "name": "CMEI Maria Das Graças Dos Santos",
    "unitCategory": "Educação Infantil",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "(66) 3410-0632",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "632",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.mariadasgracas@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000116
  },
  {
    "id": "xl-master-118",
    "name": "CMEI Cora Coralina",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0642",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "642",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "emei.coracoralina@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000117
  },
  {
    "id": "xl-master-119",
    "name": "CMEI Arthur Araujo Lula Da Silva",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "(66) 3410-0664",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "664",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.arthuraraujo@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000118
  },
  {
    "id": "xl-master-120",
    "name": "CMEITI Carlos Alberto De Carvalho",
    "unitCategory": "Educação Infantil",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "(66) 3410-0700",
    "phoneSecondary": "",
    "ramais": [
      {
        "number": "700",
        "sector": ""
      }
    ],
    "role": "",
    "company": "",
    "email": "cmei.carlosalberto@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000119
  },
  {
    "id": "xl-master-121",
    "name": "CMEI Professora Wilse Arena da Costa",
    "unitCategory": "Educação Infantil",
    "category": "POLO 02 - JARDIM ATLÂNTICO",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "cmei.wilsecosta@edu.rondonopolis.mt.gov.br",
    "location": "POLO 02 - JARDIM ATLÂNTICO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000120
  },
  {
    "id": "xl-master-122",
    "name": "CMEITI Eng Nafez Antonio Daud",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "cmeiti.engnafez@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000121
  },
  {
    "id": "xl-master-123",
    "name": "CMEITI Maria de Souza Miranda",
    "unitCategory": "Educação Infantil",
    "category": "POLO 05 - VILA SALMEM",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "cmeiti.mariamiranda@edu.rondonopolis.mt.gov.br",
    "location": "POLO 05 - VILA SALMEM",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000122
  },
  {
    "id": "xl-master-124",
    "name": "CMEITT Natalia Junqueira Botelho de Azevedo",
    "unitCategory": "Educação Infantil",
    "category": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "cmeiti.nataliajunqueira@edu.rondonopolis.mt.gov.br",
    "location": "POLO 04 - PARQUE UNIVERSITÁRIO",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000123
  },
  {
    "id": "xl-master-125",
    "name": "CMEI Machado de Assis",
    "unitCategory": "Educação Infantil",
    "category": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "phone": "Não informado",
    "phoneSecondary": "",
    "ramais": "",
    "role": "",
    "company": "",
    "email": "cmei.machadoassis@edu.rondonopolis.mt.gov.br",
    "location": "POLO 06 - CONJUNTO SÃO JOSÉ",
    "birthDay": "",
    "birthMonth": "",
    "notes": "",
    "avatarUrl": "",
    "favorite": false,
    "contactType": "unit",
    "createdAt": 1795632000124
  }
];


  const GROUP_COLORS = [
    '#4f46e5',
    '#0284c7',
    '#10b981',
    '#ec4899',
    '#f59e0b',
    '#ef4444',
    '#8b5cf6',
    '#0d9488',
  ];

  const AVATAR_PALETTE = [
    ['#4f46e5', '#7c3aed'],
    ['#0284c7', '#2563eb'],
    ['#059669', '#0d9488'],
    ['#d97706', '#ea580c'],
    ['#e11d48', '#db2777'],
    ['#7c3aed', '#c026d3'],
    ['#0f766e', '#0369a1'],
    ['#b45309', '#9333ea'],
  ];

  const MONTH_NAMES = [
    '',
    'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
    'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro',
  ];

  /* ==========================================================================
     Deterministic Hash Helper (Works on file://, http:// and https://)
     ========================================================================== */
  function hashCredential(text) {
    const str = 'eduagenda_salt_2026::' + String(text || '');
    let h1 = 0xdeadbeef ^ str.length;
    let h2 = 0x41c6ce57 ^ str.length;
    for (let i = 0; i < str.length; i++) {
      const ch = str.charCodeAt(i);
      h1 = Math.imul(h1 ^ ch, 2654435761);
      h2 = Math.imul(h2 ^ ch, 1597334677);
    }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(16);
  }

  function getDefaultAdminRecord() {
    return {
      username: 'admin',
      passwordHash: hashCredential('admin123'),
      displayName: 'Administrador',
      isDefault: true,
    };
  }

  /* ==========================================================================
     Application State
     ========================================================================== */
  const state = {
    isAuthenticated: false,
    isReadOnly: false,
    admin: getDefaultAdminRecord(),
    contacts: [],
    groups: [], // Polos (Localidades)
    unitCategories: DEFAULT_UNIT_CATEGORIES.map((c) => ({ ...c })),
    theme: 'light',
    viewMode: 'grid',
    groupsBoardCollapsed: false,
    searchQuery: '',
    selectedContactType: 'ALL', // 'ALL' | 'unit' | 'person'
    selectedUnitCategory: 'ALL', // Categoria (Fundamental, Infantil, Rural, SEMECEL, Externo...)
    selectedCategory: 'ALL', // Polo (Localidade)
    onlyFavorites: false,
    onlyBirthdaysThisMonth: false,
    selectedLetter: 'ALL',
    sortBy: 'az',
    topGroupId: null,
    unassignedGroupLabel: 'Sem Polo Definido',
    unassignedGroupDesc: 'Clique p/ ver e mover cada escola pro seu Polo',
    unassignedGroupColor: '#64748b',
    selectedGroupColor: '#4f46e5',
    // Bulk move & inline Polo creation tracking
    selectedContactIds: new Set(),
    pendingSingleMoveContactId: null,
    pendingSingleUnitCatContactId: null,
    assignSelectedIds: new Set(),
    // Multi-tab Excel import state
    parsedExcelSheets: [], // [{ sheetName, selected, records: [...] }]
    // Current contact drawer extensions (ramais)
    formExtensions: [], // [{ number: '201', sector: 'Secretaria' }]
    pendingConfirmCallback: null,
  };

  /* ==========================================================================
     DOM Element References
     ========================================================================== */
  const dom = {
    // Login Screen & App Shell
    loginScreen: document.getElementById('loginScreen'),
    appShell: document.getElementById('appShell'),
    btnLoginThemeToggle: document.getElementById('btnLoginThemeToggle'),
    loginForm: document.getElementById('loginForm'),
    loginUsername: document.getElementById('loginUsername'),
    loginPassword: document.getElementById('loginPassword'),
    btnToggleLoginPass: document.getElementById('btnToggleLoginPass'),
    loginRemember: document.getElementById('loginRemember'),
    loginErrorBox: document.getElementById('loginErrorBox'),
    loginDefaultHint: document.getElementById('loginDefaultHint'),

    // Header & Admin Menu
    btnThemeToggle: document.getElementById('btnThemeToggle'),
    btnHeaderNewGroup: document.getElementById('btnHeaderNewGroup'),
    btnNewContact: document.getElementById('btnNewContact'),
    fileImportInput: document.getElementById('fileImportInput'),
    btnOpenPdfModal: document.getElementById('btnOpenPdfModal'),
    exportDropdownWrapper: document.getElementById('exportDropdownWrapper'),
    btnExportToggle: document.getElementById('btnExportToggle'),
    exportDropdownMenu: document.getElementById('exportDropdownMenu'),
    btnExportXLSX: document.getElementById('btnExportXLSX'),
    btnExportCSV: document.getElementById('btnExportCSV'),
    btnExportJSON: document.getElementById('btnExportJSON'),
    btnDownloadTemplateXLSX: document.getElementById('btnDownloadTemplateXLSX'),

    adminDropdownWrapper: document.getElementById('adminDropdownWrapper'),
    btnAdminMenuToggle: document.getElementById('btnAdminMenuToggle'),
    adminDisplayLabel: document.getElementById('adminDisplayLabel'),
    adminDropdownMenu: document.getElementById('adminDropdownMenu'),
    btnOpenAdminSettings: document.getElementById('btnOpenAdminSettings'),
    btnLogout: document.getElementById('btnLogout'),

    // Top Clickable KPI Dashboards
    statCardTotal: document.getElementById('statCardTotal'),
    metricTotal: document.getElementById('metricTotal'),
    metricTotalSub: document.getElementById('metricTotalSub'),
    ctaTotal: document.getElementById('ctaTotal'),

    statCardFavorites: document.getElementById('statCardFavorites'),
    metricFavorites: document.getElementById('metricFavorites'),
    metricFavoritesSub: document.getElementById('metricFavoritesSub'),
    ctaFavorites: document.getElementById('ctaFavorites'),

    statCardTopGroup: document.getElementById('statCardTopGroup'),
    metricTopGroupLabel: document.getElementById('metricTopGroupLabel'),
    metricTopGroup: document.getElementById('metricTopGroup'),
    metricTopGroupCount: document.getElementById('metricTopGroupCount'),
    ctaTopGroup: document.getElementById('ctaTopGroup'),

    statCardBirthdays: document.getElementById('statCardBirthdays'),
    metricBirthdayLabel: document.getElementById('metricBirthdayLabel'),
    metricBirthdays: document.getElementById('metricBirthdays'),
    metricBirthdaysNames: document.getElementById('metricBirthdaysNames'),
    ctaBirthdays: document.getElementById('ctaBirthdays'),

    // Categorias Bar & Modal
    unitCatsTotalBadge: document.getElementById('unitCatsTotalBadge'),
    btnOpenNewUnitCatModal: document.getElementById('btnOpenNewUnitCatModal'),
    unitCategoriesBar: document.getElementById('unitCategoriesBar'),
    quickContactTypeSelect: document.getElementById('quickContactTypeSelect'),
    typeRadioUnit: document.getElementById('typeRadioUnit'),
    typeRadioPerson: document.getElementById('typeRadioPerson'),
    quickUnitTypeFilterSelect: document.getElementById('quickUnitTypeFilterSelect'),
    bulkTargetUnitCatSelect: document.getElementById('bulkTargetUnitCatSelect'),
    btnBulkUnitCatConfirm: document.getElementById('btnBulkUnitCatConfirm'),

    unitCatModalBackdrop: document.getElementById('unitCatModalBackdrop'),
    unitCatModalTitle: document.getElementById('unitCatModalTitle'),
    btnCloseUnitCatModal: document.getElementById('btnCloseUnitCatModal'),
    unitCatForm: document.getElementById('unitCatForm'),
    unitCatOriginalId: document.getElementById('unitCatOriginalId'),
    unitCatNameInput: document.getElementById('unitCatNameInput'),
    unitCatDescInput: document.getElementById('unitCatDescInput'),
    unitCatColorInput: document.getElementById('unitCatColorInput'),
    errUnitCatName: document.getElementById('errUnitCatName'),
    btnDeleteUnitCatModal: document.getElementById('btnDeleteUnitCatModal'),
    btnCancelUnitCatModal: document.getElementById('btnCancelUnitCatModal'),

    // Polos / Groups Board
    groupsTotalBadge: document.getElementById('groupsTotalBadge'),
    btnToggleGroupsBoard: document.getElementById('btnToggleGroupsBoard'),
    toggleGroupsText: document.getElementById('toggleGroupsText'),
    btnSectionNewGroup: document.getElementById('btnSectionNewGroup'),
    groupsBoardGrid: document.getElementById('groupsBoardGrid'),

    // Active Polo Banner
    activeGroupBanner: document.getElementById('activeGroupBanner'),
    activeGroupDot: document.getElementById('activeGroupDot'),
    activeGroupName: document.getElementById('activeGroupName'),
    activeGroupCount: document.getElementById('activeGroupCount'),
    activeGroupDesc: document.getElementById('activeGroupDesc'),
    btnAddContactInGroup: document.getElementById('btnAddContactInGroup'),
    btnAssignExistingToGroup: document.getElementById('btnAssignExistingToGroup'),
    btnPdfCurrentGroup: document.getElementById('btnPdfCurrentGroup'),
    btnEditActiveGroup: document.getElementById('btnEditActiveGroup'),
    btnDeleteActiveGroup: document.getElementById('btnDeleteActiveGroup'),
    btnExitActiveGroup: document.getElementById('btnExitActiveGroup'),

    // Controls & Bulk Selection
    searchInput: document.getElementById('searchInput'),
    btnClearSearch: document.getElementById('btnClearSearch'),
    quickGroupFilterSelect: document.getElementById('quickGroupFilterSelect'),
    btnFilterFavorites: document.getElementById('btnFilterFavorites'),
    sortSelect: document.getElementById('sortSelect'),
    btnViewGrid: document.getElementById('btnViewGrid'),
    btnViewList: document.getElementById('btnViewList'),
    alphabetBar: document.getElementById('alphabetBar'),
    selectAllVisibleWrap: document.getElementById('selectAllVisibleWrap'),
    chkSelectAllVisible: document.getElementById('chkSelectAllVisible'),
    resultsCountText: document.getElementById('resultsCountText'),
    btnResetFilters: document.getElementById('btnResetFilters'),

    // Viewport
    contactsGrid: document.getElementById('contactsGrid'),
    contactsTableWrapper: document.getElementById('contactsTableWrapper'),
    contactsTableBody: document.getElementById('contactsTableBody'),
    emptyState: document.getElementById('emptyState'),
    emptyStateTitle: document.getElementById('emptyStateTitle'),
    emptyStateDesc: document.getElementById('emptyStateDesc'),
    btnEmptyReset: document.getElementById('btnEmptyReset'),
    btnEmptyAssignExisting: document.getElementById('btnEmptyAssignExisting'),
    btnEmptyImportExcel: document.getElementById('btnEmptyImportExcel'),
    btnEmptyAdd: document.getElementById('btnEmptyAdd'),

    // Floating Bulk Move Bar
    bulkActionBar: document.getElementById('bulkActionBar'),
    bulkSelectedCount: document.getElementById('bulkSelectedCount'),
    bulkTargetGroupSelect: document.getElementById('bulkTargetGroupSelect'),
    btnBulkMoveConfirm: document.getElementById('btnBulkMoveConfirm'),
    btnBulkCreateAndMove: document.getElementById('btnBulkCreateAndMove'),
    btnBulkClearSelection: document.getElementById('btnBulkClearSelection'),

    // Modal 1: Create / Edit Polo
    groupModalBackdrop: document.getElementById('groupModalBackdrop'),
    groupModalTitle: document.getElementById('groupModalTitle'),
    btnCloseGroupModal: document.getElementById('btnCloseGroupModal'),
    groupForm: document.getElementById('groupForm'),
    groupOriginalId: document.getElementById('groupOriginalId'),
    groupMoveBulkAfterCreate: document.getElementById('groupMoveBulkAfterCreate'),
    groupNameInput: document.getElementById('groupNameInput'),
    groupDescInput: document.getElementById('groupDescInput'),
    errGroupName: document.getElementById('errGroupName'),
    groupColorSwatches: document.getElementById('groupColorSwatches'),
    groupCustomColor: document.getElementById('groupCustomColor'),
    btnCancelGroupModal: document.getElementById('btnCancelGroupModal'),

    // Modal 2: Assign Existing Schools to Polo
    assignModalBackdrop: document.getElementById('assignModalBackdrop'),
    assignModalTitle: document.getElementById('assignModalTitle'),
    assignModalSubtitle: document.getElementById('assignModalSubtitle'),
    btnCloseAssignModal: document.getElementById('btnCloseAssignModal'),
    assignSearchInput: document.getElementById('assignSearchInput'),
    btnSelectAllAssign: document.getElementById('btnSelectAllAssign'),
    assignContactsList: document.getElementById('assignContactsList'),
    btnCancelAssignModal: document.getElementById('btnCancelAssignModal'),
    btnConfirmAssignModal: document.getElementById('btnConfirmAssignModal'),

    // Modal 3: Multi-Tab Excel Import Wizard
    excelModalBackdrop: document.getElementById('excelModalBackdrop'),
    excelModalSubtitle: document.getElementById('excelModalSubtitle'),
    btnCloseExcelModal: document.getElementById('btnCloseExcelModal'),
    btnToggleAllSheets: document.getElementById('btnToggleAllSheets'),
    excelSheetsList: document.getElementById('excelSheetsList'),
    excelPreviewLabel: document.getElementById('excelPreviewLabel'),
    excelPreviewBody: document.getElementById('excelPreviewBody'),
    btnCancelExcelModal: document.getElementById('btnCancelExcelModal'),
    btnConfirmExcelImport: document.getElementById('btnConfirmExcelImport'),

    // Modal 4: PDF Detailed Report
    pdfModalBackdrop: document.getElementById('pdfModalBackdrop'),
    btnClosePdfModal: document.getElementById('btnClosePdfModal'),
    pdfTitleInput: document.getElementById('pdfTitleInput'),
    pdfScopeSelect: document.getElementById('pdfScopeSelect'),
    pdfGroupingSelect: document.getElementById('pdfGroupingSelect'),
    pdfSummaryCountText: document.getElementById('pdfSummaryCountText'),
    btnCancelPdfModal: document.getElementById('btnCancelPdfModal'),
    btnPrintPdfReport: document.getElementById('btnPrintPdfReport'),
    btnDownloadPdfDirect: document.getElementById('btnDownloadPdfDirect'),

    // Modal 5: Admin Settings
    adminModalBackdrop: document.getElementById('adminModalBackdrop'),
    btnCloseAdminModal: document.getElementById('btnCloseAdminModal'),
    adminSettingsForm: document.getElementById('adminSettingsForm'),
    adminNewDisplayName: document.getElementById('adminNewDisplayName'),
    adminNewUsername: document.getElementById('adminNewUsername'),
    adminNewPassword: document.getElementById('adminNewPassword'),
    adminConfirmPassword: document.getElementById('adminConfirmPassword'),
    errAdminSettings: document.getElementById('errAdminSettings'),
    btnCancelAdminModal: document.getElementById('btnCancelAdminModal'),

    // Slide-Over Contact Drawer
    contactDrawerBackdrop: document.getElementById('contactDrawerBackdrop'),
    drawerTitle: document.getElementById('drawerTitle'),
    drawerSubtitle: document.getElementById('drawerSubtitle'),
    btnCloseDrawer: document.getElementById('btnCloseDrawer'),
    btnCancelDrawer: document.getElementById('btnCancelDrawer'),
    btnSaveAndNew: document.getElementById('btnSaveAndNew'),
    contactForm: document.getElementById('contactForm'),
    contactId: document.getElementById('contactId'),
    contactUnitCategory: document.getElementById('contactUnitCategory'),
    btnToggleInlineUnitCat: document.getElementById('btnToggleInlineUnitCat'),
    newUnitCatCreator: document.getElementById('newUnitCatCreator'),
    newUnitCatNameInput: document.getElementById('newUnitCatNameInput'),
    newUnitCatColorInput: document.getElementById('newUnitCatColorInput'),
    btnSaveInlineUnitCat: document.getElementById('btnSaveInlineUnitCat'),
    btnCancelInlineUnitCat: document.getElementById('btnCancelInlineUnitCat'),
    contactCategory: document.getElementById('contactCategory'),
    btnToggleInlineGroup: document.getElementById('btnToggleInlineGroup'),
    newTagCreator: document.getElementById('newTagCreator'),
    newTagNameInput: document.getElementById('newTagNameInput'),
    newTagColorInput: document.getElementById('newTagColorInput'),
    btnSaveNewTag: document.getElementById('btnSaveNewTag'),
    btnCancelNewTag: document.getElementById('btnCancelNewTag'),
    formAvatarPreview: document.getElementById('formAvatarPreview'),
    contactAvatarUrl: document.getElementById('contactAvatarUrl'),
    contactFavorite: document.getElementById('contactFavorite'),
    contactName: document.getElementById('contactName'),
    contactRole: document.getElementById('contactRole'),
    contactCompany: document.getElementById('contactCompany'),
    contactPhone: document.getElementById('contactPhone'),
    contactPhoneSecondary: document.getElementById('contactPhoneSecondary'),
    extNumberInput: document.getElementById('extNumberInput'),
    extSectorInput: document.getElementById('extSectorInput'),
    btnAddExtension: document.getElementById('btnAddExtension'),
    extensionsListContainer: document.getElementById('extensionsListContainer'),
    contactEmail: document.getElementById('contactEmail'),
    contactLocation: document.getElementById('contactLocation'),
    contactBirthDay: document.getElementById('contactBirthDay'),
    contactBirthMonth: document.getElementById('contactBirthMonth'),
    contactNotes: document.getElementById('contactNotes'),
    errName: document.getElementById('errName'),
    errPhone: document.getElementById('errPhone'),
    errEmail: document.getElementById('errEmail'),

    // Confirmation Modal & Toasts
    confirmModalBackdrop: document.getElementById('confirmModalBackdrop'),
    confirmModalTitle: document.getElementById('confirmModalTitle'),
    confirmModalDesc: document.getElementById('confirmModalDesc'),
    btnCancelConfirm: document.getElementById('btnCancelConfirm'),
    btnAcceptConfirm: document.getElementById('btnAcceptConfirm'),
    toastContainer: document.getElementById('toastContainer'),
  };

  /* ==========================================================================
     Utility Functions
     ========================================================================== */
  function escapeHTML(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function normalizeText(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .trim();
  }

  function formatBrazilianPhone(value, autoDDD = true) {
    const raw = String(value || '').trim();
    if (!raw || raw === 'Não informado' || raw === 'Nao informado' || raw === 'Ramal interno') {
      return raw || '';
    }
    let digits = raw.replace(/\D/g, '');
    if (!digits) return raw;

    // Se o número tem 8 dígitos (ex: 34100673, fixo local de Rondonópolis/MT)
    // ou 9 dígitos (celular sem DDD), aplica o DDD padrão (66).
    if (autoDDD) {
      if (digits.length === 8) {
        digits = '66' + digits;
      } else if (digits.length === 9) {
        digits = '66' + digits;
      }
    }

    digits = digits.slice(0, 11);

    if (digits.length === 10) {
      return `(${digits.slice(0, 2)}) ${digits.slice(2, 6)}-${digits.slice(6, 10)}`;
    }
    if (digits.length === 11) {
      return `(${digits.slice(0, 2)}) ${digits.slice(2, 7)}-${digits.slice(7, 11)}`;
    }
    if (digits.length <= 2) return `(${digits}`;
    if (digits.length <= 6) return `(${digits.slice(0, 2)}) ${digits.slice(2)}`;
    if (digits.length <= 10) {
      return `(${digits.slice(0, 2)}) ${digits.slice(2, 6)}-${digits.slice(6)}`;
    }
    return `(${digits.slice(0, 2)}) ${digits.slice(2, 7)}-${digits.slice(7, 11)}`;
  }

  function cleanPhoneDigits(phone) {
    return String(phone || '').replace(/\D/g, '');
  }

  /**
   * Normalizes extensions (ramais) whether stored as array [{ number, sector }]
   * or imported as string (e.g. "201 (Secretaria), 204 - Direção" or "201 / 202").
   */
  function normalizeRamais(raw) {
    if (!raw) return [];
    if (Array.isArray(raw)) {
      return raw
        .map((item) => {
          if (typeof item === 'object' && item !== null) {
            const num = String(item.number || item.ramal || '').trim();
            const sec = String(item.sector || item.label || '').trim();
            return num ? { number: num, sector: sec } : null;
          }
          return parseSingleRamalToken(String(item));
        })
        .filter(Boolean);
    }

    const str = String(raw).trim();
    if (!str || str === '—' || normalizeText(str) === 'nao informado') return [];

    return str
      .split(/[;,|/]+/)
      .map((part) => parseSingleRamalToken(part))
      .filter(Boolean);
  }

  function parseSingleRamalToken(token) {
    const clean = String(token || '').trim();
    if (!clean) return null;

    // Match "201 (Secretaria)"
    const parenMatch = clean.match(/^([^\(\)]+?)\s*\(([^)]+)\)$/);
    if (parenMatch) {
      return { number: parenMatch[1].trim(), sector: parenMatch[2].trim() };
    }

    // Match "201 - Secretaria" or "Secretaria: 201"
    const colonMatch = clean.match(/^([^:]+):\s*(.+)$/);
    if (colonMatch) {
      const leftDigits = /\d/.test(colonMatch[1]);
      return leftDigits
        ? { number: colonMatch[1].trim(), sector: colonMatch[2].trim() }
        : { number: colonMatch[2].trim(), sector: colonMatch[1].trim() };
    }

    const dashParts = clean.split(/\s+-\s+/);
    if (dashParts.length === 2) {
      return /\d/.test(dashParts[0])
        ? { number: dashParts[0].trim(), sector: dashParts[1].trim() }
        : { number: dashParts[1].trim(), sector: dashParts[0].trim() };
    }

    return { number: clean, sector: '' };
  }

  function formatRamaisText(ramais, separator = ' · ') {
    const list = normalizeRamais(ramais);
    if (list.length === 0) return '';
    return list
      .map((r) => (r.sector ? `${r.number} (${r.sector})` : r.number))
      .join(separator);
  }

  function buildWhatsAppUrl(phone) {
    let digits = cleanPhoneDigits(phone);
    if (!digits) return '#';
    if (digits.startsWith('0')) digits = digits.slice(1);
    if (!digits.startsWith('55') && digits.length <= 11) {
      digits = '55' + digits;
    }
    return `https://wa.me/${digits}`;
  }

  function getInitials(name) {
    const clean = String(name || '')
      .replace(/^(profa?\.?|dra?\.?|srta?\.?)\s+/i, '')
      .trim();
    const parts = clean.split(/\s+/).filter(Boolean);
    if (parts.length === 0) return 'UE';
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  }

  function getAvatarGradient(name) {
    const clean = String(name || 'Unidade');
    let hash = 0;
    for (let i = 0; i < clean.length; i++) {
      hash = clean.charCodeAt(i) + ((hash << 5) - hash);
    }
    const index = Math.abs(hash) % AVATAR_PALETTE.length;
    const [c1, c2] = AVATAR_PALETTE[index];
    return `linear-gradient(135deg, ${c1}, ${c2})`;
  }

  function getFirstLetter(name) {
    const norm = normalizeText(name);
    if (!norm) return '#';
    const first = norm[0].toUpperCase();
    return /^[A-Z]$/.test(first) ? first : '#';
  }

  function hexToRgba(hex, alpha) {
    const clean = String(hex || '#4f46e5').replace('#', '');
    if (clean.length !== 6) return `rgba(79, 70, 229, ${alpha})`;
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    return `rgba(${r}, ${g}, ${b}, ${alpha})`;
  }

  function isContactUncategorized(contact) {
    return !contact.unitCategory || String(contact.unitCategory).trim() === '';
  }

  function findUnitCategory(catId) {
    if (!catId || catId === UNCATEGORIZED_UNIT_ID) return null;
    return (
      state.unitCategories.find(
        (c) => c.id.toLowerCase() === String(catId).trim().toLowerCase()
      ) || null
    );
  }

  // Retorna o nome OFICIAL da categoria se o texto for uma das categorias padrão; senão ''.
  function matchStandardCategory(raw) {
    const norm = normalizeText(raw);
    if (!norm) return '';
    if (norm.includes('semecel') || norm.includes('departamento') || norm === 'sede' || norm.includes('secretaria municipal')) return 'SEMECEL Departamento';
    if (norm.includes('fundamental') || norm === 'emef') return 'Ensino Fundamental';
    if (norm.includes('infantil') || norm === 'cmei' || norm === 'emei' || norm.includes('creche')) return 'Educação Infantil';
    if (norm === 'rural' || norm === 'zona rural' || norm.includes('educacao do campo') || norm === 'campo' || norm === 'escolas rurais' || norm === 'escola rural') return 'Rural';
    if (norm === 'externo' || norm === 'externos' || norm.includes('orgaos externos')) return 'Externo';
    return '';
  }

  // SEMECEL Departamento, Ensino Fundamental, Rural, Educação Infantil e Externo são CATEGORIAS, nunca Polos.
  function isCategoryName(raw) {
    return matchStandardCategory(raw) !== '';
  }

  function resolveStandardUnitCategoryName(raw) {
    const clean = String(raw || '').trim();
    if (!clean) return '';
    const std = matchStandardCategory(clean);
    if (std) return std;
    const existing = findUnitCategory(clean);
    if (existing) return existing.id;
    return clean;
  }

  // Separa definitivamente Categorias de Polos (roda sempre ao carregar)
  
  function normalizePoloName(rawName) {
    if (!rawName) return '';
    const s = String(rawName).trim();
    const up = s.toUpperCase();
    if (up === 'POLO 01' || up.startsWith('POLO 01 ') || up.startsWith('POLO 1 ') || up === 'POLO 1' || up.includes('CIDADE ALTA')) return 'POLO 01 - CIDADE ALTA';
    if (up === 'POLO 02' || up.startsWith('POLO 02 ') || up.startsWith('POLO 2 ') || up === 'POLO 2' || up.includes('JARDIM ATL') || up.includes('ATLÂNTICO') || up.includes('ATLANTICO')) return 'POLO 02 - JARDIM ATLÂNTICO';
    if (up === 'POLO 03' || up.startsWith('POLO 03 ') || up.startsWith('POLO 3 ') || up === 'POLO 3' || up.includes('VILA OPER') || up.includes('OPERÁRIA') || up.includes('OPERARIA')) return 'POLO 03 - VILA OPERÁRIA';
    if (up === 'POLO 04' || up.startsWith('POLO 04 ') || up.startsWith('POLO 4 ') || up === 'POLO 4' || up.includes('PARQUE UNIVERSIT') || up.includes('UNIVERSIT')) return 'POLO 04 - PARQUE UNIVERSITÁRIO';
    if (up === 'POLO 05' || up.startsWith('POLO 05 ') || up.startsWith('POLO 5 ') || up === 'POLO 5' || up.includes('VILA SALMEM') || up.includes('SALMEM')) return 'POLO 05 - VILA SALMEM';
    if (up === 'POLO 06' || up.startsWith('POLO 06 ') || up.startsWith('POLO 6 ') || up === 'POLO 6' || up.includes('CONJUNTO S') || up.includes('SÃO JOSÉ') || up.includes('SAO JOSE')) return 'POLO 06 - CONJUNTO SÃO JOSÉ';
    if (up === 'POLO 07' || up.startsWith('POLO 07 ') || up.startsWith('POLO 7 ') || up === 'POLO 7' || up.includes('VILA RICA')) return 'POLO 07 - VILA RICA';
    if (up === 'POLO 08' || up.startsWith('POLO 08 ') || up.startsWith('POLO 8 ') || up === 'POLO 8' || up.includes('CAMPO')) return 'POLO 08 - CAMPO';
    return s;
  }

    function sanitizeCategoriesVsPolos(options = {}) {
    const syncCloud = Boolean(options && options.syncCloud);
    let changed = false;

    // 1. Normaliza polos nos contatos (ex: POLO 02 -> POLO 02 - JARDIM ATLÂNTICO)
    state.contacts.forEach((c) => {
      if (c && c.category) {
        const norm = normalizePoloName(c.category);
        if (norm !== c.category) {
          c.category = norm;
          changed = true;
        }
      }
    });

    // 2. Unifica e limpa os 8 Polos da rede, eliminando qualquer duplicata curta (ex: POLO 02, POLO 03...)
    const officialPoloIds = new Set(DEFAULT_POLOS.map((dp) => dp.id));
    const mergedGroups = DEFAULT_POLOS.map((dp) => ({ ...dp }));
    state.groups.forEach((g) => {
      if (g && g.id) {
        const norm = normalizePoloName(g.id);
        if (!officialPoloIds.has(norm) && !isCategoryName(g.id) && !isCategoryName(g.name)) {
          if (!mergedGroups.some((mg) => mg.id.toLowerCase() === g.id.toLowerCase())) {
            mergedGroups.push(g);
          }
        }
      }
    });
    if (state.groups.length !== mergedGroups.length || JSON.stringify(state.groups) !== JSON.stringify(mergedGroups)) {
      state.groups = mergedGroups;
      changed = true;
    }

    // 3. Categorias: garantir as 4 oficiais (Fundamental, Infantil, Rural, SEMECEL)
    const customCats = state.unitCategories.filter((c) => c && !isCategoryName(c.id) && !isCategoryName(c.name));
    const stdCats = DEFAULT_UNIT_CATEGORIES.map((d) => {
      const old = state.unitCategories.find((c) => c && matchStandardCategory(c.id) === d.id);
      return { ...d, color: old && old.color ? old.color : d.color };
    });
    const newCats = [...stdCats, ...customCats];
    if (JSON.stringify(newCats) !== JSON.stringify(state.unitCategories)) {
      state.unitCategories = newCats;
      changed = true;
    }

    // 4. Contatos: garantir que categoria no campo Polo vá para Categoria
    state.contacts.forEach((c) => {
      if (c.unitCategory) {
        const std = matchStandardCategory(c.unitCategory);
        if (std && std !== c.unitCategory) { c.unitCategory = std; changed = true; }
      }
      if (c.category && isCategoryName(c.category)) {
        if (!c.unitCategory) c.unitCategory = matchStandardCategory(c.category);
        c.category = '';
        changed = true;
      }
    });

    // 5. Telefones: garantir formato com DDD (66)
    state.contacts.forEach((c) => {
      if (c.phone && c.phone !== 'Não informado' && c.phone !== 'Ramal interno') {
        const cleaned = formatBrazilianPhone(c.phone, true);
        if (cleaned && cleaned !== c.phone) { c.phone = cleaned; changed = true; }
      }
      if (c.phoneSecondary && c.phoneSecondary !== 'Não informado') {
        const cleaned = formatBrazilianPhone(c.phoneSecondary, true);
        if (cleaned && cleaned !== c.phoneSecondary) { c.phoneSecondary = cleaned; changed = true; }
      }
    });

    if (isCategoryName(state.selectedCategory)) state.selectedCategory = 'ALL';
    if (changed) {
      saveUnitCategories();
      saveGroups();
      saveContacts({ syncCloud });
    }
  }

  function getUnitCategoryMeta(catId) {
    if (!catId || catId === UNCATEGORIZED_UNIT_ID || String(catId).trim() === '') {
      return {
        id: UNCATEGORIZED_UNIT_ID,
        name: 'Sem Categoria',
        description: 'Aguardando definição de Categoria',
        color: '#64748b',
      };
    }
    const found = findUnitCategory(catId);
    if (found) return found;
    return { id: catId, name: catId, description: '', color: '#2563eb' };
  }

  function isContactUngrouped(contact) {
    return !contact.category || String(contact.category).trim() === '';
  }

    function findGroup(groupId) {
    if (!groupId || groupId === UNGROUPED_ID) return null;
    const norm = normalizePoloName(groupId).toLowerCase();
    return (
      state.groups.find(
        (g) => g.id.toLowerCase() === norm || g.name.toLowerCase() === norm || g.id.toLowerCase() === String(groupId).trim().toLowerCase()
      ) || null
    );
  }

  function getGroupMeta(groupId) {
    if (!groupId || groupId === UNGROUPED_ID || String(groupId).trim() === '') {
      return {
        id: UNGROUPED_ID,
        name: state.unassignedGroupLabel || 'Sem Polo Definido',
        description: state.unassignedGroupDesc || 'Unidades sem localidade / polo vinculado',
        color: state.unassignedGroupColor || '#64748b',
      };
    }
    const found = findGroup(groupId);
    if (found) return found;
    return { id: groupId, name: groupId, description: '', color: '#6366f1' };
  }

  function pickHarmoniousGroupColor(index) {
    return GROUP_COLORS[Math.abs(index) % GROUP_COLORS.length];
  }

  function showToast(message, type = 'info') {
    const toast = document.createElement('div');
    toast.className = `toast toast-${type}`;
    toast.innerHTML = `
      <span>${escapeHTML(message)}</span>
      <button type="button" aria-label="Fechar" style="color:var(--text-muted);font-weight:700;">✕</button>
    `;
    toast.querySelector('button').addEventListener('click', () => toast.remove());
    dom.toastContainer.appendChild(toast);

    setTimeout(() => {
      if (toast.parentElement) {
        toast.style.opacity = '0';
        toast.style.transform = 'translateY(8px)';
        toast.style.transition = 'all 180ms ease';
        setTimeout(() => toast.remove(), 180);
      }
    }, 3500);
  }

  /* ==========================================================================
     Storage, Clean Sample Purge & Admin Auth Persistence
     ========================================================================== */
  
  // 0. Detecção Automática do Modo Consulta (Somente Leitura)
  function checkReadOnlyFromURL() {
    try {
      if (window.__EDUAGENDA_FORCE_READONLY__) return true;
      const p = new URLSearchParams(window.location.search);
      return p.get('modo') === 'consulta' || 
             p.get('view') === 'reader' || 
             p.get('readonly') === '1' || 
             p.get('consulta') === 'true';
    } catch (_) {
      return false;
    }
  }

  
  /* ==========================================================================
     Sincronização em Nuvem em Tempo Real (Firebase Realtime Database)
     ========================================================================== */
  const FIREBASE_DB_URL = 'https://formagenda-e484c-default-rtdb.firebaseio.com';
  let lastCloudSignature = '';
  let lastRawCloudSignature = '';
  let cloudPushTimer = null;
  let isApplyingCloudUpdate = false;

  function pushContactsToCloud() {
    if (state.isReadOnly || isApplyingCloudUpdate) return;
    if (cloudPushTimer) clearTimeout(cloudPushTimer);
    cloudPushTimer = setTimeout(async () => {
      try {
        const payloadStr = JSON.stringify(state.contacts);
        lastCloudSignature = payloadStr;
        lastRawCloudSignature = payloadStr;
        await fetch(`${FIREBASE_DB_URL}/contatos.json`, {
          method: 'PUT',
          headers: { 'Content-Type': 'application/json' },
          body: payloadStr
        });
      } catch (err) {
        console.warn('Falha ao sincronizar contatos com a nuvem:', err);
      }
    }, 350);
  }

  function applyIncomingCloudContacts(data) {
    if (!Array.isArray(data) || data.length === 0) return;
    const rawSig = JSON.stringify(data);
    if (rawSig === lastRawCloudSignature || rawSig === lastCloudSignature) {
      return;
    }

    const prevSig = JSON.stringify(state.contacts);
    if (rawSig === prevSig) {
      lastRawCloudSignature = rawSig;
      lastCloudSignature = rawSig;
      return;
    }

    isApplyingCloudUpdate = true;
    try {
      state.contacts = data;
      sanitizeCategoriesVsPolos({ syncCloud: false });
      syncUnitCategoriesFromContacts();
      syncGroupsFromContacts({ syncCloud: false });

      const nextSig = JSON.stringify(state.contacts);
      lastRawCloudSignature = rawSig;
      lastCloudSignature = nextSig;
      saveContacts({ syncCloud: false });

      if (nextSig !== prevSig) {
        renderAll();
      }
    } finally {
      isApplyingCloudUpdate = false;
    }
  }

  async function pullFromCloud() {
    try {
      const resp = await fetch(`${FIREBASE_DB_URL}/contatos.json`);
      if (!resp.ok) return;
      const data = await resp.json();
      applyIncomingCloudContacts(data);
    } catch (err) {
      console.warn('Modo offline / usando cache local:', err);
    }
  }

  // Escuta contínua de alterações em tempo real via Server-Sent Events (SSE)
  function initCloudListener() {
    try {
      const evtSource = new EventSource(`${FIREBASE_DB_URL}/contatos.json`);
      evtSource.addEventListener('put', (e) => {
        try {
          const payload = JSON.parse(e.data);
          if (payload && payload.path === '/' && Array.isArray(payload.data)) {
            applyIncomingCloudContacts(payload.data);
          }
        } catch (_) {}
      });
    } catch (err) {
      console.warn('Nao foi possivel iniciar EventSource do Firebase:', err);
    }
  }

  function loadFromStorage() {
    if (checkReadOnlyFromURL()) {
      state.isReadOnly = true;
      state.isAuthenticated = true;
    }
    try {
      // 1. Preferences
      const rawPrefs =
        safeLocal.getItem(STORAGE_KEYS.PREFERENCES) ||
        safeLocal.getItem(STORAGE_KEYS.PREV_PREFS_V2);
      if (rawPrefs) {
        const prefs = JSON.parse(rawPrefs);
        if (prefs.theme === 'dark' || prefs.theme === 'light') state.theme = prefs.theme;
        if (prefs.viewMode === 'grid' || prefs.viewMode === 'list') state.viewMode = prefs.viewMode;
        if (prefs.sortBy) state.sortBy = prefs.sortBy;
        if (typeof prefs.groupsBoardCollapsed === 'boolean') {
          state.groupsBoardCollapsed = prefs.groupsBoardCollapsed;
        }
        if (prefs.unassignedGroupLabel) state.unassignedGroupLabel = prefs.unassignedGroupLabel;
        if (prefs.unassignedGroupDesc) state.unassignedGroupDesc = prefs.unassignedGroupDesc;
        if (prefs.unassignedGroupColor) state.unassignedGroupColor = prefs.unassignedGroupColor;
      } else if (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) {
        state.theme = 'dark';
      }

      // 2. Admin Credentials
      const rawAdmin = safeLocal.getItem(STORAGE_KEYS.ADMIN_AUTH);
      if (rawAdmin) {
        const parsedAdmin = JSON.parse(rawAdmin);
        if (parsedAdmin && parsedAdmin.username && parsedAdmin.passwordHash) {
          state.admin = parsedAdmin;
        }
      } else {
        state.admin = getDefaultAdminRecord();
        saveAdminRecord();
      }

      // 3. Session Check
      const activeSession =
        safeLocal.getItem(STORAGE_KEYS.SESSION_LOCAL) ||
        safeSession.getItem(STORAGE_KEYS.SESSION_LOCAL);
      state.isAuthenticated = state.isReadOnly || activeSession === state.admin.username;

      // 4. Clean Data Load (Purging all old sample/demo data!)
      const alreadyMigrated = safeLocal.getItem(STORAGE_KEYS.MIGRATED_CLEAN);
      const savedContactsV3 = safeLocal.getItem(STORAGE_KEYS.CONTACTS);
      const savedGroupsV3 = safeLocal.getItem(STORAGE_KEYS.GROUPS);

      if (alreadyMigrated && savedContactsV3 !== null) {
        state.contacts = JSON.parse(savedContactsV3) || [];
        state.groups = savedGroupsV3 ? JSON.parse(savedGroupsV3) || [] : [];
      } else {
        // Migrate ONLY real user-created contacts/groups (discarding isSample === true)
        let realContacts = [];
        let realGroups = [];

        const prevC2 = safeLocal.getItem(STORAGE_KEYS.PREV_CONTACTS_V2);
        const prevC1 = safeLocal.getItem(STORAGE_KEYS.PREV_CONTACTS_V1);
        const prevG2 = safeLocal.getItem(STORAGE_KEYS.PREV_GROUPS_V2);

        if (prevC2) {
          const parsed = JSON.parse(prevC2);
          if (Array.isArray(parsed)) {
            realContacts = parsed.filter(
              (c) => c && !c.isSample && !String(c.id || '').startsWith('edu-demo-') && !String(c.id || '').startsWith('demo-')
            );
          }
        } else if (prevC1) {
          const parsed = JSON.parse(prevC1);
          if (Array.isArray(parsed)) {
            realContacts = parsed.filter(
              (c) => c && !c.isSample && !String(c.id || '').startsWith('demo-')
            );
          }
        }

        if (prevG2) {
          const parsedG = JSON.parse(prevG2);
          if (Array.isArray(parsedG)) {
            realGroups = parsedG.filter((g) => g && !g.isSample);
          }
        }

        state.contacts = realContacts;
        state.groups = realGroups;
        safeLocal.setItem(STORAGE_KEYS.MIGRATED_CLEAN, 'true');
        saveGroups();
        saveContacts({ syncCloud: false });
      }

      // 5. Load Unit Categories (Fundamental, Infantil, Rural, SEMECEL, Externo + custom)
      const rawUnitCats = safeLocal.getItem(STORAGE_KEYS.UNIT_CATEGORIES);
      if (rawUnitCats) {
        const parsedCats = JSON.parse(rawUnitCats);
        if (Array.isArray(parsedCats) && parsedCats.length > 0) {
          state.unitCategories = parsedCats;
        }
      } else {
        state.unitCategories = DEFAULT_UNIT_CATEGORIES.map((c) => ({ ...c }));
        saveUnitCategories();
      }

      // SEMECEL Departamento, Ensino Fundamental, Rural e Educação Infantil são CATEGORIAS (não Polos)
      sanitizeCategoriesVsPolos({ syncCloud: false });

      // Restauração Garantida de Fábrica (125 Unidades Oficiais da Planilha)
      if (!Array.isArray(state.contacts) || state.contacts.length === 0) {
        state.contacts = JSON.parse(JSON.stringify(DEFAULT_CONTACTS));
        saveContacts({ syncCloud: false });
      }

      // Restauração Garantida dos 8 Polos Oficiais de Rondonópolis (preservando polos extras criados)
      if (!Array.isArray(state.groups) || state.groups.length === 0) {
        state.groups = JSON.parse(JSON.stringify(DEFAULT_POLOS));
        saveGroups();
      }

      // Reconciliação Automática dos 8 Polos para contatos sem Polo válido
      const defaultPoloMap = {};
      DEFAULT_CONTACTS.forEach((dc) => { defaultPoloMap[dc.name] = dc.category; });
      let poloReconciled = false;
      state.contacts.forEach((c) => {
        if (!c.category || c.category.trim() === '' || !findGroup(c.category)) {
          if (defaultPoloMap[c.name]) {
            c.category = defaultPoloMap[c.name];
            poloReconciled = true;
          }
        }
      });
      if (poloReconciled) {
        saveContacts({ syncCloud: false });
      }

      syncUnitCategoriesFromContacts();
      syncGroupsFromContacts({ syncCloud: false });
    } catch (err) {
      console.error('Erro ao inicializar dados locais:', err);
      state.contacts = [];
      state.groups = [];
      state.unitCategories = DEFAULT_UNIT_CATEGORIES.map((c) => ({ ...c }));
    }
  }

    function syncGroupsFromContacts(options = {}) {
    const syncCloud = options.syncCloud !== false;
    let changed = false;
    const officialIds = new Set(DEFAULT_POLOS.map((dp) => dp.id.toLowerCase()));
    state.contacts.forEach((c, idx) => {
      if (c.category && String(c.category).trim() !== '' && !findGroup(c.category) && !isCategoryName(c.category)) {
        const norm = normalizePoloName(c.category);
        if (officialIds.has(norm.toLowerCase())) {
          c.category = norm;
          changed = true;
          return;
        }
        state.groups.push({
          id: c.category.trim(),
          name: c.category.trim(),
          description: '',
          color: pickHarmoniousGroupColor(state.groups.length + idx),
        });
        changed = true;
      }
    });
    if (changed) {
      saveGroups();
      saveContacts({ syncCloud });
    }
  }

  function saveContacts(options = {}) {
    const syncCloud = options.syncCloud !== false;
    safeLocal.setItem(STORAGE_KEYS.CONTACTS, JSON.stringify(state.contacts));
    if (syncCloud && !state.isReadOnly && !isApplyingCloudUpdate) {
      pushContactsToCloud();
    }
  }

  function syncUnitCategoriesFromContacts() {
    let changed = false;
    state.contacts.forEach((c, idx) => {
      if (c.unitCategory && String(c.unitCategory).trim() !== '' && !findUnitCategory(c.unitCategory)) {
        state.unitCategories.push({
          id: c.unitCategory.trim(),
          name: c.unitCategory.trim(),
          description: '',
          color: pickHarmoniousGroupColor(state.unitCategories.length + idx),
        });
        changed = true;
      }
    });
    if (changed) saveUnitCategories();
  }

  function saveUnitCategories() {
    safeLocal.setItem(STORAGE_KEYS.UNIT_CATEGORIES, JSON.stringify(state.unitCategories));
  }

  function saveGroups() {
    safeLocal.setItem(STORAGE_KEYS.GROUPS, JSON.stringify(state.groups));
  }

  function savePreferences() {
    safeLocal.setItem(
      STORAGE_KEYS.PREFERENCES,
      JSON.stringify({
        theme: state.theme,
        viewMode: state.viewMode,
        sortBy: state.sortBy,
        groupsBoardCollapsed: state.groupsBoardCollapsed,
        unassignedGroupLabel: state.unassignedGroupLabel,
        unassignedGroupDesc: state.unassignedGroupDesc,
        unassignedGroupColor: state.unassignedGroupColor,
      })
    );
  }

  function saveAdminRecord() {
    safeLocal.setItem(STORAGE_KEYS.ADMIN_AUTH, JSON.stringify(state.admin));
  }

  /* ==========================================================================
     Authentication & Admin Credentials Flow
     ========================================================================== */
  function updateAuthVisibility() {
    if (dom.loginDefaultHint) dom.loginDefaultHint.classList.add('hidden');

    
    if (state.isReadOnly) {
      document.body.classList.add('readonly-mode');
      dom.loginScreen.classList.add('hidden');
      dom.appShell.classList.remove('hidden');
      const rBanner = document.getElementById('readonlyBanner');
      if (rBanner) rBanner.classList.remove('hidden');
      if (dom.adminDisplayLabel) dom.adminDisplayLabel.textContent = 'Modo Consulta';
      renderAll();
      return;
    }

    if (state.isAuthenticated) {
      dom.loginScreen.classList.add('hidden');
      dom.appShell.classList.remove('hidden');
      dom.adminDisplayLabel.textContent = state.admin.displayName || state.admin.username;
      const dot = document.querySelector('.admin-avatar-dot');
      if (dot) {
        dot.textContent = (state.admin.displayName || state.admin.username || 'A')[0].toUpperCase();
      }
      renderAll();
    } else {
      dom.appShell.classList.add('hidden');
      dom.loginScreen.classList.remove('hidden');
      dom.loginErrorBox.classList.add('hidden');
      dom.loginPassword.value = '';
      setTimeout(() => dom.loginUsername.focus(), 60);
    }
  }

  function handleLoginSubmit(e) {
    e.preventDefault();
    const typedUser = dom.loginUsername.value.trim();
    const typedPass = dom.loginPassword.value;

    if (
      typedUser.toLowerCase() === state.admin.username.toLowerCase() &&
      hashCredential(typedPass) === state.admin.passwordHash
    ) {
      state.isAuthenticated = true;
      dom.loginErrorBox.classList.add('hidden');

      if (dom.loginRemember.checked) {
        safeLocal.setItem(STORAGE_KEYS.SESSION_LOCAL, state.admin.username);
      } else {
        safeSession.setItem(STORAGE_KEYS.SESSION_LOCAL, state.admin.username);
      }

      updateAuthVisibility();
      showToast(`Bem-vindo(a), ${state.admin.displayName || state.admin.username}!`, 'success');
    } else {
      dom.loginErrorBox.classList.remove('hidden');
      dom.loginPassword.select();
    }
  }

  function handleLogout() {
    state.isAuthenticated = false;
    state.selectedContactIds.clear();
    safeLocal.removeItem(STORAGE_KEYS.SESSION_LOCAL);
    safeSession.removeItem(STORAGE_KEYS.SESSION_LOCAL);
    dom.adminDropdownMenu.classList.add('hidden');
    updateAuthVisibility();
    showToast('Sessão encerrada com segurança.', 'info');
  }

  function openAdminSettingsModal() {
    dom.adminDropdownMenu.classList.add('hidden');
    dom.errAdminSettings.classList.add('hidden');
    dom.adminNewDisplayName.value = state.admin.displayName || 'Administrador';
    dom.adminNewUsername.value = state.admin.username || 'admin';
    dom.adminNewPassword.value = '';
    dom.adminConfirmPassword.value = '';
    dom.adminModalBackdrop.classList.remove('hidden');
    dom.adminModalBackdrop.setAttribute('aria-hidden', 'false');
    setTimeout(() => dom.adminNewUsername.focus(), 50);
  }

  function closeAdminSettingsModal() {
    dom.adminModalBackdrop.classList.add('hidden');
    dom.adminModalBackdrop.setAttribute('aria-hidden', 'true');
  }

  function handleAdminSettingsSubmit(e) {
    e.preventDefault();
    const displayName = dom.adminNewDisplayName.value.trim() || 'Administrador';
    const username = dom.adminNewUsername.value.trim();
    const pass = dom.adminNewPassword.value;
    const confirmPass = dom.adminConfirmPassword.value;

    if (username.length < 3) {
      dom.errAdminSettings.textContent = 'O usuário deve ter pelo menos 3 caracteres.';
      dom.errAdminSettings.classList.remove('hidden');
      return;
    }
    if (pass.length < 4) {
      dom.errAdminSettings.textContent = 'A nova senha deve ter pelo menos 4 caracteres.';
      dom.errAdminSettings.classList.remove('hidden');
      return;
    }
    if (pass !== confirmPass) {
      dom.errAdminSettings.textContent = 'A confirmação de senha não confere.';
      dom.errAdminSettings.classList.remove('hidden');
      return;
    }

    state.admin = {
      username,
      passwordHash: hashCredential(pass),
      displayName,
      isDefault: false,
    };
    saveAdminRecord();

    if (safeLocal.getItem(STORAGE_KEYS.SESSION_LOCAL)) {
      safeLocal.setItem(STORAGE_KEYS.SESSION_LOCAL, username);
    } else {
      safeSession.setItem(STORAGE_KEYS.SESSION_LOCAL, username);
    }

    closeAdminSettingsModal();
    updateAuthVisibility();
    showToast('Credenciais de Administrador atualizadas!', 'success');
  }

  /* ==========================================================================
     Theme & View Mode
     ========================================================================== */
  function applyTheme() {
    document.documentElement.setAttribute('data-theme', state.theme);
    document.querySelectorAll('.theme-sun').forEach((el) => {
      el.classList.toggle('hidden', state.theme !== 'dark');
    });
    document.querySelectorAll('.theme-moon').forEach((el) => {
      el.classList.toggle('hidden', state.theme === 'dark');
    });
  }

  function toggleTheme() {
    state.theme = state.theme === 'light' ? 'dark' : 'light';
    applyTheme();
    savePreferences();
    showToast(`Modo ${state.theme === 'dark' ? 'Escuro' : 'Claro'} ativado.`, 'info');
  }

  function setViewMode(mode) {
    state.viewMode = mode;
    dom.btnViewGrid.classList.toggle('active', mode === 'grid');
    dom.btnViewList.classList.toggle('active', mode === 'list');
    savePreferences();
    renderContacts();
  }

  /* ==========================================================================
     2. Clickable Top KPI Dashboards
     ========================================================================== */
  function renderSummaryMetrics() {
    const total = state.contacts.length;
    const favCount = state.contacts.filter((c) => c.favorite).length;

    // 1. Total Units & Filtered Overview
    const hasFilters = hasActiveFilters();
    const visibleCount = getFilteredAndSortedContacts().length;

    dom.metricTotal.textContent = hasFilters ? `${visibleCount} de ${total}` : total;
    
    if (hasFilters) {
      const activeDesc = [];
      if (state.selectedCategory !== 'ALL') {
        activeDesc.push(getGroupMeta(state.selectedCategory).name);
      }
      if (state.selectedUnitCategory !== 'ALL') {
        activeDesc.push(getUnitCategoryMeta(state.selectedUnitCategory).name);
      }
      if (state.onlyFavorites) activeDesc.push('Prioritárias');
      if (state.searchQuery) activeDesc.push(`"${state.searchQuery}"`);
      
      dom.metricTotalSub.textContent = `Filtrado: ${activeDesc.join(' + ') || 'Filtro ativo'}`;
      dom.statCardTotal.classList.remove('active');
      dom.ctaTotal.innerHTML = `<span>✕ Limpar e ver todas (${total})</span><span class="stat-cta-arrow">✕</span>`;
      dom.statCardTotal.title = `Clique para limpar todos os filtros e ver todas as ${total} unidades.`;
    } else {
      dom.metricTotalSub.textContent = `${state.unitCategories.length} categorias · ${state.groups.length} polos da rede`;
      dom.statCardTotal.classList.add('active');
      dom.ctaTotal.innerHTML = `<span>✓ Exibindo todas (${total})</span><span class="stat-cta-arrow">●</span>`;
      dom.statCardTotal.title = 'Exibindo todas as escolas cadastradas.';
    }

    // 2. Categories / Priority Dynamic Card
    if (state.selectedUnitCategory !== 'ALL') {
      const catMeta = getUnitCategoryMeta(state.selectedUnitCategory);
      const catCount = state.contacts.filter((c) =>
        state.selectedUnitCategory === UNCATEGORIZED_UNIT_ID
          ? isContactUncategorized(c)
          : !isContactUncategorized(c) && c.unitCategory.toLowerCase() === catMeta.id.toLowerCase()
      ).length;
      
      dom.metricFavorites.textContent = catCount;
      dom.metricFavoritesSub.textContent = `${catCount} ${catCount === 1 ? 'unidade' : 'unidades'} em ${catMeta.name}`;
      const labelEl = dom.statCardFavorites.querySelector('.stat-label');
      if (labelEl) labelEl.textContent = '🏷️ Categoria Ativa';
      dom.statCardFavorites.classList.add('active');
      dom.ctaFavorites.innerHTML = '<span>✕ Limpar Categoria</span><span class="stat-cta-arrow">✕</span>';
      dom.statCardFavorites.title = `Categoria ativa: ${catMeta.name}. Clique para limpar.`;
    } else {
      dom.metricFavorites.textContent = favCount;
      dom.metricFavoritesSub.textContent =
        favCount === 1 ? '1 unidade prioritária' : `${favCount} fixadas no topo`;
      const labelEl = dom.statCardFavorites.querySelector('.stat-label');
      if (labelEl) labelEl.textContent = 'Prioritárias / Favoritas';
      dom.statCardFavorites.classList.toggle('active', state.onlyFavorites);
      dom.ctaFavorites.innerHTML = state.onlyFavorites
        ? '<span>✓ Filtro ativo (sair)</span><span class="stat-cta-arrow">✕</span>'
        : '<span>Filtrar prioritárias</span><span class="stat-cta-arrow">→</span>';
      dom.statCardFavorites.title = 'Clique para filtrar unidades prioritárias.';
    }

    // 3. Intuitive Dynamic Polo Card
    const isPoloFiltered = state.selectedCategory !== 'ALL';
    const isUngrouped = state.selectedCategory === UNGROUPED_ID;
    
    if (isPoloFiltered) {
      const meta = getGroupMeta(state.selectedCategory);
      const activeCount = state.contacts.filter((c) =>
        isUngrouped
          ? isContactUngrouped(c)
          : !isContactUngrouped(c) && c.category.toLowerCase() === meta.id.toLowerCase()
      ).length;

      dom.metricTopGroupLabel.textContent = '📍 Polo Ativo (Filtrado)';
      dom.metricTopGroup.textContent = meta.name;
      dom.metricTopGroupCount.textContent = `${activeCount} ${activeCount === 1 ? 'unidade' : 'unidades'} neste Polo · Clique p/ ver todos`;
      dom.statCardTopGroup.classList.add('active');
      dom.ctaTopGroup.innerHTML = '<span>✕ Limpar filtro de Polo</span><span class="stat-cta-arrow">✕</span>';
      dom.statCardTopGroup.title = `Polo ativo: ${meta.name}. Clique para limpar e ver todas as escolas.`;
    } else {
      dom.metricTopGroupLabel.textContent = '📍 Polos (Localidades)';
      dom.metricTopGroup.textContent = `${state.groups.length} Polos da Rede`;
      
      const assignedCount = state.contacts.filter((c) => !isContactUngrouped(c)).length;
      const unassignedCount = total - assignedCount;
      dom.metricTopGroupCount.textContent = `${assignedCount} em polos · ${unassignedCount} sem polo definido`;
      dom.statCardTopGroup.classList.remove('active');
      dom.ctaTopGroup.innerHTML = '<span>Escolher Polo ↓</span><span class="stat-cta-arrow">↓</span>';
      dom.statCardTopGroup.title = 'Clique para ver e escolher um dos 8 Polos de localidade abaixo.';
    }
    // (Aniversariantes removido a pedido do usuário)
  }

  /* ==========================================================================
     Polos / Grupos Board & Bulk Move Bar Sync
     ========================================================================== */
  function renderUnitCategoriesBar() {
    dom.unitCatsTotalBadge.textContent = state.unitCategories.length;

    const counts = {};
    let uncatCount = 0;
    state.contacts.forEach((c) => {
      if (isContactUncategorized(c)) {
        uncatCount++;
      } else {
        const matched = findUnitCategory(c.unitCategory);
        const key = matched ? matched.id : c.unitCategory;
        counts[key] = (counts[key] || 0) + 1;
      }
    });

    // Quick Categoria Filter Select in Controls Bar
    let quickHtml = `<option value="ALL">🏷️ Categoria: Todas (${state.contacts.length})</option>`;
    state.unitCategories.forEach((cat) => {
      const cnt = counts[cat.id] || 0;
      const isSel = state.selectedUnitCategory.toLowerCase() === cat.id.toLowerCase();
      quickHtml += `<option value="${escapeHTML(cat.id)}" ${isSel ? 'selected' : ''}>${escapeHTML(cat.name)} (${cnt})</option>`;
    });
    if (uncatCount > 0 || state.selectedUnitCategory === UNCATEGORIZED_UNIT_ID) {
      quickHtml += `<option value="${UNCATEGORIZED_UNIT_ID}" ${state.selectedUnitCategory === UNCATEGORIZED_UNIT_ID ? 'selected' : ''}>Sem Categoria (${uncatCount})</option>`;
    }
    dom.quickUnitTypeFilterSelect.innerHTML = quickHtml;

    // Bulk Target Categoria Select
    let bulkCatHtml = `<option value="">🏷️ Definir Categoria...</option>`;
    state.unitCategories.forEach((cat) => {
      bulkCatHtml += `<option value="${escapeHTML(cat.id)}">🏷️ ${escapeHTML(cat.name)}</option>`;
    });
    bulkCatHtml += `<option value="${UNCATEGORIZED_UNIT_ID}">— Remover Categoria —</option>`;
    dom.bulkTargetUnitCatSelect.innerHTML = bulkCatHtml;

    // Clickable Category Chips Bar
    const isAllActive = state.selectedUnitCategory === 'ALL';
    let chipsHtml = `
      <button
        type="button"
        class="unit-cat-chip ${isAllActive ? 'active' : ''}"
        style="--cat-color: var(--primary); --cat-soft: var(--primary-soft);"
        data-unitcat-select="ALL"
      >
        <span>Todas</span>
        <span class="unit-cat-count">${state.contacts.length}</span>
      </button>
    `;

    chipsHtml += state.unitCategories
      .map((cat) => {
        const cnt = counts[cat.id] || 0;
        const isActive = state.selectedUnitCategory.toLowerCase() === cat.id.toLowerCase();
        const soft = hexToRgba(cat.color, 0.22);
        return `
          <button
            type="button"
            class="unit-cat-chip ${isActive ? 'active' : ''}"
            style="--cat-color: ${escapeHTML(cat.color)}; --cat-soft: ${soft};"
            data-unitcat-select="${escapeHTML(cat.id)}"
            title="${escapeHTML(cat.description || 'Filtrar categoria ' + cat.name)}"
          >
            <span class="unit-cat-dot"></span>
            <span>${escapeHTML(cat.name)}</span>
            <span class="unit-cat-count">${cnt}</span>
            <span class="unit-cat-edit-btn" data-unitcat-edit="${escapeHTML(cat.id)}" title="Editar categoria ${escapeHTML(cat.name)}">✎</span>
          </button>
        `;
      })
      .join('');

    if (uncatCount > 0 || state.selectedUnitCategory === UNCATEGORIZED_UNIT_ID) {
      const isUncatActive = state.selectedUnitCategory === UNCATEGORIZED_UNIT_ID;
      chipsHtml += `
        <button
          type="button"
          class="unit-cat-chip ${isUncatActive ? 'active' : ''}"
          style="--cat-color: #64748b; --cat-soft: rgba(100,116,139,0.22);"
          data-unitcat-select="${UNCATEGORIZED_UNIT_ID}"
        >
          <span class="unit-cat-dot"></span>
          <span>Sem Categoria</span>
          <span class="unit-cat-count">${uncatCount}</span>
        </button>
      `;
    }

    dom.unitCategoriesBar.innerHTML = chipsHtml;
  }

  function renderGroupsBoard() {
    dom.groupsTotalBadge.textContent = state.groups.length;
    dom.groupsBoardGrid.classList.toggle('hidden', state.groupsBoardCollapsed);
    dom.toggleGroupsText.textContent = state.groupsBoardCollapsed
      ? 'Mostrar localidades (polos)'
      : 'Recolher localidades';

    const counts = {};
    let ungroupedCount = 0;

    state.contacts.forEach((c) => {
      if (isContactUngrouped(c)) {
        ungroupedCount++;
      } else {
        const grp = findGroup(c.category);
        const key = grp ? grp.id : c.category;
        counts[key] = (counts[key] || 0) + 1;
      }
    });

    // Quick Polo Filter Dropdown in Controls Bar
    let selectHtml = `<option value="ALL">📍 Polo: Todos (${state.contacts.length})</option>`;
    state.groups.forEach((g) => {
      const cnt = counts[g.id] || 0;
      const isSelected = state.selectedCategory.toLowerCase() === g.id.toLowerCase();
      selectHtml += `<option value="${escapeHTML(g.id)}" ${isSelected ? 'selected' : ''}>${escapeHTML(g.name)} (${cnt})</option>`;
    });
    if (ungroupedCount > 0 || state.selectedCategory === UNGROUPED_ID) {
      selectHtml += `<option value="${UNGROUPED_ID}" ${state.selectedCategory === UNGROUPED_ID ? 'selected' : ''}>Sem Polo (${ungroupedCount})</option>`;
    }
    dom.quickGroupFilterSelect.innerHTML = selectHtml;

    // Bulk Move Target Polo Dropdown
    let bulkSelectHtml = `<option value="">Escolher Polo de destino...</option>`;
    state.groups.forEach((g) => {
      bulkSelectHtml += `<option value="${escapeHTML(g.id)}">📍 ${escapeHTML(g.name)}</option>`;
    });
    bulkSelectHtml += `<option value="${UNGROUPED_ID}">— Remover de Polo (Deixar Sem Polo) —</option>`;
    dom.bulkTargetGroupSelect.innerHTML = bulkSelectHtml;

    // Render Polo Cards
    const groupCardsHTML = state.groups
      .map((group) => {
        const cnt = counts[group.id] || 0;
        const isActive = state.selectedCategory.toLowerCase() === group.id.toLowerCase();
        const softBg = hexToRgba(group.color, 0.16);

        return `
          <div
            class="group-card ${isActive ? 'active' : ''}"
            style="--group-color: ${escapeHTML(group.color)}; --group-soft: ${softBg};"
            data-group-select="${escapeHTML(group.id)}"
            role="button"
            tabindex="0"
            aria-pressed="${isActive}"
            title="Clique para filtrar as unidades do polo ${escapeHTML(group.name)}"
          >
            <div class="group-card-top">
              <div style="min-width:0;">
                <h3 class="group-card-title">${escapeHTML(group.name)}</h3>
                <p class="group-card-desc">${escapeHTML(group.description || 'Clique para abrir este Polo')}</p>
              </div>
            </div>

            <div class="group-card-bottom">
              <span class="group-count-badge">
                ${cnt === 0 ? 'Vazio · 0 unidades' : cnt === 1 ? '1 unidade' : `${cnt} unidades`}
              </span>

              <div class="group-quick-btns">
                <button
                  type="button"
                  class="btn-group-mini"
                  data-group-action="add-contact"
                  data-group-id="${escapeHTML(group.id)}"
                  title="Cadastrar nova escola neste Polo"
                >+</button>
                <button
                  type="button"
                  class="btn-group-mini"
                  data-group-action="edit-group"
                  data-group-id="${escapeHTML(group.id)}"
                  title="Editar este Polo"
                >✎</button>
              </div>
            </div>
          </div>
        `;
      })
      .join('');

    const ungroupedCardHTML =
      ungroupedCount > 0 || state.selectedCategory === UNGROUPED_ID
        ? `
          <div
            class="group-card ${state.selectedCategory === UNGROUPED_ID ? 'active' : ''}"
            style="--group-color: ${escapeHTML(state.unassignedGroupColor || '#64748b')}; --group-soft: rgba(100, 116, 139, 0.18);"
            data-group-select="${UNGROUPED_ID}"
            role="button"
            tabindex="0"
            title="Clique para filtrar ou editar o nome deste agrupamento"
          >
            <div class="group-card-top">
              <div style="min-width:0;">
                <h3 class="group-card-title">${escapeHTML(state.unassignedGroupLabel || 'Sem Polo Definido')}</h3>
                <p class="group-card-desc">${escapeHTML(state.unassignedGroupDesc || 'Clique p/ ver e mover cada escola pro seu Polo')}</p>
              </div>
            </div>
            <div class="group-card-bottom">
              <span class="group-count-badge">${ungroupedCount} ${ungroupedCount === 1 ? 'unidade' : 'unidades'}</span>
              <div class="group-quick-btns">
                <button
                  type="button"
                  class="btn-group-mini"
                  data-group-action="edit-ungrouped"
                  title="Alterar o nome deste agrupamento"
                >✎</button>
              </div>
            </div>
          </div>
        `
        : '';

    const createGroupCardHTML = `
      <button
        type="button"
        class="group-card group-card-create"
        id="btnCardCreateGroup"
        title="Criar um novo Polo ou Grupo Escolar"
      >
        <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2">
          <path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"></path>
          <line x1="12" y1="11" x2="12" y2="17"></line>
          <line x1="9" y1="14" x2="15" y2="14"></line>
        </svg>
        <strong>+ Novo Polo (Localidade)</strong>
        <small>Crie a localidade para alocar unidades</small>
      </button>
    `;

    dom.groupsBoardGrid.innerHTML = groupCardsHTML + ungroupedCardHTML + createGroupCardHTML;

    const btnCreateCard = document.getElementById('btnCardCreateGroup');
    if (btnCreateCard) {
      btnCreateCard.addEventListener('click', () => openGroupModal(null, false));
    }
  }

  function renderActiveGroupBanner() {
    if (state.selectedCategory === 'ALL') {
      dom.activeGroupBanner.classList.add('hidden');
      return;
    }

    dom.activeGroupBanner.classList.remove('hidden');
    const isUngrouped = state.selectedCategory === UNGROUPED_ID;
    const meta = getGroupMeta(state.selectedCategory);

    const groupContactsCount = state.contacts.filter((c) =>
      isUngrouped
        ? isContactUngrouped(c)
        : !isContactUngrouped(c) && c.category.toLowerCase() === meta.id.toLowerCase()
    ).length;

    dom.activeGroupBanner.style.borderColor = meta.color;
    dom.activeGroupDot.style.backgroundColor = meta.color;
    dom.activeGroupName.textContent = meta.name;
    dom.activeGroupCount.textContent =
      groupContactsCount === 1 ? '1 unidade' : `${groupContactsCount} unidades`;
    dom.activeGroupDesc.textContent =
      meta.description ||
      (isUngrouped
        ? 'Selecione o Polo diretamente no cartão de cada escola abaixo ou marque várias para mover em lote.'
        : 'Cadastre novas unidades neste Polo ou traga escolas já registradas na agenda.');

    dom.btnAssignExistingToGroup.classList.toggle('hidden', isUngrouped);
    dom.btnEditActiveGroup.classList.toggle('hidden', isUngrouped);
    dom.btnDeleteActiveGroup.classList.toggle('hidden', isUngrouped);
  }

  function renderBulkBar() {
    // Clean any stale selected IDs that no longer exist
    const validIds = new Set(state.contacts.map((c) => c.id));
    Array.from(state.selectedContactIds).forEach((id) => {
      if (!validIds.has(id)) state.selectedContactIds.delete(id);
    });

    const count = state.selectedContactIds.size;
    dom.bulkActionBar.classList.toggle('hidden', count === 0);
    dom.bulkSelectedCount.textContent = count;

    // Sync "Select All Visible" checkbox
    const visibleList = getFilteredAndSortedContacts();
    dom.selectAllVisibleWrap.classList.toggle('hidden', visibleList.length === 0);
    if (visibleList.length > 0) {
      dom.chkSelectAllVisible.checked = visibleList.every((c) =>
        state.selectedContactIds.has(c.id)
      );
    } else {
      dom.chkSelectAllVisible.checked = false;
    }
  }

  /* ==========================================================================
     4. Filtering, Sorting & Alphabet Bar
     ========================================================================== */
  function hasActiveFilters() {
    return (
      state.searchQuery.trim() !== '' ||
      state.selectedUnitCategory !== 'ALL' ||
      state.selectedCategory !== 'ALL' ||
      state.onlyFavorites ||
      state.onlyBirthdaysThisMonth ||
      state.selectedLetter !== 'ALL'
    );
  }

  function resetAllFilters() {
    state.searchQuery = '';
    state.selectedContactType = 'ALL';
    if (dom.quickContactTypeSelect) dom.quickContactTypeSelect.value = 'ALL';
    state.selectedUnitCategory = 'ALL';
    state.selectedCategory = 'ALL';
    state.onlyFavorites = false;
    state.onlyBirthdaysThisMonth = false;
    state.selectedLetter = 'ALL';
    dom.searchInput.value = '';
    dom.btnClearSearch.classList.add('hidden');
    dom.btnFilterFavorites.classList.remove('active');
    dom.btnFilterFavorites.setAttribute('aria-pressed', 'false');
    renderAll();
  }

  function getFilteredAndSortedContacts() {
    const query = normalizeText(state.searchQuery);
    const currentMonth = new Date().getMonth() + 1;

    const filtered = state.contacts.filter((contact) => {
      // 0. Filter by Contact Type (Unidade Escolar vs Pessoa Física)
      if (state.selectedContactType !== 'ALL') {
        const cType = contact.contactType || 'unit';
        if (cType !== state.selectedContactType) return false;
      }

      // 1. Filter by Categoria (Fundamental, Infantil, Rural, SEMECEL, Externo...)
      if (state.selectedUnitCategory === UNCATEGORIZED_UNIT_ID) {
        if (!isContactUncategorized(contact)) return false;
      } else if (state.selectedUnitCategory !== 'ALL') {
        if (
          isContactUncategorized(contact) ||
          contact.unitCategory.toLowerCase() !== state.selectedUnitCategory.toLowerCase()
        ) {
          return false;
        }
      }

      // 2. Filter by Polo (Localidade)
      if (state.selectedCategory === UNGROUPED_ID) {
        if (!isContactUngrouped(contact)) return false;
      } else if (state.selectedCategory !== 'ALL') {
        if (
          isContactUngrouped(contact) ||
          contact.category.toLowerCase() !== state.selectedCategory.toLowerCase()
        ) {
          return false;
        }
      }

      if (state.onlyFavorites && !contact.favorite) return false;

      if (state.onlyBirthdaysThisMonth && Number(contact.birthMonth) !== currentMonth) {
        return false;
      }

      if (state.selectedLetter !== 'ALL') {
        if (getFirstLetter(contact.name) !== state.selectedLetter) return false;
      }

      if (query) {
        const haystack = normalizeText(
          [
            contact.name,
            contact.phone,
            cleanPhoneDigits(contact.phone),
            contact.phoneSecondary,
            cleanPhoneDigits(contact.phoneSecondary),
            formatRamaisText(contact.ramais, ' '),
            contact.email,
            contact.company,
            contact.role,
            contact.unitCategory,
            contact.category,
            contact.location,
            contact.notes,
          ].join(' ')
        );
        if (!haystack.includes(query)) return false;
      }

      return true;
    });

    filtered.sort((a, b) => {
      if (Boolean(a.favorite) !== Boolean(b.favorite)) {
        return a.favorite ? -1 : 1;
      }
      if (state.sortBy === 'recent') {
        return (b.createdAt || 0) - (a.createdAt || 0);
      }
      const nameA = normalizeText(a.name);
      const nameB = normalizeText(b.name);
      if (state.sortBy === 'za') {
        return nameB.localeCompare(nameA, 'pt-BR');
      }
      return nameA.localeCompare(nameB, 'pt-BR');
    });

    return filtered;
  }

  function renderAlphabetBar() {
    const letters = ['ALL', ...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('')];
    const pool = state.contacts.filter((c) => {
      if (state.selectedUnitCategory === UNCATEGORIZED_UNIT_ID && !isContactUncategorized(c)) return false;
      if (
        state.selectedUnitCategory !== 'ALL' &&
        state.selectedUnitCategory !== UNCATEGORIZED_UNIT_ID &&
        (isContactUncategorized(c) || c.unitCategory.toLowerCase() !== state.selectedUnitCategory.toLowerCase())
      ) {
        return false;
      }
      if (state.selectedCategory === 'ALL') return true;
      if (state.selectedCategory === UNGROUPED_ID) return isContactUngrouped(c);
      return !isContactUngrouped(c) && c.category.toLowerCase() === state.selectedCategory.toLowerCase();
    });
    const availableLetters = new Set(pool.map((c) => getFirstLetter(c.name)));

    dom.alphabetBar.innerHTML = letters
      .map((letter) => {
        const isAll = letter === 'ALL';
        const hasContacts = isAll || availableLetters.has(letter);
        const isActive = state.selectedLetter === letter;
        return `
          <button
            type="button"
            class="alpha-btn ${isActive ? 'active' : ''} ${!hasContacts ? 'empty' : ''}"
            data-letter="${letter}"
            title="${isAll ? 'Mostrar todas as letras' : `Filtrar letra ${letter}`}"
          >
            ${isAll ? 'Todos' : letter}
          </button>
        `;
      })
      .join('');

    dom.alphabetBar.querySelectorAll('.alpha-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        const letter = btn.getAttribute('data-letter');
        state.selectedLetter = state.selectedLetter === letter && letter !== 'ALL' ? 'ALL' : letter;
        renderAll();
      });
    });
  }

  /* ==========================================================================
     1-Click Inline Polo Switcher + Cards & Table Rendering
     ========================================================================== */
  function buildAvatarHTML(contact, sizeClass = '') {
    const initials = getInitials(contact.name);
    const gradient = getAvatarGradient(contact.name);
    if (contact.avatarUrl && contact.avatarUrl.trim() !== '') {
      return `
        <div class="avatar ${sizeClass}" style="background: ${gradient}">
          <img
            src="${escapeHTML(contact.avatarUrl)}"
            alt="${escapeHTML(contact.name)}"
            onerror="this.style.display='none'; this.parentElement.textContent='${escapeHTML(initials)}';"
          />
        </div>
      `;
    }
    return `
      <div class="avatar ${sizeClass}" style="background: ${gradient}">
        ${escapeHTML(initials)}
      </div>
    `;
  }

  /**
   * Renders an interactive 1-click dropdown badge right on the School Card / Table Row
   * so moving any school to its Polo takes 1 click!
   */
  function buildInlineUnitCategorySelectorHTML(contact) {
    const meta = getUnitCategoryMeta(contact.unitCategory);
    const bg = hexToRgba(meta.color, 0.14);
    const currentVal = isContactUncategorized(contact) ? '' : meta.id;
    if (state.isReadOnly) {
      return `
        <div class="inline-polo-wrap is-static" style="background-color: ${bg}; color: ${escapeHTML(meta.color)};" title="Categoria: ${escapeHTML(meta.name)}">
          <span class="inline-polo-dot" style="background-color: ${escapeHTML(meta.color)}"></span>
          <span class="inline-polo-badge-text">🏷️ ${escapeHTML(meta.name)}</span>
        </div>
      `;
    }


    let options = `<option value="" ${currentVal === '' ? 'selected' : ''}>🏷️ Sem Categoria</option>`;
    state.unitCategories.forEach((cat) => {
      const sel = currentVal && cat.id.toLowerCase() === currentVal.toLowerCase();
      options += `<option value="${escapeHTML(cat.id)}" ${sel ? 'selected' : ''}>🏷️ ${escapeHTML(cat.name)}</option>`;
    });
    options += `<option value="${NEW_UNIT_CAT_OPTION}">+ Nova Categoria...</option>`;

    return `
      <div
        class="inline-polo-wrap"
        style="background-color: ${bg}; color: ${escapeHTML(meta.color)};"
        title="Categoria (Fundamental, Infantil, Rural, SEMECEL, Externo) — clique p/ alterar"
      >
        <span class="inline-polo-dot" style="background-color: ${escapeHTML(meta.color)}"></span>
        <select
          class="inline-polo-select"
          data-inline-unitcat-id="${escapeHTML(contact.id)}"
          aria-label="Alterar categoria de ${escapeHTML(contact.name)}"
        >
          ${options}
        </select>
      </div>
    `;
  }

  function buildInlinePoloSelectorHTML(contact) {
    const meta = getGroupMeta(contact.category);
    const bg = hexToRgba(meta.color, 0.14);
    const currentVal = isContactUngrouped(contact) ? '' : meta.id;
    if (state.isReadOnly) {
      return `
        <div class="inline-polo-wrap is-static" style="background-color: ${bg}; color: ${escapeHTML(meta.color)};" title="Polo: ${escapeHTML(meta.name)}">
          <span class="inline-polo-dot" style="background-color: ${escapeHTML(meta.color)}"></span>
          <span class="inline-polo-badge-text">📍 ${escapeHTML(meta.name)}</span>
        </div>
      `;
    }


    let options = `<option value="" ${currentVal === '' ? 'selected' : ''}>📍 Sem Polo</option>`;
    state.groups.forEach((g) => {
      const sel = currentVal && g.id.toLowerCase() === currentVal.toLowerCase();
      options += `<option value="${escapeHTML(g.id)}" ${sel ? 'selected' : ''}>📍 ${escapeHTML(g.name)}</option>`;
    });
    options += `<option value="${NEW_POLO_OPTION}">+ Novo Polo (Localidade)...</option>`;

    return `
      <div
        class="inline-polo-wrap"
        style="background-color: ${bg}; color: ${escapeHTML(meta.color)};"
        title="Clique para mover esta escola de Polo imediatamente"
      >
        <span class="inline-polo-dot" style="background-color: ${escapeHTML(meta.color)}"></span>
        <select
          class="inline-polo-select"
          data-inline-move-id="${escapeHTML(contact.id)}"
          aria-label="Mover escola ${escapeHTML(contact.name)} para Polo"
        >
          ${options}
        </select>
      </div>
    `;
  }

  function buildBirthdayBadgeHTML(contact) {
    return '';
  }

  function buildRamaisBadgesHTML(contact) {
    const list = normalizeRamais(contact.ramais);
    if (list.length === 0) return '';
    return `
      <div class="ramal-badges-wrap">
        ${list
          .map(
            (r) => `
          <button
            type="button"
            class="ramal-pill"
            data-action="copy"
            data-copy="${escapeHTML(r.number)}"
            data-label="Ramal"
            title="Clique para copiar o ramal ${escapeHTML(r.number)}${r.sector ? ' (' + escapeHTML(r.sector) + ')' : ''}"
          >
            ☎️ Ramal ${escapeHTML(r.number)}${r.sector ? ` <span>· ${escapeHTML(r.sector)}</span>` : ''}
          </button>
        `
          )
          .join('')}
      </div>
    `;
  }

  function renderContacts() {
    const list = getFilteredAndSortedContacts();
    const total = state.contacts.length;
    const activeFilters = hasActiveFilters();

    dom.resultsCountText.innerHTML = activeFilters
      ? `Exibindo <strong>${list.length}</strong> de <strong>${total}</strong> unidades`
      : `Exibindo <strong>${list.length}</strong> ${list.length === 1 ? 'unidade cadastrada' : 'unidades cadastradas'}`;

    dom.btnResetFilters.classList.toggle('hidden', !activeFilters);
    renderBulkBar();

    if (list.length === 0) {
      dom.contactsGrid.classList.add('hidden');
      dom.contactsTableWrapper.classList.add('hidden');
      dom.emptyState.classList.remove('hidden');

      const isSpecificGroupOnly =
        state.selectedCategory !== 'ALL' &&
        state.selectedCategory !== UNGROUPED_ID &&
        !state.searchQuery.trim() &&
        !state.onlyFavorites &&
        !state.onlyBirthdaysThisMonth &&
        state.selectedLetter === 'ALL';

      if (isSpecificGroupOnly) {
        const meta = getGroupMeta(state.selectedCategory);
        dom.emptyStateTitle.textContent = `O Polo "${meta.name}" está pronto!`;
        dom.emptyStateDesc.textContent =
          'Cadastre uma nova escola diretamente neste Polo ou traga escolas que já estão registradas no sistema.';
        dom.btnEmptyAdd.textContent = `+ Cadastrar em "${meta.name}"`;
        dom.btnEmptyAssignExisting.classList.toggle('hidden', total === 0);
        dom.btnEmptyImportExcel.classList.add('hidden');
        dom.btnEmptyReset.classList.remove('hidden');
      } else if (total === 0) {
        dom.emptyStateTitle.textContent = 'Agenda limpa e pronta para suas Unidades Escolares';
        dom.emptyStateDesc.textContent =
          'Você pode importar uma planilha Excel (inclusive com abas separadas por Polo) ou cadastrar suas escolas e polos diretamente aqui no sistema.';
        dom.btnEmptyAdd.textContent = '+ Cadastrar Primeira Unidade';
        dom.btnEmptyAssignExisting.classList.add('hidden');
        dom.btnEmptyImportExcel.classList.remove('hidden');
        dom.btnEmptyReset.classList.add('hidden');
      } else {
        dom.emptyStateTitle.textContent = 'Nenhuma unidade encontrada para este filtro';
        dom.emptyStateDesc.textContent =
          'Ajuste o termo pesquisado ou limpe os filtros ativos para visualizar todas as escolas.';
        dom.btnEmptyAdd.textContent = '+ Nova Unidade / Contato';
        dom.btnEmptyAssignExisting.classList.add('hidden');
        dom.btnEmptyImportExcel.classList.add('hidden');
        dom.btnEmptyReset.classList.remove('hidden');
      }
      return;
    }

    dom.emptyState.classList.add('hidden');

    if (state.viewMode === 'grid') {
      dom.contactsGrid.classList.remove('hidden');
      dom.contactsTableWrapper.classList.add('hidden');
      renderGridView(list);
    } else {
      dom.contactsGrid.classList.add('hidden');
      dom.contactsTableWrapper.classList.remove('hidden');
      renderTableView(list);
    }
  }

  function renderGridView(contacts) {
    dom.contactsGrid.innerHTML = contacts
      .map((contact) => {
        const waUrl = buildWhatsAppUrl(contact.phone);
        const telDigits = cleanPhoneDigits(contact.phone);
        const hasValidDigits = telDigits.length >= 8;
        const roleAndCompany = [contact.role, contact.company].filter(Boolean).join(' · ');
        const isSelected = state.selectedContactIds.has(contact.id);

        return `
          <article class="contact-card ${contact.favorite ? 'is-favorite' : ''} ${isSelected ? 'is-selected' : ''}" data-id="${escapeHTML(contact.id)}">
            <div>
              <div class="card-top">
                <div class="card-identity">
                  <input
                    type="checkbox"
                    class="card-select-chk"
                    data-select-id="${escapeHTML(contact.id)}"
                    ${isSelected ? 'checked' : ''}
                    title="Selecionar escola para mover em lote"
                  />
                  ${buildAvatarHTML(contact)}
                  <div class="card-title-group">
                    <h3 class="card-name" title="${escapeHTML(contact.name)}">
                      ${escapeHTML(contact.name)}
                      ${contact.contactType === 'person' ? '<span class="badge-person-tag">👤 Pessoa</span>' : ''}
                    </h3>
                    <p class="card-role-company" title="${escapeHTML(roleAndCompany || (contact.contactType === 'person' ? 'Contato Individual' : 'Unidade Escolar'))}">
                      ${escapeHTML(roleAndCompany || (contact.contactType === 'person' ? 'Contato Individual' : 'Unidade Escolar'))}
                    </p>
                    <div class="card-badges">
                      ${buildInlineUnitCategorySelectorHTML(contact)}
                      ${buildInlinePoloSelectorHTML(contact)}
                      ${buildBirthdayBadgeHTML(contact)}
                    </div>
                  </div>
                </div>

                <button
                  type="button"
                  class="btn-fav ${contact.favorite ? 'active' : ''}"
                  data-action="toggle-fav"
                  data-id="${escapeHTML(contact.id)}"
                  title="${contact.favorite ? 'Remover das prioritárias' : 'Fixar como unidade prioritária'}"
                >
                  <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"></polygon>
                  </svg>
                </button>
              </div>

              <div class="card-details" style="margin-top: 0.85rem;">
                <div class="detail-row">
                  <div class="detail-left">
                    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                      <path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7A2 2 0 0 1 22 16.92z"></path>
                    </svg>
                    <span class="detail-text">${escapeHTML(contact.phone || 'Não informado')}</span>
                    ${
                      contact.phoneSecondary
                        ? `<span class="detail-sub" title="Fixo / Secretaria">/ ${escapeHTML(contact.phoneSecondary)}</span>`
                        : ''
                    }
                  </div>
                  ${
                    hasValidDigits
                      ? `
                    <button
                      type="button"
                      class="btn-copy-inline"
                      data-action="copy"
                      data-copy="${escapeHTML(contact.phone)}"
                      data-label="Telefone"
                      title="Copiar telefone"
                    >
                      <span>Copiar</span>
                    </button>`
                      : ''
                  }
                </div>

                ${
                  normalizeRamais(contact.ramais).length > 0
                    ? `
                <div class="detail-row">
                  ${buildRamaisBadgesHTML(contact)}
                </div>`
                    : ''
                }

                ${
                  contact.email
                    ? `
                <div class="detail-row">
                  <div class="detail-left">
                    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                      <path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z"></path>
                      <polyline points="22,6 12,13 2,6"></polyline>
                    </svg>
                    <span class="detail-text" title="${escapeHTML(contact.email)}">${escapeHTML(contact.email)}</span>
                  </div>
                  <button
                    type="button"
                    class="btn-copy-inline"
                    data-action="copy"
                    data-copy="${escapeHTML(contact.email)}"
                    data-label="E-mail"
                  >
                    <span>Copiar</span>
                  </button>
                </div>`
                    : ''
                }

                ${
                  contact.location
                    ? `
                <div class="detail-row">
                  <div class="detail-left">
                    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                      <path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z"></path>
                      <circle cx="12" cy="10" r="3"></circle>
                    </svg>
                    <span class="detail-sub" title="${escapeHTML(contact.location)}">${escapeHTML(contact.location)}</span>
                  </div>
                </div>`
                    : ''
                }
              </div>

              ${
                contact.notes
                  ? `<p class="card-notes" style="margin-top: 0.65rem;" title="${escapeHTML(contact.notes)}">${escapeHTML(contact.notes)}</p>`
                  : ''
              }
            </div>

            <div class="card-actions">
              <div class="quick-actions-left">
                ${
                  hasValidDigits
                    ? `
                  <a
                    href="${waUrl}"
                    target="_blank"
                    rel="noopener noreferrer"
                    class="btn-action-pill btn-whatsapp"
                    title="Abrir conversa no WhatsApp"
                  >
                    <span>WhatsApp</span>
                  </a>
                  <a
                    href="tel:${telDigits}"
                    class="btn-action-pill btn-call"
                    title="Ligar para ${escapeHTML(contact.phone)}"
                  >
                    <span>Ligar</span>
                  </a>`
                    : `<span class="detail-sub">Sem telefone p/ discagem</span>`
                }
              </div>

              <div class="card-crud-actions">
                <button
                  type="button"
                  class="btn-crud"
                  data-action="edit"
                  data-id="${escapeHTML(contact.id)}"
                  title="Editar todos os detalhes da unidade"
                >
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"></path>
                    <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"></path>
                  </svg>
                </button>
                <button
                  type="button"
                  class="btn-crud delete"
                  data-action="delete"
                  data-id="${escapeHTML(contact.id)}"
                  title="Excluir unidade"
                >
                  <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <polyline points="3 6 5 6 21 6"></polyline>
                    <path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path>
                  </svg>
                </button>
              </div>
            </div>
          </article>
        `;
      })
      .join('');
  }

  function renderTableView(contacts) {
    dom.contactsTableBody.innerHTML = contacts
      .map((contact) => {
        const waUrl = buildWhatsAppUrl(contact.phone);
        const telDigits = cleanPhoneDigits(contact.phone);
        const hasValidDigits = telDigits.length >= 8;
        const isSelected = state.selectedContactIds.has(contact.id);

        return `
          <tr class="${isSelected ? 'is-selected' : ''}" data-id="${escapeHTML(contact.id)}">
            <td class="th-check">
              <input
                type="checkbox"
                data-select-id="${escapeHTML(contact.id)}"
                ${isSelected ? 'checked' : ''}
                style="width:16px;height:16px;accent-color:var(--primary);cursor:pointer;"
              />
            </td>
            <td class="th-fav">
              <button
                type="button"
                class="btn-fav ${contact.favorite ? 'active' : ''}"
                data-action="toggle-fav"
                data-id="${escapeHTML(contact.id)}"
              >
                <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                  <polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"></polygon>
                </svg>
              </button>
            </td>
            <td>
              <div class="table-contact-cell">
                ${buildAvatarHTML(contact, 'avatar-sm')}
                <div>
                  <strong style="display:block;color:var(--text-primary);">${escapeHTML(contact.name)}</strong>
                  ${
                    contact.notes
                      ? `<small style="color:var(--text-muted);display:block;max-width:200px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHTML(contact.notes)}</small>`
                      : ''
                  }
                </div>
              </div>
            </td>
            <td>${buildInlineUnitCategorySelectorHTML(contact)}</td>
            <td>${buildInlinePoloSelectorHTML(contact)}</td>
            <td>
              <div style="display:flex;align-items:center;gap:0.35rem;">
                <span style="font-weight:600;white-space:nowrap;">${escapeHTML(contact.phone || '—')}</span>
                ${
                  hasValidDigits
                    ? `<button type="button" class="btn-copy-inline" data-action="copy" data-copy="${escapeHTML(contact.phone)}" data-label="Telefone"><span>Copiar</span></button>`
                    : ''
                }
              </div>
              ${
                contact.phoneSecondary
                  ? `<small style="color:var(--text-muted);display:block;">${escapeHTML(contact.phoneSecondary)}</small>`
                  : ''
              }
              ${
                normalizeRamais(contact.ramais).length > 0
                  ? `<div style="margin-top:0.25rem;">${buildRamaisBadgesHTML(contact)}</div>`
                  : ''
              }
            </td>
            <td>
              <strong style="display:block;font-weight:600;">${escapeHTML(contact.role || '—')}</strong>
              <small style="color:var(--text-muted)">${escapeHTML(contact.company || '')}</small>
            </td>
            <td>
              ${contact.email ? `<div style="font-size:0.78rem;">${escapeHTML(contact.email)}</div>` : ''}
              ${contact.location ? `<small style="color:var(--text-muted);display:block;">${escapeHTML(contact.location)}</small>` : ''}
              ${buildBirthdayBadgeHTML(contact)}
            </td>
            <td>
              <div class="table-actions-cell">
                ${
                  hasValidDigits
                    ? `
                  <a href="${waUrl}" target="_blank" rel="noopener noreferrer" class="btn-action-pill btn-whatsapp">WhatsApp</a>
                  <a href="tel:${telDigits}" class="btn-action-pill btn-call">Ligar</a>`
                    : ''
                }
                <button type="button" class="btn-crud" data-action="edit" data-id="${escapeHTML(contact.id)}" title="Editar">
                  <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"></path>
                    <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"></path>
                  </svg>
                </button>
                <button type="button" class="btn-crud delete" data-action="delete" data-id="${escapeHTML(contact.id)}" title="Excluir">
                  <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                    <polyline points="3 6 5 6 21 6"></polyline>
                    <path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path>
                  </svg>
                </button>
              </div>
            </td>
          </tr>
        `;
      })
      .join('');
  }

  function renderAll() {
    if (!state.isAuthenticated) return;
    renderSummaryMetrics();
    renderUnitCategoriesBar();
    renderGroupsBoard();
    renderActiveGroupBanner();
    renderAlphabetBar();
    renderContacts();
  }

  /* ==========================================================================
     Moving Schools Between Polos (Single 1-Click & Bulk Selection)
     ========================================================================== */
  function handleInlineUnitCatChange(contactId, targetCatValue) {
    const contact = state.contacts.find((c) => c.id === contactId);
    if (!contact) return;

    if (targetCatValue === NEW_UNIT_CAT_OPTION) {
      state.pendingSingleUnitCatContactId = contactId;
      openUnitCatModal(null);
      renderContacts();
      return;
    }

    contact.unitCategory = targetCatValue;
    contact.updatedAt = Date.now();
    saveContacts();
    renderAll();

    showToast(
      targetCatValue
        ? `"${contact.name}" classificada na Categoria "${targetCatValue}"!`
        : `"${contact.name}" definida como Sem Categoria.`,
      'success'
    );
  }

  function handleBulkUnitCatConfirm() {
    const targetVal = dom.bulkTargetUnitCatSelect.value;
    if (!targetVal) {
      showToast('Selecione a Categoria que deseja aplicar em lote.', 'warning');
      dom.bulkTargetUnitCatSelect.focus();
      return;
    }

    const newUnitCat = targetVal === UNCATEGORIZED_UNIT_ID ? '' : targetVal;
    let count = 0;

    state.contacts.forEach((c) => {
      if (state.selectedContactIds.has(c.id)) {
        c.unitCategory = newUnitCat;
        c.updatedAt = Date.now();
        count++;
      }
    });

    state.selectedContactIds.clear();
    saveContacts();
    renderAll();

    showToast(
      newUnitCat
        ? `${count} unidade(s) classificada(s) como "${newUnitCat}"!`
        : `Categoria removida de ${count} unidade(s).`,
      'success'
    );
  }

  function openUnitCatModal(catIdToEdit = null) {
    dom.errUnitCatName.classList.add('hidden');
    dom.unitCatNameInput.classList.remove('invalid');

    if (catIdToEdit) {
      const cat = findUnitCategory(catIdToEdit);
      if (!cat) return;
      dom.unitCatModalTitle.textContent = 'Editar Categoria';
      dom.unitCatOriginalId.value = cat.id;
      dom.unitCatNameInput.value = cat.name;
      dom.unitCatDescInput.value = cat.description || '';
      dom.unitCatColorInput.value = cat.color || '#2563eb';
      dom.btnDeleteUnitCatModal.classList.remove('hidden');
    } else {
      dom.unitCatModalTitle.textContent = 'Nova Categoria';
      dom.unitCatOriginalId.value = '';
      dom.unitCatNameInput.value = '';
      dom.unitCatDescInput.value = '';
      dom.unitCatColorInput.value = pickHarmoniousGroupColor(state.unitCategories.length);
      dom.btnDeleteUnitCatModal.classList.add('hidden');
    }

    dom.unitCatModalBackdrop.classList.remove('hidden');
    dom.unitCatModalBackdrop.setAttribute('aria-hidden', 'false');
    setTimeout(() => dom.unitCatNameInput.focus(), 50);
  }

  function closeUnitCatModal() {
    dom.unitCatModalBackdrop.classList.add('hidden');
    dom.unitCatModalBackdrop.setAttribute('aria-hidden', 'true');
    state.pendingSingleUnitCatContactId = null;
  }

  function handleUnitCatFormSubmit(e) {
    e.preventDefault();
    const originalId = dom.unitCatOriginalId.value.trim();
    const newName = dom.unitCatNameInput.value.trim();
    const newDesc = dom.unitCatDescInput.value.trim();
    const color = dom.unitCatColorInput.value || '#2563eb';

    if (newName.length < 2) {
      dom.unitCatNameInput.classList.add('invalid');
      dom.errUnitCatName.textContent = 'Informe um nome válido para a Categoria.';
      dom.errUnitCatName.classList.remove('hidden');
      return;
    }

    const dup = state.unitCategories.find(
      (c) =>
        c.id.toLowerCase() === newName.toLowerCase() &&
        (!originalId || c.id.toLowerCase() !== originalId.toLowerCase())
    );
    if (dup) {
      dom.unitCatNameInput.classList.add('invalid');
      dom.errUnitCatName.textContent = 'Já existe uma Categoria com este nome.';
      dom.errUnitCatName.classList.remove('hidden');
      return;
    }

    if (originalId === UNGROUPED_ID) {
      state.unassignedGroupLabel = newName;
      state.unassignedGroupDesc = newDesc;
      state.unassignedGroupColor = color;
      savePreferences();
      closeGroupModal();
      renderAll();
      showToast(`Nome alterado para "${newName}"!`, 'success');
      return;
    }

    if (originalId) {
      const idx = state.unitCategories.findIndex(
        (c) => c.id.toLowerCase() === originalId.toLowerCase()
      );
      if (idx !== -1) {
        state.unitCategories[idx] = { id: newName, name: newName, description: newDesc, color };
      }
      state.contacts.forEach((c) => {
        if (!isContactUncategorized(c) && c.unitCategory.toLowerCase() === originalId.toLowerCase()) {
          c.unitCategory = newName;
        }
      });
      if (state.selectedUnitCategory.toLowerCase() === originalId.toLowerCase()) {
        state.selectedUnitCategory = newName;
      }
      saveUnitCategories();
      saveContacts();
      closeUnitCatModal();
      renderAll();
      showToast(`Categoria "${newName}" atualizada!`, 'success');
    } else {
      state.unitCategories.push({ id: newName, name: newName, description: newDesc, color });
      if (state.pendingSingleUnitCatContactId) {
        const single = state.contacts.find((c) => c.id === state.pendingSingleUnitCatContactId);
        if (single) single.unitCategory = newName;
        state.pendingSingleUnitCatContactId = null;
        saveContacts();
      }
      saveUnitCategories();
      closeUnitCatModal();
      renderAll();
      showToast(`Categoria "${newName}" criada!`, 'success');
    }
  }

  function requestDeleteCurrentModalUnitCategory() {
    const origId = dom.unitCatOriginalId.value.trim();
    const cat = findUnitCategory(origId);
    if (!cat) return;

    const countInCat = state.contacts.filter(
      (c) => !isContactUncategorized(c) && c.unitCategory.toLowerCase() === cat.id.toLowerCase()
    ).length;

    closeUnitCatModal();
    openConfirmModal({
      title: 'Excluir Categoria',
      description:
        countInCat > 0
          ? `Deseja remover a Categoria "${cat.name}"? As ${countInCat} unidades nela NÃO serão apagadas (ficarão "Sem Categoria").`
          : `Deseja remover a Categoria "${cat.name}"?`,
      confirmLabel: 'Excluir Categoria',
      onConfirm: () => {
        state.unitCategories = state.unitCategories.filter(
          (c) => c.id.toLowerCase() !== cat.id.toLowerCase()
        );
        state.contacts.forEach((c) => {
          if (!isContactUncategorized(c) && c.unitCategory.toLowerCase() === cat.id.toLowerCase()) {
            c.unitCategory = '';
          }
        });
        if (state.selectedUnitCategory.toLowerCase() === cat.id.toLowerCase()) {
          state.selectedUnitCategory = 'ALL';
        }
        saveUnitCategories();
        saveContacts();
        renderAll();
        showToast(`Categoria "${cat.name}" removida.`, 'info');
      },
    });
  }

  function handleInlineMovePoloChange(contactId, targetPoloValue) {
    const contact = state.contacts.find((c) => c.id === contactId);
    if (!contact) return;

    if (targetPoloValue === NEW_POLO_OPTION) {
      state.pendingSingleMoveContactId = contactId;
      openGroupModal(null, false);
      renderContacts(); // resets dropdown visually until modal saves
      return;
    }

    contact.category = targetPoloValue;
    contact.updatedAt = Date.now();
    saveContacts();
    renderAll();

    showToast(
      targetPoloValue
        ? `"${contact.name}" movida para o Polo "${targetPoloValue}"!`
        : `"${contact.name}" definida como Sem Polo.`,
      'success'
    );
  }

  function handleBulkMoveConfirm() {
    const targetVal = dom.bulkTargetGroupSelect.value;
    if (!targetVal) {
      showToast('Selecione o Polo de destino na barra inferior.', 'warning');
      dom.bulkTargetGroupSelect.focus();
      return;
    }

    const newCategory = targetVal === UNGROUPED_ID ? '' : targetVal;
    let movedCount = 0;

    state.contacts.forEach((c) => {
      if (state.selectedContactIds.has(c.id)) {
        c.category = newCategory;
        c.updatedAt = Date.now();
        movedCount++;
      }
    });

    state.selectedContactIds.clear();
    saveContacts();
    renderAll();

    showToast(
      newCategory
        ? `${movedCount} escola(s) movida(s) para o Polo "${newCategory}"!`
        : `${movedCount} escola(s) desvinculada(s) de Polo.`,
      'success'
    );
  }

  /* ==========================================================================
     Modal 1: Create & Edit Polo / Grupo Escolar
     ========================================================================== */
  function selectGroupSwatch(color) {
    state.selectedGroupColor = color;
    dom.groupCustomColor.value = color;
    dom.groupColorSwatches.querySelectorAll('.color-swatch').forEach((btn) => {
      btn.classList.toggle(
        'active',
        btn.getAttribute('data-color').toLowerCase() === color.toLowerCase()
      );
    });
  }

  function openGroupModal(groupIdToEdit = null, moveBulkAfter = false) {
    dom.errGroupName.classList.add('hidden');
    dom.groupNameInput.classList.remove('invalid');
    dom.groupMoveBulkAfterCreate.value = moveBulkAfter ? 'true' : 'false';

    if (groupIdToEdit === UNGROUPED_ID) {
      dom.groupModalTitle.textContent = 'Alterar Nome do Agrupamento';
      dom.groupOriginalId.value = UNGROUPED_ID;
      dom.groupNameInput.value = state.unassignedGroupLabel || 'Sem Polo Definido';
      dom.groupDescInput.value = state.unassignedGroupDesc || 'Clique p/ ver e mover cada escola pro seu Polo';
      selectGroupSwatch(state.unassignedGroupColor || '#64748b');
    } else if (groupIdToEdit) {
      const group = findGroup(groupIdToEdit);
      if (!group) return;
      dom.groupModalTitle.textContent = 'Editar Polo / Grupo Escolar';
      dom.groupOriginalId.value = group.id;
      dom.groupNameInput.value = group.name;
      dom.groupDescInput.value = group.description || '';
      selectGroupSwatch(group.color || '#4f46e5');
    } else {
      dom.groupModalTitle.textContent = moveBulkAfter
        ? `Criar Novo Polo e Mover ${state.selectedContactIds.size} Escola(s)`
        : state.pendingSingleMoveContactId
        ? 'Criar Novo Polo e Mover Escola'
        : 'Novo Polo / Grupo Escolar';
      dom.groupOriginalId.value = '';
      dom.groupNameInput.value = '';
      dom.groupDescInput.value = '';
      selectGroupSwatch(pickHarmoniousGroupColor(state.groups.length));
    }

    dom.groupModalBackdrop.classList.remove('hidden');
    dom.groupModalBackdrop.setAttribute('aria-hidden', 'false');
    setTimeout(() => dom.groupNameInput.focus(), 50);
  }

  function closeGroupModal() {
    dom.groupModalBackdrop.classList.add('hidden');
    dom.groupModalBackdrop.setAttribute('aria-hidden', 'true');
    state.pendingSingleMoveContactId = null;
  }

  function handleGroupFormSubmit(e) {
    e.preventDefault();
    const originalId = dom.groupOriginalId.value.trim();
    const newName = dom.groupNameInput.value.trim();
    const newDesc = dom.groupDescInput.value.trim();
    const color = state.selectedGroupColor || '#4f46e5';
    const shouldMoveBulk = dom.groupMoveBulkAfterCreate.value === 'true';

    if (newName.length < 2) {
      dom.groupNameInput.classList.add('invalid');
      dom.errGroupName.textContent = 'Informe um nome válido para o Polo.';
      dom.errGroupName.classList.remove('hidden');
      return;
    }

    if (isCategoryName(newName)) {
      dom.groupNameInput.classList.add('invalid');
      dom.errGroupName.textContent = `"${newName}" é uma CATEGORIA, não um Polo. Polo é apenas localidade.`;
      dom.errGroupName.classList.remove('hidden');
      return;
    }

    const duplicate = state.groups.find(
      (g) =>
        g.id.toLowerCase() === newName.toLowerCase() &&
        (!originalId || g.id.toLowerCase() !== originalId.toLowerCase())
    );
    if (duplicate) {
      dom.groupNameInput.classList.add('invalid');
      dom.errGroupName.textContent = 'Já existe um Polo cadastrado com este nome.';
      dom.errGroupName.classList.remove('hidden');
      return;
    }

    if (originalId === UNGROUPED_ID) {
      state.unassignedGroupLabel = newName;
      state.unassignedGroupDesc = newDesc;
      state.unassignedGroupColor = color;
      savePreferences();
      closeGroupModal();
      renderAll();
      showToast(`Nome alterado para "${newName}"!`, 'success');
      return;
    }

    if (originalId) {
      const idx = state.groups.findIndex((g) => g.id.toLowerCase() === originalId.toLowerCase());
      if (idx !== -1) {
        state.groups[idx] = { id: newName, name: newName, description: newDesc, color };
      }
      state.contacts.forEach((c) => {
        if (!isContactUngrouped(c) && c.category.toLowerCase() === originalId.toLowerCase()) {
          c.category = newName;
        }
      });
      if (state.selectedCategory.toLowerCase() === originalId.toLowerCase()) {
        state.selectedCategory = newName;
      }
      saveGroups();
      saveContacts();
      closeGroupModal();
      renderAll();
      showToast(`Polo "${newName}" atualizado!`, 'success');
    } else {
      state.groups.push({ id: newName, name: newName, description: newDesc, color });
      state.groupsBoardCollapsed = false;

      if (shouldMoveBulk && state.selectedContactIds.size > 0) {
        let count = 0;
        state.contacts.forEach((c) => {
          if (state.selectedContactIds.has(c.id)) {
            c.category = newName;
            count++;
          }
        });
        state.selectedContactIds.clear();
        state.selectedCategory = newName;
        saveGroups();
        saveContacts();
        closeGroupModal();
        renderAll();
        showToast(`Polo "${newName}" criado com ${count} escola(s) movida(s)!`, 'success');
        return;
      }

      if (state.pendingSingleMoveContactId) {
        const single = state.contacts.find((c) => c.id === state.pendingSingleMoveContactId);
        if (single) single.category = newName;
        state.pendingSingleMoveContactId = null;
        saveGroups();
        saveContacts();
        closeGroupModal();
        renderAll();
        showToast(`Polo "${newName}" criado e escola alocada!`, 'success');
        return;
      }

      state.selectedCategory = newName;
      saveGroups();
      savePreferences();
      closeGroupModal();
      renderAll();
      showToast(`Polo "${newName}" criado!`, 'success');
    }
  }

  function requestDeleteGroup(groupId) {
    const group = findGroup(groupId);
    if (!group) return;

    const countInGroup = state.contacts.filter(
      (c) => !isContactUngrouped(c) && c.category.toLowerCase() === group.id.toLowerCase()
    ).length;

    openConfirmModal({
      title: 'Excluir Polo / Grupo',
      description:
        countInGroup > 0
          ? `Deseja excluir o Polo "${group.name}"? As ${countInGroup} unidades dentro dele NÃO serão apagadas (ficarão "Sem Polo" para realocação).`
          : `Deseja excluir o Polo vazio "${group.name}"?`,
      confirmLabel: 'Excluir Polo',
      onConfirm: () => {
        state.groups = state.groups.filter((g) => g.id.toLowerCase() !== group.id.toLowerCase());
        state.contacts.forEach((c) => {
          if (!isContactUngrouped(c) && c.category.toLowerCase() === group.id.toLowerCase()) {
            c.category = '';
          }
        });
        if (state.selectedCategory.toLowerCase() === group.id.toLowerCase()) {
          state.selectedCategory = 'ALL';
        }
        saveGroups();
        saveContacts();
        renderAll();
        showToast(`Polo "${group.name}" removido.`, 'info');
      },
    });
  }

  /* ==========================================================================
     Modal 2: Pull Existing Schools Into Active Polo
     ========================================================================== */
  function openAssignContactsModal() {
    if (state.selectedCategory === 'ALL' || state.selectedCategory === UNGROUPED_ID) return;
    const targetGroup = getGroupMeta(state.selectedCategory);

    state.assignSelectedIds = new Set();
    dom.assignSearchInput.value = '';
    dom.assignModalTitle.textContent = `Trazer Escolas para "${targetGroup.name}"`;
    dom.assignModalSubtitle.textContent =
      'Marque as unidades escolares já cadastradas no sistema que devem fazer parte deste Polo.';

    renderAssignContactsList();
    dom.assignModalBackdrop.classList.remove('hidden');
    dom.assignModalBackdrop.setAttribute('aria-hidden', 'false');
    setTimeout(() => dom.assignSearchInput.focus(), 50);
  }

  function closeAssignContactsModal() {
    dom.assignModalBackdrop.classList.add('hidden');
    dom.assignModalBackdrop.setAttribute('aria-hidden', 'true');
  }

  function renderAssignContactsList() {
    const targetGroupId = state.selectedCategory;
    const q = normalizeText(dom.assignSearchInput.value);

    const candidates = state.contacts.filter((c) => {
      const alreadyInTarget =
        !isContactUngrouped(c) && c.category.toLowerCase() === targetGroupId.toLowerCase();
      if (alreadyInTarget) return false;
      if (!q) return true;
      return normalizeText([c.name, c.role, c.company, c.category || 'Sem Polo'].join(' ')).includes(q);
    });

    if (candidates.length === 0) {
      dom.assignContactsList.innerHTML = `
        <div style="padding: 1.8rem 1rem; text-align: center; color: var(--text-muted); font-size: 0.84rem;">
          Nenhuma outra unidade fora deste Polo foi encontrada.
        </div>
      `;
      dom.btnConfirmAssignModal.textContent = 'Mover p/ este Polo';
      return;
    }

    dom.assignContactsList.innerHTML = candidates
      .map((c) => {
        const currentMeta = getGroupMeta(c.category);
        const checked = state.assignSelectedIds.has(c.id);
        const subText = [c.role, c.company, c.phone].filter(Boolean).join(' · ');

        return `
          <label class="assign-item">
            <div class="assign-item-left">
              <input type="checkbox" data-assign-id="${escapeHTML(c.id)}" ${checked ? 'checked' : ''} />
              <div class="assign-item-info">
                <strong>${escapeHTML(c.name)}</strong>
                <small>${escapeHTML(subText)}</small>
              </div>
            </div>
            <span style="font-size:0.71rem;font-weight:700;padding:0.16rem 0.52rem;border-radius:999px;background:${hexToRgba(currentMeta.color, 0.14)};color:${escapeHTML(currentMeta.color)};">
              ${escapeHTML(currentMeta.name)}
            </span>
          </label>
        `;
      })
      .join('');

    const count = state.assignSelectedIds.size;
    dom.btnConfirmAssignModal.textContent =
      count > 0 ? `Mover p/ este Polo (${count})` : 'Mover p/ este Polo';
  }

  function handleConfirmAssignContacts() {
    if (state.assignSelectedIds.size === 0) {
      showToast('Marque ao menos uma escola da lista.', 'warning');
      return;
    }
    const targetGroup = getGroupMeta(state.selectedCategory);
    let moved = 0;

    state.contacts.forEach((c) => {
      if (state.assignSelectedIds.has(c.id)) {
        c.category = targetGroup.id;
        moved++;
      }
    });

    saveContacts();
    closeAssignContactsModal();
    renderAll();
    showToast(`${moved} unidade(s) movida(s) para "${targetGroup.name}"!`, 'success');
  }

  /* ==========================================================================
     3. Slide-Over Drawer: Register / Edit School directly in the System
     ========================================================================== */

  
  function updateContactFormTypeUI(type) {
    const isPerson = type === 'person';
    const isEdit = Boolean(dom.contactId && dom.contactId.value);
    
    if (isPerson) {
      dom.drawerTitle.textContent = isEdit ? 'Editar Contato de Pessoa' : 'Novo Contato de Pessoa';
      dom.drawerSubtitle.textContent = 'Cadastro de servidor(a), professor(a), técnico(a), motorista, fornecedor ou contato pessoal';
      
      const nameLabel = document.getElementById('labelContactName');
      if (nameLabel) nameLabel.innerHTML = '👤 Nome Completo da Pessoa <span class="req">*</span>';
      dom.contactName.placeholder = 'Ex: Prof. Carlos Eduardo, Dra. Juliana, João da Silva...';
      
      const roleLabel = document.getElementById('labelContactRole');
      if (roleLabel) roleLabel.textContent = '💼 Cargo / Profissão / Função';
      dom.contactRole.placeholder = 'Ex: Professor(a), Motorista, Nutricionista, Técnico(a), Coordenador(a)...';
      
      const compLabel = document.getElementById('labelContactCompany');
      if (compLabel) compLabel.textContent = '🏢 Setor / Lotação / Empresa / Vínculo';
      dom.contactCompany.placeholder = 'Ex: SEMECEL - Transporte, SME, Empresa Terceirizada, Autônomo...';
      
      const phone2Label = document.getElementById('labelContactPhoneSecondary');
      if (phone2Label) phone2Label.textContent = 'Telefone Celular 2 / Residencial';
      
      const locLabel = document.getElementById('labelContactLocation');
      if (locLabel) locLabel.textContent = 'Endereço Residencial / Bairro / Cidade';
      dom.contactLocation.placeholder = 'Ex: Rua das Flores, 123 - Centro, Rondonópolis - MT';
      
      const favLabel = document.querySelector('#contactFavorite + span');
      if (favLabel) favLabel.textContent = '★ Contato Prioritário / Favorito';
    } else {
      dom.drawerTitle.textContent = isEdit ? 'Editar Unidade Escolar / Contato' : 'Nova Unidade Escolar / Setor';
      dom.drawerSubtitle.textContent = 'Cadastro de escola, creche, CMEI ou setor administrativo da rede';
      
      const nameLabel = document.getElementById('labelContactName');
      if (nameLabel) nameLabel.innerHTML = 'Nome da Unidade Escolar ou Setor <span class="req">*</span>';
      dom.contactName.placeholder = 'Ex: EMEF Monteiro Lobato ou CMEI Criança Feliz';
      
      const roleLabel = document.getElementById('labelContactRole');
      if (roleLabel) roleLabel.textContent = 'Diretor(a) / Gestor(a) / Cargo';
      dom.contactRole.placeholder = 'Ex: Dir. Profa. Márcia · Secretária Ana';
      
      const compLabel = document.getElementById('labelContactCompany');
      if (compLabel) compLabel.textContent = 'Código INEP / Departamento / Órgão';
      dom.contactCompany.placeholder = 'Ex: INEP 51012345 · Depto. Pedagógico';
      
      const phone2Label = document.getElementById('labelContactPhoneSecondary');
      if (phone2Label) phone2Label.textContent = 'Telefone Secretaria / Fixo / PABX';
      
      const locLabel = document.getElementById('labelContactLocation');
      if (locLabel) locLabel.textContent = 'Endereço Completo / Bairro / Comunidade';
      dom.contactLocation.placeholder = 'Ex: Av. dos Estudantes, 1500 - Bairro Sagrada Família';
      
      const favLabel = document.querySelector('#contactFavorite + span');
      if (favLabel) favLabel.textContent = '★ Unidade Prioritária';
    }
  }

  function populateDrawerUnitCatSelect(selectedCatId = '') {
    const cleanSelected =
      selectedCatId === UNCATEGORIZED_UNIT_ID || selectedCatId === 'ALL' ? '' : selectedCatId;

    let html = `<option value="" ${cleanSelected === '' ? 'selected' : ''}>— Sem Categoria (definir depois) —</option>`;
    state.unitCategories.forEach((cat) => {
      const isSel = cleanSelected && cat.id.toLowerCase() === String(cleanSelected).toLowerCase();
      html += `<option value="${escapeHTML(cat.id)}" ${isSel ? 'selected' : ''}>🏷️ ${escapeHTML(cat.name)}</option>`;
    });
    dom.contactUnitCategory.innerHTML = html;
  }

  function populateDrawerGroupSelect(selectedGroupId = '') {
    const cleanSelected =
      selectedGroupId === UNGROUPED_ID || selectedGroupId === 'ALL' ? '' : selectedGroupId;

    let html = `<option value="" ${cleanSelected === '' ? 'selected' : ''}>— Sem Polo / Não se aplica —</option>`;
    state.groups.forEach((g) => {
      const isSel = cleanSelected && g.id.toLowerCase() === String(cleanSelected).toLowerCase();
      html += `<option value="${escapeHTML(g.id)}" ${isSel ? 'selected' : ''}>📍 ${escapeHTML(g.name)}</option>`;
    });
    dom.contactCategory.innerHTML = html;
  }

  function updateFormAvatarPreview() {
    const name = dom.contactName.value.trim() || 'UE';
    const url = dom.contactAvatarUrl.value.trim();
    const initials = getInitials(name);
    const gradient = getAvatarGradient(name);

    dom.formAvatarPreview.style.background = gradient;
    if (url) {
      dom.formAvatarPreview.innerHTML = `<img src="${escapeHTML(url)}" alt="Preview" onerror="this.remove(); document.getElementById('formAvatarPreview').textContent='${escapeHTML(initials)}';" />`;
    } else {
      dom.formAvatarPreview.textContent = initials;
    }
  }

  function clearFormErrors() {
    dom.contactName.classList.remove('invalid');
    dom.contactPhone.classList.remove('invalid');
    dom.contactEmail.classList.remove('invalid');
    dom.errName.classList.add('hidden');
    dom.errPhone.classList.add('hidden');
    dom.errEmail.classList.add('hidden');
  }

  function renderFormExtensions() {
    dom.extensionsListContainer.innerHTML = state.formExtensions
      .map(
        (ext, idx) => `
        <span class="ext-chip">
          ☎️ <strong>${escapeHTML(ext.number)}</strong>${ext.sector ? ` · ${escapeHTML(ext.sector)}` : ''}
          <button type="button" class="ext-chip-remove" data-remove-ext-idx="${idx}" title="Remover este ramal" aria-label="Remover ramal">✕</button>
        </span>
      `
      )
      .join('');
  }

  function handleAddExtensionToForm() {
    const rawNum = dom.extNumberInput.value.trim();
    const rawSector = dom.extSectorInput.value.trim();
    if (!rawNum) {
      showToast('Digite o número do ramal antes de incluir.', 'warning');
      dom.extNumberInput.focus();
      return;
    }

    if (rawSector) {
      state.formExtensions.push({ number: rawNum, sector: rawSector });
    } else {
      const parsed = normalizeRamais(rawNum);
      if (parsed.length > 0) {
        state.formExtensions.push(...parsed);
      } else {
        state.formExtensions.push({ number: rawNum, sector: '' });
      }
    }

    dom.extNumberInput.value = '';
    dom.extSectorInput.value = '';
    dom.contactPhone.classList.remove('invalid');
    dom.errPhone.classList.add('hidden');
    renderFormExtensions();
    dom.extNumberInput.focus();
  }

    function openContactDrawer(contactId = null, preselectedGroupId = null) {
    if (state.isReadOnly) {
      if (contactId) openContactViewModal(contactId);
      return;
    }

    clearFormErrors();
    dom.newTagCreator.classList.add('hidden');
    dom.newUnitCatCreator.classList.add('hidden');
    dom.extNumberInput.value = '';
    dom.extSectorInput.value = '';

    if (contactId) {
      const contact = state.contacts.find((c) => c.id === contactId);
      if (!contact) return;

      dom.drawerTitle.textContent = 'Editar Unidade Escolar / Contato';
      dom.drawerSubtitle.textContent = `Editando ficha de ${contact.name}`;
      dom.btnSaveAndNew.classList.add('hidden');
      dom.contactId.value = contact.id;
      const cType = contact.contactType || 'unit';
      if (dom.typeRadioPerson) dom.typeRadioPerson.checked = (cType === 'person');
      if (dom.typeRadioUnit) dom.typeRadioUnit.checked = (cType !== 'person');
      updateContactFormTypeUI(cType);
      populateDrawerUnitCatSelect(contact.unitCategory || '');
      populateDrawerGroupSelect(contact.category || '');
      dom.contactName.value = contact.name || '';
      dom.contactRole.value = contact.role || '';
      dom.contactCompany.value = contact.company || '';
      dom.contactPhone.value =
        contact.phone === 'Não informado' || contact.phone === 'Ramal interno'
          ? ''
          : formatBrazilianPhone(contact.phone || '');
      dom.contactPhoneSecondary.value = formatBrazilianPhone(contact.phoneSecondary || '');
      state.formExtensions = normalizeRamais(contact.ramais);
      dom.contactEmail.value = contact.email || '';
      dom.contactLocation.value = contact.location || '';
      if (dom.contactBirthDay) dom.contactBirthDay.value = contact.birthDay || '';
      if (dom.contactBirthMonth) dom.contactBirthMonth.value = contact.birthMonth || '';
      dom.contactNotes.value = contact.notes || '';
      dom.contactAvatarUrl.value = contact.avatarUrl || '';
      dom.contactFavorite.checked = Boolean(contact.favorite);
    } else {
      const defaultGroup =
        preselectedGroupId !== null
          ? preselectedGroupId
          : state.selectedCategory !== 'ALL' && state.selectedCategory !== UNGROUPED_ID
          ? state.selectedCategory
          : '';

      const defaultUnitCat =
        state.selectedUnitCategory !== 'ALL' && state.selectedUnitCategory !== UNCATEGORIZED_UNIT_ID
          ? state.selectedUnitCategory
          : '';

      dom.drawerTitle.textContent = 'Nova Unidade Escolar / Contato';
      const subtitleParts = [];
      if (defaultUnitCat) subtitleParts.push(`Categoria: ${defaultUnitCat}`);
      if (defaultGroup) subtitleParts.push(`Polo: ${defaultGroup}`);
      dom.drawerSubtitle.textContent =
        subtitleParts.length > 0
          ? `Pré-selecionado — ${subtitleParts.join(' · ')}`
          : 'Selecione a Categoria (Fundamental, Infantil, Rural, SEMECEL, Externo) e a Localidade (Polo)';
      dom.btnSaveAndNew.classList.remove('hidden');
      dom.contactForm.reset();
      dom.contactId.value = '';
      if (dom.typeRadioUnit) dom.typeRadioUnit.checked = true;
      if (dom.typeRadioPerson) dom.typeRadioPerson.checked = false;
      updateContactFormTypeUI('unit');
      state.formExtensions = [];
      populateDrawerUnitCatSelect(defaultUnitCat);
      populateDrawerGroupSelect(defaultGroup);
    }

    renderFormExtensions();
    updateFormAvatarPreview();
    dom.contactDrawerBackdrop.classList.remove('hidden');
    dom.contactDrawerBackdrop.setAttribute('aria-hidden', 'false');
    setTimeout(() => dom.contactName.focus(), 60);
  }

  function closeContactDrawer() {
    dom.contactDrawerBackdrop.classList.add('hidden');
    dom.contactDrawerBackdrop.setAttribute('aria-hidden', 'true');
  }

  function handleSaveInlineUnitCat() {
    const catName = dom.newUnitCatNameInput.value.trim();
    const catColor = dom.newUnitCatColorInput.value || '#2563eb';
    if (!catName) {
      showToast('Informe o nome da nova Categoria.', 'warning');
      dom.newUnitCatNameInput.focus();
      return;
    }
    if (!findUnitCategory(catName)) {
      state.unitCategories.push({
        id: catName,
        name: catName,
        description: '',
        color: catColor,
      });
      saveUnitCategories();
    }
    populateDrawerUnitCatSelect(catName);
    dom.newUnitCatNameInput.value = '';
    dom.newUnitCatCreator.classList.add('hidden');
    renderUnitCategoriesBar();
    renderSummaryMetrics();
    showToast(`Categoria "${catName}" criada e selecionada!`, 'success');
  }

  function handleSaveInlineGroup() {
    const groupName = dom.newTagNameInput.value.trim();
    const groupColor = dom.newTagColorInput.value || '#4f46e5';

    if (!groupName) {
      showToast('Informe o nome do novo Polo.', 'warning');
      dom.newTagNameInput.focus();
      return;
    }
    if (isCategoryName(groupName)) {
      showToast(`"${groupName}" é uma CATEGORIA, não um Polo. Selecione-a no campo Categoria.`, 'warning');
      dom.newTagNameInput.focus();
      return;
    }

    if (!findGroup(groupName)) {
      state.groups.push({
        id: groupName,
        name: groupName,
        description: '',
        color: groupColor,
      });
      saveGroups();
    }

    populateDrawerGroupSelect(groupName);
    dom.newTagNameInput.value = '';
    dom.newTagCreator.classList.add('hidden');
    renderGroupsBoard();
    renderSummaryMetrics();
    showToast(`Polo "${groupName}" criado e selecionado!`, 'success');
  }

  function saveContactFromForm(keepOpenForNext = false) {
    clearFormErrors();

    // Auto-include pending typed ramal if user didn't click "+ Ramal" yet
    const pendingNum = dom.extNumberInput.value.trim();
    const pendingSec = dom.extSectorInput.value.trim();
    if (pendingNum) {
      if (pendingSec) {
        state.formExtensions.push({ number: pendingNum, sector: pendingSec });
      } else {
        const parsedPending = normalizeRamais(pendingNum);
        if (parsedPending.length > 0) state.formExtensions.push(...parsedPending);
        else state.formExtensions.push({ number: pendingNum, sector: '' });
      }
      dom.extNumberInput.value = '';
      dom.extSectorInput.value = '';
      renderFormExtensions();
    }

    const id = dom.contactId.value.trim();
    const contactType = document.querySelector('input[name="contactTypeRadio"]:checked')?.value || 'unit';
    const unitCategory = dom.contactUnitCategory.value.trim();
    const category = dom.contactCategory.value.trim();
    const name = dom.contactName.value.trim();
    const role = dom.contactRole.value.trim();
    const company = dom.contactCompany.value.trim();
    const rawFormattedPhone = formatBrazilianPhone(dom.contactPhone.value);
    const phoneSecondary = formatBrazilianPhone(dom.contactPhoneSecondary.value);
    const finalExtensions = [...state.formExtensions];
    const email = dom.contactEmail.value.trim();
    const location = dom.contactLocation.value.trim();
    const birthDay = dom.contactBirthDay && dom.contactBirthDay.value ? Number(dom.contactBirthDay.value) : null;
    const birthMonth = dom.contactBirthMonth && dom.contactBirthMonth.value ? Number(dom.contactBirthMonth.value) : null;
    const notes = dom.contactNotes.value.trim();
    const avatarUrl = dom.contactAvatarUrl.value.trim();
    const favorite = dom.contactFavorite.checked;

    let valid = true;

    if (name.length < 2) {
      dom.contactName.classList.add('invalid');
      dom.errName.classList.remove('hidden');
      valid = false;
    }

    if (cleanPhoneDigits(rawFormattedPhone).length < 8 && finalExtensions.length === 0) {
      dom.contactPhone.classList.add('invalid');
      dom.errPhone.classList.remove('hidden');
      valid = false;
    }

    const phone =
      rawFormattedPhone ||
      (finalExtensions.length > 0 ? 'Ramal interno' : 'Não informado');

    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      dom.contactEmail.classList.add('invalid');
      dom.errEmail.classList.remove('hidden');
      valid = false;
    }

    if (!valid) return;

    if (id) {
      const idx = state.contacts.findIndex((c) => c.id === id);
      if (idx !== -1) {
        state.contacts[idx] = {
          ...state.contacts[idx],
          name,
          role,
          company,
          phone,
          phoneSecondary,
          ramais: finalExtensions,
          email,
          unitCategory,
          category,
          birthDay,
          birthMonth,
          location,
          notes,
          avatarUrl,
          favorite,
          contactType,
          updatedAt: Date.now(),
        };
      }
      saveContacts();
      renderAll();
      closeContactDrawer();
      showToast(`"${name}" atualizada com sucesso!`, 'success');
    } else {
      state.contacts.unshift({
        id: 'ue-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6),
        name,
        role,
        company,
        phone,
        phoneSecondary,
        ramais: finalExtensions,
        email,
        unitCategory,
        category,
        birthDay,
        birthMonth,
        location,
        notes,
        avatarUrl,
        favorite,
        contactType,
        createdAt: Date.now(),
      });
      saveContacts();
      renderAll();

      if (keepOpenForNext) {
        const preservedUnitCat = unitCategory;
        const preservedGroup = category;
        dom.contactForm.reset();
        dom.contactId.value = '';
        state.formExtensions = [];
        renderFormExtensions();
        populateDrawerUnitCatSelect(preservedUnitCat);
        populateDrawerGroupSelect(preservedGroup);
        updateFormAvatarPreview();
        dom.contactName.focus();
        showToast(`"${name}" salva! Digite a próxima unidade.`, 'success');
      } else {
        closeContactDrawer();
        showToast(
          category ? `"${name}" cadastrada no Polo "${category}"!` : `"${name}" cadastrada!`,
          'success'
        );
      }
    }
  }

  /* ==========================================================================
     Multi-Tab Excel (.xlsx / .xls / .ods) Smart Migration Engine
     ========================================================================== */
  function splitPackedPhones(rawStr) {
    const str = String(rawStr || '').trim();
    if (!str) return { primary: '', secondary: '' };

    // Split if two numbers are separated by /, ;, |, or "e"
    const parts = str.split(/[\/;|]+|\s+e\s+/i).map((p) => p.trim()).filter(Boolean);
    if (parts.length >= 2) {
      const p1 = cleanPhoneDigits(parts[0]).length >= 8 ? formatBrazilianPhone(parts[0]) : parts[0];
      const p2 = cleanPhoneDigits(parts[1]).length >= 8 ? formatBrazilianPhone(parts[1]) : parts[1];
      return { primary: p1, secondary: p2 };
    }

    const digits = cleanPhoneDigits(str);
    if (digits.length >= 8) {
      return { primary: formatBrazilianPhone(str), secondary: '' };
    }
    return { primary: str, secondary: '' };
  }

  function parseSheetRowsSmart(rows2D, sheetName) {
    if (!Array.isArray(rows2D) || rows2D.length === 0) return [];

    // Filter out completely blank rows
    const nonEmptyRows = rows2D.filter((r) =>
      Array.isArray(r) && r.some((cell) => String(cell ?? '').trim() !== '')
    );
    if (nonEmptyRows.length === 0) return [];

    const KEYWORDS = {
      name: ['unidade', 'escola', 'cmei', 'emef', 'emei', 'creche', 'instituicao', 'nome', 'ue', 'colegio', 'estabelecimento'],
      phone: ['telefone', 'celular', 'whatsapp', 'whats', 'fone', 'contato', 'tel'],
      phone2: ['fixo', 'secretaria', 'secundario', 'comercial', 'pabx', 'tel 2', 'telefone 2'],
      ramal: ['ramal', 'ramais', 'extensao', 'extensoes'],
      role: ['diretor', 'diretora', 'direcao', 'gestor', 'gestora', 'coordenador', 'responsavel', 'cargo', 'secretario'],
      company: ['inep', 'codigo', 'cod', 'departamento', 'orgao', 'setor', 'cie'],
      email: ['email', 'e-mail', 'correio', 'institucional'],
      location: ['endereco', 'rua', 'avenida', 'bairro', 'localizacao', 'comunidade', 'cidade', 'logradouro'],
      unitCat: ['categoria', 'segmento', 'etapa', 'modalidade', 'vinculo', 'rede'],
      polo: ['polo', 'localidade', 'regiao', 'regional', 'nucleo', 'distrito'],
      notes: ['obs', 'observacao', 'observacoes', 'turno', 'turnos', 'alunos', 'detalhe', 'nota', 'horario'],
      fav: ['priorit', 'favorit', 'destaque'],
    };

    // Detect best header row within first 12 non-empty rows
    let bestHeaderIdx = -1;
    let bestScore = 0;

    const scanLimit = Math.min(nonEmptyRows.length, 12);
    for (let r = 0; r < scanLimit; r++) {
      const row = nonEmptyRows[r];
      let score = 0;
      row.forEach((cell) => {
        const norm = normalizeText(cell);
        if (!norm || norm.length > 45) return;
        const allKw = Object.values(KEYWORDS).flat();
        if (allKw.some((kw) => norm === kw || norm.includes(kw))) {
          score++;
        }
      });
      if (score > bestScore) {
        bestScore = score;
        bestHeaderIdx = r;
      }
    }

    const colMap = {
      name: -1,
      phone: -1,
      phone2: -1,
      ramal: -1,
      role: -1,
      company: -1,
      email: -1,
      location: -1,
      neighborhood: -1,
      unitCat: -1,
      polo: -1,
      notes: -1,
      fav: -1,
    };

    let dataStartRow = 0;

    if (bestScore >= 1 && bestHeaderIdx !== -1) {
      dataStartRow = bestHeaderIdx + 1;
      const headerRow = nonEmptyRows[bestHeaderIdx].map((c) => normalizeText(c));

      headerRow.forEach((h, idx) => {
        if (!h) return;
        if (colMap.unitCat === -1 && KEYWORDS.unitCat.some((k) => h.includes(k))) {
          colMap.unitCat = idx;
        } else if (colMap.polo === -1 && KEYWORDS.polo.some((k) => h.includes(k))) {
          colMap.polo = idx;
        } else if (colMap.name === -1 && KEYWORDS.name.some((k) => h === k || h.includes(k))) {
          colMap.name = idx;
        } else if (colMap.ramal === -1 && KEYWORDS.ramal.some((k) => h.includes(k))) {
          colMap.ramal = idx;
        } else if (colMap.phone2 === -1 && KEYWORDS.phone2.some((k) => h.includes(k))) {
          colMap.phone2 = idx;
        } else if (colMap.phone === -1 && KEYWORDS.phone.some((k) => h.includes(k))) {
          colMap.phone = idx;
        } else if (colMap.phone !== -1 && colMap.phone2 === -1 && KEYWORDS.phone.some((k) => h.includes(k))) {
          colMap.phone2 = idx;
        } else if (colMap.role === -1 && KEYWORDS.role.some((k) => h.includes(k))) {
          colMap.role = idx;
        } else if (colMap.company === -1 && KEYWORDS.company.some((k) => h.includes(k))) {
          colMap.company = idx;
        } else if (colMap.email === -1 && KEYWORDS.email.some((k) => h.includes(k))) {
          colMap.email = idx;
        } else if (h === 'bairro' && colMap.location !== -1) {
          colMap.neighborhood = idx;
        } else if (colMap.location === -1 && KEYWORDS.location.some((k) => h.includes(k))) {
          colMap.location = idx;
        } else if (colMap.notes === -1 && KEYWORDS.notes.some((k) => h.includes(k))) {
          colMap.notes = idx;
        } else if (colMap.fav === -1 && KEYWORDS.fav.some((k) => h.includes(k))) {
          colMap.fav = idx;
        }
      });
    }

    // Fallback heuristics if no explicit "Name" or "Phone" header matched
    const sampleRows = nonEmptyRows.slice(dataStartRow, dataStartRow + 10);
    if (sampleRows.length === 0) return [];

    const maxCols = Math.max(...sampleRows.map((r) => r.length));

    if (colMap.phone === -1) {
      for (let c = 0; c < maxCols; c++) {
        const phoneHits = sampleRows.filter((r) => cleanPhoneDigits(r[c]).length >= 8).length;
        if (phoneHits >= Math.ceil(sampleRows.length * 0.3)) {
          colMap.phone = c;
          break;
        }
      }
    }

    if (colMap.email === -1) {
      for (let c = 0; c < maxCols; c++) {
        const mailHits = sampleRows.filter((r) => String(r[c] || '').includes('@')).length;
        if (mailHits >= 1) {
          colMap.email = c;
          break;
        }
      }
    }

    if (colMap.name === -1) {
      // Pick first text-heavy column that isn't purely numeric ID (1, 2, 3...) or phone
      for (let c = 0; c < maxCols; c++) {
        if (c === colMap.phone || c === colMap.email) continue;
        const textHits = sampleRows.filter((r) => {
          const v = String(r[c] || '').trim();
          return v.length >= 3 && !/^\d+$/.test(v);
        }).length;
        if (textHits >= 1) {
          colMap.name = c;
          break;
        }
      }
    }

    if (colMap.name === -1) return [];

    const records = [];
    for (let r = dataStartRow; r < nonEmptyRows.length; r++) {
      const row = nonEmptyRows[r];
      const rawName = String(row[colMap.name] ?? '').trim();
      if (!rawName || rawName.length < 2) continue;

      const normName = normalizeText(rawName);
      if (
        normName === 'total' ||
        normName === 'subtotal' ||
        normName === 'unidade escolar' ||
        normName === 'escola'
      ) {
        continue;
      }

      const rawPhone1 = colMap.phone !== -1 ? String(row[colMap.phone] ?? '').trim() : '';
      const rawPhone2 = colMap.phone2 !== -1 ? String(row[colMap.phone2] ?? '').trim() : '';
      const split1 = splitPackedPhones(rawPhone1);

      let finalPrimary = split1.primary;
      let finalSecondary = rawPhone2 ? formatBrazilianPhone(rawPhone2) || rawPhone2 : split1.secondary;

      if (!finalPrimary && finalSecondary) {
        finalPrimary = finalSecondary;
        finalSecondary = '';
      }
      if (!finalPrimary) {
        finalPrimary = 'Não informado';
      }

      const addrPart = colMap.location !== -1 ? String(row[colMap.location] ?? '').trim() : '';
      const neighPart = colMap.neighborhood !== -1 ? String(row[colMap.neighborhood] ?? '').trim() : '';
      const fullLocation = [addrPart, neighPart].filter(Boolean).join(' — ');

      const explicitUnitCat = colMap.unitCat !== -1 ? resolveStandardUnitCategoryName(row[colMap.unitCat]) : '';
      const explicitPolo = colMap.polo !== -1 ? String(row[colMap.polo] ?? '').trim() : '';
      const rawRamais = colMap.ramal !== -1 ? String(row[colMap.ramal] ?? '').trim() : '';
      const parsedRamais = normalizeRamais(rawRamais);
      const favRaw = colMap.fav !== -1 ? normalizeText(row[colMap.fav]) : '';

      if (finalPrimary === 'Não informado' && parsedRamais.length > 0) {
        finalPrimary = 'Ramal interno';
      }

      records.push({
        sheetName,
        explicitUnitCat,
        explicitPolo,
        name: rawName,
        phone: finalPrimary,
        phoneSecondary: finalSecondary,
        ramais: parsedRamais,
        role: colMap.role !== -1 ? String(row[colMap.role] ?? '').trim() : '',
        company: colMap.company !== -1 ? String(row[colMap.company] ?? '').trim() : '',
        email: colMap.email !== -1 ? String(row[colMap.email] ?? '').trim() : '',
        location: fullLocation,
        notes: colMap.notes !== -1 ? String(row[colMap.notes] ?? '').trim() : '',
        favorite: favRaw === 'sim' || favRaw === 'true' || favRaw === '1' || favRaw === 'x',
      });
    }

    return records;
  }

  function handleWorkbookArrayBuffer(arrayBuffer, fileName) {
    if (typeof XLSX === 'undefined') {
      showToast('A biblioteca de leitura Excel (.xlsx) não pôde ser carregada. Verifique sua conexão ou use CSV.', 'danger');
      return;
    }

    try {
      const workbook = XLSX.read(arrayBuffer, { type: 'array' });
      const parsedSheets = workbook.SheetNames.map((sheetName) => {
        const worksheet = workbook.Sheets[sheetName];
        const rows2D = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
        const records = parseSheetRowsSmart(rows2D, sheetName);
        return {
          sheetName,
          selected: records.length > 0,
          records,
        };
      });

      const totalFound = parsedSheets.reduce((acc, s) => acc + s.records.length, 0);
      if (totalFound === 0) {
        showToast('Nenhuma unidade escolar válida foi identificada nas abas desta planilha.', 'warning');
        return;
      }

      state.parsedExcelSheets = parsedSheets;
      openExcelWizardModal(fileName);
    } catch (err) {
      console.error('Erro ao ler arquivo Excel:', err);
      showToast('Não foi possível ler a planilha Excel selecionada.', 'danger');
    }
  }

  function getSelectedExcelPoloMode() {
    const checked = document.querySelector('input[name="excelPoloMode"]:checked');
    return checked ? checked.value : 'sheet_name';
  }

  function openExcelWizardModal(fileName) {
    dom.excelModalSubtitle.textContent = `Arquivo "${fileName}" — ${state.parsedExcelSheets.length} aba(s) analisada(s).`;
    renderExcelWizardSheets();
    renderExcelWizardPreview();
    dom.excelModalBackdrop.classList.remove('hidden');
    dom.excelModalBackdrop.setAttribute('aria-hidden', 'false');
  }

  function closeExcelWizardModal() {
    dom.excelModalBackdrop.classList.add('hidden');
    dom.excelModalBackdrop.setAttribute('aria-hidden', 'true');
    state.parsedExcelSheets = [];
  }

  function renderExcelWizardSheets() {
    dom.excelSheetsList.innerHTML = state.parsedExcelSheets
      .map(
        (sheet, idx) => `
        <label class="sheet-check-card">
          <div class="sheet-check-left">
            <input
              type="checkbox"
              data-sheet-idx="${idx}"
              ${sheet.selected ? 'checked' : ''}
              ${sheet.records.length === 0 ? 'disabled' : ''}
            />
            <strong title="${escapeHTML(sheet.sheetName)}">${escapeHTML(sheet.sheetName)}</strong>
          </div>
          <span class="sheet-count-pill">${sheet.records.length} unid.</span>
        </label>
      `
      )
      .join('');
  }

  function renderExcelWizardPreview() {
    const poloMode = getSelectedExcelPoloMode();
    const activeRecords = [];

    state.parsedExcelSheets.forEach((sheet) => {
      if (!sheet.selected) return;
      sheet.records.forEach((rec) => {
        let targetUnitCat = rec.explicitUnitCat || '';
        let targetPolo = rec.explicitPolo || '';
        if (poloMode === 'sheet_name') {
          targetPolo = rec.explicitPolo || sheet.sheetName;
          if (isCategoryName(targetPolo)) {
            targetUnitCat = targetUnitCat || matchStandardCategory(targetPolo);
            targetPolo = '';
          }
        } else if (poloMode === 'sheet_category') {
          targetUnitCat = rec.explicitUnitCat || resolveStandardUnitCategoryName(sheet.sheetName);
        }
        activeRecords.push({ ...rec, resolvedUnitCat: targetUnitCat, resolvedPolo: targetPolo });
      });
    });

    dom.excelPreviewLabel.textContent = `Pré-visualização (${activeRecords.length} unidades prontas nas abas marcadas):`;
    dom.btnConfirmExcelImport.textContent =
      activeRecords.length > 0
        ? `Importar ${activeRecords.length} Unidade(s)`
        : 'Selecione ao menos 1 aba';
    dom.btnConfirmExcelImport.disabled = activeRecords.length === 0;

    if (activeRecords.length === 0) {
      dom.excelPreviewBody.innerHTML = `
        <tr><td colspan="9" style="text-align:center;color:var(--text-muted);padding:1.2rem;">Marque pelo menos uma aba com registros para importar.</td></tr>
      `;
      return;
    }

    dom.excelPreviewBody.innerHTML = activeRecords
      .slice(0, 40)
      .map(
        (r) => `
        <tr>
          <td><strong>${escapeHTML(r.resolvedUnitCat || 'Sem Categoria')}</strong></td>
          <td><strong>${escapeHTML(r.resolvedPolo || 'Sem Polo')}</strong></td>
          <td>${escapeHTML(r.name)}</td>
          <td>${escapeHTML(r.phone)}</td>
          <td>${escapeHTML(r.phoneSecondary || '—')}</td>
          <td>${escapeHTML(formatRamaisText(r.ramais) || '—')}</td>
          <td>${escapeHTML(r.role || '—')}</td>
          <td>${escapeHTML(r.company || '—')}</td>
          <td>${escapeHTML([r.location, r.email].filter(Boolean).join(' · ') || '—')}</td>
        </tr>
      `
      )
      .join('');
  }

  function confirmExcelMultiSheetImport() {
    const poloMode = getSelectedExcelPoloMode();
    let importedUnits = 0;
    let createdPolos = 0;
    let createdCats = 0;

    state.parsedExcelSheets.forEach((sheet) => {
      if (!sheet.selected) return;

      sheet.records.forEach((rec, idx) => {
        let targetUnitCat =
          poloMode === 'sheet_category'
            ? resolveStandardUnitCategoryName(rec.explicitUnitCat || sheet.sheetName || '')
            : resolveStandardUnitCategoryName(rec.explicitUnitCat || '');

        let targetPolo =
          poloMode === 'sheet_name'
            ? (rec.explicitPolo || sheet.sheetName || '').trim()
            : (rec.explicitPolo || '').trim();
        if (targetPolo && isCategoryName(targetPolo)) {
          targetUnitCat = targetUnitCat || matchStandardCategory(targetPolo);
          targetPolo = '';
        }

        if (targetUnitCat && !findUnitCategory(targetUnitCat)) {
          state.unitCategories.push({
            id: targetUnitCat,
            name: targetUnitCat,
            description: `Importada da planilha`,
            color: pickHarmoniousGroupColor(state.unitCategories.length + createdCats),
          });
          createdCats++;
        }

        if (targetPolo && !findGroup(targetPolo)) {
          state.groups.push({
            id: targetPolo,
            name: targetPolo,
            description: `Localidade importada da aba "${sheet.sheetName}"`,
            color: pickHarmoniousGroupColor(state.groups.length + createdPolos),
          });
          createdPolos++;
        }

        state.contacts.push({
          id: 'xl-' + Date.now() + '-' + importedUnits + '-' + Math.random().toString(36).slice(2, 6),
          name: rec.name,
          unitCategory: targetUnitCat,
          category: targetPolo,
          phone: rec.phone,
          phoneSecondary: rec.phoneSecondary,
          ramais: rec.ramais || [],
          role: rec.role,
          company: rec.company,
          email: rec.email,
          location: rec.location,
          birthDay: null,
          birthMonth: null,
          notes: rec.notes,
          avatarUrl: '',
          favorite: Boolean(rec.favorite),
          createdAt: Date.now() - idx,
        });
        importedUnits++;
      });
    });

    if (importedUnits > 0) {
      saveUnitCategories();
      saveGroups();
      saveContacts();
      closeExcelWizardModal();
      renderAll();
      showToast(
        createdPolos > 0
          ? `${importedUnits} unidades e ${createdPolos} Polos importados do Excel!`
          : `${importedUnits} unidades importadas com sucesso!`,
        'success'
      );
    }
  }

  /* ==========================================================================
     Export Multi-Tab Excel (.xlsx), Template (.xlsx), CSV & JSON
     ========================================================================== */
  function sanitizeExcelSheetName(name, usedNames) {
    let base = String(name || 'Polo')
      .replace(/[:\\/?*\[\]]/g, ' ')
      .trim()
      .slice(0, 28);
    if (!base) base = 'Polo';
    let candidate = base;
    let counter = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      candidate = `${base.slice(0, 24)} (${counter++})`;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  function mapContactToRowObject(c) {
    return {
      'Unidade Escolar / Nome': c.name || '',
      'Categoria': c.unitCategory || 'Sem Categoria',
      'Polo (Localidade)': c.category || 'Sem Polo',
      'Telefone Principal / WhatsApp': c.phone || '',
      'Telefone Secretaria / Fixo': c.phoneSecondary || '',
      'Ramais': formatRamaisText(c.ramais, '; ') || '',
      'Diretor(a) / Gestor / Cargo': c.role || '',
      'Código INEP / Etapa / Setor': c.company || '',
      'E-mail Institucional': c.email || '',
      'Endereço / Bairro': c.location || '',
      'Aniversário':
        c.birthDay && c.birthMonth
          ? `${String(c.birthDay).padStart(2, '0')}/${String(c.birthMonth).padStart(2, '0')}`
          : '',
      'Prioritária': c.favorite ? 'Sim' : 'Não',
      'Turnos / Observações': c.notes || '',
    };
  }

  function exportMultiSheetXLSX() {
    if (state.contacts.length === 0) {
      showToast('Cadastre ou importe unidades antes de exportar.', 'warning');
      return;
    }
    if (typeof XLSX === 'undefined') {
      exportToCSV();
      return;
    }

    const wb = XLSX.utils.book_new();
    const usedSheetNames = new Set();

    // 1. General Sheet with ALL units
    const allSorted = [...state.contacts].sort((a, b) =>
      normalizeText(a.name).localeCompare(normalizeText(b.name), 'pt-BR')
    );
    const wsGeneral = XLSX.utils.json_to_sheet(allSorted.map(mapContactToRowObject));
    XLSX.utils.book_append_sheet(wb, wsGeneral, sanitizeExcelSheetName('Lista Geral', usedSheetNames));

    // 2. Separate Tab for each populated Categoria (Fundamental, Infantil, Rural, SEMECEL, Externo...)
    state.unitCategories.forEach((cat) => {
      const unitsInCat = allSorted.filter(
        (c) => !isContactUncategorized(c) && c.unitCategory.toLowerCase() === cat.id.toLowerCase()
      );
      if (unitsInCat.length > 0) {
        const wsCat = XLSX.utils.json_to_sheet(unitsInCat.map(mapContactToRowObject));
        XLSX.utils.book_append_sheet(wb, wsCat, sanitizeExcelSheetName('Cat - ' + cat.name, usedSheetNames));
      }
    });

    // 3. Separate Tab for each Polo (Localidade)
    state.groups.forEach((grp) => {
      const unitsInPolo = allSorted.filter(
        (c) => !isContactUngrouped(c) && c.category.toLowerCase() === grp.id.toLowerCase()
      );
      if (unitsInPolo.length > 0) {
        const wsPolo = XLSX.utils.json_to_sheet(unitsInPolo.map(mapContactToRowObject));
        XLSX.utils.book_append_sheet(wb, wsPolo, sanitizeExcelSheetName(grp.name, usedSheetNames));
      }
    });

    // 3. Ungrouped Tab if any
    const ungrouped = allSorted.filter(isContactUngrouped);
    if (ungrouped.length > 0) {
      const wsUngrouped = XLSX.utils.json_to_sheet(ungrouped.map(mapContactToRowObject));
      XLSX.utils.book_append_sheet(wb, wsUngrouped, sanitizeExcelSheetName('Sem Polo', usedSheetNames));
    }

    const dateSlug = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `formagenda-polos-e-unidades-${dateSlug}.xlsx`);
    showToast('Planilha Excel (.xlsx) exportada com abas separadas por Polo!', 'success');
  }

  function downloadTemplateXLSX() {
    if (typeof XLSX === 'undefined') {
      showToast('Biblioteca XLSX indisponível offline.', 'warning');
      return;
    }
    const wb = XLSX.utils.book_new();
    const sampleHeaders = [
      {
        'Unidade Escolar / Nome': 'EMEF Exemplo 01',
        'Categoria': 'Fundamental',
        'Polo (Localidade)': 'Polo 01 - Centro',
        'Telefone Principal / WhatsApp': '(11) 99999-0000',
        'Telefone Secretaria / Fixo': '(11) 3333-0000',
        'Ramais': '201 (Secretaria); 204 (Direção)',
        'Diretor(a) / Gestor / Cargo': 'Dir. Nome do Gestor',
        'Código INEP / Etapa / Setor': 'INEP 00000000 - Ensino Fundamental',
        'E-mail Institucional': 'escola@educacao.gov.br',
        'Endereço / Bairro': 'Rua Exemplo, 100 - Centro',
        'Turnos / Observações': 'Matutino e Vespertino',
      },
    ];

    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sampleHeaders), 'Polo 01');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sampleHeaders), 'Polo 02');
    XLSX.writeFile(wb, 'modelo-importacao-unidades-por-abas.xlsx');
    showToast('Modelo Excel (.xlsx) com abas baixado!', 'success');
  }

  function downloadBlob(content, filename, mimeType) {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  }

  function exportToCSV() {
    if (state.contacts.length === 0) {
      showToast('Não há unidades cadastradas para exportar.', 'warning');
      return;
    }
    const headers = [
      'Unidade Escolar / Nome',
      'Categoria',
      'Polo (Localidade)',
      'Telefone Principal',
      'Telefone Secretaria / Fixo',
      'Ramais',
      'Diretor(a) / Cargo',
      'INEP / Etapa / Setor',
      'E-mail Institucional',
      'Endereco / Bairro',
      'Dia Aniversario',
      'Mes Aniversario',
      'Observacoes',
      'Prioritaria',
    ];
    const esc = (v) => {
      const s = v === null || v === undefined ? '' : String(v);
      return /[";,\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };
    const rows = state.contacts.map((c) =>
      [
        c.name,
        c.unitCategory || 'Sem Categoria',
        c.category || 'Sem Polo',
        c.phone,
        c.phoneSecondary || '',
        formatRamaisText(c.ramais, '; ') || '',
        c.role || '',
        c.company || '',
        c.email || '',
        c.location || '',
        c.birthDay || '',
        c.birthMonth || '',
        c.notes || '',
        c.favorite ? 'Sim' : 'Não',
      ]
        .map(esc)
        .join(';')
    );
    const dateSlug = new Date().toISOString().slice(0, 10);
    downloadBlob('\uFEFF' + [headers.join(';'), ...rows].join('\r\n'), `formagenda-unidades-${dateSlug}.csv`, 'text/csv;charset=utf-8');
    showToast('Arquivo CSV exportado!', 'success');
  }

  function exportToJSON() {
    if (state.contacts.length === 0 && state.groups.length === 0) {
      showToast('Agenda vazia para backup.', 'warning');
      return;
    }
    const dateSlug = new Date().toISOString().slice(0, 10);
    downloadBlob(
      JSON.stringify({ version: '4.0', exportedAt: new Date().toISOString(), unitCategories: state.unitCategories, groups: state.groups, contacts: state.contacts }, null, 2),
      `formagenda-backup-${dateSlug}.json`,
      'application/json;charset=utf-8'
    );
    showToast('Backup JSON completo baixado!', 'success');
  }

  function importFromJSONText(jsonText) {
    try {
      const parsed = JSON.parse(jsonText);
      const list = Array.isArray(parsed) ? parsed : Array.isArray(parsed.contacts) ? parsed.contacts : [];
      const incomingUnitCats = parsed.unitCategories || [];
      if (Array.isArray(incomingUnitCats)) {
        incomingUnitCats.forEach((uc) => {
          if (uc && uc.id && !findUnitCategory(uc.id)) {
            state.unitCategories.push({
              id: String(uc.id).trim(),
              name: String(uc.name || uc.id).trim(),
              description: uc.description || '',
              color: uc.color || '#2563eb',
            });
          }
        });
      }
      const incomingGroups = parsed.groups || [];
      let addedG = 0;

      if (Array.isArray(incomingGroups)) {
        incomingGroups.forEach((g) => {
          if (g && g.id && !findGroup(g.id)) {
            state.groups.push({
              id: String(g.id).trim(),
              name: String(g.name || g.id).trim(),
              description: g.description || '',
              color: g.color || pickHarmoniousGroupColor(state.groups.length),
            });
            addedG++;
          }
        });
      }

      let addedC = 0;
      list.forEach((item, idx) => {
        if (!item || !item.name) return;
        const cat = item.category ? String(item.category).trim() : '';
        if (cat && !findGroup(cat)) {
          state.groups.push({ id: cat, name: cat, description: '', color: pickHarmoniousGroupColor(state.groups.length) });
          addedG++;
        }
        state.contacts.unshift({
          id: 'imp-j-' + Date.now() + '-' + idx + '-' + Math.random().toString(36).slice(2, 5),
          name: String(item.name).trim(),
          phone: item.phone ? formatBrazilianPhone(item.phone) || item.phone : 'Não informado',
          phoneSecondary: formatBrazilianPhone(item.phoneSecondary || ''),
          ramais: normalizeRamais(item.ramais || item.extensions),
          email: item.email || '',
          company: item.company || '',
          role: item.role || '',
          unitCategory: resolveStandardUnitCategoryName(item.unitCategory || ''),
          category: item.polo !== undefined ? String(item.polo || '').trim() : cat,
          birthDay: item.birthDay ? Number(item.birthDay) : null,
          birthMonth: item.birthMonth ? Number(item.birthMonth) : null,
          location: item.location || '',
          notes: item.notes || '',
          avatarUrl: item.avatarUrl || '',
          favorite: Boolean(item.favorite),
          createdAt: Date.now() + idx,
        });
        addedC++;
      });

      saveUnitCategories();
      saveGroups();
      saveContacts();
      renderAll();
      showToast(`Backup importado (${addedC} unidades)!`, 'success');
    } catch (_) {
      showToast('Arquivo JSON inválido.', 'danger');
    }
  }

  /* ==========================================================================
     Detailed General PDF Report Generator (Every Detail Specified!)
     ========================================================================== */
  function sanitizePdfText(str) {
    if (!str) return '—';
    return String(str)
      .replace(/[—–]/g, '-')
      .replace(/·/g, '|')
      .replace(/[^\x09\x0A\x0D\x20-\xFF]/g, '')
      .trim() || '—';
  }

  function getPdfReportData() {
    const scope = dom.pdfScopeSelect.value; // 'all' | 'filtered'
    const grouping = dom.pdfGroupingSelect.value; // 'by_polo' | 'alphabetical'
    const layoutEl = document.querySelector('input[name="pdfLayoutMode"]:checked');
    const layout = layoutEl ? layoutEl.value : 'detailed_cards';
    const title = dom.pdfTitleInput.value.trim() || 'Relatório Geral de Unidades Escolares';

    const baseList =
      scope === 'filtered'
        ? [...getFilteredAndSortedContacts()]
        : [...state.contacts].sort((a, b) =>
            normalizeText(a.name).localeCompare(normalizeText(b.name), 'pt-BR')
          );

    const sections = [];
    if (grouping === 'by_polo') {
      const poloNames = state.groups.map((g) => g.id);
      poloNames.forEach((pid) => {
        const items = baseList
          .filter((c) => !isContactUngrouped(c) && c.category.toLowerCase() === pid.toLowerCase())
          .sort((a, b) => normalizeText(a.name).localeCompare(normalizeText(b.name), 'pt-BR'));
        if (items.length > 0) {
          sections.push({ title: `Polo (Localidade): ${pid}`, items });
        }
      });

      const ungroupedItems = baseList
        .filter((c) => isContactUngrouped(c))
        .sort((a, b) => normalizeText(a.name).localeCompare(normalizeText(b.name), 'pt-BR'));
      if (ungroupedItems.length > 0) {
        sections.push({ title: 'Sem Polo (Localidade Não Vinculada)', items: ungroupedItems });
      }
    } else if (grouping === 'by_category') {
      state.unitCategories.forEach((cat) => {
        const items = baseList
          .filter((c) => !isContactUncategorized(c) && c.unitCategory.toLowerCase() === cat.id.toLowerCase())
          .sort((a, b) => normalizeText(a.name).localeCompare(normalizeText(b.name), 'pt-BR'));
        if (items.length > 0) {
          sections.push({ title: `Categoria: ${cat.name}`, items });
        }
      });

      const uncatItems = baseList
        .filter((c) => isContactUncategorized(c))
        .sort((a, b) => normalizeText(a.name).localeCompare(normalizeText(b.name), 'pt-BR'));
      if (uncatItems.length > 0) {
        sections.push({ title: 'Unidades Sem Categoria Definida', items: uncatItems });
      }
    } else {
      sections.push({
        title: 'Relação Geral em Ordem Alfabética',
        items: [...baseList].sort((a, b) =>
          normalizeText(a.name).localeCompare(normalizeText(b.name), 'pt-BR')
        ),
      });
    }

    return { title, baseList, sections, layout, grouping };
  }

  function updatePdfSummaryBanner() {
    const filteredCount = getFilteredAndSortedContacts().length;
    const totalCount = state.contacts.length;
    const targetCount = dom.pdfScopeSelect.value === 'filtered' ? filteredCount : totalCount;
    dom.pdfSummaryCountText.textContent =
      targetCount === 0
        ? 'Atenção: não há unidades selecionadas para este escopo.'
        : `O documento PDF incluirá todos os detalhes de ${targetCount} unidade(s) escolar(es).`;
  }

  function openPdfModal(forceScope = null) {
    if (state.contacts.length === 0) {
      showToast('Cadastre ou importe unidades escolares antes de gerar a lista em PDF.', 'warning');
      return;
    }
    if (forceScope) {
      dom.pdfScopeSelect.value = forceScope;
    } else {
      dom.pdfScopeSelect.value = hasActiveFilters() ? 'filtered' : 'all';
    }
    updatePdfSummaryBanner();
    dom.pdfModalBackdrop.classList.remove('hidden');
    dom.pdfModalBackdrop.setAttribute('aria-hidden', 'false');
  }

  function closePdfModal() {
    dom.pdfModalBackdrop.classList.add('hidden');
    dom.pdfModalBackdrop.setAttribute('aria-hidden', 'true');
  }

  function generateDirectPdfDownload() {
    const { title, baseList, sections, layout } = getPdfReportData();
    if (baseList.length === 0) {
      showToast('Nenhuma unidade disponível para incluir no PDF.', 'warning');
      return;
    }

    // Fallback to Print Report if jsPDF wasn't loaded (offline)
    if (!window.jspdf || !window.jspdf.jsPDF) {
      openPrintableReportWindow();
      return;
    }

    const { jsPDF } = window.jspdf;
    const isLandscape = layout === 'landscape_table';
    const doc = new jsPDF({
      orientation: isLandscape ? 'landscape' : 'portrait',
      unit: 'mm',
      format: 'a4',
    });

    const pageWidth = doc.internal.pageSize.getWidth();
    const pageHeight = doc.internal.pageSize.getHeight();
    const nowStr = new Date().toLocaleString('pt-BR');

    // Institutional Header Banner
    doc.setFillColor(79, 70, 229);
    doc.rect(0, 0, pageWidth, 24, 'F');
    doc.setTextColor(255, 255, 255);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(14);
    doc.text(sanitizePdfText(title), 14, 11);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    doc.text(
      sanitizePdfText(
        `Emitido em: ${nowStr}   |   Total listado: ${baseList.length} unidade(s)   |   Polos cadastrados: ${state.groups.length}`
      ),
      14,
      18
    );

    let cursorY = 31;

    if (isLandscape && typeof doc.autoTable === 'function') {
      sections.forEach((sec) => {
        if (cursorY > pageHeight - 30) {
          doc.addPage();
          cursorY = 16;
        }
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(11);
        doc.setTextColor(30, 41, 59);
        doc.text(
          sanitizePdfText(`${sec.title} (${sec.items.length})`),
          14,
          cursorY
        );
        cursorY += 3;

        const bodyRows = sec.items.map((c, idx) => [
          String(idx + 1),
          sanitizePdfText(c.name + (c.favorite ? ' [Prioritaria]' : '')),
          sanitizePdfText(c.unitCategory || 'Sem Categoria'),
          sanitizePdfText(c.category || 'Sem Polo'),
          sanitizePdfText(c.phone),
          sanitizePdfText(c.phoneSecondary || '-'),
          sanitizePdfText(formatRamaisText(c.ramais, ', ') || '-'),
          sanitizePdfText([c.role, c.company].filter(Boolean).join(' / ')),
          sanitizePdfText([c.email, c.location].filter(Boolean).join(' | ')),
          sanitizePdfText(c.notes || '-'),
        ]);

        doc.autoTable({
          startY: cursorY,
          head: [['#', 'Unidade / Contato', 'Categoria', 'Polo (Localidade)', 'Principal / WhatsApp', 'Fixo / Sec.', 'Ramais', 'Direcao / INEP', 'E-mail / Endereco', 'Observacoes']],
          body: bodyRows,
          styles: { fontSize: 7.2, cellPadding: 2, overflow: 'linebreak' },
          headStyles: { fillColor: [79, 70, 229], textColor: 255, fontStyle: 'bold' },
          alternateRowStyles: { fillColor: [248, 250, 252] },
          margin: { left: 14, right: 14 },
        });

        cursorY = doc.lastAutoTable.finalY + 8;
      });
    } else {
      // Detailed Individual School Specification Sheets ("Ficha Completa Especificando Cada Detalhe")
      sections.forEach((sec) => {
        if (cursorY > pageHeight - 35) {
          doc.addPage();
          cursorY = 16;
        }

        // Section Polo Header Bar
        doc.setFillColor(226, 232, 240);
        doc.roundedRect(14, cursorY - 5, pageWidth - 28, 8, 1.5, 1.5, 'F');
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(10.5);
        doc.setTextColor(15, 23, 42);
        doc.text(
          sanitizePdfText(`${sec.title.toUpperCase()} — ${sec.items.length} UNIDADE(S)`),
          17,
          cursorY + 0.5
        );
        cursorY += 8;

        sec.items.forEach((c, idx) => {
          const bdayStr =
            c.birthDay && c.birthMonth
              ? `${String(c.birthDay).padStart(2, '0')}/${String(c.birthMonth).padStart(2, '0')}`
              : 'Nao informado';

          const ramaisStr = formatRamaisText(c.ramais, ', ') || 'Nao possui / Nao informado';
          const ramaisLines = doc.splitTextToSize(
            `Ramais: ${sanitizePdfText(ramaisStr)}   |   E-mail: ${sanitizePdfText(c.email || 'Nao informado')}`,
            pageWidth - 36
          );
          const notesLines = doc.splitTextToSize(
            `Turnos / Observacoes: ${sanitizePdfText(c.notes || 'Sem observacoes adicionais')}`,
            pageWidth - 36
          );
          const addrLines = doc.splitTextToSize(
            `Endereco / Bairro: ${sanitizePdfText(c.location || 'Nao informado')}`,
            pageWidth - 36
          );

          const cardHeight =
            36 +
            (ramaisLines.length - 1) * 4 +
            (notesLines.length - 1) * 4 +
            (addrLines.length - 1) * 4;

          if (cursorY + cardHeight > pageHeight - 16) {
            doc.addPage();
            cursorY = 16;
          }

          // Card border
          doc.setDrawColor(203, 213, 225);
          doc.setFillColor(255, 255, 255);
          doc.roundedRect(14, cursorY, pageWidth - 28, cardHeight, 2, 2, 'FD');

          let innerY = cursorY + 5.5;

          // Title line
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(10);
          doc.setTextColor(79, 70, 229);
          const priorityTag = c.favorite ? '  [PRIORITARIA]' : '';
          doc.text(
            sanitizePdfText(`${idx + 1}. ${c.name}${priorityTag}`),
            18,
            innerY
          );

          doc.setFont('helvetica', 'bold');
          doc.setFontSize(8.2);
          doc.setTextColor(71, 85, 105);
          const poloAndCatLabel = sanitizePdfText(`Categoria: ${c.unitCategory || 'Sem Categoria'}   |   Polo: ${c.category || 'Sem Polo'}`);
          doc.text(poloAndCatLabel, pageWidth - 18 - doc.getTextWidth(poloAndCatLabel), innerY);

          innerY += 5.2;
          doc.setFont('helvetica', 'normal');
          doc.setFontSize(8.5);
          doc.setTextColor(30, 41, 59);

          // Row 1: Phones
          doc.text(
            sanitizePdfText(
              `Tel. Principal/WhatsApp: ${c.phone || 'Nao informado'}   |   Fixo/Secretaria: ${c.phoneSecondary || 'Nao informado'}`
            ),
            18,
            innerY
          );

          innerY += 4.6;
          // Row 2: Ramais & Email
          doc.text(ramaisLines, 18, innerY);
          innerY += ramaisLines.length * 4.2 + 0.5;

          // Row 3: Director/Role, INEP/Sector & Birthday
          doc.text(
            sanitizePdfText(
              `Direcao/Responsavel: ${c.role || 'Nao informado'}   |   INEP/Etapa/Setor: ${c.company || 'Nao informado'}   |   Aniversario: ${bdayStr}`
            ),
            18,
            innerY
          );

          innerY += 4.6;
          // Row 4: Full Address
          doc.text(addrLines, 18, innerY);
          innerY += addrLines.length * 4.2 + 0.5;

          // Row 5: Full Notes / Shifts
          doc.setTextColor(71, 85, 105);
          doc.text(notesLines, 18, innerY);

          cursorY += cardHeight + 4;
        });

        cursorY += 3;
      });
    }

    // Page Footers
    const pageCount = doc.internal.getNumberOfPages();
    for (let p = 1; p <= pageCount; p++) {
      doc.setPage(p);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8);
      doc.setTextColor(148, 163, 184);
      doc.text(
        `FormAgenda — Lista Geral Detalhada de Unidades Escolares | Pagina ${p} de ${pageCount}`,
        14,
        pageHeight - 7
      );
    }

    const dateSlug = new Date().toISOString().slice(0, 10);
    doc.save(`lista-geral-unidades-escolares-${dateSlug}.pdf`);
    closePdfModal();
    showToast('Lista Geral Detalhada em PDF baixada com sucesso!', 'success');
  }

  function openPrintableReportWindow() {
    const { title, baseList, sections } = getPdfReportData();
    if (baseList.length === 0) {
      showToast('Nenhuma unidade disponível para impressão.', 'warning');
      return;
    }

    const nowStr = new Date().toLocaleString('pt-BR');
    const sectionsHtml = sections
      .map(
        (sec) => `
        <div class="polo-block">
          <h2 class="polo-title">${escapeHTML(sec.title)} <span>(${sec.items.length} unidade${sec.items.length === 1 ? '' : 's'})</span></h2>
          ${sec.items
            .map((c, i) => {
              const bday =
                c.birthDay && c.birthMonth
                  ? `${String(c.birthDay).padStart(2, '0')}/${String(c.birthMonth).padStart(2, '0')}`
                  : 'Não informado';
              return `
              <div class="unit-card">
                <div class="unit-head">
                  <strong>${i + 1}. ${escapeHTML(c.name)} ${c.favorite ? '<em class="prio">★ Prioritária</em>' : ''}</strong>
                  <span class="polo-pill">Categoria: ${escapeHTML(c.unitCategory || 'Sem Categoria')} · Polo: ${escapeHTML(c.category || 'Sem Polo')}</span>
                </div>
                <div class="unit-grid">
                  <div><b>Tel. Principal / WhatsApp:</b> ${escapeHTML(c.phone || 'Não informado')}</div>
                  <div><b>Fixo / Secretaria:</b> ${escapeHTML(c.phoneSecondary || 'Não informado')}</div>
                  <div><b>Ramais:</b> ${escapeHTML(formatRamaisText(c.ramais, ' · ') || 'Não informado')}</div>
                  <div><b>E-mail Institucional:</b> ${escapeHTML(c.email || 'Não informado')}</div>
                  <div><b>Direção / Responsável:</b> ${escapeHTML(c.role || 'Não informado')}</div>
                  <div><b>Código INEP / Setor:</b> ${escapeHTML(c.company || 'Não informado')}</div>
                </div>
                <div class="unit-line"><b>Aniversário:</b> ${escapeHTML(bday)}</div>
                <div class="unit-line"><b>Endereço / Bairro:</b> ${escapeHTML(c.location || 'Não informado')}</div>
                <div class="unit-line"><b>Turnos / Observações:</b> ${escapeHTML(c.notes || 'Sem observações registradas')}</div>
              </div>
            `;
            })
            .join('')}
        </div>
      `
      )
      .join('');

    const win = window.open('', '_blank');
    if (!win) {
      showToast('Permita pop-ups no navegador ou clique em "Baixar Arquivo PDF (.pdf)".', 'warning');
      return;
    }

    win.document.write(`<!DOCTYPE html>
      <html lang="pt-BR">
      <head>
        <meta charset="UTF-8" />
        <title>${escapeHTML(title)}</title>
        <style>
          body { font-family: Arial, Helvetica, sans-serif; color: #0f172a; margin: 24px; font-size: 12px; line-height: 1.45; }
          .report-header { border-bottom: 3px solid #4f46e5; padding-bottom: 12px; margin-bottom: 18px; display: flex; justify-content: space-between; align-items: flex-end; }
          .report-header h1 { margin: 0; font-size: 18px; color: #1e1b4b; }
          .report-header p { margin: 4px 0 0; color: #475569; font-size: 11px; }
          .polo-block { margin-bottom: 20px; }
          .polo-title { background: #eef2ff; color: #312e81; padding: 7px 12px; border-left: 4px solid #4f46e5; font-size: 13px; margin: 0 0 10px; }
          .polo-title span { font-weight: normal; color: #475569; }
          .unit-card { border: 1px solid #cbd5e1; border-radius: 6px; padding: 10px 12px; margin-bottom: 9px; page-break-inside: avoid; }
          .unit-head { display: flex; justify-content: space-between; border-bottom: 1px solid #e2e8f0; padding-bottom: 5px; margin-bottom: 6px; font-size: 13px; }
          .polo-pill { font-size: 11px; font-weight: bold; color: #4f46e5; }
          .prio { font-style: normal; color: #d97706; font-size: 11px; margin-left: 6px; }
          .unit-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 4px 16px; margin-bottom: 4px; }
          .unit-line { margin-top: 3px; color: #334155; }
          @media print { .no-print { display: none; } body { margin: 10mm; } }
        </style>
      </head>
      <body>
        <div class="no-print" style="margin-bottom:14px;text-align:right;">
          <button onclick="window.print()" style="background:#4f46e5;color:#fff;border:none;padding:8px 16px;border-radius:6px;font-weight:bold;cursor:pointer;">Imprimir / Salvar em PDF</button>
        </div>
        <div class="report-header">
          <div>
            <h1>${escapeHTML(title)}</h1>
            <p>Total listado: <strong>${baseList.length}</strong> unidade(s) escolar(es) · Polos: <strong>${state.groups.length}</strong></p>
          </div>
          <p>Emitido em ${escapeHTML(nowStr)}</p>
        </div>
        ${sectionsHtml}
      </body>
      </html>`);
    win.document.close();
    closePdfModal();
  }

  /* ==========================================================================
     Delete Confirmation, Favorite & Copy Helpers
     ========================================================================== */
  function openConfirmModal({ title, description, confirmLabel = 'Sim, Excluir', onConfirm }) {
    dom.confirmModalTitle.textContent = title;
    dom.confirmModalDesc.textContent = description;
    dom.btnAcceptConfirm.textContent = confirmLabel;
    state.pendingConfirmCallback = onConfirm;
    dom.confirmModalBackdrop.classList.remove('hidden');
    dom.confirmModalBackdrop.setAttribute('aria-hidden', 'false');
  }

  function closeConfirmModal() {
    dom.confirmModalBackdrop.classList.add('hidden');
    dom.confirmModalBackdrop.setAttribute('aria-hidden', 'true');
    state.pendingConfirmCallback = null;
  }

  function requestDeleteContact(contactId) {
    const contact = state.contacts.find((c) => c.id === contactId);
    if (!contact) return;

    openConfirmModal({
      title: 'Excluir Unidade Escolar / Contato',
      description: `Tem certeza que deseja excluir "${contact.name}" do sistema? Esta ação não pode ser desfeita.`,
      confirmLabel: 'Sim, Excluir',
      onConfirm: () => {
        state.contacts = state.contacts.filter((c) => c.id !== contactId);
        state.selectedContactIds.delete(contactId);
        saveContacts();
        renderAll();
        showToast(`"${contact.name}" foi excluída.`, 'danger');
      },
    });
  }

  function toggleFavoriteContact(contactId) {
    const contact = state.contacts.find((c) => c.id === contactId);
    if (!contact) return;
    contact.favorite = !contact.favorite;
    saveContacts();
    renderAll();
    showToast(
      contact.favorite
        ? `★ "${contact.name}" marcada como prioritária!`
        : `"${contact.name}" removida das prioritárias.`,
      'info'
    );
  }

  async function handleCopyText(buttonEl, textToCopy, label = 'Dado') {
    if (!textToCopy) return;
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(textToCopy);
      } else {
        const tempInput = document.createElement('textarea');
        tempInput.value = textToCopy;
        document.body.appendChild(tempInput);
        tempInput.select();
        document.execCommand('copy');
        tempInput.remove();
      }

      const span = buttonEl.querySelector('span');
      const originalText = span ? span.textContent : 'Copiar';
      buttonEl.classList.add('copied');
      if (span) span.textContent = 'Copiado!';
      showToast(`${label} copiado: ${textToCopy}`, 'success');

      setTimeout(() => {
        buttonEl.classList.remove('copied');
        if (span) span.textContent = originalText;
      }, 1600);
    } catch (_) {
      showToast('Não foi possível copiar automaticamente.', 'warning');
    }
  }

  /* ==========================================================================
     Event Bindings
     ========================================================================== */
  
  /* ==========================================================================
     Modo Consulta & Compartilhamento de Link (Somente Leitura)
     ========================================================================== */
  function openContactViewModal(contactId) {
    const contact = state.contacts.find((c) => c.id === contactId);
    if (!contact) return;

    const modal = document.getElementById('modalContactViewBackdrop');
    if (!modal) return;

    const nameEl = document.getElementById('viewModalName');
    const tagsEl = document.getElementById('viewModalBadges');
    const bodyEl = document.getElementById('viewModalBody');

    const catMeta = getUnitCategoryMeta(contact.unitCategory);
    const poloMeta = getGroupMeta(contact.category);
    const telDigits = cleanPhoneDigits(contact.phone);
    const hasValidDigits = telDigits.length >= 8;
    const waUrl = buildWhatsAppUrl(contact.phone);

    if (nameEl) {
      nameEl.textContent = contact.name;
    }

    if (tagsEl) {
      tagsEl.innerHTML = `
        <span class="inline-polo-wrap is-static" style="background-color:${hexToRgba(catMeta.color, 0.15)};color:${catMeta.color};font-weight:700;">
          <span class="inline-polo-dot" style="background-color:${catMeta.color}"></span>
          🏷️ ${escapeHTML(catMeta.name)}
        </span>
        <span class="inline-polo-wrap is-static" style="background-color:${hexToRgba(poloMeta.color, 0.15)};color:${poloMeta.color};font-weight:700;">
          <span class="inline-polo-dot" style="background-color:${poloMeta.color}"></span>
          📍 ${escapeHTML(poloMeta.name)}
        </span>
        ${contact.contactType === 'person' ? '<span class="badge-person-tag" style="margin-left:0;">👤 Pessoa</span>' : ''}
      `;
    }

    const ramaisList = normalizeRamais(contact.ramais);

    if (bodyEl) {
      bodyEl.innerHTML = `
        <div class="detail-view-grid">
          <div class="detail-view-item">
            <div class="detail-view-label">Telefone Principal / Contato</div>
            <div class="detail-view-val" style="display:flex;align-items:center;justify-content:space-between;gap:0.5rem;flex-wrap:wrap;">
              <span>${escapeHTML(contact.phone || 'Não informado')}</span>
              ${hasValidDigits ? `
                <div style="display:flex;gap:0.35rem;">
                  <button type="button" class="btn-copy-inline" data-action="copy" data-copy="${escapeHTML(contact.phone)}" data-label="Telefone">Copiar</button>
                  <a href="${waUrl}" target="_blank" rel="noopener noreferrer" class="btn-action-pill btn-whatsapp" style="padding:0.2rem 0.5rem;font-size:0.75rem;">WhatsApp</a>
                  <a href="tel:${telDigits}" class="btn-action-pill btn-call" style="padding:0.2rem 0.5rem;font-size:0.75rem;">Ligar</a>
                </div>
              ` : ''}
            </div>
            ${contact.phoneSecondary ? `<div style="font-size:0.78rem;color:var(--text-muted);margin-top:0.25rem;">Secundário: <strong>${escapeHTML(contact.phoneSecondary)}</strong></div>` : ''}
          </div>

          <div class="detail-view-item">
            <div class="detail-view-label">Ramais da Unidade / Setores</div>
            <div class="detail-view-val">
              ${ramaisList.length > 0 ? buildRamaisBadgesHTML(contact) : '<span style="color:var(--text-muted);font-weight:400;font-size:0.85rem;">Nenhum ramal registrado</span>'}
            </div>
          </div>

          <div class="detail-view-item">
            <div class="detail-view-label">Direção / Responsável / Cargo</div>
            <div class="detail-view-val">${escapeHTML(contact.role || 'Não informado')}</div>
          </div>

          <div class="detail-view-item">
            <div class="detail-view-label">Código INEP / Setor / Órgão</div>
            <div class="detail-view-val">${escapeHTML(contact.company || 'Não informado')}</div>
          </div>

          <div class="detail-view-item">
            <div class="detail-view-label">E-mail Institucional</div>
            <div class="detail-view-val" style="display:flex;align-items:center;justify-content:space-between;gap:0.5rem;">
              <span style="font-size:0.85rem;">${contact.email ? `<a href="mailto:${escapeHTML(contact.email)}" style="color:var(--primary);text-decoration:underline;">${escapeHTML(contact.email)}</a>` : 'Não informado'}</span>
              ${contact.email ? `<button type="button" class="btn-copy-inline" data-action="copy" data-copy="${escapeHTML(contact.email)}" data-label="E-mail">Copiar</button>` : ''}
            </div>
          </div>

          <div class="detail-view-item">
            <div class="detail-view-label">Endereço / Bairro / Localidade</div>
            <div class="detail-view-val" style="font-size:0.88rem;">${escapeHTML(contact.location || 'Não informado')}</div>
          </div>
        </div>

        ${contact.notes ? `
          <div class="detail-view-item" style="margin-top:1rem;">
            <div class="detail-view-label">Turnos / Informações / Observações</div>
            <div class="detail-view-val" style="font-size:0.85rem;font-weight:400;line-height:1.5;">${escapeHTML(contact.notes)}</div>
          </div>
        ` : ''}
      `;
    }

    modal.classList.remove('hidden');
    modal.setAttribute('aria-hidden', 'false');
  }

  function closeContactViewModal() {
    const modal = document.getElementById('modalContactViewBackdrop');
    if (modal) {
      modal.classList.add('hidden');
      modal.setAttribute('aria-hidden', 'true');
    }
  }

  async function openShareModal() {
    const modal = document.getElementById('modalShareBackdrop');
    if (!modal) return;

    const netInput = document.getElementById('shareNetworkLinkInput');
    const localInput = document.getElementById('shareLocalLinkInput');

    const origin = window.location.origin && window.location.origin !== 'null' ? window.location.origin : 'http://localhost:3333';
    const pathname = window.location.pathname || '/';
    const localUrl = `${origin}${pathname}?modo=consulta`;

    if (localInput) localInput.value = localUrl;
    if (netInput) netInput.value = localUrl;

    // Try fetching network IP from server.js /api/info
    try {
      const res = await fetch('/api/info');
      if (res.ok) {
        const info = await res.json();
        if (info.ip && info.port) {
          const netUrl = `http://${info.ip}:${info.port}/?modo=consulta`;
          if (netInput) netInput.value = netUrl;
          if (localInput) localInput.value = `http://localhost:${info.port}/?modo=consulta`;
        }
      }
    } catch (_) {}

    modal.classList.remove('hidden');
    modal.setAttribute('aria-hidden', 'false');
  }

  function closeShareModal() {
    const modal = document.getElementById('modalShareBackdrop');
    if (modal) {
      modal.classList.add('hidden');
      modal.setAttribute('aria-hidden', 'true');
    }
  }

  function exportStandaloneConsultationHTML() {
    try {
      showToast('Gerando arquivo web completo para consulta...', 'info');
      // Clone current HTML document and set it to open in modo=consulta automatically
      let htmlContent = document.documentElement.outerHTML;
      // Inject auto-consulta script before </head>
      const autoScript = '<' + 'script>' +
        'try {' +
        '  if (!window.location.search.includes("modo=consulta")) {' +
        '    window.__EDUAGENDA_FORCE_READONLY__ = true;' +
        '  }' +
        '} catch(_) {}' +
        '<' + '/script>';
      htmlContent = htmlContent.replace('</head>', autoScript + '\n</head>');
      
      const blob = new Blob([htmlContent], { type: 'text/html;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `Agenda_SEMECEL_Consulta_${new Date().toISOString().slice(0, 10)}.html`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(a.href);
      showToast('Arquivo web de consulta baixado com sucesso! Pode enviar no WhatsApp/E-mail.', 'success');
    } catch (err) {
      console.error(err);
      showToast('Erro ao exportar arquivo de consulta: ' + err.message, 'danger');
    }
  }

  function bindEvents() {
    // Login & Theme
    dom.loginForm.addEventListener('submit', handleLoginSubmit);
    dom.btnLoginThemeToggle.addEventListener('click', toggleTheme);
    dom.btnThemeToggle.addEventListener('click', toggleTheme);

    dom.btnToggleLoginPass.addEventListener('click', () => {
      const isPass = dom.loginPassword.type === 'password';
      dom.loginPassword.type = isPass ? 'text' : 'password';
    });

    // Admin Dropdown & Credentials Modal
    dom.btnAdminMenuToggle.addEventListener('click', (e) => {
      e.stopPropagation();
      dom.adminDropdownMenu.classList.toggle('hidden');
      dom.exportDropdownMenu.classList.add('hidden');
    });

    dom.btnOpenAdminSettings.addEventListener('click', openAdminSettingsModal);
    dom.btnLogout.addEventListener('click', handleLogout);
    dom.btnCloseAdminModal.addEventListener('click', closeAdminSettingsModal);
    dom.btnCancelAdminModal.addEventListener('click', closeAdminSettingsModal);
    dom.adminModalBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.adminModalBackdrop) closeAdminSettingsModal();
    });
    dom.adminSettingsForm.addEventListener('submit', handleAdminSettingsSubmit);

    // Header Actions
    dom.btnHeaderNewGroup.addEventListener('click', () => openGroupModal(null, false));
    dom.btnSectionNewGroup.addEventListener('click', () => openGroupModal(null, false));
    dom.btnNewContact.addEventListener('click', () => openContactDrawer(null));
    dom.btnEmptyAdd.addEventListener('click', () => openContactDrawer(null));
    dom.btnOpenPdfModal.addEventListener('click', () => openPdfModal(null));
    dom.btnPdfCurrentGroup.addEventListener('click', () => openPdfModal('filtered'));

    // Export Dropdown
    dom.btnExportToggle.addEventListener('click', (e) => {
      e.stopPropagation();
      dom.exportDropdownMenu.classList.toggle('hidden');
      dom.adminDropdownMenu.classList.add('hidden');
    });

    document.addEventListener('click', (e) => {
      if (!dom.exportDropdownWrapper.contains(e.target)) {
        dom.exportDropdownMenu.classList.add('hidden');
      }
      if (!dom.adminDropdownWrapper.contains(e.target)) {
        dom.adminDropdownMenu.classList.add('hidden');
      }
    });

    dom.btnExportXLSX.addEventListener('click', () => {
      dom.exportDropdownMenu.classList.add('hidden');
      exportMultiSheetXLSX();
    });
    dom.btnExportCSV.addEventListener('click', () => {
      dom.exportDropdownMenu.classList.add('hidden');
      exportToCSV();
    });
    dom.btnExportJSON.addEventListener('click', () => {
      dom.exportDropdownMenu.classList.add('hidden');
      exportToJSON();
    });
    dom.btnDownloadTemplateXLSX.addEventListener('click', () => {
      dom.exportDropdownMenu.classList.add('hidden');
      downloadTemplateXLSX();
    });

    // File Import (.xlsx, .xls, .ods, .csv, .json)
    dom.fileImportInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      const lower = file.name.toLowerCase();

      if (lower.endsWith('.json')) {
        const reader = new FileReader();
        reader.onload = (ev) => {
          importFromJSONText(String(ev.target.result || ''));
          dom.fileImportInput.value = '';
        };
        reader.readAsText(file, 'UTF-8');
      } else {
        // Use SheetJS ArrayBuffer reader for .xlsx, .xls, .ods AND .csv!
        const reader = new FileReader();
        reader.onload = (ev) => {
          handleWorkbookArrayBuffer(ev.target.result, file.name);
          dom.fileImportInput.value = '';
        };
        reader.readAsArrayBuffer(file);
      }
    });

    // Multi-Tab Excel Wizard Events
    dom.btnCloseExcelModal.addEventListener('click', closeExcelWizardModal);
    dom.btnCancelExcelModal.addEventListener('click', closeExcelWizardModal);
    dom.excelModalBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.excelModalBackdrop) closeExcelWizardModal();
    });

    dom.excelSheetsList.addEventListener('change', (e) => {
      const cb = e.target.closest('input[data-sheet-idx]');
      if (!cb) return;
      const idx = Number(cb.getAttribute('data-sheet-idx'));
      if (state.parsedExcelSheets[idx]) {
        state.parsedExcelSheets[idx].selected = cb.checked;
        renderExcelWizardPreview();
      }
    });

    dom.btnToggleAllSheets.addEventListener('click', () => {
      const nonEmpty = state.parsedExcelSheets.filter((s) => s.records.length > 0);
      const allChecked = nonEmpty.every((s) => s.selected);
      nonEmpty.forEach((s) => {
        s.selected = !allChecked;
      });
      renderExcelWizardSheets();
      renderExcelWizardPreview();
    });

    document.querySelectorAll('input[name="excelPoloMode"]').forEach((radio) => {
      radio.addEventListener('change', renderExcelWizardPreview);
    });

    dom.btnConfirmExcelImport.addEventListener('click', confirmExcelMultiSheetImport);

    // PDF Modal Events
    dom.btnClosePdfModal.addEventListener('click', closePdfModal);
    dom.btnCancelPdfModal.addEventListener('click', closePdfModal);
    dom.pdfModalBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.pdfModalBackdrop) closePdfModal();
    });
    dom.pdfScopeSelect.addEventListener('change', updatePdfSummaryBanner);
    dom.btnDownloadPdfDirect.addEventListener('click', generateDirectPdfDownload);
    dom.btnPrintPdfReport.addEventListener('click', openPrintableReportWindow);

    // Top 4 Clickable KPI Dashboards
    dom.statCardTotal.addEventListener('click', resetAllFilters);

    dom.statCardFavorites.addEventListener('click', () => {
      if (state.selectedUnitCategory !== 'ALL') {
        state.selectedUnitCategory = 'ALL';
        renderAll();
        return;
      }
      const next = !state.onlyFavorites;
      state.onlyFavorites = next;
      state.onlyBirthdaysThisMonth = false;
      dom.btnFilterFavorites.classList.toggle('active', next);
      dom.btnFilterFavorites.setAttribute('aria-pressed', String(next));
      renderAll();
    });

    dom.statCardTopGroup.addEventListener('click', () => {
      if (state.selectedCategory !== 'ALL') {
        // Clear active Polo filter
        state.selectedCategory = 'ALL';
        renderAll();
        showToast('Filtro de Polo removido. Exibindo todos os Polos.', 'info');
      } else {
        // Smoothly scroll down to Polos board so the user can pick any Polo
        const board = document.getElementById('groupsBoardGrid') || document.querySelector('.groups-section');
        if (board) {
          if (state.groupsBoardCollapsed) {
            state.groupsBoardCollapsed = false;
            savePreferences();
            renderGroupsBoard();
          }
          board.scrollIntoView({ behavior: 'smooth', block: 'center' });
          showToast('Clique em qualquer um dos 8 Polos abaixo para filtrar.', 'info');
        }
      }
    });

    if (dom.statCardBirthdays) {
      dom.statCardBirthdays.addEventListener('click', () => {
        const next = !state.onlyBirthdaysThisMonth;
        state.onlyBirthdaysThisMonth = next;
        state.onlyFavorites = false;
        dom.btnFilterFavorites.classList.remove('active');
        renderAll();
      });
    }

    // Contact Type Switcher Listeners
    if (dom.quickContactTypeSelect) {
      dom.quickContactTypeSelect.addEventListener('change', (e) => {
        state.selectedContactType = e.target.value;
        renderAll();
      });
    }

    document.querySelectorAll('input[name="contactTypeRadio"]').forEach((radio) => {
      radio.addEventListener('change', (e) => {
        updateContactFormTypeUI(e.target.value);
      });
    });

    // Categorias Bar & Modal Events
    dom.btnOpenNewUnitCatModal.addEventListener('click', () => openUnitCatModal(null));
    dom.btnCloseUnitCatModal.addEventListener('click', closeUnitCatModal);
    dom.btnCancelUnitCatModal.addEventListener('click', closeUnitCatModal);
    dom.unitCatModalBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.unitCatModalBackdrop) closeUnitCatModal();
    });
    dom.unitCatForm.addEventListener('submit', handleUnitCatFormSubmit);
    dom.btnDeleteUnitCatModal.addEventListener('click', requestDeleteCurrentModalUnitCategory);

    dom.unitCategoriesBar.addEventListener('click', (e) => {
      const editBtn = e.target.closest('[data-unitcat-edit]');
      if (editBtn) {
        e.stopPropagation();
        openUnitCatModal(editBtn.getAttribute('data-unitcat-edit'));
        return;
      }
      const chip = e.target.closest('[data-unitcat-select]');
      if (chip) {
        const cid = chip.getAttribute('data-unitcat-select');
        if (cid === 'ALL') {
          state.selectedUnitCategory = 'ALL';
          renderAll();
          showToast('Exibindo todas as Categorias.', 'info');
        } else {
          const willSelect = state.selectedUnitCategory.toLowerCase() !== cid.toLowerCase();
          state.selectedUnitCategory = willSelect ? cid : 'ALL';
          renderAll();
          if (willSelect) {
            const meta = getUnitCategoryMeta(cid);
            showToast(`Filtrado por Categoria: ${meta.name}`, 'info');
          } else {
            showToast('Filtro de Categoria removido.', 'info');
          }
        }
      }
    });

    // Polos Board Events
    dom.btnToggleGroupsBoard.addEventListener('click', () => {
      state.groupsBoardCollapsed = !state.groupsBoardCollapsed;
      savePreferences();
      renderGroupsBoard();
    });

    dom.groupsBoardGrid.addEventListener('click', (e) => {
      const actionBtn = e.target.closest('[data-group-action]');
      if (actionBtn) {
        e.stopPropagation();
        const act = actionBtn.getAttribute('data-group-action');
        const gid = actionBtn.getAttribute('data-group-id');
        if (act === 'add-contact') openContactDrawer(null, gid);
        else if (act === 'edit-group') openGroupModal(gid, false);
        else if (act === 'edit-ungrouped') openGroupModal(UNGROUPED_ID, false);
        return;
      }
      const card = e.target.closest('[data-group-select]');
      if (card) {
        const gid = card.getAttribute('data-group-select');
        const willSelect = state.selectedCategory.toLowerCase() !== gid.toLowerCase();
        state.selectedCategory = willSelect ? gid : 'ALL';
        renderAll();
        if (willSelect) {
          const meta = getGroupMeta(gid);
          showToast(`Filtrado pelo Polo: ${meta.name}`, 'info');
        } else {
          showToast('Filtro de Polo removido. Exibindo todos.', 'info');
        }
      }
    });

    // Active Polo Banner
    dom.btnAddContactInGroup.addEventListener('click', () => {
      const target =
        state.selectedCategory !== 'ALL' && state.selectedCategory !== UNGROUPED_ID
          ? state.selectedCategory
          : '';
      openContactDrawer(null, target);
    });
    dom.btnAssignExistingToGroup.addEventListener('click', openAssignContactsModal);
    dom.btnEmptyAssignExisting.addEventListener('click', openAssignContactsModal);
    dom.btnEditActiveGroup.addEventListener('click', () => {
      if (state.selectedCategory !== 'ALL' && state.selectedCategory !== UNGROUPED_ID) {
        openGroupModal(state.selectedCategory, false);
      }
    });
    dom.btnDeleteActiveGroup.addEventListener('click', () => {
      if (state.selectedCategory !== 'ALL' && state.selectedCategory !== UNGROUPED_ID) {
        requestDeleteGroup(state.selectedCategory);
      }
    });
    dom.btnExitActiveGroup.addEventListener('click', () => {
      state.selectedCategory = 'ALL';
      renderAll();
    });

    // Controls Bar
    dom.quickUnitTypeFilterSelect.addEventListener('change', (e) => {
      state.selectedUnitCategory = e.target.value;
      renderAll();
    });

    dom.quickGroupFilterSelect.addEventListener('change', (e) => {
      state.selectedCategory = e.target.value;
      renderAll();
    });

    dom.searchInput.addEventListener('input', (e) => {
      state.searchQuery = e.target.value;
      dom.btnClearSearch.classList.toggle('hidden', state.searchQuery.trim() === '');
      renderSummaryMetrics();
      renderContacts();
    });

    dom.btnClearSearch.addEventListener('click', () => {
      state.searchQuery = '';
      dom.searchInput.value = '';
      dom.btnClearSearch.classList.add('hidden');
      dom.searchInput.focus();
      renderSummaryMetrics();
      renderContacts();
    });

    dom.btnFilterFavorites.addEventListener('click', () => {
      state.onlyFavorites = !state.onlyFavorites;
      dom.btnFilterFavorites.classList.toggle('active', state.onlyFavorites);
      dom.btnFilterFavorites.setAttribute('aria-pressed', String(state.onlyFavorites));
      renderAll();
    });

    dom.sortSelect.addEventListener('change', (e) => {
      state.sortBy = e.target.value;
      savePreferences();
      renderContacts();
    });

    dom.btnViewGrid.addEventListener('click', () => setViewMode('grid'));
    dom.btnViewList.addEventListener('click', () => setViewMode('list'));
    dom.btnResetFilters.addEventListener('click', resetAllFilters);
    dom.btnEmptyReset.addEventListener('click', resetAllFilters);

    // Bulk Selection & Floating Bulk Move Bar
    dom.chkSelectAllVisible.addEventListener('change', (e) => {
      const visible = getFilteredAndSortedContacts();
      visible.forEach((c) => {
        if (e.target.checked) state.selectedContactIds.add(c.id);
        else state.selectedContactIds.delete(c.id);
      });
      renderContacts();
    });

    dom.btnBulkUnitCatConfirm.addEventListener('click', handleBulkUnitCatConfirm);
    dom.btnBulkMoveConfirm.addEventListener('click', handleBulkMoveConfirm);
    dom.btnBulkCreateAndMove.addEventListener('click', () => openGroupModal(null, true));
    dom.btnBulkClearSelection.addEventListener('click', () => {
      state.selectedContactIds.clear();
      renderContacts();
    });

    // Delegated Viewport Events (Buttons, Checkboxes & 1-Click Inline Move-to-Polo)
    const handleViewportClick = (e) => {
      const btn = e.target.closest('[data-action]');
      if (btn) {
        const act = btn.getAttribute('data-action');
        const id = btn.getAttribute('data-id');

        if (act === 'copy') {
          handleCopyText(btn, btn.getAttribute('data-copy'), btn.getAttribute('data-label') || 'Dado');
          return;
        }
        if (state.isReadOnly) return;

        if (act === 'toggle-fav') toggleFavoriteContact(id);
        else if (act === 'edit') openContactDrawer(id);
        else if (act === 'delete') requestDeleteContact(id);
        return;
      }

      if (state.isReadOnly) {
        if (e.target.closest('a, button, select, input, label')) return;
        const cardOrRow = e.target.closest('[data-id]');
        if (cardOrRow) {
          openContactViewModal(cardOrRow.getAttribute('data-id'));
        }
      }
    };

    const handleViewportChange = (e) => {
      // 1-Click Inline Change Categoria Select
      const unitCatSelect = e.target.closest('select[data-inline-unitcat-id]');
      if (unitCatSelect) {
        const cid = unitCatSelect.getAttribute('data-inline-unitcat-id');
        handleInlineUnitCatChange(cid, unitCatSelect.value);
        return;
      }

      // 1-Click Inline Move to Polo (Localidade) Select
      const poloSelect = e.target.closest('select[data-inline-move-id]');
      if (poloSelect) {
        const cid = poloSelect.getAttribute('data-inline-move-id');
        handleInlineMovePoloChange(cid, poloSelect.value);
        return;
      }

      // Multi-select Checkbox
      const chk = e.target.closest('input[data-select-id]');
      if (chk) {
        const cid = chk.getAttribute('data-select-id');
        if (chk.checked) state.selectedContactIds.add(cid);
        else state.selectedContactIds.delete(cid);
        renderContacts();
      }
    };

    dom.contactsGrid.addEventListener('click', handleViewportClick);
    dom.contactsTableBody.addEventListener('click', handleViewportClick);
    dom.contactsGrid.addEventListener('change', handleViewportChange);
    dom.contactsTableBody.addEventListener('change', handleViewportChange);

    // Polo Modal Events
    dom.btnCloseGroupModal.addEventListener('click', closeGroupModal);
    dom.btnCancelGroupModal.addEventListener('click', closeGroupModal);
    dom.groupModalBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.groupModalBackdrop) closeGroupModal();
    });
    dom.groupColorSwatches.addEventListener('click', (e) => {
      const sw = e.target.closest('.color-swatch');
      if (sw) selectGroupSwatch(sw.getAttribute('data-color'));
    });
    dom.groupCustomColor.addEventListener('input', (e) => selectGroupSwatch(e.target.value));
    dom.groupForm.addEventListener('submit', handleGroupFormSubmit);

    // Assign Modal Events
    dom.btnCloseAssignModal.addEventListener('click', closeAssignContactsModal);
    dom.btnCancelAssignModal.addEventListener('click', closeAssignContactsModal);
    dom.assignModalBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.assignModalBackdrop) closeAssignContactsModal();
    });
    dom.assignSearchInput.addEventListener('input', renderAssignContactsList);
    dom.assignContactsList.addEventListener('change', (e) => {
      const cb = e.target.closest('input[data-assign-id]');
      if (!cb) return;
      const cid = cb.getAttribute('data-assign-id');
      if (cb.checked) state.assignSelectedIds.add(cid);
      else state.assignSelectedIds.delete(cid);
      const cnt = state.assignSelectedIds.size;
      dom.btnConfirmAssignModal.textContent =
        cnt > 0 ? `Mover p/ este Polo (${cnt})` : 'Mover p/ este Polo';
    });
    dom.btnSelectAllAssign.addEventListener('click', () => {
      const boxes = Array.from(dom.assignContactsList.querySelectorAll('input[data-assign-id]'));
      if (boxes.length === 0) return;
      const allChecked = boxes.every((b) => b.checked);
      boxes.forEach((b) => {
        const cid = b.getAttribute('data-assign-id');
        b.checked = !allChecked;
        if (!allChecked) state.assignSelectedIds.add(cid);
        else state.assignSelectedIds.delete(cid);
      });
      const cnt = state.assignSelectedIds.size;
      dom.btnConfirmAssignModal.textContent =
        cnt > 0 ? `Mover p/ este Polo (${cnt})` : 'Mover p/ este Polo';
    });
    dom.btnConfirmAssignModal.addEventListener('click', handleConfirmAssignContacts);

    // Contact Drawer Events
    dom.btnCloseDrawer.addEventListener('click', closeContactDrawer);
    dom.btnCancelDrawer.addEventListener('click', closeContactDrawer);
    dom.contactDrawerBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.contactDrawerBackdrop) closeContactDrawer();
    });
    dom.contactPhone.addEventListener('input', (e) => {
      const digits = e.target.value.replace(/\D/g, '');
      const shouldAutoDDD = digits.length >= 8 && !digits.startsWith('66');
      e.target.value = formatBrazilianPhone(e.target.value, shouldAutoDDD);
    });
    dom.contactPhone.addEventListener('blur', (e) => {
      e.target.value = formatBrazilianPhone(e.target.value, true);
    });
    dom.contactPhoneSecondary.addEventListener('input', (e) => {
      const digits = e.target.value.replace(/\D/g, '');
      const shouldAutoDDD = digits.length >= 8 && !digits.startsWith('66');
      e.target.value = formatBrazilianPhone(e.target.value, shouldAutoDDD);
    });
    dom.contactPhoneSecondary.addEventListener('blur', (e) => {
      e.target.value = formatBrazilianPhone(e.target.value, true);
    });

    // Extensions (Ramais) Builder Events
    dom.btnAddExtension.addEventListener('click', handleAddExtensionToForm);
    const handleExtEnterKey = (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        handleAddExtensionToForm();
      }
    };
    dom.extNumberInput.addEventListener('keydown', handleExtEnterKey);
    dom.extSectorInput.addEventListener('keydown', handleExtEnterKey);

    dom.extensionsListContainer.addEventListener('click', (e) => {
      const remBtn = e.target.closest('[data-remove-ext-idx]');
      if (!remBtn) return;
      const idx = Number(remBtn.getAttribute('data-remove-ext-idx'));
      if (!Number.isNaN(idx)) {
        state.formExtensions.splice(idx, 1);
        renderFormExtensions();
      }
    });

    dom.contactName.addEventListener('input', updateFormAvatarPreview);
    dom.contactAvatarUrl.addEventListener('input', updateFormAvatarPreview);

    dom.btnToggleInlineUnitCat.addEventListener('click', () => {
      const hidden = dom.newUnitCatCreator.classList.toggle('hidden');
      if (!hidden) dom.newUnitCatNameInput.focus();
    });
    dom.btnCancelInlineUnitCat.addEventListener('click', () => {
      dom.newUnitCatCreator.classList.add('hidden');
      dom.newUnitCatNameInput.value = '';
    });
    dom.btnSaveInlineUnitCat.addEventListener('click', handleSaveInlineUnitCat);
    dom.newUnitCatNameInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        handleSaveInlineUnitCat();
      }
    });

    dom.btnToggleInlineGroup.addEventListener('click', () => {
      const hidden = dom.newTagCreator.classList.toggle('hidden');
      if (!hidden) dom.newTagNameInput.focus();
    });
    dom.btnCancelNewTag.addEventListener('click', () => {
      dom.newTagCreator.classList.add('hidden');
      dom.newTagNameInput.value = '';
    });
    dom.btnSaveNewTag.addEventListener('click', handleSaveInlineGroup);
    dom.newTagNameInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        handleSaveInlineGroup();
      }
    });

    dom.contactForm.addEventListener('submit', (e) => {
      e.preventDefault();
      saveContactFromForm(false);
    });
    dom.btnSaveAndNew.addEventListener('click', () => saveContactFromForm(true));

    // Confirm Modal
    dom.btnCancelConfirm.addEventListener('click', closeConfirmModal);
    dom.confirmModalBackdrop.addEventListener('click', (e) => {
      if (e.target === dom.confirmModalBackdrop) closeConfirmModal();
    });
    dom.btnAcceptConfirm.addEventListener('click', () => {
      if (typeof state.pendingConfirmCallback === 'function') {
        state.pendingConfirmCallback();
      }
      closeConfirmModal();
    });

    // Keyboard Shortcuts
    
    // Share Modal & Consultation Events
    const btnShare = document.getElementById('btnShareModal');
    if (btnShare) btnShare.addEventListener('click', openShareModal);

    const btnCloseShare1 = document.getElementById('btnCloseShareModal');
    if (btnCloseShare1) btnCloseShare1.addEventListener('click', closeShareModal);

    const btnCloseShare2 = document.getElementById('btnCloseShareModal2');
    if (btnCloseShare2) btnCloseShare2.addEventListener('click', closeShareModal);

    const shareBackdrop = document.getElementById('modalShareBackdrop');
    if (shareBackdrop) {
      shareBackdrop.addEventListener('click', (e) => {
        if (e.target === shareBackdrop) closeShareModal();
      });
    }

    const btnCopyNet = document.getElementById('btnCopyNetworkLink');
    if (btnCopyNet) {
      btnCopyNet.addEventListener('click', () => {
        const inp = document.getElementById('shareNetworkLinkInput');
        if (inp && inp.value) {
          navigator.clipboard.writeText(inp.value).then(() => {
            showToast('Link de consulta copiado! Pode colar no WhatsApp ou e-mail.', 'success');
          }).catch(() => {
            inp.select();
            document.execCommand('copy');
            showToast('Link selecionado e copiado!', 'success');
          });
        }
      });
    }

    const btnCopyLoc = document.getElementById('btnCopyLocalLink');
    if (btnCopyLoc) {
      btnCopyLoc.addEventListener('click', () => {
        const inp = document.getElementById('shareLocalLinkInput');
        if (inp && inp.value) {
          navigator.clipboard.writeText(inp.value).then(() => {
            showToast('Link local copiado!', 'success');
          });
        }
      });
    }

    const btnExportWeb = document.getElementById('btnExportStandaloneWeb');
    if (btnExportWeb) btnExportWeb.addEventListener('click', exportStandaloneConsultationHTML);

    const btnReadPdf = document.getElementById('btnReadOnlyPdf');
    if (btnReadPdf) btnReadPdf.addEventListener('click', () => openPdfModal(null));

    // Contact View Modal Events
    const btnCloseView = document.getElementById('btnCloseViewModal');
    if (btnCloseView) btnCloseView.addEventListener('click', closeContactViewModal);

    const btnCloseView2 = document.getElementById('btnCloseViewModal2');
    if (btnCloseView2) btnCloseView2.addEventListener('click', closeContactViewModal);

    const viewBackdrop = document.getElementById('modalContactViewBackdrop');
    if (viewBackdrop) {
      viewBackdrop.addEventListener('click', (e) => {
        const copyBtn = e.target.closest('[data-action="copy"]');
        if (copyBtn) {
          handleCopyText(copyBtn, copyBtn.getAttribute('data-copy'), copyBtn.getAttribute('data-label') || 'Dado');
          return;
        }
        if (e.target === viewBackdrop) closeContactViewModal();
      });
    }

    document.addEventListener('keydown', (e) => {
      if (!state.isAuthenticated) return;
      if (e.key === 'Escape') {
        if (!dom.confirmModalBackdrop.classList.contains('hidden')) closeConfirmModal();
        else if (!dom.excelModalBackdrop.classList.contains('hidden')) closeExcelWizardModal();
        else if (!dom.pdfModalBackdrop.classList.contains('hidden')) closePdfModal();
        else if (!dom.adminModalBackdrop.classList.contains('hidden')) closeAdminSettingsModal();
        else if (!dom.assignModalBackdrop.classList.contains('hidden')) closeAssignContactsModal();
        else if (!dom.unitCatModalBackdrop.classList.contains('hidden')) closeUnitCatModal();
        else if (!dom.groupModalBackdrop.classList.contains('hidden')) closeGroupModal();
        else if (!dom.contactDrawerBackdrop.classList.contains('hidden')) closeContactDrawer();
      } else if (
        e.key === '/' &&
        document.activeElement &&
        !['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement.tagName)
      ) {
        e.preventDefault();
        dom.searchInput.focus();
      }
    });
  }

  /* ==========================================================================
     Initialize Application
     ========================================================================== */
  function init() {
    try {
            loadFromStorage();
      applyTheme();
      if (dom.sortSelect) dom.sortSelect.value = state.sortBy;
      if (dom.btnViewGrid) dom.btnViewGrid.classList.toggle('active', state.viewMode === 'grid');
      if (dom.btnViewList) dom.btnViewList.classList.toggle('active', state.viewMode === 'list');
      bindEvents();
      updateAuthVisibility();
      setTimeout(loadOptionalExternalLibs, 120);
    } catch (err) {
      console.error('Erro crítico na inicialização:', err);
      const banner = document.getElementById('emergencyRecoveryBox');
      const detail = document.getElementById('emergencyErrorDetail');
      if (banner) banner.style.display = 'flex';
      if (detail) detail.textContent = err && err.message ? err.message : String(err);
    }
  }

  init();
  pullFromCloud();
  initCloudListener();
})();
