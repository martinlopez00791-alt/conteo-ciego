// Generado por scripts/generar_app_conteo.py desde datos/catalogo.xlsx (formato_conteo).
// No editar a mano.
const CATALOGO_VERSION = '59beb53a';
const ADMIN_PIN_HASH = 'ad00915076576e5f5326b139722713f0e79aa9ec43b0d0220851a26a4e69c709';
const CATALOGO = {
 "sucursales": [
  "Valle Alto",
  "Conquista",
  "Humaya",
  "Alturas del Sur",
  "Esplanada",
  "Los Ángeles",
  "Sendero",
  "Guadalupe",
  "Sanalona",
  "Universitarios",
  "Valles Españoles"
 ],
 "productos": [
  {
   "n": 1,
   "codigo": "30169",
   "producto": "Queso para pizza",
   "area": "Lácteos",
   "unidad": "kg",
   "como": "Pesar en báscula. Bolsa cerrada = 2 kg; las abiertas se pesan",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 2.0
   }
  },
  {
   "n": 2,
   "codigo": "55475",
   "producto": "Queso Fud (Chicago y Ultra)",
   "area": "Lácteos",
   "unidad": "kg",
   "como": "Bolsa cerrada = 2.27 kg; las abiertas se pesan",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 2.27
   }
  },
  {
   "n": 3,
   "codigo": "27231",
   "producto": "Orilla de queso",
   "area": "Lácteos",
   "unidad": "kg",
   "como": "Pesar en báscula",
   "entero": false,
   "envase": null
  },
  {
   "n": 4,
   "codigo": "26941",
   "producto": "Philadelphia",
   "area": "Lácteos",
   "unidad": "kg",
   "como": "Caja cerrada = 1.9 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "caja",
    "cantidad": 1.9
   }
  },
  {
   "n": 5,
   "codigo": "26931",
   "producto": "Peperoni",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Bolsa cerrada = 5.6 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 5.6
   }
  },
  {
   "n": 6,
   "codigo": "26930",
   "producto": "Jamón",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Bolsa cerrada = 1 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 1.0
   }
  },
  {
   "n": 7,
   "codigo": "26933",
   "producto": "Tocino",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Bolsa cerrada = 1 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 1.0
   }
  },
  {
   "n": 8,
   "codigo": "26934",
   "producto": "Chorizo (tiras)",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Pesar en báscula",
   "entero": false,
   "envase": null
  },
  {
   "n": 9,
   "codigo": "26936",
   "producto": "Chilorio",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Cubeta cerrada = 3.65 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "cubeta",
    "cantidad": 3.65
   }
  },
  {
   "n": 10,
   "codigo": "114982",
   "producto": "Salchicha italiana",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Bolsa cerrada = 2.27 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 2.27
   }
  },
  {
   "n": 11,
   "codigo": "30182",
   "producto": "Boneless",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Bolsa cerrada = 2 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 2.0
   }
  },
  {
   "n": 12,
   "codigo": "30176",
   "producto": "Alitas de pollo",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Pesar en báscula",
   "entero": false,
   "envase": null
  },
  {
   "n": 13,
   "codigo": "30178",
   "producto": "Costillas de puerco",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Pesar en báscula",
   "entero": false,
   "envase": null
  },
  {
   "n": 14,
   "codigo": "30170",
   "producto": "Papa en gajo",
   "area": "Carnes",
   "unidad": "kg",
   "como": "Bolsa cerrada = 2.26 kg; la abierta se pesa",
   "entero": false,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 2.26
   }
  },
  {
   "n": 15,
   "codigo": "37322",
   "producto": "Harina Diluvio",
   "area": "Secos",
   "unidad": "kg",
   "como": "Anotar los kg totales (bultos cerrados + abiertos pesados)",
   "entero": false,
   "envase": null
  },
  {
   "n": 16,
   "codigo": "37403",
   "producto": "Aceite",
   "area": "Secos",
   "unidad": "litro",
   "como": "Galón cerrado = 5 L; el abierto se estima en litros",
   "entero": false,
   "envase": {
    "nombre": "galón",
    "cantidad": 5.0
   }
  },
  {
   "n": 17,
   "codigo": "37404",
   "producto": "Azúcar",
   "area": "Secos",
   "unidad": "kg",
   "como": "Paquete = 1 kg; el abierto se pesa",
   "entero": false,
   "envase": {
    "nombre": "paquete",
    "cantidad": 1.0
   }
  },
  {
   "n": 18,
   "codigo": "37405",
   "producto": "Levadura",
   "area": "Secos",
   "unidad": "kg",
   "como": "Paquete = 450 g = 0.45 kg; anotar en kg",
   "entero": false,
   "envase": {
    "nombre": "paquete",
    "cantidad": 0.45
   }
  },
  {
   "n": 19,
   "codigo": "30160",
   "producto": "Puré para pizza (preparado)",
   "area": "Salsas y verduras",
   "unidad": "kg",
   "como": "Pesar el puré ya preparado",
   "entero": false,
   "envase": null
  },
  {
   "n": 20,
   "codigo": "44219",
   "producto": "Puré del Fuerte",
   "area": "Salsas y verduras",
   "unidad": "kg",
   "como": "Producto cerrado, en kg",
   "entero": false,
   "envase": null
  },
  {
   "n": 21,
   "codigo": "113084",
   "producto": "Puré Costeña",
   "area": "Salsas y verduras",
   "unidad": "pieza",
   "como": "Latas o bolsas cerradas",
   "entero": true,
   "envase": null
  },
  {
   "n": 22,
   "codigo": "26937",
   "producto": "Champiñón",
   "area": "Salsas y verduras",
   "unidad": "kg",
   "como": "Pesar en báscula",
   "entero": false,
   "envase": null
  },
  {
   "n": 23,
   "codigo": "26943",
   "producto": "Piña",
   "area": "Salsas y verduras",
   "unidad": "kg",
   "como": "Pesar en báscula",
   "entero": false,
   "envase": null
  },
  {
   "n": 24,
   "codigo": "30164",
   "producto": "Salsa Burriolis (sobre)",
   "area": "Salsas y verduras",
   "unidad": "pieza",
   "como": "Bolsa cerrada = 100 sobres; contar las abiertas. No confundir con aderezo",
   "entero": true,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 100.0
   }
  },
  {
   "n": 25,
   "codigo": "30163",
   "producto": "Aderezo Burriolis (sobre)",
   "area": "Salsas y verduras",
   "unidad": "pieza",
   "como": "Bolsa cerrada = 100 sobres; contar las abiertas. No confundir con salsa",
   "entero": true,
   "envase": {
    "nombre": "bolsa",
    "cantidad": 100.0
   }
  },
  {
   "n": 26,
   "codigo": "30165",
   "producto": "Caja Burriolis 35x35",
   "area": "Empaques",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  },
  {
   "n": 27,
   "codigo": "30166",
   "producto": "Caja 20 rebanadas 46x30",
   "area": "Empaques",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  },
  {
   "n": 28,
   "codigo": "30162",
   "producto": "Caja Burrita 25x25",
   "area": "Empaques",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  },
  {
   "n": 29,
   "codigo": "90467",
   "producto": "Caja Nys 41x41",
   "area": "Empaques",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  },
  {
   "n": 30,
   "codigo": "30167",
   "producto": "Caja 40 rebanadas (Kraft maxi)",
   "area": "Empaques",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  },
  {
   "n": 31,
   "codigo": "55460",
   "producto": "Caja Chicago",
   "area": "Empaques",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  },
  {
   "n": 32,
   "codigo": "30168",
   "producto": "Contenedor 7x7",
   "area": "Empaques",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  },
  {
   "n": 33,
   "codigo": "26945",
   "producto": "Pepsi 2 L",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar botellas",
   "entero": true,
   "envase": null
  },
  {
   "n": 34,
   "codigo": "26946",
   "producto": "Pepsi 600 ml",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar botellas. No confundir con Pepsi Black",
   "entero": true,
   "envase": null
  },
  {
   "n": 35,
   "codigo": "27429",
   "producto": "Manzanita Sol 2 L",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar botellas",
   "entero": true,
   "envase": null
  },
  {
   "n": 36,
   "codigo": "58091",
   "producto": "Manzanita Sol 600 ml",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar botellas",
   "entero": true,
   "envase": null
  },
  {
   "n": 37,
   "codigo": "27432",
   "producto": "Vita Fresa 2 L",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar botellas",
   "entero": true,
   "envase": null
  },
  {
   "n": 38,
   "codigo": "58087",
   "producto": "Vita Fresa 600 ml",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar botellas",
   "entero": true,
   "envase": null
  },
  {
   "n": 39,
   "codigo": "68710",
   "producto": "Agua 600 ml",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar botellas",
   "entero": true,
   "envase": null
  },
  {
   "n": 40,
   "codigo": "120912",
   "producto": "Squishy",
   "area": "Bebidas",
   "unidad": "pieza",
   "como": "Contar piezas",
   "entero": true,
   "envase": null
  }
 ]
};
