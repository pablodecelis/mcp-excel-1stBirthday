# Excel MCP Server - Documento Explicativo

**Asignatura:** Modelos de inteligencia artificial  
**Autor:** Pablo de Celis Belizón  
**Fecha:** 1 Diciembre 2025

---

## 📋 Índice
1. [Uso del Procesamiento del Lenguaje Natural](#1-uso-del-procesamiento-del-lenguaje-natural)
2. [Utilidad del PLN en la aplicación](#2-utilidad-del-pln-en-la-aplicación)
3. [Diseño del sistema](#3-diseño-del-sistema)
4. [Consultas disponibles](#4-consultas-disponibles)
5. [Aplicación desplegada](#5-aplicación-desplegada)
6. [Model Context Protocol (MCP)](#6-model-context-protocol-mcp)
7. [Enlaces de Entrega](#7-enlaces-de-entrega)

---

## 1. Uso del Procesamiento del Lenguaje Natural

### ¿Qué es Excel MCP Server?

**Excel MCP Server** es un servidor MCP que permite a agentes de IA (LLMs) manipular archivos Excel mediante lenguaje natural.

### ¿Cómo utiliza el PLN?

El procesamiento del lenguaje natural se aplica en **dos niveles**:

#### Nivel 1: Interpretación de instrucciones del usuario

El LLM (modelo de lenguaje) recibe instrucciones en lenguaje natural del usuario y las interpreta para determinar:
- **Qué acción** quiere realizar el usuario
- **Qué herramienta MCP** debe invocar
- **Qué parámetros** debe pasar a la herramienta

**Ejemplo de procesamiento:**
```
Usuario: "Muéstrame todos los empleados de Madrid que ganen más de 30000€"

El LLM procesa esta frase y extrae:
  → Acción: consultar datos
  → Tool: consultar_filas
  → Parámetros: file_path="empleados.xlsx", condiciones={"Ciudad": "Madrid", "Salario": ">30000"}
```

#### Nivel 2: Descripciones semánticas de herramientas

Cada herramienta del servidor tiene descripciones en lenguaje natural que el LLM usa para entender su propósito:

```python
def consultar_filas(file_path: str, condiciones: dict = None):
    """
    Consulta filas de un archivo Excel, opcionalmente filtrando por condiciones.
    Equivalente a SELECT * FROM tabla WHERE condiciones.
    Las condiciones son pares clave:valor que deben cumplirse (AND lógico).
    Soporta operadores: >, <, >=, <=, != para comparaciones numéricas.
    """
```

El LLM lee estas descripciones para decidir qué herramienta usar según la intención del usuario.

#### Nivel 3: Generación de respuestas naturales

Una vez obtenidos los resultados, el LLM los transforma en una respuesta comprensible:

```
Resultado JSON: {"filas": [{"Nombre": "Ana", "Ciudad": "Madrid", "Salario": 35000}], "total": 1}

Respuesta del LLM: "Encontré 1 empleado en Madrid con salario superior a 30000€: 
Ana con un salario de 35.000€"
```

---

## 2. Utilidad del PLN en la aplicación

### ¿Por qué es útil usar PLN en este proyecto?

#### 2.1 Elimina la barrera técnica

| Sin PLN | Con PLN |
|---------|---------|
| El usuario necesita conocer Python/pandas | El usuario habla en lenguaje natural |
| Debe escribir código: `df[df['Ciudad']=='Madrid']` | Dice: "Muéstrame los de Madrid" |
| Requiere conocer sintaxis Excel/SQL | No requiere conocimientos técnicos |

#### 2.2 Automatiza tareas repetitivas

Un usuario puede realizar operaciones complejas con una sola instrucción:

```
"Del archivo ventas.xlsx, actualiza el estado a 'Premium' para todos los 
clientes de Madrid con compras mayores a 1000€ y luego muéstrame el resultado"
```

Sin PLN, esto requeriría:
1. Abrir Excel
2. Filtrar por Ciudad = Madrid
3. Filtrar por Compras > 1000
4. Cambiar manualmente cada celda de Estado
5. Guardar el archivo

#### 2.3 Permite encadenar operaciones

El agente puede mantener contexto y realizar múltiples operaciones en secuencia:

```
Usuario: "Crea una tabla de empleados con Nombre, Departamento y Salario"
Usuario: "Añade a Juan del departamento IT con salario 40000"
Usuario: "Añade a María de Marketing con salario 35000"
Usuario: "¿Cuál es el salario promedio?"
```

El LLM entiende el contexto y opera sobre el mismo archivo.

#### 2.4 Accesibilidad universal

- **Usuarios no técnicos** pueden manipular datos sin formación
- **Multiidioma**: el LLM entiende instrucciones en español, inglés, etc.
- **Tolerancia a errores**: entiende variaciones ("borra", "elimina", "quita")

---

## 3. Diseño del sistema

### 3.1 Diagrama de Arquitectura

```mermaid
flowchart TB
    subgraph Usuario
        U[👤 Usuario]
    end
    
    subgraph Cliente MCP
        C[🖥️ Cursor IDE]
        LLM[🧠 LLM - Claude]
    end
    
    subgraph Servidor MCP - Excel MCP Server
        G[🎨 Gradio App]
        subgraph Tools - 12 herramientas
            T1[cargar_tabla]
            T2[crear_tabla_excel]
            T3[añadir_fila_excel]
            T4[añadir_filas_excel]
            T5[fusionar_tablas_excel]
            T6[actualizar_fila_excel]
            T7[actualizar_por_condicion]
            T8[eliminar_fila_excel]
            T9[eliminar_filas_por_condicion]
            T10[consultar_filas]
            T11[obtener_columnas]
            T12[actualizar_excel]
        end
    end
    
    subgraph Datos
        E[(📁 Archivos .xlsx)]
    end
    
    U -->|1. Lenguaje Natural| C
    C -->|2. Prompt| LLM
    LLM -->|3. Tool + Params| G
    G --> Tools
    Tools -->|4. pandas/openpyxl| E
    E -->|5. Datos| Tools
    Tools -->|6. JSON| G
    G -->|7. Response| LLM
    LLM -->|8. Respuesta Natural| C
    C -->|9. Resultado| U
```

### 3.2 Flujo de comunicación

```mermaid
sequenceDiagram
    participant U as Usuario
    participant C as Cursor
    participant LLM as Claude (LLM)
    participant MCP as Excel MCP Server
    participant E as Archivo Excel
    
    U->>C: "Muéstrame los empleados de Madrid"
    C->>LLM: Prompt + Schema de Tools
    LLM->>LLM: Analiza intención (PLN)
    LLM->>MCP: consultar_filas("emp.xlsx", {"Ciudad":"Madrid"})
    MCP->>E: pd.read_excel()
    E-->>MCP: DataFrame
    MCP->>MCP: Filtra filas
    MCP-->>LLM: JSON con resultados
    LLM->>LLM: Genera respuesta natural (PLN)
    LLM-->>C: "Hay 3 empleados en Madrid: ..."
    C-->>U: Muestra respuesta
```

### 3.3 Stack Tecnológico

| Componente | Tecnología | Propósito |
|------------|------------|-----------|
| Framework | Gradio 6.0.1 | Interfaz web + servidor MCP |
| Datos | pandas ≥2.0.0 | Manipulación de DataFrames |
| Excel | openpyxl ≥3.1.0 | Lectura/escritura .xlsx |
| Hosting | Hugging Face Spaces | Despliegue en la nube |
| Cliente MCP | Cursor IDE | Interfaz con el LLM |

---

## 4. Consultas disponibles

El sistema permite realizar **12 tipos de consultas/operaciones** mediante lenguaje natural:

### 4.1 Consultas de lectura (SELECT)

| Consulta en lenguaje natural | Tool MCP |
|------------------------------|----------|
| "Muéstrame las primeras 5 filas del archivo" | `cargar_tabla` |
| "¿Qué columnas tiene la tabla?" | `obtener_columnas` |
| "Busca todos los empleados de Madrid" | `consultar_filas` |
| "Muéstrame los que ganan más de 30000" | `consultar_filas` con operador `>` |

### 4.2 Consultas de escritura (INSERT/UPDATE/DELETE)

| Consulta en lenguaje natural | Tool MCP |
|------------------------------|----------|
| "Crea una tabla con columnas Nombre, Edad, Ciudad" | `crear_tabla_excel` |
| "Añade a Carlos, 28 años, de Madrid" | `añadir_fila_excel` |
| "Añade estos 5 empleados de una vez" | `añadir_filas_excel` |
| "Cambia el salario de la fila 3 a 50000" | `actualizar_fila_excel` |
| "Actualiza el departamento a IT donde Ciudad sea Madrid" | `actualizar_por_condicion` |
| "Elimina la fila 5" | `eliminar_fila_excel` |
| "Borra todos los de Valencia" | `eliminar_filas_por_condicion` |

### 4.3 Operaciones avanzadas

| Consulta en lenguaje natural | Tool MCP |
|------------------------------|----------|
| "Une estas dos tablas de empleados" | `fusionar_tablas_excel` |
| "Guarda los cambios" | `actualizar_excel` |

### 4.4 Ejemplo de sesión completa

```
Usuario: Crea una tabla de productos con Nombre, Precio y Stock
Agente: ✓ Tabla creada en productos.xlsx con columnas [Nombre, Precio, Stock]

Usuario: Añade: Laptop 999€ 50 unidades, Mouse 25€ 200 unidades, Teclado 75€ 150 unidades
Agente: ✓ Añadidas 3 filas a productos.xlsx

Usuario: ¿Cuántos productos tienen stock menor a 100?
Agente: Hay 1 producto con stock menor a 100: Laptop (50 unidades)

Usuario: Actualiza el stock de Laptop a 75
Agente: ✓ Actualizado: Laptop ahora tiene 75 unidades en stock

Usuario: Elimina los productos con precio menor a 50€
Agente: ✓ Eliminado 1 producto: Mouse (25€)
```

---

## 5. Aplicación desplegada

### 5.1 URL de la aplicación

🔗 **https://huggingface.co/spaces/MCP-1st-Birthday/excel-mcp-server**

### 5.2 Estado del despliegue

| Aspecto | Estado |
|---------|--------|
| Plataforma | Hugging Face Spaces |
| Estado | ✅ **Running** |
| Badge MCP | ✅ Activo |
| Endpoint MCP | `/gradio_api/mcp/schema` |

### 5.3 Cómo usar la aplicación

#### Opción A: Interfaz web (Gradio)
1. Acceder a la URL del Space
2. Usar las pestañas para cada operación
3. Subir archivo Excel y ejecutar operaciones

#### Opción B: Como servidor MCP (con Cursor)
1. Abrir Cursor IDE
2. Configurar MCP con el endpoint: `https://huggingface.co/spaces/MCP-1st-Birthday/excel-mcp-server/gradio_api/mcp/schema`
3. Dar instrucciones en lenguaje natural en el chat

---

## 6. Model Context Protocol (MCP)

### ¿Qué es MCP?

**Model Context Protocol (MCP)** es un protocolo abierto de Anthropic que estandariza cómo los LLMs se comunican con herramientas externas.

```
┌─────────────────┐                      ┌─────────────────┐
│   LLM (Claude)  │◄──── MCP Protocol ──►│   MCP Server    │
│                 │      JSON-RPC 2.0    │  (Excel Tools)  │
└─────────────────┘                      └─────────────────┘
```

### ¿Por qué MCP es importante?

| Problema anterior | Solución con MCP |
|-------------------|------------------|
| Cada integración era custom | Protocolo estándar |
| N×M integraciones necesarias | N+M integraciones |
| APIs incompatibles | Interoperabilidad |

### MCP en este proyecto

```python
# Una línea activa el servidor MCP
demo.launch(mcp_server=True)
```

---

## 7. Enlaces de Entrega

| Recurso | Enlace |
|---------|--------|
| 📦 **Hugging Face Space** | https://huggingface.co/spaces/MCP-1st-Birthday/excel-mcp-server |
| 💻 **Repositorio GitHub** | https://github.com/pablodecelis/mcp-excel-1stBirthday.git |
| 📹 **Video Demo (3:16 min)** | https://www.linkedin.com/posts/pablo-de-celis-010b80329_mcphackathon-gradio-ai-activity-7400678272986148864-H6PZ |

---

## 📚 Referencias

- [Model Context Protocol - Documentación Oficial](https://modelcontextprotocol.io/)
- [Gradio MCP Server Guide](https://www.gradio.app/guides/building-mcp-server-with-gradio)
- [MCP 1st Birthday Hackathon](https://huggingface.co/MCP-1st-Birthday)
