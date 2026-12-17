# Asistente de correo de TI - Vicos

Contesta por Guillermo los correos de soporte que llegan a `gbermeo@vicos.com.ec`. Corre solo en una
Azure Function que revisa el buzón cada 2 minutos y usa Claude a través de Microsoft Foundry.

Por cada correo nuevo de un colaborador de Vicos, Claude lo lee junto con [conocimiento.md](conocimiento.md)
(lo que Guillermo sabe y cómo escribe) y decide una de estas cuatro cosas:

| Decisión | Qué hace |
|---|---|
| **Responder** | Es un caso que se resuelve por correo (ej. "no hay internet" → llamar a Netlife). Redacta la respuesta. |
| **Derivar al portal** | Es un pedido a TI que no se resuelve por correo. Pide registrarlo en http://tickets.vicos.com.ec con los datos necesarios. |
| **Requiere tu autorización** | Compras de equipos, accesos nuevos, etc. Deja un **borrador** con la categoría "Asistente: requiere tu autorización" y **nunca lo envía**, ni en modo activo. |
| **No responder** | Jefes, proveedores, conversaciones, temas delicados o cualquier duda. Lo deja para Guillermo. |

## Modos (variable `MODO`)

- `prueba` (al inicio): **no envía nada**. Deja la respuesta como **borrador** en Outlook, en la conversación,
  y pone la categoría "Asistente: borrador" al correo. Así ves exactamente qué habría contestado y, si quieres,
  lo envías tú.
- `activo`: envía la respuesta y pone la categoría "Asistente: respondido".
- `apagado`: no revisa nada.

## Protecciones

- Solo contesta a remitentes de `DOMINIOS_PERMITIDOS` (vicos.com.ec) y nunca a los de `NO_RESPONDER_A`.
- Solo si el buzón está en **Para** (no en copia).
- No contesta respuestas automáticas, rebotes ni hilos de tickets `[TI-…]` o `[VICOS …]`.
- Solo correos de la última hora (`MINUTOS_ANTIGUEDAD`): al encenderlo no contesta correos viejos.
- Máximo 3 respuestas automáticas a la misma persona cada 4 horas.
- Cada correo revisado queda marcado (con una propiedad interna que no se ve en Outlook), así nunca se
  revisa ni se contesta dos veces.
- Cada respuesta lleva al pie "Respuesta generada por el asistente automático de TI" (`PIE_RESPUESTA`).

## Enseñarle cosas nuevas

Edita [conocimiento.md](conocimiento.md) en GitHub (botón del lápiz) y guarda. Se publica solo en unos minutos.
Escribe los casos como se los explicarías a un asistente nuevo: qué pasa, qué tiene que hacer la persona,
números o enlaces exactos.

## Instalación en Azure (una sola vez)

### 1. Registro de aplicación para leer y responder el correo
1. Portal de Azure → **Microsoft Entra ID** → **Registros de aplicaciones** → **Nuevo registro**.
   Nombre: `Asistente de correo TI`. Cuentas de este directorio. Sin URI de redirección.
2. Copia el **Id. de aplicación (cliente)** y el **Id. de directorio (inquilino)**.
3. **Certificados y secretos** → **Nuevo secreto de cliente** (24 meses) → copia el **Valor**.
4. **Permisos de API** → **Agregar un permiso** → **Microsoft Graph** → **Permisos de aplicación** →
   `Mail.ReadWrite` y `Mail.Send` → **Conceder consentimiento de administrador**.
5. Recomendado: estos permisos alcanzan a todos los buzones. Para limitarlos al tuyo, en PowerShell de
   Exchange Online:
   ```powershell
   Connect-ExchangeOnline
   New-ApplicationAccessPolicy -AppId <Id de aplicación> -PolicyScopeGroupId gbermeo@vicos.com.ec `
     -AccessRight RestrictAccess -Description "Asistente de correo TI solo en el buzón de Guillermo"
   ```

### 2. Claude en Microsoft Foundry
1. Entra a https://ai.azure.com con tu cuenta, en la **Azure subscription 1**.
2. Crea un recurso de Foundry (proyecto nuevo). Región **East US 2** (los modelos Claude se implementan como
   *Global Standard*).
3. **Catálogo de modelos** → busca **claude-opus-5-5** → **Implementar**. Acepta la oferta del Marketplace.
   Deja el nombre de implementación `claude-opus-5-5`.
4. En **Claves y punto de conexión** del recurso copia la **clave** y el **nombre del recurso** (la parte
   antes de `.services.ai.azure.com`).

Si Azure dice que la suscripción no admite compras del Marketplace o que la cuota es 0, la suscripción de
prueba gratuita no sirve para Claude: hay que pasarla a pago por uso.

### 3. Function App
1. Portal de Azure → **Crear un recurso** → **Function App** → plan **Flex Consumption**.
   Grupo de recursos nuevo `rg-vicos-asistente`, nombre `asistente-correo-vicos`, pila **Python 3.12**,
   región **East US 2**.
2. Cuando esté creada: **Centro de implementación** → origen **GitHub** → repositorio
   `respuestas-automaticas-vicos`, rama `main` → Guardar. Azure agrega el flujo de GitHub Actions y publica.
3. **Configuración → Variables de entorno**: agrega las de [config.ejemplo.env](config.ejemplo.env):
   `MODO=prueba`, `HORARIO=0 */2 * * * *`, `BUZON`, `GRAPH_TENANT_ID`, `GRAPH_CLIENT_ID`,
   `GRAPH_CLIENT_SECRET`, `PROVEEDOR_IA=foundry`, `FOUNDRY_RESOURCE`, `FOUNDRY_API_KEY`,
   `CLAUDE_MODELO=claude-opus-5-5`, `DOMINIOS_PERMITIDOS=vicos.com.ec`, y en `NO_RESPONDER_A` los correos de
   gerencia separados por coma.
4. En **Registros / Log stream** de la función verás cada revisión ("Borrador para …", "Sin respuesta …").

### 4. Activarlo
Deja `MODO=prueba` uno o dos días y revisa los borradores en Outlook. Cuando estén bien, cambia a
`MODO=activo`.

## Probar en tu equipo

```bash
pip install -r requirements.txt
cp config.ejemplo.env .env     # y completa los valores
python asistente.py --probar   # prueba el buzón y Claude
python asistente.py            # una revisión (respeta MODO)
```

## Costo aproximado
La Function en plan Flex Consumption entra en el nivel gratuito para este uso. Claude cobra por uso a través
de Azure: cada correo revisado es una llamada (del orden de 3.000 tokens de entrada y unos cientos de salida).
