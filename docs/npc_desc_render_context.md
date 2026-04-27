# Contexto para editor: render de `Desc=` en NPC al hacer click

Este documento resume **cómo lo resuelve el cliente hoy**, para replicarlo en el editor **sin tocar lógica del cliente**.

## 1) De dónde sale `Desc=`

El cliente carga la descripción del NPC en `NpcData(npc).desc` durante la carga de recursos:

- `Recursos.bas` usa `GetLocalizedValue(..., "desc", ...)` para cada NPC.
- Si existe clave localizada (`sp_desc`, `en_desc`, etc.) la usa; si no, cae a `desc`.

## 2) Qué evento dispara la visualización

Cuando se interactúa/click en NPC, el cliente envía `WriteLeftClick(tX, tY)`.
Luego el server responde con un texto overhead especial con prefijo `NPCDESC`.

## 3) Cómo se renderiza en cliente

En `Protocol.HandleChatOverHeadImpl`:

1. Detecta el caso `NPCDESC`.
2. Toma el índice enviado por server (`text`).
3. Resuelve `chat = NpcData(text).desc`.
4. Si están habilitados los carteles (`npcs_en_render`) y no está en tutorial, invoca `mostrarCartel(...)` con:
   - Título: nombre del NPC (`Split(NpcData(text).Name, " <")(0)`).
   - Cuerpo: `NpcData(text).desc`.
   - Icono/cabeza/cuerpo según tenga head o no.

## 4) Recomendación para el editor (sin modificar cliente)

Para replicar el comportamiento visual en el editor:

- Fuente del texto: usar `NpcData(npcIdx).desc`.
- Si está vacío, mostrar fallback de editor (ej. `"200"` en rojo).
- Título sugerido: `Split(NpcData(npcIdx).Name, " <")(0)`.
- Render sugerido:
  - Línea 1: nombre del NPC.
  - Líneas siguientes: `Desc=` respetando saltos de línea si existen.
- Trigger recomendado: click sobre NPC en lista o sobre entidad en mapa (equivalente a interacción).

## 5) Pseudocódigo para integrar en editor

```vb
Private Function GetNpcEditorDesc(ByVal npcIdx As Long) As String
    Dim d As String
    d = Trim$(NpcData(npcIdx).desc)
    If LenB(d) = 0 Then
        d = "200"
    End If
    GetNpcEditorDesc = d
End Function

Private Sub RenderNpcContext(ByVal npcIdx As Long)
    Dim title As String
    Dim body As String

    title = Split(NpcData(npcIdx).Name, " <")(0)
    body = GetNpcEditorDesc(npcIdx)

    ' Ejemplo de render en label/panel del editor
    lblNpcTitle.Caption = title
    lblNpcDesc.Caption = body
End Sub
```

## 6) Matriz de combinaciones para QA/correcciones puntuales

Para reportar ajustes sin romper casos ya correctos, usar esta codificación:

- **Combo 1**: `Desc` + `Head`
- **Combo 2**: `Desc` + `Sin Head`
- **Combo 3**: `Sin Desc` + `Head`
- **Combo 4**: `Sin Desc` + `Sin Head`

En el editor, al seleccionar un NPC, se imprime el combo actual en `StatTxt`.
