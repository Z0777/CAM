# Mantenimiento preventivo · YAML completo + cambios de fórmulas

Sintaxis Power Fx: `;` separa argumentos, `;;` encadena, decimales con coma en RGBA.
En el YAML cada fórmula empieza con `=`. Las fórmulas largas van en bloque `|-`.

**Regla de diseño aplicada:** `Label` **no lleva** `RadiusTopLeft/TopRight/BottomLeft/BottomRight`.
Todo lo redondeado (chips, badges, tarjetas, barras) está hecho con **Button** en `DisplayMode.View` o con **TextInput**.

---

## 0. Nombres de columna

Todo el código usa estos nombres. Si en tu lista están con guion bajo, haz un reemplazo global antes de pegar.

| En este documento | Tipo | Sustituye a |
|---|---|---|
| `CODIGO` | Una línea de texto | *(nueva)* código del QR |
| `SUB_CATEGORIA` | Una línea de texto | *(nueva)* |
| `FRECUENCIA` | Número (días) | `VIDA UTIL` |
| `'ULTIMO SERVICIO'` | Fecha y hora | base del cálculo (antes `INSTALACION`) |
| `'PROXIMO SERVICIO'` | Fecha y hora · **indexar** | fecha calculada (antes `CAMBIO`) |
| `INSTALACION` | Fecha y hora | se queda, solo informativa |
| `'DIAS RESTANTES'` · `ESTADOS` · `ULTIMO_CALCULO` | igual que hoy | — |

**Cálculo nuevo:** `PROXIMO SERVICIO = ULTIMO SERVICIO + FRECUENCIA` → de ahí salen `DIAS RESTANTES` y `ESTADOS`.
`INSTALACION` ya no entra en ningún cálculo.

**Se elimina la rama por horas.** `HORAS_ACUM` y las categorías `Mesas / Electrico / Electronico` ya no cuentan por horas, porque `FRECUENCIA` siempre está en días. Deja la columna `HORAS_ACUM` en SharePoint si quieres conservar el histórico, pero ninguna fórmula la vuelve a tocar.

**Migración de los datos existentes** (una sola vez, desde un botón temporal):

```powerfx
ClearCollect(colMig; DB);;
ForAll(
    colMig As A;
    Patch(
        DB;
        LookUp(DB; ID = A.ID);
        {
            FRECUENCIA: Value(Coalesce(A.'VIDA UTIL'; 0));
            'ULTIMO SERVICIO': Coalesce(A.INSTALACION; Today());
            'PROXIMO SERVICIO': DateAdd(Coalesce(A.INSTALACION; Today()); Value(Coalesce(A.'VIDA UTIL'; 0)); TimeUnit.Days);
            CODIGO: If(IsBlank(A.CODIGO); "MTO-" & Text(A.ID; "[$-en-US]0000"); A.CODIGO)
        }
    )
);;
Clear(colMig);;
Refresh(DB);;
Notify("Migración terminada."; NotificationType.Success)
```

Borra ese botón cuando termines.

---

## 1. Controles existentes: qué hacer con cada uno

| Control | Acción |
|---|---|
| `glD01_3` (galería preventiva actual) | **Visible** → `false`. Déjala hasta validar; después se elimina. |
| `btnD01_6`, `LbD04_5`, `LbD05_6`, `Button9` y demás hijos de `glD01_3` | No se tocan: se van con la galería. |
| `cntDV11_3` (pie actual) | **Visible** → `false`. Lo sustituye `cntPrevPie`. |
| `Button10` (agregar, en el pie) | Se sustituye por `btnPrevAgregar` y `btnPiePrevAgregar`. |
| `Icon4_1` (lápiz del panel) | Se queda. Solo cambia su `Visible` (ver punto 4). |
| `cntPanel` y todo el flujo de asignación | **No se toca.** Solo cambian dos bloques de `btnGuardar` (punto 5). |
| `btnAbrirActivo` (botón oculto) | Se queda. Solo cambia su `OnSelect` (punto 4). |
| `conarchivos` (evidencia) | Se queda. La galería de fotos nueva es aparte. |

**Controles nuevos** (el YAML de los puntos 6 a 10):
`cntPreventivo` · `btnBuildPrev` · `conFiltroPrev` · `conQRPrev` · `conFotosPrev` · `conCorreoPrev` · `conEditPrev`

---

## 2. App.Formulas → AGREGAR al final

```powerfx
lstEstadosPrev = Table(
    {VALOR: "TODOS";    DESC: "todos los items";    HEX: "#092162"};
    {VALOR: "VENCIDO";   DESC: "pasó la fecha";      HEX: "#c62828"};
    {VALOR: "POR VENCER"; DESC: "dentro del umbral"; HEX: "#e8a020"};
    {VALOR: "VIGENTE";   DESC: "en buen plazo";      HEX: "#16a34a"}
);;
lstCamposFecha = ["PROXIMO SERVICIO"; "ULTIMO SERVICIO"; "INSTALACION"];;
lstUmbral30 = ["PLASTICO"; "MOTOR"; "MALLA"; "CLIMA"; "COOLING"; "VENTILADORES"; "RIEGO"; "SENSOR"];;
lstUmbral20 = ["EQUIPO"; "MAQUINARIA"; "VEHICULOS"; "HERRAMIENTAS"];;
hexNavy = "#092162";;
hexLinea = "#dfe6ee";;
hexSup2 = "#f4f8fc";;
hexSup3 = "#eaf0f6";;
```

> `lstUmbral30` y `lstUmbral20` van en MAYÚSCULAS porque se comparan con `Upper(CATEGORIA)`.

---

## 3. App.OnStart

### 3.1 AGREGAR (después de `Set(varRespTxt; "");;`)

```powerfx
Set(varPrevEstado; "TODOS");;
Set(varPrevCampo; "PROXIMO SERVICIO");;
Set(varPrevD1; Blank());;
Set(varPrevD2; Blank());;
Set(varPrevBuscar; "");;
Set(varFiltroPrevAbierto; false);;
Set(varQRPrevAbierto; false);;
Set(varFotosPrevAbierto; false);;
Set(varCorreoPrevAbierto; false);;
Set(varEditPrevAbierto; false);;
Set(varModoPrev; "");;
Set(varSelCampo; "");;

ClearCollect(colFiltroCat; {VALOR: ""});;
Clear(colFiltroCat);;
ClearCollect(colFiltroSub; {VALOR: ""});;
Clear(colFiltroSub);;
ClearCollect(colFiltroCatTmp; {VALOR: ""});;
Clear(colFiltroCatTmp);;
ClearCollect(colFiltroSubTmp; {VALOR: ""});;
Clear(colFiltroSubTmp);;

ClearCollect(
    colPrev;
    {
        IDSP: 0; CODIGO: ""; AREA: ""; MODULO: ""; DESCRIPCION: ""; CATEGORIA: ""; SUBCAT: "";
        USO: ""; CASA: ""; UNIDAD: ""; CANTIDAD: 0; DETALLES: "";
        INSTALACION: Today(); ULTIMO: Today(); PROXIMO: Today(); FREC: 0; DIAS: 0;
        ESTADO: ""; HEX: ""; PCT: 0; NFOTOS: 0; TAREA: ""
    }
);;
Clear(colPrev)
```

### 3.2 REEMPLAZAR el bloque de recálculo

Sustituye todo el `IfError( ForAll( colRecalc As A; ... ); Notify(...) );;` por este. Es la misma lógica, pero sobre `ULTIMO SERVICIO + FRECUENCIA` y sin la rama por horas.

```powerfx
IfError(
    ForAll(
        colRecalc As A;
        With(
            {
                fProx: DateAdd(
                    Coalesce(A.'ULTIMO SERVICIO'; A.INSTALACION; Today());
                    Value(Coalesce(A.FRECUENCIA; 0));
                    TimeUnit.Days
                );
                cat: Upper(Coalesce(A.CATEGORIA; ""))
            };
            With(
                {
                    rest: DateDiff(Today(); fProx; TimeUnit.Days);
                    um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                };
                Patch(
                    DB;
                    LookUp(DB; ID = A.ID);
                    {
                        'PROXIMO SERVICIO': fProx;
                        'DIAS RESTANTES': rest;
                        ULTIMO_CALCULO: Now();
                        ESTADOS: {
                            Value: If(
                                rest < 0; "VENCIDO";
                                rest <= um; "POR VENCER";
                                "VIGENTE"
                            )
                        }
                    }
                )
            )
        )
    );
    Notify("Aviso: el recálculo de vida útil no se completó."; NotificationType.Warning)
);;
```

### 3.3 AGREGAR al final del OnStart

```powerfx
Clear(colRecalc);;
IfError(Refresh(DB); false);;
Select(btnBuildPrev)
```

> `Select(btnBuildPrev)` va **después** del `Refresh(DB)`. Es el botón oculto que arma la colección de la galería.

---

## 4. Cambios en controles que ya existen

**`Icon4_1`** (lápiz del panel) → `OnSelect`
```powerfx
Set(varModoPrev; "EDITAR");;
Set(varEditPrevAbierto; true)
```

**`btnAbrirActivo`** → `OnSelect`
Solo cambia el registro base: `CREADO` y `COMPROMISO` ahora salen de las columnas nuevas.
```powerfx
With(
    {
        a: LookUp(DB; ID = varIDActivo);
        ab: First(
            Sort(
                Filter(DBASIG; ID_ACTIVO = varIDActivo; TIPO.Value = "PREVENTIVO"; ESTADO.Value <> "FINALIZADO");
                ID;
                SortOrder.Descending
            )
        )
    };
    Set(varTipoPanel; "PREVENTIVO");;
    Clear(colPersonalMant);;
    If(
        !IsBlank(ab);
        Set(varFuentePanel; "DBASIG");;
        Set(varRegMant; ab);;
        If(
            !IsBlank(ab.RESPONSABLE);
            ForAll(Split(ab.RESPONSABLE; ", ") As S; Collect(colPersonalMant; {NOMBRE: Trim(S.Value)}))
        );

        Set(varFuentePanel; "ACTIVO");;
        Set(
            varRegMant;
            {
                ID: a.ID;
                AREA: a.AREA;
                CATEGORIA: a.CATEGORIA;
                DESCRIPCION: a.DESCRIPCION;
                SOLICITANTE: User().FullName;
                CORREO: varUsuarioActual;
                CREADO: Coalesce(a.'ULTIMO SERVICIO'; a.INSTALACION);
                ASIGNACION: Blank();
                COMPROMISO: a.'PROXIMO SERVICIO';
                'INICIO REAL': Blank();
                'FIN REAL': Blank();
                RESPONSABLE: "";
                ESTADO: {Value: "PENDIENTE"};
                PRIORIDADES: {Value: "Media 72 hrs"};
                HISTORIAL: "";
                COMENTARIO: "";
                ID_ACTIVO: a.ID
            }
        )
    );;
    Reset(txtComentMant);;
    Set(varPanelMantAbierto; true)
)
```

---

## 5. `btnGuardar` · bloque 8 (reiniciar activo)

REEMPLAZA solo el bloque `/* ====== 8. REINICIAR ACTIVO (PREVENTIVO) ====== */` por este. Lo demás del botón se queda igual.

```powerfx
If(
    varTipoPanel = "PREVENTIVO" && varEstadoNuevo = "FINALIZADO" && varIDActivo > 0;
    With(
        {
            a: LookUp(DB; ID = varIDActivo);
            fFin: dpRealMant.SelectedDate
        };
        With(
            {
                fProx: DateAdd(fFin; Value(Coalesce(a.FRECUENCIA; 0)); TimeUnit.Days);
                cat: Upper(Coalesce(a.CATEGORIA; ""))
            };
            With(
                {
                    rest: DateDiff(Today(); fProx; TimeUnit.Days);
                    um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                };
                Patch(
                    DB;
                    a;
                    {
                        'ULTIMO SERVICIO': fFin;
                        'PROXIMO SERVICIO': fProx;
                        'DIAS RESTANTES': rest;
                        ESTADOS: {Value: If(rest < 0; "VENCIDO"; rest <= um; "POR VENCER"; "VIGENTE")};
                        ULTIMO_CALCULO: varAhora
                    }
                )
            )
        )
    )
);;
```

Y en el **bloque 10** (refrescar y cerrar), sustituye esta línea:

```powerfx
If(varTipoPanel = "PREVENTIVO"; Refresh(DB));;
```

por:

```powerfx
If(varTipoPanel = "PREVENTIVO"; Refresh(DB);; Select(btnBuildPrev));;
```

En el **correo** (bloque 9), cambia la fila "Proximo cambio" por:

```powerfx
{
    k: "Proximo servicio";
    v: If(
        varTipoPanel = "PREVENTIVO" && varIDActivo > 0;
        Text(LookUp(DB; ID = varIDActivo).'PROXIMO SERVICIO'; "dd/mm/yyyy");
        "—"
    )
};
```

---

## 6. `btnBuildPrev` — botón oculto que arma la galería

Inserta un **Botón (clásico)** a nivel de pantalla, fuera de contenedores.
`Visible` → `false` · `Width` → `1` · `Height` → `1`

`OnSelect`
```powerfx
ClearCollect(
    colPrev;
    ForAll(
        DB As A;
        With(
            {
                fUlt: Coalesce(A.'ULTIMO SERVICIO'; A.INSTALACION; Today());
                frec: Value(Coalesce(A.FRECUENCIA; 0));
                cat: Upper(Coalesce(A.CATEGORIA; ""))
            };
            With(
                {
                    fProx: Coalesce(A.'PROXIMO SERVICIO'; DateAdd(fUlt; frec; TimeUnit.Days))
                };
                With(
                    {
                        rest: DateDiff(Today(); fProx; TimeUnit.Days);
                        um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50);
                        trans: DateDiff(fUlt; Today(); TimeUnit.Days)
                    };
                    {
                        IDSP: A.ID;
                        CODIGO: Coalesce(A.CODIGO; "SIN CODIGO");
                        AREA: Coalesce(A.AREA; "—");
                        MODULO: Coalesce(A.MODULO; "");
                        DESCRIPCION: Coalesce(A.DESCRIPCION; "—");
                        CATEGORIA: Coalesce(A.CATEGORIA; "—");
                        SUBCAT: Coalesce(A.SUB_CATEGORIA; "");
                        USO: Coalesce(A.USO; "—");
                        CASA: Coalesce(A.'CASA COMERCIAL'; "—");
                        UNIDAD: Coalesce(A.'UNIDAD MEDIDA'; "");
                        CANTIDAD: Coalesce(A.CANTIDAD; 0);
                        DETALLES: Coalesce(A.DETALLES; "");
                        INSTALACION: A.INSTALACION;
                        ULTIMO: fUlt;
                        PROXIMO: fProx;
                        FREC: frec;
                        DIAS: rest;
                        ESTADO: If(rest < 0; "VENCIDO"; rest <= um; "POR VENCER"; "VIGENTE");
                        HEX: If(rest < 0; "#c62828"; rest <= um; "#e8a020"; "#16a34a");
                        PCT: If(frec <= 0; 100; Max(0; Min(100; RoundDown(trans / frec * 100; 0))));
                        NFOTOS: CountRows(A.'Datos adjuntos');
                        TAREA: Coalesce(
                            First(
                                Sort(
                                    Filter(DBASIG; ID_ACTIVO = A.ID; TIPO.Value = "PREVENTIVO"; ESTADO.Value <> "FINALIZADO");
                                    ID;
                                    SortOrder.Descending
                                )
                            ).ESTADO.Value;
                            ""
                        )
                    }
                )
            )
        )
    )
)
```

> Si `DB` pasa de unos 800 registros, quita `NFOTOS` y `TAREA` del `ForAll` (son las dos líneas que hacen consultas por fila) y muestra el contador de fotos solo dentro del popup.

---

## 7. YAML · `cntPreventivo` (la sección completa)

Pega esto **dentro de la pantalla** `SOLICITUD DE MANTENIMIENTO`, al mismo nivel que los demás contenedores de sección.

```yaml
- cntPreventivo:
    Control: GroupContainer@1.3.0
    Variant: ManualLayout
    Properties:
      Visible: =varSeccionActiva = "Preventivo"
      X: =0
      Y: =0
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =ColorValue("#eef2f7")
    Children:

      # ---------------- BARRA SUPERIOR ----------------
      - cntPrevBarra:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =10
            Y: =10
            Width: =Parent.Width - 20
            Height: =If(Parent.Width < bpCel; 118; 58)
            Fill: =RGBA(255; 255; 255; 1)
            BorderColor: =ColorValue(hexLinea)
            BorderThickness: =1
          Children:
            - lblPrevTitulo:
                Control: Label@2.5.1
                Properties:
                  Text: ="🗓 Mantenimiento preventivo"
                  X: =12
                  Y: =8
                  Width: =300
                  Height: =22
                  Size: =14
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(hexNavy)
            - lblPrevSub:
                Control: Label@2.5.1
                Properties:
                  Text: ="El estado sale de ÚLTIMO SERVICIO + FRECUENCIA = PRÓXIMO SERVICIO"
                  X: =12
                  Y: =29
                  Width: =420
                  Height: =18
                  Size: =9
                  Color: =ColorValue("#5a6b7b")
                  Visible: =Parent.Width > bpTablet
            - txtPrevBuscar:
                Control: Classic/TextInput@2.3.2
                Properties:
                  X: =If(Parent.Width < bpCel; 12; Parent.Width - 582)
                  Y: =If(Parent.Width < bpCel; 52; 12)
                  Width: =If(Parent.Width < bpCel; Parent.Width - 24; 240)
                  Height: =34
                  Default: =""
                  HintText: ="Buscar por código, área, equipo o categoría"
                  BorderColor: =ColorValue("#c8d4e0")
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Size: =10
                  OnChange: =Set(varPrevBuscar; Self.Text)
            - btnPrevQR:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =If(Parent.Width < bpCel; "🔳"; "🔳 Escanear QR")
                  X: =If(Parent.Width < bpCel; 12; Parent.Width - 334)
                  Y: =If(Parent.Width < bpCel; 94; 12)
                  Width: =If(Parent.Width < bpCel; (Parent.Width - 42) / 4; 120)
                  Height: =34
                  Fill: =ColorValue("#1f8fcf")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =10
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: |
                    =Reset(txtQRCodigo);;
                    Set(varQRPrevAbierto; true)
            - btnPrevFiltro:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: |
                    =If(Parent.Width < bpCel; "⚙️"; "⚙️ Filtros") &
                    If(
                        (If(varPrevEstado = "TODOS"; 0; 1) + If(IsEmpty(colFiltroCat); 0; 1) +
                         If(IsEmpty(colFiltroSub); 0; 1) + If(IsBlank(varPrevD1) && IsBlank(varPrevD2); 0; 1)) = 0;
                        "";
                        " (" & (If(varPrevEstado = "TODOS"; 0; 1) + If(IsEmpty(colFiltroCat); 0; 1) +
                        If(IsEmpty(colFiltroSub); 0; 1) + If(IsBlank(varPrevD1) && IsBlank(varPrevD2); 0; 1)) & ")"
                    )
                  X: =If(Parent.Width < bpCel; 22 + (Parent.Width - 42) / 4; Parent.Width - 208)
                  Y: =If(Parent.Width < bpCel; 94; 12)
                  Width: =If(Parent.Width < bpCel; (Parent.Width - 42) / 4; 96)
                  Height: =34
                  Fill: =RGBA(255; 255; 255; 1)
                  Color: =ColorValue("#5a6b7b")
                  Size: =10
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =ColorValue("#c8d4e0")
                  BorderThickness: =1
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: |
                    =ClearCollect(colFiltroCatTmp; colFiltroCat);;
                    ClearCollect(colFiltroSubTmp; colFiltroSub);;
                    Set(varFiltroPrevAbierto; true)
            - btnPrevCorreo:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =If(Parent.Width < bpCel; "✉️"; "✉️ Avisar vencimientos")
                  X: =If(Parent.Width < bpCel; 32 + (Parent.Width - 42) / 2; Parent.Width - 106)
                  Y: =If(Parent.Width < bpCel; 94; 12)
                  Width: =If(Parent.Width < bpCel; (Parent.Width - 42) / 4; 94)
                  Height: =34
                  Fill: =ColorValue("#e8a020")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =10
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Visible: =varEsEncargado
                  OnSelect: =Set(varCorreoPrevAbierto; true)
            - btnPrevAgregar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =If(Parent.Width < bpCel; "➕"; "➕ Agregar item")
                  X: =If(Parent.Width < bpCel; 42 + 3 * (Parent.Width - 42) / 4; Parent.Width - 106)
                  Y: =If(Parent.Width < bpCel; 94; 12)
                  Width: =If(Parent.Width < bpCel; (Parent.Width - 42) / 4; 94)
                  Height: =34
                  Fill: =ColorValue(hexNavy)
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =10
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Visible: =varEsAdminMant
                  OnSelect: |
                    =Set(varModoPrev; "NUEVO");;
                    Set(varIDActivo; 0);;
                    Set(varEditPrevAbierto; true)

      # ---------------- GALERÍA DE ESTATUS (radio 4) ----------------
      - galPrevEstados:
          Control: Gallery@2.15.0
          Variant: Horizontal
          Properties:
            Items: =lstEstadosPrev
            X: =10
            Y: =cntPrevBarra.Y + cntPrevBarra.Height + 8
            Width: =Parent.Width - 20
            Height: =If(Parent.Width < bpCel; 112; 56)
            TemplateSize: =If(Parent.Width < bpCel; (Self.Width - 8) / 2; (Self.Width - 24) / 4)
            TemplatePadding: =4
            WrapCount: =If(Parent.Width < bpCel; 2; 4)
            ShowScrollbar: =false
            ShowNavigation: =false
            Layout: =Layout.Vertical
          Children:
            - btnEstFondo:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =0
                  Y: =0
                  Width: =Parent.TemplateWidth
                  Height: =Parent.TemplateHeight
                  Fill: =RGBA(255; 255; 255; 1)
                  HoverFill: =ColorValue(hexSup2)
                  PressedFill: =ColorValue(hexSup2)
                  BorderColor: =If(varPrevEstado = ThisItem.VALOR; ColorValue(ThisItem.HEX); ColorValue(hexLinea))
                  BorderThickness: =If(varPrevEstado = ThisItem.VALOR; 2; 1)
                  RadiusTopLeft: =10
                  RadiusTopRight: =10
                  RadiusBottomLeft: =10
                  RadiusBottomRight: =10
                  OnSelect: =Set(varPrevEstado; ThisItem.VALOR)
            - recEstBarra:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =4
                  Height: =Parent.TemplateHeight
                  Fill: =ColorValue(ThisItem.HEX)
            - btnEstRadioExt:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =14
                  Y: =(Parent.TemplateHeight - 18) / 2
                  Width: =18
                  Height: =18
                  Fill: =RGBA(255; 255; 255; 1)
                  BorderColor: =If(varPrevEstado = ThisItem.VALOR; ColorValue(ThisItem.HEX); ColorValue("#c8d4e0"))
                  BorderThickness: =2
                  RadiusTopLeft: =9
                  RadiusTopRight: =9
                  RadiusBottomLeft: =9
                  RadiusBottomRight: =9
                  DisplayMode: =DisplayMode.View
            - btnEstRadioInt:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =18
                  Y: =(Parent.TemplateHeight - 18) / 2 + 4
                  Width: =10
                  Height: =10
                  Fill: =ColorValue(ThisItem.HEX)
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =5
                  RadiusTopRight: =5
                  RadiusBottomLeft: =5
                  RadiusBottomRight: =5
                  DisplayMode: =DisplayMode.View
                  Visible: =varPrevEstado = ThisItem.VALOR
            - lblEstNombre:
                Control: Label@2.5.1
                Properties:
                  Text: =ThisItem.VALOR
                  X: =40
                  Y: =10
                  Width: =Parent.TemplateWidth - 110
                  Height: =17
                  Size: =9
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue("#5a6b7b")
            - lblEstDesc:
                Control: Label@2.5.1
                Properties:
                  Text: =ThisItem.DESC
                  X: =40
                  Y: =26
                  Width: =Parent.TemplateWidth - 110
                  Height: =16
                  Size: =8
                  Color: =ColorValue("#93a4b4")
                  Visible: =Parent.Width > bpCel
            - lblEstN:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =Text(
                        CountRows(
                            Filter(
                                colPrev;
                                ThisItem.VALOR = "TODOS" || ESTADO = ThisItem.VALOR
                            )
                        )
                    )
                  X: =Parent.TemplateWidth - 66
                  Y: =(Parent.TemplateHeight - 34) / 2
                  Width: =54
                  Height: =34
                  Size: =17
                  FontWeight: =FontWeight.Bold
                  Align: =Align.Right
                  Color: =ColorValue(ThisItem.HEX)

      # ---------------- CHIPS DE FILTRO ACTIVO ----------------
      - lblPrevChips:
          Control: Label@2.5.1
          Properties:
            Text: |
              =If(
                  varPrevEstado = "TODOS" && IsEmpty(colFiltroCat) && IsEmpty(colFiltroSub) &&
                  IsBlank(varPrevD1) && IsBlank(varPrevD2) && IsBlank(varPrevBuscar);
                  "Sin filtros aplicados · se muestran todos los items";
                  "Filtros: " &
                  If(varPrevEstado = "TODOS"; ""; varPrevEstado & "   ·   ") &
                  If(IsEmpty(colFiltroCat); ""; "Categoría: " & Concat(colFiltroCat; VALOR; ", ") & "   ·   ") &
                  If(IsEmpty(colFiltroSub); ""; "Sub-categoría: " & Concat(colFiltroSub; VALOR; ", ") & "   ·   ") &
                  If(
                      IsBlank(varPrevD1) && IsBlank(varPrevD2);
                      "";
                      varPrevCampo & ": " &
                      If(IsBlank(varPrevD1); "inicio"; Text(varPrevD1; "dd/mm/yyyy")) & " → " &
                      If(IsBlank(varPrevD2); "en adelante"; Text(varPrevD2; "dd/mm/yyyy")) & "   ·   "
                  ) &
                  If(IsBlank(varPrevBuscar); ""; "Búsqueda: " & varPrevBuscar)
              )
            X: =12
            Y: =galPrevEstados.Y + galPrevEstados.Height + 6
            Width: =Parent.Width - 120
            Height: =18
            Size: =9
            Color: =ColorValue("#5a6b7b")
      - btnPrevLimpiar:
          Control: Classic/Button@2.2.0
          Properties:
            Text: ="Limpiar"
            X: =Parent.Width - 104
            Y: =galPrevEstados.Y + galPrevEstados.Height + 2
            Width: =94
            Height: =26
            Fill: =RGBA(255; 255; 255; 1)
            Color: =ColorValue("#5a6b7b")
            Size: =9
            BorderColor: =ColorValue("#c8d4e0")
            BorderThickness: =1
            RadiusTopLeft: =6
            RadiusTopRight: =6
            RadiusBottomLeft: =6
            RadiusBottomRight: =6
            OnSelect: |
              =Set(varPrevEstado; "TODOS");;
              Clear(colFiltroCat);;
              Clear(colFiltroSub);;
              Set(varPrevD1; Blank());;
              Set(varPrevD2; Blank());;
              Set(varPrevCampo; "PROXIMO SERVICIO");;
              Set(varPrevBuscar; "");;
              Reset(txtPrevBuscar)

      # ---------------- GALERÍA DE ITEMS ----------------
      - galPrevItems:
          Control: Gallery@2.15.0
          Variant: Vertical
          Properties:
            Items: |
              =Sort(
                  Filter(
                      colPrev;
                      (varPrevEstado = "TODOS" || ESTADO = varPrevEstado);
                      (IsEmpty(colFiltroCat) || CATEGORIA in colFiltroCat.VALOR);
                      (IsEmpty(colFiltroSub) || SUBCAT in colFiltroSub.VALOR);
                      (
                          IsBlank(varPrevD1) ||
                          Switch(varPrevCampo; "INSTALACION"; INSTALACION; "ULTIMO SERVICIO"; ULTIMO; PROXIMO) >= varPrevD1
                      );
                      (
                          IsBlank(varPrevD2) ||
                          Switch(varPrevCampo; "INSTALACION"; INSTALACION; "ULTIMO SERVICIO"; ULTIMO; PROXIMO) <= varPrevD2
                      );
                      (
                          IsBlank(varPrevBuscar) ||
                          varPrevBuscar in CODIGO || varPrevBuscar in AREA ||
                          varPrevBuscar in DESCRIPCION || varPrevBuscar in CATEGORIA ||
                          varPrevBuscar in SUBCAT || varPrevBuscar in CASA
                      )
                  );
                  DIAS;
                  SortOrder.Ascending
              )
            X: =10
            Y: =galPrevEstados.Y + galPrevEstados.Height + 28
            Width: =Parent.Width - 20
            Height: =Parent.Height - Self.Y - 62
            TemplateSize: =272
            TemplatePadding: =5
            WrapCount: =If(Self.Width < 600; 1; Self.Width < 940; 2; Self.Width < 1420; 3; 4)
            ShowScrollbar: =true
            Layout: =Layout.Vertical
          Children:

            # ----- fondo de la tarjeta (va al fondo del z-order) -----
            - btnPCard:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =0
                  Y: =0
                  Width: =Parent.TemplateWidth - 6
                  Height: =262
                  Fill: =RGBA(255; 255; 255; 1)
                  HoverFill: =RGBA(255; 255; 255; 1)
                  PressedFill: =RGBA(255; 255; 255; 1)
                  BorderColor: =ColorValue(hexLinea)
                  BorderThickness: =1
                  RadiusTopLeft: =12
                  RadiusTopRight: =12
                  RadiusBottomLeft: =12
                  RadiusBottomRight: =12
                  DisplayMode: =DisplayMode.View
            - recPFranja:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =1
                  Width: =4
                  Height: =260
                  Fill: =ColorValue(ThisItem.HEX)

            # ----- encabezado -----
            - btnPCodigo:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =ThisItem.CODIGO
                  X: =14
                  Y: =12
                  Width: =82
                  Height: =20
                  Fill: =ColorValue(hexNavy)
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =8
                  FontWeight: =FontWeight.Bold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =5
                  RadiusTopRight: =5
                  RadiusBottomLeft: =5
                  RadiusBottomRight: =5
                  DisplayMode: =DisplayMode.View
            - lblPUbic:
                Control: Label@2.5.1
                Properties:
                  Text: =ThisItem.AREA & If(IsBlank(ThisItem.MODULO); ""; " · " & ThisItem.MODULO)
                  X: =102
                  Y: =12
                  Width: =Parent.TemplateWidth - 146
                  Height: =20
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  Color: =ColorValue("#5a6b7b")

            # ----- descripción y taxonomía -----
            - lblPDesc:
                Control: Label@2.5.1
                Properties:
                  Text: =ThisItem.DESCRIPCION
                  X: =14
                  Y: =38
                  Width: =Parent.TemplateWidth - 28
                  Height: =38
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =ColorValue("#16273a")
                  VerticalAlign: =VerticalAlign.Top
            - btnPCat:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =Upper(ThisItem.CATEGORIA)
                  X: =14
                  Y: =80
                  Width: =Min(130; Len(ThisItem.CATEGORIA) * 8 + 18)
                  Height: =19
                  Fill: =ColorValue(hexSup3)
                  Color: =ColorValue("#5a6b7b")
                  Size: =7.5
                  FontWeight: =FontWeight.Bold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =4
                  RadiusTopRight: =4
                  RadiusBottomLeft: =4
                  RadiusBottomRight: =4
                  DisplayMode: =DisplayMode.View
            - btnPSub:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =ThisItem.SUBCAT
                  X: =btnPCat.X + btnPCat.Width + 5
                  Y: =80
                  Width: =Min(150; Len(ThisItem.SUBCAT) * 8 + 18)
                  Height: =19
                  Fill: =ColorValue("#e8f1fa")
                  Color: =ColorValue("#1a5a8a")
                  Size: =7.5
                  FontWeight: =FontWeight.Bold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =4
                  RadiusTopRight: =4
                  RadiusBottomLeft: =4
                  RadiusBottomRight: =4
                  DisplayMode: =DisplayMode.View
                  Visible: =!IsBlank(ThisItem.SUBCAT)

            # ----- caja de estado -----
            - btnPCaja:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =14
                  Y: =105
                  Width: =Parent.TemplateWidth - 28
                  Height: =72
                  Fill: =ColorValue(hexSup2)
                  BorderColor: =ColorValue(hexLinea)
                  BorderThickness: =1
                  RadiusTopLeft: =9
                  RadiusTopRight: =9
                  RadiusBottomLeft: =9
                  RadiusBottomRight: =9
                  DisplayMode: =DisplayMode.View
            - lblPDias:
                Control: Label@2.5.1
                Properties:
                  Text: =Text(Abs(ThisItem.DIAS))
                  X: =24
                  Y: =114
                  Width: =74
                  Height: =32
                  Size: =19
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(ThisItem.HEX)
            - lblPDiasTxt:
                Control: Label@2.5.1
                Properties:
                  Text: =If(ThisItem.DIAS < 0; "días de atraso"; "días restantes")
                  X: =24 + Len(Text(Abs(ThisItem.DIAS))) * 13
                  Y: =127
                  Width: =96
                  Height: =17
                  Size: =8.5
                  FontWeight: =FontWeight.Semibold
                  Color: =ColorValue(ThisItem.HEX)
            - btnPBadge:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =ThisItem.ESTADO
                  X: =Parent.TemplateWidth - 24 - Min(110; Len(ThisItem.ESTADO) * 8 + 18)
                  Y: =114
                  Width: =Min(110; Len(ThisItem.ESTADO) * 8 + 18)
                  Height: =19
                  Fill: =ColorValue(ThisItem.HEX)
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =7.5
                  FontWeight: =FontWeight.Bold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =4
                  RadiusTopRight: =4
                  RadiusBottomLeft: =4
                  RadiusBottomRight: =4
                  DisplayMode: =DisplayMode.View
            - lblPProx:
                Control: Label@2.5.1
                Properties:
                  Text: ="Próximo: " & Text(ThisItem.PROXIMO; "dd/mm/yyyy")
                  X: =Parent.TemplateWidth - 184
                  Y: =136
                  Width: =160
                  Height: =17
                  Size: =8.5
                  Align: =Align.Right
                  Color: =ColorValue("#5a6b7b")
            - recPBarraBg:
                Control: Rectangle@2.3.0
                Properties:
                  X: =24
                  Y: =158
                  Width: =Parent.TemplateWidth - 48
                  Height: =6
                  Fill: =ColorValue("#dce4ed")
            - recPBarra:
                Control: Rectangle@2.3.0
                Properties:
                  X: =24
                  Y: =158
                  Width: =(Parent.TemplateWidth - 48) * ThisItem.PCT / 100
                  Height: =6
                  Fill: =ColorValue(ThisItem.HEX)

            # ----- metadatos -----
            - lblPMeta1:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    ="Último " & Text(ThisItem.ULTIMO; "dd/mm/yyyy") &
                    "      Cada " & ThisItem.FREC & " días" &
                    "      Instalado " & Text(ThisItem.INSTALACION; "dd/mm/yyyy")
                  X: =14
                  Y: =184
                  Width: =Parent.TemplateWidth - 28
                  Height: =17
                  Size: =8.5
                  Color: =ColorValue("#5a6b7b")
            - lblPMeta2:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =ThisItem.USO & "      " & ThisItem.CASA & "      " &
                    ThisItem.CANTIDAD & " " & ThisItem.UNIDAD
                  X: =14
                  Y: =201
                  Width: =Parent.TemplateWidth - 28
                  Height: =17
                  Size: =8
                  Color: =ColorValue("#93a4b4")
                  Visible: =Parent.Width > bpCel
            - recPSep:
                Control: Rectangle@2.3.0
                Properties:
                  X: =14
                  Y: =224
                  Width: =Parent.TemplateWidth - 28
                  Height: =1
                  Fill: =ColorValue(hexLinea)

            # ----- pie de la tarjeta -----
            - btnPTarea:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =If(IsBlank(ThisItem.TAREA); "SIN TAREA"; "TAREA " & ThisItem.TAREA)
                  X: =14
                  Y: =231
                  Width: =Min(140; Len(ThisItem.TAREA) * 8 + 76)
                  Height: =20
                  Fill: |
                    =Switch(
                        ThisItem.TAREA;
                        "PENDIENTE"; ColorValue("#e6f2fb");
                        "ASIGNADO"; ColorValue("#fcf1de");
                        "EN PROCESO"; ColorValue("#efe8fc");
                        "PARCIAL"; ColorValue("#efe8fc");
                        ColorValue(hexSup3)
                    )
                  Color: |
                    =Switch(
                        ThisItem.TAREA;
                        "PENDIENTE"; ColorValue("#0078d4");
                        "ASIGNADO"; ColorValue("#e8a020");
                        "EN PROCESO"; ColorValue("#7c3aed");
                        "PARCIAL"; ColorValue("#7c3aed");
                        ColorValue("#93a4b4")
                    )
                  Size: =7.5
                  FontWeight: =FontWeight.Bold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =4
                  RadiusTopRight: =4
                  RadiusBottomLeft: =4
                  RadiusBottomRight: =4
                  DisplayMode: =DisplayMode.View

            # ----- zona clicable (encima de las etiquetas) -----
            - btnPHit:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =0
                  Y: =0
                  Width: =Parent.TemplateWidth - 6
                  Height: =224
                  Fill: =RGBA(0; 0; 0; 0)
                  HoverFill: =RGBA(31; 143; 207; 0,05)
                  PressedFill: =RGBA(31; 143; 207; 0,1)
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =12
                  RadiusTopRight: =12
                  RadiusBottomLeft: =0
                  RadiusBottomRight: =0
                  OnSelect: |
                    =Set(varIDActivo; ThisItem.IDSP);;
                    Select(btnAbrirActivo)

            # ----- botones de acción (encima de btnPHit) -----
            - icoPQR:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Hamburger
                  X: =Parent.TemplateWidth - 38
                  Y: =12
                  Width: =22
                  Height: =22
                  Color: =ColorValue("#93a4b4")
                  HoverColor: =ColorValue(hexNavy)
                  Tooltip: ="Ver código QR"
                  OnSelect: |
                    =Set(varIDActivo; ThisItem.IDSP);;
                    Set(varQRPrevAbierto; true)
            - icoPEditar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Edit
                  X: =Parent.TemplateWidth - 82
                  Y: =230
                  Width: =22
                  Height: =22
                  Color: =ColorValue("#5a6b7b")
                  HoverColor: =ColorValue(hexNavy)
                  Tooltip: ="Editar item"
                  Visible: =varEsAdminMant
                  OnSelect: |
                    =Set(varIDActivo; ThisItem.IDSP);;
                    Set(varModoPrev; "EDITAR");;
                    Set(varEditPrevAbierto; true)
            - icoPFotos:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Camera
                  X: =Parent.TemplateWidth - 48
                  Y: =230
                  Width: =22
                  Height: =22
                  Color: =If(ThisItem.NFOTOS > 0; ColorValue("#1f8fcf"); ColorValue("#5a6b7b"))
                  HoverColor: =ColorValue(hexNavy)
                  Tooltip: ="Fotos del item"
                  OnSelect: |
                    =Set(varIDActivo; ThisItem.IDSP);;
                    Set(varFotosPrevAbierto; true)
            - lblPNFotos:
                Control: Label@2.5.1
                Properties:
                  Text: =Text(ThisItem.NFOTOS)
                  X: =Parent.TemplateWidth - 32
                  Y: =226
                  Width: =16
                  Height: =14
                  Size: =7
                  FontWeight: =FontWeight.Bold
                  Align: =Align.Center
                  Color: =ColorValue("#1f8fcf")
                  Visible: =ThisItem.NFOTOS > 0

      # ---------------- PIE ----------------
      - cntPrevPie:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =10
            Y: =Parent.Height - 50
            Width: =Parent.Width - 20
            Height: =42
            Fill: =RGBA(255; 255; 255; 1)
            BorderColor: =ColorValue(hexLinea)
            BorderThickness: =1
          Children:
            - lblPieTotal:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =CountRows(galPrevItems.AllItems) & " de " & CountRows(colPrev) & " item(s)   ·   " &
                    CountRows(Filter(colPrev; ESTADO = "VENCIDO")) & " vencido(s)   ·   " &
                    CountRows(Filter(colPrev; ESTADO = "POR VENCER")) & " por vencer"
                  X: =12
                  Y: =11
                  Width: =Parent.Width - 180
                  Height: =20
                  Size: =9.5
                  Color: =ColorValue("#5a6b7b")
            - btnPieRefrescar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="🔄 Actualizar"
                  X: =Parent.Width - 160
                  Y: =6
                  Width: =148
                  Height: =30
                  Fill: =RGBA(255; 255; 255; 1)
                  Color: =ColorValue("#5a6b7b")
                  Size: =9
                  BorderColor: =ColorValue("#c8d4e0")
                  BorderThickness: =1
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: |
                    =Refresh(DB);;
                    Select(btnBuildPrev);;
                    Notify("Lista actualizada."; NotificationType.Success)
```

> **Z-order:** en el árbol, `btnPCard` y `recPFranja` deben quedar **al fondo** y los iconos `icoPQR / icoPEditar / icoPFotos` **arriba de todo**. Si al pegar quedan al revés, selecciona `btnPCard` → *Reordenar → Enviar al fondo*, y cada icono → *Traer al frente*.

---

## 8. YAML · `conFiltroPrev` (popup de filtros)

Va **a nivel de pantalla**, al final del árbol.

```yaml
- conFiltroPrev:
    Control: GroupContainer@1.3.0
    Variant: ManualLayout
    Properties:
      Visible: =varFiltroPrevAbierto
      X: =0
      Y: =0
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =RGBA(10; 24; 45; 0,5)
    Children:
      - btnFiltroScrim:
          Control: Classic/Button@2.2.0
          Properties:
            Text: =""
            X: =0
            Y: =0
            Width: =Parent.Width
            Height: =Parent.Height
            Fill: =RGBA(0; 0; 0; 0)
            HoverFill: =RGBA(0; 0; 0; 0)
            PressedFill: =RGBA(0; 0; 0; 0)
            BorderColor: =RGBA(0; 0; 0; 0)
            OnSelect: =Set(varFiltroPrevAbierto; false)
      - cntFiltroCard:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =(Parent.Width - Self.Width) / 2
            Y: =(Parent.Height - Self.Height) / 2
            Width: =Min(880; Parent.Width - 24)
            Height: =Min(620; Parent.Height - 24)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recFiltroHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =42
                  Fill: =ColorValue(hexNavy)
            - lblFiltroTit:
                Control: Label@2.5.1
                Properties:
                  Text: ="⚙️ Filtros de mantenimiento preventivo"
                  X: =14
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =42
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoFiltroCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 36
                  Y: =11
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: =Set(varFiltroPrevAbierto; false)

            # ---- estado (radio 4) ----
            - lblFiltroEstTit:
                Control: Label@2.5.1
                Properties:
                  Text: ="ESTADO DEL ITEM"
                  X: =14
                  Y: =52
                  Width: =300
                  Height: =18
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue("#5a6b7b")
            - galFiltroEstado:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =lstEstadosPrev
                  X: =14
                  Y: =72
                  Width: =Parent.Width - 28
                  Height: =If(Parent.Width < 560; 96; 44)
                  TemplateSize: =If(Parent.Width < 560; (Self.Width - 8) / 2; (Self.Width - 24) / 4)
                  TemplatePadding: =4
                  WrapCount: =If(Parent.Width < 560; 2; 4)
                  ShowScrollbar: =false
                  ShowNavigation: =false
                  Layout: =Layout.Vertical
                Children:
                  - btnFEFondo:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =""
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =Parent.TemplateHeight
                        Fill: =RGBA(255; 255; 255; 1)
                        HoverFill: =ColorValue(hexSup2)
                        BorderColor: =If(varPrevEstado = ThisItem.VALOR; ColorValue(ThisItem.HEX); ColorValue("#c8d4e0"))
                        BorderThickness: =If(varPrevEstado = ThisItem.VALOR; 2; 1)
                        RadiusTopLeft: =8
                        RadiusTopRight: =8
                        RadiusBottomLeft: =8
                        RadiusBottomRight: =8
                        OnSelect: =Set(varPrevEstado; ThisItem.VALOR)
                  - btnFERadioExt:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =""
                        X: =10
                        Y: =(Parent.TemplateHeight - 16) / 2
                        Width: =16
                        Height: =16
                        Fill: =RGBA(255; 255; 255; 1)
                        BorderColor: =If(varPrevEstado = ThisItem.VALOR; ColorValue(ThisItem.HEX); ColorValue("#c8d4e0"))
                        BorderThickness: =2
                        RadiusTopLeft: =8
                        RadiusTopRight: =8
                        RadiusBottomLeft: =8
                        RadiusBottomRight: =8
                        DisplayMode: =DisplayMode.View
                  - btnFERadioInt:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =""
                        X: =13
                        Y: =(Parent.TemplateHeight - 16) / 2 + 3
                        Width: =10
                        Height: =10
                        Fill: =ColorValue(ThisItem.HEX)
                        BorderColor: =RGBA(0; 0; 0; 0)
                        RadiusTopLeft: =5
                        RadiusTopRight: =5
                        RadiusBottomLeft: =5
                        RadiusBottomRight: =5
                        DisplayMode: =DisplayMode.View
                        Visible: =varPrevEstado = ThisItem.VALOR
                  - lblFENombre:
                      Control: Label@2.5.1
                      Properties:
                        Text: =ThisItem.VALOR
                        X: =32
                        Y: =0
                        Width: =Parent.TemplateWidth - 42
                        Height: =Parent.TemplateHeight
                        Size: =9
                        FontWeight: =FontWeight.Semibold
                        Color: =ColorValue(ThisItem.HEX)
                        VerticalAlign: =VerticalAlign.Middle

            # ---- categorías ----
            - lblFiltroCatTit:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    ="CATEGORÍA · " & If(IsEmpty(colFiltroCatTmp); "TODAS"; CountRows(colFiltroCatTmp) & " SELECCIONADA(S)")
                  X: =14
                  Y: =galFiltroEstado.Y + galFiltroEstado.Height + 12
                  Width: =400
                  Height: =18
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue("#5a6b7b")
            - galFiltroCat:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =Sort(Distinct(colPrev; CATEGORIA); Value)
                  X: =14
                  Y: =lblFiltroCatTit.Y + 20
                  Width: =Parent.Width - 28
                  Height: =78
                  TemplateSize: =If(Parent.Width < 560; (Self.Width - 6) / 2; (Self.Width - 18) / 4)
                  TemplatePadding: =3
                  WrapCount: =If(Parent.Width < 560; 2; 4)
                  ShowScrollbar: =true
                  ShowNavigation: =false
                  Layout: =Layout.Vertical
                Children:
                  - btnFCat:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: |
                          =If(ThisItem.Value in colFiltroCatTmp.VALOR; "☑  "; "☐  ") & ThisItem.Value &
                          "   (" & CountRows(Filter(colPrev; CATEGORIA = ThisItem.Value)) & ")"
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =30
                        Fill: =If(ThisItem.Value in colFiltroCatTmp.VALOR; ColorValue("#e8f3fb"); RGBA(255; 255; 255; 1))
                        Color: =If(ThisItem.Value in colFiltroCatTmp.VALOR; ColorValue(hexNavy); ColorValue("#5a6b7b"))
                        Size: =9
                        Align: =Align.Left
                        PaddingLeft: =8
                        BorderColor: =If(ThisItem.Value in colFiltroCatTmp.VALOR; ColorValue("#1f8fcf"); ColorValue("#c8d4e0"))
                        BorderThickness: =1
                        RadiusTopLeft: =15
                        RadiusTopRight: =15
                        RadiusBottomLeft: =15
                        RadiusBottomRight: =15
                        OnSelect: |
                          =If(
                              ThisItem.Value in colFiltroCatTmp.VALOR;
                              RemoveIf(colFiltroCatTmp; VALOR = ThisItem.Value);
                              Collect(colFiltroCatTmp; {VALOR: ThisItem.Value})
                          )

            # ---- sub-categorías ----
            - lblFiltroSubTit:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    ="SUB-CATEGORÍA · " & If(IsEmpty(colFiltroSubTmp); "TODAS"; CountRows(colFiltroSubTmp) & " SELECCIONADA(S)")
                  X: =14
                  Y: =galFiltroCat.Y + galFiltroCat.Height + 10
                  Width: =400
                  Height: =18
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue("#5a6b7b")
            - galFiltroSub:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =Sort(Distinct(Filter(colPrev; !IsBlank(SUBCAT)); SUBCAT); Value)
                  X: =14
                  Y: =lblFiltroSubTit.Y + 20
                  Width: =Parent.Width - 28
                  Height: =78
                  TemplateSize: =If(Parent.Width < 560; (Self.Width - 6) / 2; (Self.Width - 18) / 4)
                  TemplatePadding: =3
                  WrapCount: =If(Parent.Width < 560; 2; 4)
                  ShowScrollbar: =true
                  ShowNavigation: =false
                  Layout: =Layout.Vertical
                Children:
                  - btnFSub:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: |
                          =If(ThisItem.Value in colFiltroSubTmp.VALOR; "☑  "; "☐  ") & ThisItem.Value &
                          "   (" & CountRows(Filter(colPrev; SUBCAT = ThisItem.Value)) & ")"
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =30
                        Fill: =If(ThisItem.Value in colFiltroSubTmp.VALOR; ColorValue("#e8f3fb"); RGBA(255; 255; 255; 1))
                        Color: =If(ThisItem.Value in colFiltroSubTmp.VALOR; ColorValue(hexNavy); ColorValue("#5a6b7b"))
                        Size: =9
                        Align: =Align.Left
                        PaddingLeft: =8
                        BorderColor: =If(ThisItem.Value in colFiltroSubTmp.VALOR; ColorValue("#1f8fcf"); ColorValue("#c8d4e0"))
                        BorderThickness: =1
                        RadiusTopLeft: =15
                        RadiusTopRight: =15
                        RadiusBottomLeft: =15
                        RadiusBottomRight: =15
                        OnSelect: |
                          =If(
                              ThisItem.Value in colFiltroSubTmp.VALOR;
                              RemoveIf(colFiltroSubTmp; VALOR = ThisItem.Value);
                              Collect(colFiltroSubTmp; {VALOR: ThisItem.Value})
                          )

            # ---- rango de fechas ----
            - lblFiltroFecTit:
                Control: Label@2.5.1
                Properties:
                  Text: ="RANGO DE FECHAS"
                  X: =14
                  Y: =galFiltroSub.Y + galFiltroSub.Height + 10
                  Width: =300
                  Height: =18
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue("#5a6b7b")
            - galFiltroCampo:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =lstCamposFecha
                  X: =14
                  Y: =lblFiltroFecTit.Y + 20
                  Width: =Parent.Width - 28
                  Height: =32
                  TemplateSize: =(Self.Width - 12) / 3
                  TemplatePadding: =3
                  ShowScrollbar: =false
                  ShowNavigation: =false
                Children:
                  - btnFCampo:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =ThisItem.Value
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =30
                        Fill: =If(varPrevCampo = ThisItem.Value; ColorValue(hexNavy); RGBA(255; 255; 255; 1))
                        Color: =If(varPrevCampo = ThisItem.Value; RGBA(255; 255; 255; 1); ColorValue("#5a6b7b"))
                        Size: =9
                        FontWeight: =FontWeight.Semibold
                        BorderColor: =ColorValue("#c8d4e0")
                        BorderThickness: =1
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        OnSelect: =Set(varPrevCampo; ThisItem.Value)
            - dpFiltroD1:
                Control: Classic/DatePicker@2.6.0
                Properties:
                  X: =14
                  Y: =galFiltroCampo.Y + 38
                  Width: =(Parent.Width - 36) / 2
                  Height: =32
                  DefaultDate: =varPrevD1
                  Format: ="dd/mm/yyyy"
                  BorderColor: =ColorValue("#c8d4e0")
                  OnChange: =Set(varPrevD1; Self.SelectedDate)
            - dpFiltroD2:
                Control: Classic/DatePicker@2.6.0
                Properties:
                  X: =22 + (Parent.Width - 36) / 2
                  Y: =galFiltroCampo.Y + 38
                  Width: =(Parent.Width - 36) / 2
                  Height: =32
                  DefaultDate: =varPrevD2
                  Format: ="dd/mm/yyyy"
                  BorderColor: =ColorValue("#c8d4e0")
                  OnChange: =Set(varPrevD2; Self.SelectedDate)
            - galFiltroAtajo:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: |
                    =Table(
                        {ETIQ: "Vencen en 30 días"; D: 30};
                        {ETIQ: "Vencen en 60 días"; D: 60};
                        {ETIQ: "Vencen en 90 días"; D: 90};
                        {ETIQ: "Ya vencidos"; D: -1}
                    )
                  X: =14
                  Y: =dpFiltroD1.Y + 40
                  Width: =Parent.Width - 28
                  Height: =30
                  TemplateSize: =(Self.Width - 18) / 4
                  TemplatePadding: =3
                  ShowScrollbar: =false
                  ShowNavigation: =false
                Children:
                  - btnFAtajo:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =ThisItem.ETIQ
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =28
                        Fill: =RGBA(255; 255; 255; 1)
                        Color: =ColorValue("#5a6b7b")
                        Size: =8.5
                        BorderColor: =ColorValue("#c8d4e0")
                        BorderThickness: =1
                        RadiusTopLeft: =14
                        RadiusTopRight: =14
                        RadiusBottomLeft: =14
                        RadiusBottomRight: =14
                        OnSelect: |
                          =Set(varPrevCampo; "PROXIMO SERVICIO");;
                          If(
                              ThisItem.D < 0;
                              Set(varPrevD1; Blank());; Set(varPrevD2; DateAdd(Today(); -1; TimeUnit.Days));
                              Set(varPrevD1; Today());; Set(varPrevD2; DateAdd(Today(); ThisItem.D; TimeUnit.Days))
                          );;
                          Reset(dpFiltroD1);;
                          Reset(dpFiltroD2)

            # ---- pie del popup ----
            - btnFiltroLimpiar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Limpiar todo"
                  X: =14
                  Y: =Parent.Height - 44
                  Width: =130
                  Height: =32
                  Fill: =ColorValue("#64748b")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: |
                    =Set(varPrevEstado; "TODOS");;
                    Clear(colFiltroCatTmp);;
                    Clear(colFiltroSubTmp);;
                    Set(varPrevD1; Blank());;
                    Set(varPrevD2; Blank());;
                    Set(varPrevCampo; "PROXIMO SERVICIO");;
                    Reset(dpFiltroD1);;
                    Reset(dpFiltroD2)
            - btnFiltroCancelar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Cancelar"
                  X: =Parent.Width - 280
                  Y: =Parent.Height - 44
                  Width: =120
                  Height: =32
                  Fill: =RGBA(255; 255; 255; 1)
                  Color: =ColorValue("#5a6b7b")
                  Size: =9.5
                  BorderColor: =ColorValue("#c8d4e0")
                  BorderThickness: =1
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: =Set(varFiltroPrevAbierto; false)
            - btnFiltroAplicar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: |
                    ="Aplicar (" &
                    CountRows(
                        Filter(
                            colPrev;
                            (varPrevEstado = "TODOS" || ESTADO = varPrevEstado);
                            (IsEmpty(colFiltroCatTmp) || CATEGORIA in colFiltroCatTmp.VALOR);
                            (IsEmpty(colFiltroSubTmp) || SUBCAT in colFiltroSubTmp.VALOR);
                            (IsBlank(varPrevD1) || Switch(varPrevCampo; "INSTALACION"; INSTALACION; "ULTIMO SERVICIO"; ULTIMO; PROXIMO) >= varPrevD1);
                            (IsBlank(varPrevD2) || Switch(varPrevCampo; "INSTALACION"; INSTALACION; "ULTIMO SERVICIO"; ULTIMO; PROXIMO) <= varPrevD2)
                        )
                    ) & ")"
                  X: =Parent.Width - 150
                  Y: =Parent.Height - 44
                  Width: =136
                  Height: =32
                  Fill: =ColorValue(hexNavy)
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: |
                    =ClearCollect(colFiltroCat; colFiltroCatTmp);;
                    ClearCollect(colFiltroSub; colFiltroSubTmp);;
                    Set(varFiltroPrevAbierto; false)
```

---

## 9. YAML · `conQRPrev` (escanear / ver código)

```yaml
- conQRPrev:
    Control: GroupContainer@1.3.0
    Variant: ManualLayout
    Properties:
      Visible: =varQRPrevAbierto
      X: =0
      Y: =0
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =RGBA(10; 24; 45; 0,5)
    Children:
      - btnQRScrim:
          Control: Classic/Button@2.2.0
          Properties:
            Text: =""
            X: =0
            Y: =0
            Width: =Parent.Width
            Height: =Parent.Height
            Fill: =RGBA(0; 0; 0; 0)
            HoverFill: =RGBA(0; 0; 0; 0)
            BorderColor: =RGBA(0; 0; 0; 0)
            OnSelect: =Set(varQRPrevAbierto; false)
      - cntQRCard:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =(Parent.Width - Self.Width) / 2
            Y: =(Parent.Height - Self.Height) / 2
            Width: =Min(520; Parent.Width - 24)
            Height: =380
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recQRHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =42
                  Fill: =ColorValue(hexNavy)
            - lblQRTit:
                Control: Label@2.5.1
                Properties:
                  Text: =If(varIDActivo > 0; "🔳 Código del item"; "🔳 Escanear o escribir el código")
                  X: =14
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =42
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoQRCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 36
                  Y: =11
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: |
                    =Set(varIDActivo; 0);;
                    Set(varQRPrevAbierto; false)
            - bcQRLector:
                Control: BarcodeScanner@0.0.5
                Properties:
                  X: =14
                  Y: =56
                  Width: =Parent.Width - 28
                  Height: =48
                  Text: ="📷 Escanear código QR"
                  BarcodeType: ='BarcodeType'.Any
                  OnScan: |
                    =Set(varQRTexto; Upper(Trim(Self.Value)));;
                    With(
                        {a: LookUp(DB; Upper(CODIGO) = varQRTexto)};
                        If(
                            IsBlank(a);
                            Notify("No existe ningún item con el código " & varQRTexto; NotificationType.Error);
                            Set(varIDActivo; a.ID);;
                            Set(varQRPrevAbierto; false);;
                            Select(btnAbrirActivo)
                        )
                    )
            - lblQRInfo:
                Control: Label@2.5.1
                Properties:
                  Text: ="O escribe el código manualmente:"
                  X: =14
                  Y: =112
                  Width: =Parent.Width - 28
                  Height: =18
                  Size: =9
                  Color: =ColorValue("#5a6b7b")
                  Visible: =varIDActivo = 0
            - txtQRCodigo:
                Control: Classic/TextInput@2.3.2
                Properties:
                  X: =14
                  Y: =132
                  Width: =Parent.Width - 28
                  Height: =36
                  Default: =""
                  HintText: ="MTO-0001"
                  Format: =TextFormat.Text
                  BorderColor: =ColorValue("#c8d4e0")
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Visible: =varIDActivo = 0
            - lblQRCodigoItem:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =With(
                        {a: LookUp(DB; ID = varIDActivo)};
                        Coalesce(a.CODIGO; "SIN CODIGO") & Char(10) &
                        Coalesce(a.AREA; "") & " · " & Coalesce(a.DESCRIPCION; "")
                    )
                  X: =14
                  Y: =120
                  Width: =Parent.Width - 28
                  Height: =70
                  Size: =13
                  FontWeight: =FontWeight.Bold
                  Align: =Align.Center
                  Color: =ColorValue(hexNavy)
                  Visible: =varIDActivo > 0
            - imgQR:
                Control: Image@2.2.3
                Properties:
                  Image: |
                    ="https://api.qrserver.com/v1/create-qr-code/?size=220x220&data=" &
                    EncodeUrl(Coalesce(LookUp(DB; ID = varIDActivo).CODIGO; ""))
                  X: =(Parent.Width - 180) / 2
                  Y: =192
                  Width: =180
                  Height: =180
                  Visible: =varIDActivo > 0
            - lblQRNota:
                Control: Label@2.5.1
                Properties:
                  Text: ="El sistema sigue usando el ID interno para todos los cambios. El código solo sirve para buscar el item en campo."
                  X: =14
                  Y: =180
                  Width: =Parent.Width - 28
                  Height: =34
                  Size: =8
                  Color: =ColorValue("#93a4b4")
                  Visible: =varIDActivo = 0
            - btnQRBuscar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Buscar"
                  X: =Parent.Width - 150
                  Y: =Parent.Height - 46
                  Width: =136
                  Height: =34
                  Fill: =ColorValue(hexNavy)
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Visible: =varIDActivo = 0
                  OnSelect: |
                    =With(
                        {a: LookUp(DB; Upper(CODIGO) = Upper(Trim(txtQRCodigo.Text)))};
                        If(
                            IsBlank(a);
                            Notify("No existe ningún item con el código " & txtQRCodigo.Text; NotificationType.Error);
                            Set(varIDActivo; a.ID);;
                            Set(varQRPrevAbierto; false);;
                            Select(btnAbrirActivo)
                        )
                    )
```

> **`imgQR`** usa un servicio externo para dibujar el QR. Si tu entorno bloquea dominios externos, quita ese control y genera los códigos con una etiquetadora; el lector `bcQRLector` seguirá funcionando igual.
> Si el control `BarcodeScanner` no te aparece, actívalo en **Configuración → Características próximas**, o borra ese control y usa solo el campo de texto.

---

## 10. YAML · `conFotosPrev` (galería de imágenes del item)

```yaml
- conFotosPrev:
    Control: GroupContainer@1.3.0
    Variant: ManualLayout
    Properties:
      Visible: =varFotosPrevAbierto
      X: =0
      Y: =0
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =RGBA(10; 24; 45; 0,5)
    Children:
      - cntFotosCard:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =(Parent.Width - Self.Width) / 2
            Y: =(Parent.Height - Self.Height) / 2
            Width: =Min(960; Parent.Width - 24)
            Height: =Min(620; Parent.Height - 24)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recFotosHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =42
                  Fill: =ColorValue(hexNavy)
            - lblFotosTit:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =With(
                        {a: LookUp(DB; ID = varIDActivo)};
                        "🖼 Fotos · " & Coalesce(a.CODIGO; "") & " · " & Coalesce(a.AREA; "")
                    )
                  X: =14
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =42
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoFotosCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 36
                  Y: =11
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: =Set(varFotosPrevAbierto; false)
            - frmFotos:
                Control: Form@2.3.3
                Variant: Vertical
                Properties:
                  DataSource: =DB
                  Item: =LookUp(DB; ID = varIDActivo)
                  DefaultMode: =FormMode.Edit
                  X: =14
                  Y: =52
                  Width: =Parent.Width - 28
                  Height: =Parent.Height - 110
                  OnSuccess: |
                    =Refresh(DB);;
                    Select(btnBuildPrev);;
                    Notify("Imágenes guardadas."; NotificationType.Success)
                  OnFailure: =Notify("No se pudieron guardar las imágenes: " & frmFotos.Error; NotificationType.Error)
            - btnFotosGuardar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="💾 Guardar imágenes"
                  X: =Parent.Width - 186
                  Y: =Parent.Height - 46
                  Width: =172
                  Height: =34
                  Fill: =ColorValue("#16a34a")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: =SubmitForm(frmFotos)
            - btnFotosCerrar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Cerrar"
                  X: =Parent.Width - 310
                  Y: =Parent.Height - 46
                  Width: =116
                  Height: =34
                  Fill: =ColorValue("#64748b")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: =Set(varFotosPrevAbierto; false)
```

**Después de pegar `frmFotos`:** en *Editar campos* deja **solo** `Datos adjuntos`. Ese control ya trae el botón de adjuntar y el de cámara en móvil, y guarda las imágenes contra el `ID` del item.

---

## 11. YAML · `conCorreoPrev` (aviso de vencimientos)

```yaml
- conCorreoPrev:
    Control: GroupContainer@1.3.0
    Variant: ManualLayout
    Properties:
      Visible: =varCorreoPrevAbierto
      X: =0
      Y: =0
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =RGBA(10; 24; 45; 0,5)
    Children:
      - cntCorreoCard:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =(Parent.Width - Self.Width) / 2
            Y: =(Parent.Height - Self.Height) / 2
            Width: =Min(880; Parent.Width - 24)
            Height: =Min(560; Parent.Height - 24)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recCorreoHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =42
                  Fill: =ColorValue(hexNavy)
            - lblCorreoTit:
                Control: Label@2.5.1
                Properties:
                  Text: ="✉️ Aviso de vencimientos"
                  X: =14
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =42
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoCorreoCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 36
                  Y: =11
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: =Set(varCorreoPrevAbierto; false)
            - lblCorreoPara:
                Control: Label@2.5.1
                Properties:
                  Text: ="PARA"
                  X: =14
                  Y: =52
                  Width: =120
                  Height: =16
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue("#5a6b7b")
            - txtCorreoPara:
                Control: Classic/TextInput@2.3.2
                Properties:
                  X: =14
                  Y: =70
                  Width: =Parent.Width - 28
                  Height: =34
                  Default: ="mantenimiento@bti.gt; " & varUsuarioActual
                  BorderColor: =ColorValue("#c8d4e0")
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Size: =10
            - htmlCorreoPrev:
                Control: HtmlViewer@2.1.0
                Properties:
                  X: =14
                  Y: =112
                  Width: =Parent.Width - 28
                  Height: =Parent.Height - 170
                  HtmlText: |
                    ="<div style='font-family:Segoe UI,Arial,sans-serif;color:#16273a;font-size:13px'>" &
                    "<h3 style='color:#092162;margin-bottom:4px'>Items que requieren atención</h3>" &
                    "<p>Al " & Text(Today(); "dd/mm/yyyy") & " hay <b style='color:#c62828'>" &
                    CountRows(Filter(colPrev; ESTADO = "VENCIDO")) & " item(s) vencidos</b> y <b style='color:#e8a020'>" &
                    CountRows(Filter(colPrev; ESTADO = "POR VENCER")) & " por vencer</b>.</p>" &
                    "<table style='border-collapse:collapse;font-size:12px;width:100%'>" &
                    "<tr style='background:#092162;color:#fff'>" &
                    "<th style='padding:6px 8px;text-align:left'>Código</th>" &
                    "<th style='padding:6px 8px;text-align:left'>Área</th>" &
                    "<th style='padding:6px 8px;text-align:left'>Descripción</th>" &
                    "<th style='padding:6px 8px;text-align:left'>Sub-categoría</th>" &
                    "<th style='padding:6px 8px'>Próximo servicio</th>" &
                    "<th style='padding:6px 8px'>Días</th></tr>" &
                    Concat(
                        Sort(Filter(colPrev; ESTADO in ["VENCIDO"; "POR VENCER"]); DIAS; SortOrder.Ascending) As I;
                        "<tr><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.CODIGO &
                        "</td><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.AREA &
                        "</td><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.DESCRIPCION &
                        "</td><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.SUBCAT &
                        "</td><td style='padding:5px 8px;border:1px solid #dfe6ee;text-align:center'>" &
                        Text(I.PROXIMO; "dd/mm/yyyy") &
                        "</td><td style='padding:5px 8px;border:1px solid #dfe6ee;text-align:center;font-weight:700;color:" &
                        I.HEX & "'>" & I.DIAS & "</td></tr>"
                    ) &
                    "</table>" &
                    "<p style='font-size:11px;color:#93a4b4;margin-top:12px'>Mensaje automático · Equipo de Mantenimiento</p></div>"
            - btnCorreoCancelar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Cancelar"
                  X: =Parent.Width - 290
                  Y: =Parent.Height - 46
                  Width: =120
                  Height: =34
                  Fill: =ColorValue("#64748b")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: =Set(varCorreoPrevAbierto; false)
            - btnCorreoEnviar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: |
                    ="Enviar (" & CountRows(Filter(colPrev; ESTADO in ["VENCIDO"; "POR VENCER"])) & ")"
                  X: =Parent.Width - 160
                  Y: =Parent.Height - 46
                  Width: =146
                  Height: =34
                  Fill: =ColorValue("#e8a020")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  DisplayMode: |
                    =If(
                        CountRows(Filter(colPrev; ESTADO in ["VENCIDO"; "POR VENCER"])) > 0 && !varProcesando;
                        DisplayMode.Edit;
                        DisplayMode.Disabled
                    )
                  OnSelect: |
                    =Set(varProcesando; true);;
                    IfError(
                        Office365Outlook.SendEmailV2(
                            txtCorreoPara.Text;
                            "Mantenimiento preventivo · " &
                            CountRows(Filter(colPrev; ESTADO = "VENCIDO")) & " vencidos y " &
                            CountRows(Filter(colPrev; ESTADO = "POR VENCER")) & " por vencer";
                            htmlCorreoPrev.HtmlText;
                            {IsHtml: true}
                        );
                        Notify("No se pudo enviar el correo."; NotificationType.Error)
                    );;
                    Set(varProcesando; false);;
                    Set(varCorreoPrevAbierto; false);;
                    Notify("Correo enviado."; NotificationType.Success)
```

---

## 12. YAML · `conEditPrev` (agregar y editar item)

Galería de un solo registro con entradas de texto y selectores de fecha, como pediste. La categoría y la sub-categoría se eligen con un popup, no con cuadro combinado.

```yaml
- conEditPrev:
    Control: GroupContainer@1.3.0
    Variant: ManualLayout
    Properties:
      Visible: =varEditPrevAbierto
      X: =0
      Y: =0
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =RGBA(10; 24; 45; 0,5)
    Children:
      - cntEditCard:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =(Parent.Width - Self.Width) / 2
            Y: =(Parent.Height - Self.Height) / 2
            Width: =Min(880; Parent.Width - 24)
            Height: =Min(640; Parent.Height - 24)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recEditHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =42
                  Fill: =ColorValue(hexNavy)
            - lblEditTit:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =If(
                        varModoPrev = "EDITAR";
                        "✏️ Editar item · " & Coalesce(LookUp(DB; ID = varIDActivo).CODIGO; "");
                        "➕ Nuevo item de mantenimiento preventivo"
                    )
                  X: =14
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =42
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoEditCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 36
                  Y: =11
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: =Set(varEditPrevAbierto; false)
            - galEditPrev:
                Control: Gallery@2.15.0
                Variant: Vertical
                Properties:
                  Items: |
                    =If(
                        varModoPrev = "NUEVO";
                        Table(Defaults(DB));
                        Filter(DB; ID = varIDActivo)
                    )
                  X: =0
                  Y: =48
                  Width: =Parent.Width
                  Height: =Parent.Height - 104
                  TemplateSize: =Self.Height
                  TemplatePadding: =0
                  ShowScrollbar: =true
                  ShowNavigation: =false
                Children:
                  - lblEFCodigo:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CÓDIGO (QR)"
                        X: =14
                        Y: =6
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFCodigo:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =14
                        Y: =24
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: |
                          =If(
                              varModoPrev = "NUEVO";
                              "MTO-" & Text(Max(DB; ID) + 1; "[$-en-US]0000");
                              Coalesce(ThisItem.CODIGO; "")
                          )
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFArea:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="ÁREA *"
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =6
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFArea:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =24
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.AREA; "")
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFModulo:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="MÓDULO"
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =6
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFModulo:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =24
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.MODULO; "")
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFDesc:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="DESCRIPCIÓN *"
                        X: =14
                        Y: =64
                        Width: =300
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFDesc:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =14
                        Y: =82
                        Width: =Parent.TemplateWidth - 28
                        Height: =32
                        Default: =Coalesce(ThisItem.DESCRIPCION; "")
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFCat:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CATEGORÍA *"
                        X: =14
                        Y: =122
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - btnEFCat:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =If(IsBlank(varEditCat); "Seleccionar categoría…"; varEditCat)
                        X: =14
                        Y: =140
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Fill: =RGBA(255; 255; 255; 1)
                        Color: =If(IsBlank(varEditCat); ColorValue("#93a4b4"); ColorValue("#16273a"))
                        Size: =10
                        Align: =Align.Left
                        PaddingLeft: =9
                        BorderColor: =ColorValue("#c8d4e0")
                        BorderThickness: =1
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        OnSelect: |
                          =Set(varSelCampo; "CATEGORIA");;
                          Set(varSelAbierto; true)
                  - lblEFSub:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="SUB-CATEGORÍA"
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =122
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - btnEFSub:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =If(IsBlank(varEditSub); "Seleccionar sub-categoría…"; varEditSub)
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =140
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Fill: =RGBA(255; 255; 255; 1)
                        Color: =If(IsBlank(varEditSub); ColorValue("#93a4b4"); ColorValue("#16273a"))
                        Size: =10
                        Align: =Align.Left
                        PaddingLeft: =9
                        BorderColor: =ColorValue("#c8d4e0")
                        BorderThickness: =1
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        OnSelect: |
                          =Set(varSelCampo; "SUB_CATEGORIA");;
                          Set(varSelAbierto; true)
                  - lblEFUso:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="USO"
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =122
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFUso:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =140
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.USO; "")
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFCasa:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CASA COMERCIAL"
                        X: =14
                        Y: =180
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFCasa:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =14
                        Y: =198
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.'CASA COMERCIAL'; "")
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFUnidad:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="UNIDAD DE MEDIDA"
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =180
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFUnidad:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =198
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.'UNIDAD MEDIDA'; "")
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFCant:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CANTIDAD"
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =180
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFCant:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =198
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: =Text(Coalesce(ThisItem.CANTIDAD; 0))
                        Format: =TextFormat.Number
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - lblEFProg:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="PROGRAMACIÓN DEL SERVICIO"
                        X: =14
                        Y: =242
                        Width: =400
                        Height: =18
                        Size: =8.5
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - lblEFInst:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="FECHA DE INSTALACIÓN"
                        X: =14
                        Y: =264
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - dpEFInst:
                      Control: Classic/DatePicker@2.6.0
                      Properties:
                        X: =14
                        Y: =282
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        DefaultDate: =Coalesce(ThisItem.INSTALACION; Today())
                        Format: ="dd/mm/yyyy"
                        BorderColor: =ColorValue("#c8d4e0")
                  - lblEFUlt:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="ÚLTIMO SERVICIO *"
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =264
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - dpEFUlt:
                      Control: Classic/DatePicker@2.6.0
                      Properties:
                        X: =28 + (Parent.TemplateWidth - 42) / 3
                        Y: =282
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        DefaultDate: =Coalesce(ThisItem.'ULTIMO SERVICIO'; ThisItem.INSTALACION; Today())
                        Format: ="dd/mm/yyyy"
                        BorderColor: =ColorValue("#c8d4e0")
                  - lblEFFrec:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="FRECUENCIA (DÍAS) *"
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =264
                        Width: =200
                        Height: =16
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue("#5a6b7b")
                  - txtEFFrec:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =42 + 2 * (Parent.TemplateWidth - 42) / 3
                        Y: =282
                        Width: =(Parent.TemplateWidth - 42) / 3
                        Height: =32
                        Default: =Text(Coalesce(ThisItem.FRECUENCIA; 0))
                        Format: =TextFormat.Number
                        BorderColor: =ColorValue("#c8d4e0")
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Size: =10
                  - btnEFPreview:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: |
                          =With(
                              {
                                  frec: Value(txtEFFrec.Text);
                                  ult: dpEFUlt.SelectedDate;
                                  cat: Upper(Coalesce(varEditCat; ""))
                              };
                              If(
                                  IsBlank(ult) || frec <= 0;
                                  "Indica el último servicio y la frecuencia para calcular el próximo servicio.";
                                  With(
                                      {fp: DateAdd(ult; frec; TimeUnit.Days)};
                                      With(
                                          {
                                              rest: DateDiff(Today(); fp; TimeUnit.Days);
                                              um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                                          };
                                          "Próximo servicio: " & Text(fp; "dd/mm/yyyy") &
                                          "      " & rest & " días restantes" &
                                          "      " & If(rest < 0; "VENCIDO"; rest <= um; "POR VENCER"; "VIGENTE") &
                                          "      (aviso a " & um & " días)"
                                      )
                                  )
                              )
                          )
                        X: =14
                        Y: =324
                        Width: =Parent.TemplateWidth - 28
                        Height: =38
                        Fill: |
                          =With(
                              {
                                  frec: Value(txtEFFrec.Text);
                                  ult: dpEFUlt.SelectedDate;
                                  cat: Upper(Coalesce(varEditCat; ""))
                              };
                              If(
                                  IsBlank(ult) || frec <= 0;
                                  ColorValue("#64748b");
                                  With(
                                      {
                                          rest: DateDiff(Today(); DateAdd(ult; frec; TimeUnit.Days); TimeUnit.Days);
                                          um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                                      };
                                      If(rest < 0; ColorValue("#c62828"); rest <= um; ColorValue("#e8a020"); ColorValue("#16a34a"))
                                  )
                              )
                          )
                        Color: =RGBA(255; 255; 255; 1)
                        Size: =9.5
                        FontWeight: =FontWeight.Semibold
                        BorderColor: =RGBA(0; 0; 0; 0)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        DisplayMode: =DisplayMode.View
                  - lblEFNota:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="La fecha de instalación es informativa. El estado se calcula con ÚLTIMO SERVICIO + FRECUENCIA."
                        X: =14
                        Y: =368
                        Width: =Parent.TemplateWidth - 28
                        Height: =18
                        Size: =8
                        Color: =ColorValue("#93a4b4")
            - btnEditFotos:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="🖼 Fotos del item"
                  X: =14
                  Y: =Parent.Height - 46
                  Width: =150
                  Height: =34
                  Fill: =RGBA(255; 255; 255; 1)
                  Color: =ColorValue("#5a6b7b")
                  Size: =9.5
                  BorderColor: =ColorValue("#c8d4e0")
                  BorderThickness: =1
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  DisplayMode: =If(varModoPrev = "EDITAR"; DisplayMode.Edit; DisplayMode.Disabled)
                  OnSelect: =Set(varFotosPrevAbierto; true)
            - btnEditCancelar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Cancelar"
                  X: =Parent.Width - 290
                  Y: =Parent.Height - 46
                  Width: =120
                  Height: =34
                  Fill: =ColorValue("#64748b")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: =Set(varEditPrevAbierto; false)
            - btnEditGuardar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =If(varModoPrev = "EDITAR"; "Guardar cambios"; "Agregar item")
                  X: =Parent.Width - 160
                  Y: =Parent.Height - 46
                  Width: =146
                  Height: =34
                  Fill: =ColorValue(hexNavy)
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  DisplayMode: =If(varEsAdminMant; DisplayMode.Edit; DisplayMode.Disabled)
                  OnSelect: |
                    =If(
                        IsBlank(Trim(txtEFArea.Text)) || IsBlank(Trim(txtEFDesc.Text)) ||
                        IsBlank(varEditCat) || IsBlank(dpEFUlt.SelectedDate) || Value(txtEFFrec.Text) <= 0;
                        Notify("Completa Área, Descripción, Categoría, Último servicio y Frecuencia."; NotificationType.Error);

                        With(
                            {
                                frec: Value(txtEFFrec.Text);
                                ult: dpEFUlt.SelectedDate;
                                cat: Upper(varEditCat)
                            };
                            With(
                                {fp: DateAdd(ult; frec; TimeUnit.Days)};
                                With(
                                    {
                                        rest: DateDiff(Today(); fp; TimeUnit.Days);
                                        um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                                    };
                                    Patch(
                                        DB;
                                        If(varModoPrev = "NUEVO"; Defaults(DB); LookUp(DB; ID = varIDActivo));
                                        {
                                            Title: Left(Trim(txtEFDesc.Text); 255);
                                            CODIGO: Trim(txtEFCodigo.Text);
                                            AREA: Trim(txtEFArea.Text);
                                            MODULO: txtEFModulo.Text;
                                            DESCRIPCION: Trim(txtEFDesc.Text);
                                            CATEGORIA: varEditCat;
                                            SUB_CATEGORIA: Upper(Coalesce(varEditSub; ""));
                                            USO: txtEFUso.Text;
                                            'CASA COMERCIAL': txtEFCasa.Text;
                                            'UNIDAD MEDIDA': txtEFUnidad.Text;
                                            CANTIDAD: Value(txtEFCant.Text);
                                            INSTALACION: Coalesce(dpEFInst.SelectedDate; ult);
                                            'ULTIMO SERVICIO': ult;
                                            FRECUENCIA: frec;
                                            'PROXIMO SERVICIO': fp;
                                            'DIAS RESTANTES': rest;
                                            ESTADOS: {Value: If(rest < 0; "VENCIDO"; rest <= um; "POR VENCER"; "VIGENTE")};
                                            ULTIMO_CALCULO: Now()
                                        }
                                    )
                                )
                            )
                        );;
                        Refresh(DB);;
                        Select(btnBuildPrev);;
                        Set(varEditPrevAbierto; false);;
                        Notify(
                            If(varModoPrev = "EDITAR"; "Item actualizado."; "Item agregado.");
                            NotificationType.Success
                        )
                    )
```

**Dos variables más en `App.OnStart`:**
```powerfx
Set(varEditCat; "");;
Set(varEditSub; "");;
Set(varSelAbierto; false);;
```

**Y en `Icon4_1.OnSelect` y `icoPEditar.OnSelect`**, antes de abrir el popup, carga los valores actuales:
```powerfx
Set(varEditCat; Coalesce(LookUp(DB; ID = varIDActivo).CATEGORIA; ""));;
Set(varEditSub; Coalesce(LookUp(DB; ID = varIDActivo).SUB_CATEGORIA; ""));;
```
Y en `btnPrevAgregar.OnSelect`:
```powerfx
Set(varEditCat; "");;
Set(varEditSub; "");;
```

---

## 13. YAML · `conSelectorPrev` (popup de categoría y sub-categoría)

Un solo popup sirve para los dos botones, según `varSelCampo`.

```yaml
- conSelectorPrev:
    Control: GroupContainer@1.3.0
    Variant: ManualLayout
    Properties:
      Visible: =varSelAbierto
      X: =0
      Y: =0
      Width: =Parent.Width
      Height: =Parent.Height
      Fill: =RGBA(10; 24; 45; 0,55)
    Children:
      - cntSelCard:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =(Parent.Width - Self.Width) / 2
            Y: =(Parent.Height - Self.Height) / 2
            Width: =Min(560; Parent.Width - 24)
            Height: =Min(520; Parent.Height - 24)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recSelHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =42
                  Fill: =ColorValue(hexNavy)
            - lblSelTit:
                Control: Label@2.5.1
                Properties:
                  Text: =If(varSelCampo = "CATEGORIA"; "Seleccionar categoría"; "Seleccionar sub-categoría")
                  X: =14
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =42
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoSelCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 36
                  Y: =11
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: =Set(varSelAbierto; false)
            - txtSelNuevo:
                Control: Classic/TextInput@2.3.2
                Properties:
                  X: =14
                  Y: =54
                  Width: =Parent.Width - 150
                  Height: =34
                  Default: =""
                  HintText: ="Escribe un valor nuevo si no está en la lista"
                  BorderColor: =ColorValue("#c8d4e0")
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Size: =10
            - btnSelNuevo:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Usar"
                  X: =Parent.Width - 128
                  Y: =54
                  Width: =114
                  Height: =34
                  Fill: =ColorValue("#16a34a")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  DisplayMode: =If(IsBlank(Trim(txtSelNuevo.Text)); DisplayMode.Disabled; DisplayMode.Edit)
                  OnSelect: |
                    =If(
                        varSelCampo = "CATEGORIA";
                        Set(varEditCat; Trim(txtSelNuevo.Text));
                        Set(varEditSub; Upper(Trim(txtSelNuevo.Text)))
                    );;
                    Reset(txtSelNuevo);;
                    Set(varSelAbierto; false)
            - galSelValores:
                Control: Gallery@2.15.0
                Variant: Vertical
                Properties:
                  Items: |
                    =Sort(
                        If(
                            varSelCampo = "CATEGORIA";
                            Distinct(Filter(colPrev; !IsBlank(CATEGORIA)); CATEGORIA);
                            Distinct(Filter(colPrev; !IsBlank(SUBCAT)); SUBCAT)
                        );
                        Value
                    )
                  X: =14
                  Y: =96
                  Width: =Parent.Width - 28
                  Height: =Parent.Height - 150
                  TemplateSize: =38
                  TemplatePadding: =3
                  ShowScrollbar: =true
                  ShowNavigation: =false
                Children:
                  - btnSelValor:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =ThisItem.Value
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =34
                        Fill: |
                          =If(
                              (varSelCampo = "CATEGORIA" && varEditCat = ThisItem.Value) ||
                              (varSelCampo = "SUB_CATEGORIA" && varEditSub = ThisItem.Value);
                              ColorValue("#e8f3fb");
                              RGBA(255; 255; 255; 1)
                          )
                        Color: =ColorValue("#16273a")
                        Size: =10
                        Align: =Align.Left
                        PaddingLeft: =10
                        BorderColor: =ColorValue("#c8d4e0")
                        BorderThickness: =1
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        OnSelect: |
                          =If(
                              varSelCampo = "CATEGORIA";
                              Set(varEditCat; ThisItem.Value);
                              Set(varEditSub; ThisItem.Value)
                          );;
                          Set(varSelAbierto; false)
            - btnSelCerrar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Cancelar"
                  X: =Parent.Width - 140
                  Y: =Parent.Height - 46
                  Width: =126
                  Height: =34
                  Fill: =ColorValue("#64748b")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: =Set(varSelAbierto; false)
```

---

## 14. Orden en el árbol de la pantalla

De arriba (encima) hacia abajo:

1. `conarchivos` (evidencia del panel, ya existe)
2. `conSelectorPrev`
3. `conQRPrev`
4. `conFotosPrev`
5. `conEditPrev`
6. `conCorreoPrev`
7. `conFiltroPrev`
8. `cntPanel` y el resto de popups actuales
9. `cntPreventivo`
10. Las demás secciones
11. `btnBuildPrev`, `btnAbrirActivo` y los demás botones ocultos

---

## 15. Correo automático · flujo de Power Automate

El botón `btnCorreoEnviar` manda el aviso cuando alguien entra a la pantalla. Para que llegue solo, crea un flujo programado:

1. **Periodicidad** → todos los días a las 7:00 (hora de Guatemala).
2. **Obtener elementos** → lista `DB`.
   Consulta de filtro OData: `PROXIMO_SERVICIO le '@{addDays(utcNow(),30)}'`
   (usa el nombre interno real de la columna; por eso conviene indexarla).
3. **Redactar** → arma la tabla HTML con los elementos devueltos.
4. **Enviar un correo (V2)** → a los encargados.
5. **Condición** → si no hay elementos, termina sin enviar nada.

Así el aviso no depende de que alguien abra la aplicación.

---

## 16. Prueba rápida

1. Pega el YAML, corre la migración una sola vez y borra el botón temporal.
2. Las tarjetas deben mostrar días restantes, barra de avance y color por estado.
3. En PC se ven 3 o 4 columnas; en tablet 2; en teléfono 1. Comprueba con **Vista previa** redimensionando la ventana.
4. Filtros: marca dos categorías y una sub-categoría, aplica, y revisa que el contador del botón coincida.
5. Atajo "Vencen en 30 días": debe fijar el campo en `PROXIMO SERVICIO` y el rango de hoy a hoy + 30.
6. Toca una tarjeta → abre el panel con el flujo. Asigna y finaliza.
7. En `DB`, `ULTIMO SERVICIO` toma la fecha de fin y `PROXIMO SERVICIO` se recalcula. La tarjeta pasa a VIGENTE.
8. Escanea el QR de un item → debe abrir ese panel.
9. Adjunta una foto desde el ícono de cámara y revisa que el contador suba.
