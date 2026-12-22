# Mantenimiento preventivo · YAML completo (v2)

Sintaxis Power Fx: `;` separa argumentos, `;;` encadena, decimales con coma en RGBA.
En el YAML cada fórmula empieza con `=`. Las fórmulas de varias líneas van en bloque `|-`.

**Este documento reemplaza al anterior.** Dos cambios respecto a la v1:

1. **Se conserva la lógica por horas.** `HORAS_ACUM` y las categorías `Mesas / Electrico / Electronico` siguen contando por horas, igual que hoy. Nada de eso se quita.
2. **El correo es automático.** Se quitó el botón de aviso. El sistema manda el correo solo, una vez al día, cuando hay items vencidos o por vencer.

---

## 0. Columnas

| Nombre usado aquí | Tipo | Observación |
|---|---|---|
| `CODIGO` | Una línea de texto | **nueva** · texto del QR |
| `SUB_CATEGORIA` | Una línea de texto | **nueva** |
| `FRECUENCIA` | Número | sustituye a `VIDA UTIL` · en **días**, o en **horas** si la categoría es Mesas / Electrico / Electronico |
| `'ULTIMO SERVICIO'` | Fecha y hora | base del cálculo · sustituye el papel de `INSTALACION` |
| `'PROXIMO SERVICIO'` | Fecha y hora · **indexar** | calculada · sustituye el papel de `CAMBIO` |
| `INSTALACION` | Fecha y hora | se queda, solo informativa |
| `HORAS_ACUM` | Número | **se conserva**, sigue en uso |
| `'DIAS RESTANTES'` · `ESTADOS` · `ULTIMO_CALCULO` | igual que hoy | sin cambios |

**Lista nueva `AVISOSMANT`** (control de envíos, para no repetir el correo):

| Columna | Tipo |
|---|---|
| `Title` | Una línea de texto (clave `PREV-yyyymmdd`) |
| `FECHA` | Fecha y hora |
| `TIPO` | Elección: `PREVENTIVO` |
| `DESTINO` | Varias líneas de texto |
| `ENVIADOS` | Número |

Agrégala a la app: **Datos → Agregar datos → SharePoint**.

### Lógica de estado (idéntica a la actual, solo cambian las columnas base)

```
PROXIMO SERVICIO = ULTIMO SERVICIO + FRECUENCIA (días)
porHoras         = Upper(CATEGORIA) está en Mesas / Electrico / Electronico
restanHoras      = FRECUENCIA - HORAS_ACUM
valor            = Si porHoras → restanHoras ; si no → PROXIMO SERVICIO - hoy
DIAS RESTANTES   = Si porHoras → RoundDown(restanHoras / 24) ; si no → valor
ESTADOS          = valor < 0 → VENCIDO ; valor <= umbral → POR VENCER ; VIGENTE
umbral           = 30 / 20 / 50 según categoría
```

### Migración (una sola vez, botón temporal que luego borras)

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

---

## 1. Qué hacer con los controles existentes

| Control | Acción |
|---|---|
| `glD01_3` y todos sus hijos | `Visible` → `false`. Elimínala cuando valides. |
| `cntDV11_3` (pie actual) y `Button10` | `Visible` → `false`. Los sustituye `cntPrevPie`. |
| `Icon4_1` (lápiz del panel) | Se queda. Cambia su `OnSelect` (punto 4). |
| `btnAbrirActivo` | Se queda. Cambia su `OnSelect` (punto 4). |
| `cntPanel` y el flujo de asignación | **No se toca.** Solo cambian tres bloques de `btnGuardar` (punto 5). |
| `conarchivos` (evidencia) | Se queda. La galería de fotos es aparte. |

**Controles nuevos:** `btnBuildPrev` · `btnAvisoAuto` · `cntPreventivo` · `conFiltroPrev` · `conQRPrev` · `conFotosPrev` · `conEditPrev` · `conSelectorPrev`

---

## 2. App.Formulas → AGREGAR al final

```powerfx
lstEstadosPrev = Table(
    {VALOR: "TODOS";      DESC: "todos los items";    HEX: "#092162"};
    {VALOR: "VENCIDO";    DESC: "pasó la fecha";      HEX: "#c62828"};
    {VALOR: "POR VENCER"; DESC: "dentro del umbral";  HEX: "#e8a020"};
    {VALOR: "VIGENTE";    DESC: "en buen plazo";      HEX: "#16a34a"}
);;
lstCamposFecha = ["PROXIMO SERVICIO"; "ULTIMO SERVICIO"; "INSTALACION"];;
lstCatHoras = ["MESAS"; "ELECTRICO"; "ELECTRONICO"];;
lstUmbral30 = ["PLASTICO"; "MOTOR"; "MALLA"; "CLIMA"; "COOLING"; "VENTILADORES"; "RIEGO"; "SENSOR"];;
lstUmbral20 = ["EQUIPO"; "MAQUINARIA"; "VEHICULOS"; "HERRAMIENTAS"];;
hexNavy = "#092162";;
hexLinea = "#dfe6ee";;
hexLinea2 = "#c8d4e0";;
hexSup2 = "#f4f8fc";;
hexSup3 = "#eaf0f6";;
hexMudo = "#5a6b7b";;
hexTenue = "#93a4b4";;
```

---

## 3. App.OnStart

### 3.1 AGREGAR después de `Set(varRespTxt; "");;`

```powerfx
Set(varPrevEstado; "TODOS");;
Set(varPrevCampo; "PROXIMO SERVICIO");;
Set(varPrevD1; Blank());;
Set(varPrevD2; Blank());;
Set(varPrevBuscar; "");;
Set(varFiltroPrevAbierto; false);;
Set(varQRPrevAbierto; false);;
Set(varFotosPrevAbierto; false);;
Set(varEditPrevAbierto; false);;
Set(varSelAbierto; false);;
Set(varModoPrev; "");;
Set(varSelCampo; "");;
Set(varEditCat; "");;
Set(varEditSub; "");;
Set(varAvisoOK; false);;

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
        USO: ""; CASA: ""; UNIDAD: ""; CANTIDAD: 0;
        INSTALACION: Today(); ULTIMO: Today(); PROXIMO: Today();
        FREC: 0; UNIFREC: ""; HORASACUM: 0; DIAS: 0; NUM: 0; TXT: "";
        ESTADO: ""; HEX: ""; PCT: 0; NFOTOS: 0; TAREA: ""
    }
);;
Clear(colPrev)
```

### 3.2 REEMPLAZAR el bloque de recálculo

Es la misma lógica que tienes hoy —incluida la rama por horas— cambiando solo las columnas base.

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
                porHoras: Upper(Coalesce(A.CATEGORIA; "")) in lstCatHoras;
                restanHoras: Value(Coalesce(A.FRECUENCIA; 0)) - Coalesce(A.HORAS_ACUM; 0);
                cat: Upper(Coalesce(A.CATEGORIA; ""))
            };
            With(
                {
                    valor: If(porHoras; restanHoras; DateDiff(Today(); fProx; TimeUnit.Days));
                    um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                };
                Patch(
                    DB;
                    LookUp(DB; ID = A.ID);
                    {
                        'PROXIMO SERVICIO': fProx;
                        'DIAS RESTANTES': If(
                            porHoras;
                            RoundDown(restanHoras / 24; 0);
                            DateDiff(Today(); fProx; TimeUnit.Days)
                        );
                        ULTIMO_CALCULO: Now();
                        ESTADOS: {
                            Value: If(
                                valor < 0; "VENCIDO";
                                valor <= um; "POR VENCER";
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
Select(btnBuildPrev);;
Select(btnAvisoAuto)
```

`btnAvisoAuto` va **después** de `btnBuildPrev`, porque el correo se arma con `colPrev`.

---

## 4. Cambios en controles que ya existen

**`Icon4_1`** → `OnSelect`
```powerfx
Set(varEditCat; Coalesce(LookUp(DB; ID = varIDActivo).CATEGORIA; ""));;
Set(varEditSub; Coalesce(LookUp(DB; ID = varIDActivo).SUB_CATEGORIA; ""));;
Set(varModoPrev; "EDITAR");;
Set(varEditPrevAbierto; true)
```

**`btnAbrirActivo`** → `OnSelect`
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

## 5. `btnGuardar` · tres cambios

### 5.1 Bloque 8 — reiniciar el activo

REEMPLAZA el bloque completo. Conserva la rama por horas: al finalizar, los equipos por horas vuelven a `HORAS_ACUM = 0`.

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
                frec: Value(Coalesce(a.FRECUENCIA; 0));
                porHoras: Upper(Coalesce(a.CATEGORIA; "")) in lstCatHoras;
                cat: Upper(Coalesce(a.CATEGORIA; ""))
            };
            With(
                {
                    fProx: DateAdd(fFin; frec; TimeUnit.Days);
                    um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                };
                With(
                    {valor: If(porHoras; frec; DateDiff(Today(); fProx; TimeUnit.Days))};
                    Patch(
                        DB;
                        a;
                        {
                            'ULTIMO SERVICIO': fFin;
                            'PROXIMO SERVICIO': fProx;
                            HORAS_ACUM: 0;
                            'DIAS RESTANTES': If(porHoras; RoundDown(frec / 24; 0); valor);
                            ESTADOS: {Value: If(valor < 0; "VENCIDO"; valor <= um; "POR VENCER"; "VIGENTE")};
                            ULTIMO_CALCULO: varAhora
                        }
                    )
                )
            )
        )
    )
);;
```

### 5.2 Bloque 9 — correo del panel

Cambia la fila `"Proximo cambio"` por:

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

### 5.3 Bloque 10 — refrescar

Sustituye:
```powerfx
If(varTipoPanel = "PREVENTIVO"; Refresh(DB));;
```
por:
```powerfx
If(varTipoPanel = "PREVENTIVO"; Refresh(DB);; Select(btnBuildPrev));;
```

---

## 6. `btnBuildPrev` — arma la colección de la galería

Botón clásico a nivel de pantalla · `Visible` = `false` · `Width` = `1` · `Height` = `1`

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
                hAcum: Coalesce(A.HORAS_ACUM; 0);
                cat: Upper(Coalesce(A.CATEGORIA; ""))
            };
            With(
                {
                    fProx: DateAdd(fUlt; frec; TimeUnit.Days);
                    porHoras: cat in lstCatHoras;
                    restanHoras: frec - hAcum;
                    um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                };
                With(
                    {
                        valor: If(porHoras; restanHoras; DateDiff(Today(); fProx; TimeUnit.Days));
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
                        INSTALACION: A.INSTALACION;
                        ULTIMO: fUlt;
                        PROXIMO: fProx;
                        FREC: frec;
                        UNIFREC: If(porHoras; "horas"; "días");
                        HORASACUM: hAcum;
                        DIAS: If(porHoras; RoundDown(restanHoras / 24; 0); valor);
                        NUM: Abs(valor);
                        TXT: If(
                            porHoras;
                            If(valor < 0; "horas de atraso"; "horas restantes");
                            If(valor < 0; "días de atraso"; "días restantes")
                        );
                        ESTADO: If(valor < 0; "VENCIDO"; valor <= um; "POR VENCER"; "VIGENTE");
                        HEX: If(valor < 0; "#c62828"; valor <= um; "#e8a020"; "#16a34a");
                        PCT: If(
                            frec <= 0;
                            100;
                            If(
                                porHoras;
                                Max(0; Min(100; RoundDown(hAcum / frec * 100; 0)));
                                Max(0; Min(100; RoundDown(trans / frec * 100; 0)))
                            )
                        );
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

> Si `DB` pasa de unos 800 registros, quita las dos últimas líneas (`NFOTOS` y `TAREA`): son las que consultan por fila.

---

## 7. `btnAvisoAuto` — correo automático de vencimientos

Botón clásico a nivel de pantalla · `Visible` = `false` · `Width` = `1` · `Height` = `1`

Nadie lo presiona. Lo dispara `App.OnStart`. Revisa si ya se mandó el aviso hoy; si no, lo manda y lo registra en `AVISOSMANT`.

`OnSelect`
```powerfx
With(
    {
        clave: "PREV-" & Text(Today(); "[$-en-US]yyyymmdd");
        pend: Sort(Filter(colPrev; ESTADO in ["VENCIDO"; "POR VENCER"]); DIAS; SortOrder.Ascending)
    };
    If(
        CountRows(pend) > 0 && IsBlank(LookUp(AVISOSMANT; Title = clave));

        With(
            {
                dest: Concat(
                    Filter(ROLESMANT; ROL.Value in ["ADMIN"; "ENCARGADO"]);
                    Lower(Title);
                    ";"
                )
            };
            If(
                IsBlank(dest);
                Notify("No hay encargados con correo en ROLESMANT."; NotificationType.Warning);

                Set(varAvisoOK; true);;
                IfError(
                    Office365Outlook.SendEmailV2(
                        dest;
                        "Mantenimiento preventivo · " &
                        CountRows(Filter(pend; ESTADO = "VENCIDO")) & " vencidos y " &
                        CountRows(Filter(pend; ESTADO = "POR VENCER")) & " por vencer";
                        "<div style='font-family:Segoe UI,Arial,sans-serif;color:#16273a;font-size:13px'>" &
                        "<h3 style='color:#092162;margin-bottom:4px'>Items que requieren atencion</h3>" &
                        "<p>Al " & Text(Today(); "dd/mm/yyyy") & " hay <b style='color:#c62828'>" &
                        CountRows(Filter(pend; ESTADO = "VENCIDO")) & " item(s) vencidos</b> y <b style='color:#e8a020'>" &
                        CountRows(Filter(pend; ESTADO = "POR VENCER")) & " por vencer</b>.</p>" &
                        "<table style='border-collapse:collapse;font-size:12px;width:100%'>" &
                        "<tr style='background:#092162;color:#fff'>" &
                        "<th style='padding:6px 8px;text-align:left'>Codigo</th>" &
                        "<th style='padding:6px 8px;text-align:left'>Area</th>" &
                        "<th style='padding:6px 8px;text-align:left'>Descripcion</th>" &
                        "<th style='padding:6px 8px;text-align:left'>Sub-categoria</th>" &
                        "<th style='padding:6px 8px'>Proximo servicio</th>" &
                        "<th style='padding:6px 8px'>Restante</th></tr>" &
                        Concat(
                            pend As I;
                            "<tr><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.CODIGO &
                            "</td><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.AREA &
                            "</td><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.DESCRIPCION &
                            "</td><td style='padding:5px 8px;border:1px solid #dfe6ee'>" & I.SUBCAT &
                            "</td><td style='padding:5px 8px;border:1px solid #dfe6ee;text-align:center'>" &
                            Text(I.PROXIMO; "dd/mm/yyyy") &
                            "</td><td style='padding:5px 8px;border:1px solid #dfe6ee;text-align:center;font-weight:700;color:" &
                            I.HEX & "'>" & I.NUM & " " & I.TXT & "</td></tr>"
                        ) &
                        "</table>" &
                        "<p style='font-size:11px;color:#93a4b4;margin-top:12px'>Mensaje automatico &middot; Equipo de Mantenimiento</p></div>";
                        {IsHtml: true}
                    );
                    Set(varAvisoOK; false)
                );;
                If(
                    varAvisoOK;
                    Patch(
                        AVISOSMANT;
                        Defaults(AVISOSMANT);
                        {
                            Title: clave;
                            FECHA: Now();
                            TIPO: {Value: "PREVENTIVO"};
                            DESTINO: dest;
                            ENVIADOS: CountRows(pend)
                        }
                    )
                )
            )
        )
    )
)
```

### Importante sobre este envío

Funciona sin que nadie toque nada, pero **solo corre cuando alguien abre la aplicación**, y el correo sale a nombre de quien la abrió primero ese día. Si nadie entra un lunes, ese día no sale aviso.

Para que el envío sea independiente de la app, duplica el aviso en un flujo programado. Es la forma correcta y toma diez minutos:

1. **Periodicidad** → diario, 7:00, hora de Guatemala.
2. **Obtener elementos** → lista `DB`
   Consulta de filtro: `PROXIMO_SERVICIO le '@{addDays(utcNow(),30)}'`
   (usa el nombre interno real de la columna; por eso conviene indexarla)
3. **Condición** → `length(body('Obtener_elementos')?['value'])` es mayor que 0
4. **Redactar** → arma la tabla HTML con los elementos devueltos
5. **Enviar un correo (V2)** → a los encargados, desde una cuenta de servicio

Con el flujo activo puedes dejar `btnAvisoAuto` como respaldo: la lista `AVISOSMANT` evita que salgan dos correos el mismo día.

---

## 8. Mapa de posiciones de la tarjeta

Referencia para verificar el pegado. `TW` = `Parent.TemplateWidth`.

| Control | X | Y | Ancho | Alto |
|---|---|---|---|---|
| `btnPCard` (fondo) | 3 | 3 | TW − 6 | 250 |
| `recPFranja` | 3 | 4 | 4 | 248 |
| `btnPCodigo` | 17 | 13 | 84 | 20 |
| `lblPUbic` | 105 | 13 | TW − 122 | 20 |
| `lblPDesc` | 17 | 39 | TW − 34 | 36 |
| `btnPCat` | 17 | 79 | calculado | 19 |
| `btnPSub` | tras `btnPCat` | 79 | calculado | 19 |
| `btnPCaja` | 17 | 104 | TW − 34 | 70 |
| `lblPNum` | 27 | 112 | 72 | 30 |
| `lblPTxt` | 27 + ancho núm. | 124 | 110 | 16 |
| `btnPBadge` | derecha − 10 | 112 | calculado | 19 |
| `lblPProx` | TW − 190 | 133 | 163 | 16 |
| `recPBarraBg` | 27 | 156 | TW − 54 | 6 |
| `recPBarra` | 27 | 156 | proporcional | 6 |
| `lblPMeta1` | 17 | 182 | TW − 34 | 16 |
| `lblPMeta2` | 17 | 199 | TW − 34 | 16 |
| `recPSep` | 17 | 220 | TW − 34 | 1 |
| `btnPTarea` | 17 | 226 | calculado | 20 |
| `btnPHit` (clic) | 3 | 3 | TW − 6 | 215 |
| `icoPQR` | TW − 113 | 225 | 22 | 22 |
| `icoPEditar` | TW − 79 | 225 | 22 | 22 |
| `icoPFotos` | TW − 45 | 225 | 22 | 22 |
| `lblPNFotos` | TW − 30 | 221 | 16 | 14 |

Los tres iconos quedan **fuera** del área de `btnPHit` (que termina en Y = 218), así que no hay conflicto de clics.

**Orden en el árbol, de atrás hacia adelante:**
`btnPCard` → `recPFranja` → `btnPCodigo` → `lblPUbic` → `lblPDesc` → `btnPCat` → `btnPSub` → `btnPCaja` → `lblPNum` → `lblPTxt` → `btnPBadge` → `lblPProx` → `recPBarraBg` → `recPBarra` → `lblPMeta1` → `lblPMeta2` → `recPSep` → `btnPTarea` → **`btnPHit`** → `icoPQR` → `icoPEditar` → `icoPFotos` → `lblPNFotos`

`btnPHit` tiene que quedar **delante de las etiquetas**. Si al pegar queda detrás, selecciónalo y usa *Reordenar → Traer al frente*, y luego trae al frente los cuatro últimos.

---

## 9. YAML · `cntPreventivo`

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

      # =============== BARRA SUPERIOR ===============
      - cntPrevBarra:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =10
            Y: =10
            Width: =Parent.Width - 20
            Height: =If(Parent.Width < bpDesktop; 136; 58)
            Fill: =RGBA(255; 255; 255; 1)
            BorderColor: =ColorValue(hexLinea)
            BorderThickness: =1
          Children:
            - lblPrevTitulo:
                Control: Label@2.5.1
                Properties:
                  Text: ="🗓 Mantenimiento preventivo"
                  X: =14
                  Y: =8
                  Width: =340
                  Height: =22
                  Size: =14
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(hexNavy)
            - lblPrevSub:
                Control: Label@2.5.1
                Properties:
                  Text: ="El estado sale de ÚLTIMO SERVICIO + FRECUENCIA = PRÓXIMO SERVICIO"
                  X: =14
                  Y: =30
                  Width: =Parent.Width - 28
                  Height: =18
                  Size: =9
                  Color: =ColorValue(hexMudo)
                  Visible: =Parent.Width > bpCel
            - txtPrevBuscar:
                Control: Classic/TextInput@2.3.2
                Properties:
                  X: =If(Parent.Width < bpDesktop; 14; Parent.Width - 616)
                  Y: =If(Parent.Width < bpDesktop; 52; 12)
                  Width: =If(Parent.Width < bpDesktop; Parent.Width - 28; 248)
                  Height: =34
                  Default: =""
                  HintText: ="Buscar por código, área, equipo o categoría"
                  Size: =10
                  BorderColor: =ColorValue(hexLinea2)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnChange: =Set(varPrevBuscar; Trim(Self.Text))
            - btnPrevFiltro:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: |
                    ="⚙️ Filtros" &
                    With(
                        {
                            n: If(varPrevEstado = "TODOS"; 0; 1) +
                               If(IsEmpty(colFiltroCat); 0; 1) +
                               If(IsEmpty(colFiltroSub); 0; 1) +
                               If(IsBlank(varPrevD1) && IsBlank(varPrevD2); 0; 1)
                        };
                        If(n = 0; ""; " (" & n & ")")
                    )
                  X: =If(Parent.Width < bpDesktop; 14; Parent.Width - 360)
                  Y: =If(Parent.Width < bpDesktop; 94; 12)
                  Width: =If(Parent.Width < bpDesktop; (Parent.Width - 44) / 3; 100)
                  Height: =34
                  Fill: =RGBA(255; 255; 255; 1)
                  HoverFill: =ColorValue(hexSup2)
                  Color: =ColorValue(hexMudo)
                  Size: =10
                  FontWeight: =FontWeight.Semibold
                  BorderColor: =ColorValue(hexLinea2)
                  BorderThickness: =1
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: |
                    =ClearCollect(colFiltroCatTmp; colFiltroCat);;
                    ClearCollect(colFiltroSubTmp; colFiltroSub);;
                    Set(varFiltroPrevAbierto; true)
            - btnPrevQR:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="🔳 Escanear QR"
                  X: =If(Parent.Width < bpDesktop; 24 + (Parent.Width - 44) / 3; Parent.Width - 252)
                  Y: =If(Parent.Width < bpDesktop; 94; 12)
                  Width: =If(Parent.Width < bpDesktop; (Parent.Width - 44) / 3; 110)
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
                    =Set(varIDActivo; 0);;
                    Reset(txtQRCodigo);;
                    Set(varQRPrevAbierto; true)
            - btnPrevAgregar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="➕ Agregar item"
                  X: =If(Parent.Width < bpDesktop; 34 + 2 * (Parent.Width - 44) / 3; Parent.Width - 134)
                  Y: =If(Parent.Width < bpDesktop; 94; 12)
                  Width: =If(Parent.Width < bpDesktop; (Parent.Width - 44) / 3; 120)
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
                    Set(varEditCat; "");;
                    Set(varEditSub; "");;
                    Set(varEditPrevAbierto; true)

      # =============== GALERÍA DE ESTATUS (radio 4) ===============
      - galPrevEstados:
          Control: Gallery@2.15.0
          Variant: Horizontal
          Properties:
            Items: =lstEstadosPrev
            X: =10
            Y: =cntPrevBarra.Y + cntPrevBarra.Height + 8
            Width: =Parent.Width - 20
            Height: =If(Parent.Width < bpCel; 116; 58)
            TemplateSize: =If(Parent.Width < bpCel; (Self.Width - 10) / 2; (Self.Width - 20) / 4)
            TemplatePadding: =5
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
                  Height: =52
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
            - recEstFranja:
                Control: Rectangle@2.3.0
                Properties:
                  X: =1
                  Y: =1
                  Width: =4
                  Height: =50
                  Fill: =ColorValue(ThisItem.HEX)
            - btnEstRadioExt:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =16
                  Y: =17
                  Width: =18
                  Height: =18
                  Fill: =RGBA(255; 255; 255; 1)
                  BorderColor: =If(varPrevEstado = ThisItem.VALOR; ColorValue(ThisItem.HEX); ColorValue(hexLinea2))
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
                  X: =20
                  Y: =21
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
                  X: =42
                  Y: =9
                  Width: =Parent.TemplateWidth - 112
                  Height: =17
                  Size: =9
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(hexMudo)
            - lblEstDesc:
                Control: Label@2.5.1
                Properties:
                  Text: =ThisItem.DESC
                  X: =42
                  Y: =26
                  Width: =Parent.TemplateWidth - 112
                  Height: =16
                  Size: =8
                  Color: =ColorValue(hexTenue)
                  Visible: =Parent.Width > bpCel
            - lblEstN:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =Text(
                        CountRows(
                            Filter(colPrev; ThisItem.VALOR = "TODOS" || ESTADO = ThisItem.VALOR)
                        )
                    )
                  X: =Parent.TemplateWidth - 68
                  Y: =10
                  Width: =56
                  Height: =32
                  Size: =17
                  FontWeight: =FontWeight.Bold
                  Align: =Align.Right
                  Color: =ColorValue(ThisItem.HEX)

      # =============== CHIPS DE FILTRO ACTIVO ===============
      - lblPrevChips:
          Control: Label@2.5.1
          Properties:
            Text: |
              =If(
                  varPrevEstado = "TODOS" && IsEmpty(colFiltroCat) && IsEmpty(colFiltroSub) &&
                  IsBlank(varPrevD1) && IsBlank(varPrevD2) && IsBlank(varPrevBuscar);
                  "Sin filtros aplicados · se muestran todos los items";
                  "Filtros:   " &
                  If(varPrevEstado = "TODOS"; ""; varPrevEstado & "      ") &
                  If(IsEmpty(colFiltroCat); ""; "Categoría: " & Concat(colFiltroCat; VALOR; ", ") & "      ") &
                  If(IsEmpty(colFiltroSub); ""; "Sub-categoría: " & Concat(colFiltroSub; VALOR; ", ") & "      ") &
                  If(
                      IsBlank(varPrevD1) && IsBlank(varPrevD2);
                      "";
                      varPrevCampo & ": " &
                      If(IsBlank(varPrevD1); "inicio"; Text(varPrevD1; "dd/mm/yyyy")) & " a " &
                      If(IsBlank(varPrevD2); "en adelante"; Text(varPrevD2; "dd/mm/yyyy")) & "      "
                  ) &
                  If(IsBlank(varPrevBuscar); ""; "Búsqueda: " & varPrevBuscar)
              )
            X: =14
            Y: =galPrevEstados.Y + galPrevEstados.Height + 6
            Width: =Parent.Width - 130
            Height: =18
            Size: =9
            Color: =ColorValue(hexMudo)
      - btnPrevLimpiar:
          Control: Classic/Button@2.2.0
          Properties:
            Text: ="Limpiar"
            X: =Parent.Width - 108
            Y: =galPrevEstados.Y + galPrevEstados.Height + 2
            Width: =98
            Height: =26
            Fill: =RGBA(255; 255; 255; 1)
            HoverFill: =ColorValue(hexSup2)
            Color: =ColorValue(hexMudo)
            Size: =9
            BorderColor: =ColorValue(hexLinea2)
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

      # =============== GALERÍA DE ITEMS ===============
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
                          Switch(
                              varPrevCampo;
                              "INSTALACION"; INSTALACION;
                              "ULTIMO SERVICIO"; ULTIMO;
                              PROXIMO
                          ) >= varPrevD1
                      );
                      (
                          IsBlank(varPrevD2) ||
                          Switch(
                              varPrevCampo;
                              "INSTALACION"; INSTALACION;
                              "ULTIMO SERVICIO"; ULTIMO;
                              PROXIMO
                          ) <= varPrevD2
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
            Y: =galPrevEstados.Y + galPrevEstados.Height + 32
            Width: =Parent.Width - 20
            Height: =Parent.Height - Self.Y - 58
            TemplateSize: =262
            TemplatePadding: =6
            WrapCount: =If(Self.Width < 600; 1; Self.Width < 940; 2; Self.Width < 1420; 3; 4)
            ShowScrollbar: =true
            Layout: =Layout.Vertical
          Children:

            # ---- fondo ----
            - btnPCard:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =3
                  Y: =3
                  Width: =Parent.TemplateWidth - 6
                  Height: =250
                  Fill: =RGBA(255; 255; 255; 1)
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
                  X: =3
                  Y: =4
                  Width: =4
                  Height: =248
                  Fill: =ColorValue(ThisItem.HEX)

            # ---- encabezado ----
            - btnPCodigo:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =ThisItem.CODIGO
                  X: =17
                  Y: =13
                  Width: =84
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
                  X: =105
                  Y: =13
                  Width: =Parent.TemplateWidth - 122
                  Height: =20
                  Size: =9.5
                  FontWeight: =FontWeight.Semibold
                  Color: =ColorValue(hexMudo)

            # ---- descripción y taxonomía ----
            - lblPDesc:
                Control: Label@2.5.1
                Properties:
                  Text: =ThisItem.DESCRIPCION
                  X: =17
                  Y: =39
                  Width: =Parent.TemplateWidth - 34
                  Height: =36
                  Size: =11
                  FontWeight: =FontWeight.Semibold
                  Color: =ColorValue("#16273a")
                  VerticalAlign: =VerticalAlign.Top
            - btnPCat:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =Upper(ThisItem.CATEGORIA)
                  X: =17
                  Y: =79
                  Width: =Min(132; Len(ThisItem.CATEGORIA) * 7 + 20)
                  Height: =19
                  Fill: =ColorValue(hexSup3)
                  Color: =ColorValue(hexMudo)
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
                  Y: =79
                  Width: =Min(156; Len(ThisItem.SUBCAT) * 7 + 20)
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

            # ---- caja de estado ----
            - btnPCaja:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =17
                  Y: =104
                  Width: =Parent.TemplateWidth - 34
                  Height: =70
                  Fill: =ColorValue(hexSup2)
                  BorderColor: =ColorValue(hexLinea)
                  BorderThickness: =1
                  RadiusTopLeft: =9
                  RadiusTopRight: =9
                  RadiusBottomLeft: =9
                  RadiusBottomRight: =9
                  DisplayMode: =DisplayMode.View
            - lblPNum:
                Control: Label@2.5.1
                Properties:
                  Text: =Text(ThisItem.NUM)
                  X: =27
                  Y: =112
                  Width: =72
                  Height: =30
                  Size: =19
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(ThisItem.HEX)
            - lblPTxt:
                Control: Label@2.5.1
                Properties:
                  Text: =ThisItem.TXT
                  X: =27 + Len(Text(ThisItem.NUM)) * 12
                  Y: =124
                  Width: =110
                  Height: =16
                  Size: =8.5
                  FontWeight: =FontWeight.Semibold
                  Color: =ColorValue(ThisItem.HEX)
            - btnPBadge:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =ThisItem.ESTADO
                  X: =Parent.TemplateWidth - 27 - Min(104; Len(ThisItem.ESTADO) * 7 + 20)
                  Y: =112
                  Width: =Min(104; Len(ThisItem.ESTADO) * 7 + 20)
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
                  X: =Parent.TemplateWidth - 190
                  Y: =133
                  Width: =163
                  Height: =16
                  Size: =8.5
                  Align: =Align.Right
                  Color: =ColorValue(hexMudo)
            - recPBarraBg:
                Control: Rectangle@2.3.0
                Properties:
                  X: =27
                  Y: =156
                  Width: =Parent.TemplateWidth - 54
                  Height: =6
                  Fill: =ColorValue("#dce4ed")
            - recPBarra:
                Control: Rectangle@2.3.0
                Properties:
                  X: =27
                  Y: =156
                  Width: =(Parent.TemplateWidth - 54) * ThisItem.PCT / 100
                  Height: =6
                  Fill: =ColorValue(ThisItem.HEX)

            # ---- metadatos ----
            - lblPMeta1:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    ="Último " & Text(ThisItem.ULTIMO; "dd/mm/yyyy") &
                    "      Cada " & ThisItem.FREC & " " & ThisItem.UNIFREC &
                    If(
                        ThisItem.UNIFREC = "horas";
                        "      Acum. " & ThisItem.HORASACUM & " h";
                        "      Instalado " & Text(ThisItem.INSTALACION; "dd/mm/yyyy")
                    )
                  X: =17
                  Y: =182
                  Width: =Parent.TemplateWidth - 34
                  Height: =16
                  Size: =8.5
                  Color: =ColorValue(hexMudo)
            - lblPMeta2:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =ThisItem.USO & "      " & ThisItem.CASA & "      " &
                    ThisItem.CANTIDAD & " " & ThisItem.UNIDAD
                  X: =17
                  Y: =199
                  Width: =Parent.TemplateWidth - 34
                  Height: =16
                  Size: =8
                  Color: =ColorValue(hexTenue)
            - recPSep:
                Control: Rectangle@2.3.0
                Properties:
                  X: =17
                  Y: =220
                  Width: =Parent.TemplateWidth - 34
                  Height: =1
                  Fill: =ColorValue(hexLinea)

            # ---- pie ----
            - btnPTarea:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =If(IsBlank(ThisItem.TAREA); "SIN TAREA"; "TAREA " & ThisItem.TAREA)
                  X: =17
                  Y: =226
                  Width: =Min(146; Len(ThisItem.TAREA) * 7 + 78)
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
                        ColorValue(hexTenue)
                    )
                  Size: =7.5
                  FontWeight: =FontWeight.Bold
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =4
                  RadiusTopRight: =4
                  RadiusBottomLeft: =4
                  RadiusBottomRight: =4
                  DisplayMode: =DisplayMode.View

            # ---- zona clicable (delante de las etiquetas) ----
            - btnPHit:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: =""
                  X: =3
                  Y: =3
                  Width: =Parent.TemplateWidth - 6
                  Height: =215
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

            # ---- iconos (fuera del área de btnPHit) ----
            - icoPQR:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Hamburger
                  X: =Parent.TemplateWidth - 113
                  Y: =225
                  Width: =22
                  Height: =22
                  Color: =ColorValue(hexMudo)
                  HoverColor: =ColorValue(hexNavy)
                  Tooltip: ="Ver código QR"
                  OnSelect: |
                    =Set(varIDActivo; ThisItem.IDSP);;
                    Set(varQRPrevAbierto; true)
            - icoPEditar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Edit
                  X: =Parent.TemplateWidth - 79
                  Y: =225
                  Width: =22
                  Height: =22
                  Color: =ColorValue(hexMudo)
                  HoverColor: =ColorValue(hexNavy)
                  Tooltip: ="Editar item"
                  Visible: =varEsAdminMant
                  OnSelect: |
                    =Set(varIDActivo; ThisItem.IDSP);;
                    Set(varEditCat; ThisItem.CATEGORIA);;
                    Set(varEditSub; ThisItem.SUBCAT);;
                    Set(varModoPrev; "EDITAR");;
                    Set(varEditPrevAbierto; true)
            - icoPFotos:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Camera
                  X: =Parent.TemplateWidth - 45
                  Y: =225
                  Width: =22
                  Height: =22
                  Color: =If(ThisItem.NFOTOS > 0; ColorValue("#1f8fcf"); ColorValue(hexMudo))
                  HoverColor: =ColorValue(hexNavy)
                  Tooltip: ="Fotos del item"
                  OnSelect: |
                    =Set(varIDActivo; ThisItem.IDSP);;
                    Set(varFotosPrevAbierto; true)
            - lblPNFotos:
                Control: Label@2.5.1
                Properties:
                  Text: =Text(ThisItem.NFOTOS)
                  X: =Parent.TemplateWidth - 30
                  Y: =221
                  Width: =16
                  Height: =14
                  Size: =7
                  FontWeight: =FontWeight.Bold
                  Align: =Align.Center
                  Color: =ColorValue("#1f8fcf")
                  Visible: =ThisItem.NFOTOS > 0

      # =============== PIE ===============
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
                    =CountRows(galPrevItems.AllItems) & " de " & CountRows(colPrev) & " item(s)      " &
                    CountRows(Filter(colPrev; ESTADO = "VENCIDO")) & " vencido(s)      " &
                    CountRows(Filter(colPrev; ESTADO = "POR VENCER")) & " por vencer"
                  X: =14
                  Y: =11
                  Width: =Parent.Width - 190
                  Height: =20
                  Size: =9.5
                  Color: =ColorValue(hexMudo)
            - btnPieRefrescar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="🔄 Actualizar"
                  X: =Parent.Width - 164
                  Y: =6
                  Width: =150
                  Height: =30
                  Fill: =RGBA(255; 255; 255; 1)
                  HoverFill: =ColorValue(hexSup2)
                  Color: =ColorValue(hexMudo)
                  Size: =9
                  BorderColor: =ColorValue(hexLinea2)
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

---

## 10. YAML · `conFiltroPrev`

Va **a nivel de pantalla**. Alturas fijas para que las secciones no se encimen.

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
            Width: =Min(860; Parent.Width - 24)
            Height: =Min(600; Parent.Height - 24)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recFiltroHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =44
                  Fill: =ColorValue(hexNavy)
            - lblFiltroTit:
                Control: Label@2.5.1
                Properties:
                  Text: ="⚙️ Filtros de mantenimiento preventivo"
                  X: =16
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =44
                  Size: =11.5
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoFiltroCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 38
                  Y: =12
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: =Set(varFiltroPrevAbierto; false)

            # ---- estado ----
            - lblFEstTit:
                Control: Label@2.5.1
                Properties:
                  Text: ="ESTADO DEL ITEM"
                  X: =16
                  Y: =54
                  Width: =300
                  Height: =16
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(hexMudo)
            - galFiltroEstado:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =lstEstadosPrev
                  X: =16
                  Y: =72
                  Width: =Parent.Width - 32
                  Height: =If(Parent.Width < 620; 76; 36)
                  TemplateSize: =If(Parent.Width < 620; (Self.Width - 8) / 2; (Self.Width - 16) / 4)
                  TemplatePadding: =4
                  WrapCount: =If(Parent.Width < 620; 2; 4)
                  ShowScrollbar: =false
                  ShowNavigation: =false
                  Layout: =Layout.Vertical
                Children:
                  - btnFEst:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =If(varPrevEstado = ThisItem.VALOR; "◉  "; "◯  ") & ThisItem.VALOR
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =32
                        Fill: =If(varPrevEstado = ThisItem.VALOR; ColorValue("#f2f7fc"); RGBA(255; 255; 255; 1))
                        HoverFill: =ColorValue(hexSup2)
                        Color: =ColorValue(ThisItem.HEX)
                        Size: =9.5
                        FontWeight: =FontWeight.Semibold
                        Align: =Align.Left
                        PaddingLeft: =10
                        BorderColor: =If(varPrevEstado = ThisItem.VALOR; ColorValue(ThisItem.HEX); ColorValue(hexLinea2))
                        BorderThickness: =If(varPrevEstado = ThisItem.VALOR; 2; 1)
                        RadiusTopLeft: =8
                        RadiusTopRight: =8
                        RadiusBottomLeft: =8
                        RadiusBottomRight: =8
                        OnSelect: =Set(varPrevEstado; ThisItem.VALOR)

            # ---- categorías ----
            - lblFCatTit:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    ="CATEGORÍA · " & If(IsEmpty(colFiltroCatTmp); "TODAS"; CountRows(colFiltroCatTmp) & " SELECCIONADA(S)")
                  X: =16
                  Y: =galFiltroEstado.Y + galFiltroEstado.Height + 12
                  Width: =420
                  Height: =16
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(hexMudo)
            - galFiltroCat:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =Sort(Distinct(colPrev; CATEGORIA); Value)
                  X: =16
                  Y: =lblFCatTit.Y + 20
                  Width: =Parent.Width - 32
                  Height: =80
                  TemplateSize: =If(Parent.Width < 620; (Self.Width - 8) / 2; (Self.Width - 16) / 4)
                  TemplatePadding: =4
                  WrapCount: =If(Parent.Width < 620; 2; 4)
                  ShowScrollbar: =true
                  ShowNavigation: =false
                  Layout: =Layout.Vertical
                Children:
                  - btnFCat:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: |
                          =If(ThisItem.Value in colFiltroCatTmp.VALOR; "☑  "; "☐  ") & ThisItem.Value &
                          "  (" & CountRows(Filter(colPrev; CATEGORIA = ThisItem.Value)) & ")"
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =32
                        Fill: =If(ThisItem.Value in colFiltroCatTmp.VALOR; ColorValue("#e8f3fb"); RGBA(255; 255; 255; 1))
                        HoverFill: =ColorValue(hexSup2)
                        Color: =If(ThisItem.Value in colFiltroCatTmp.VALOR; ColorValue(hexNavy); ColorValue(hexMudo))
                        Size: =9
                        Align: =Align.Left
                        PaddingLeft: =10
                        BorderColor: =If(ThisItem.Value in colFiltroCatTmp.VALOR; ColorValue("#1f8fcf"); ColorValue(hexLinea2))
                        BorderThickness: =1
                        RadiusTopLeft: =16
                        RadiusTopRight: =16
                        RadiusBottomLeft: =16
                        RadiusBottomRight: =16
                        OnSelect: |
                          =If(
                              ThisItem.Value in colFiltroCatTmp.VALOR;
                              RemoveIf(colFiltroCatTmp; VALOR = ThisItem.Value);
                              Collect(colFiltroCatTmp; {VALOR: ThisItem.Value})
                          )

            # ---- sub-categorías ----
            - lblFSubTit:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    ="SUB-CATEGORÍA · " & If(IsEmpty(colFiltroSubTmp); "TODAS"; CountRows(colFiltroSubTmp) & " SELECCIONADA(S)")
                  X: =16
                  Y: =galFiltroCat.Y + galFiltroCat.Height + 10
                  Width: =420
                  Height: =16
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(hexMudo)
            - galFiltroSub:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =Sort(Distinct(Filter(colPrev; !IsBlank(SUBCAT)); SUBCAT); Value)
                  X: =16
                  Y: =lblFSubTit.Y + 20
                  Width: =Parent.Width - 32
                  Height: =80
                  TemplateSize: =If(Parent.Width < 620; (Self.Width - 8) / 2; (Self.Width - 16) / 4)
                  TemplatePadding: =4
                  WrapCount: =If(Parent.Width < 620; 2; 4)
                  ShowScrollbar: =true
                  ShowNavigation: =false
                  Layout: =Layout.Vertical
                Children:
                  - btnFSub:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: |
                          =If(ThisItem.Value in colFiltroSubTmp.VALOR; "☑  "; "☐  ") & ThisItem.Value &
                          "  (" & CountRows(Filter(colPrev; SUBCAT = ThisItem.Value)) & ")"
                        X: =0
                        Y: =0
                        Width: =Parent.TemplateWidth
                        Height: =32
                        Fill: =If(ThisItem.Value in colFiltroSubTmp.VALOR; ColorValue("#e8f3fb"); RGBA(255; 255; 255; 1))
                        HoverFill: =ColorValue(hexSup2)
                        Color: =If(ThisItem.Value in colFiltroSubTmp.VALOR; ColorValue(hexNavy); ColorValue(hexMudo))
                        Size: =9
                        Align: =Align.Left
                        PaddingLeft: =10
                        BorderColor: =If(ThisItem.Value in colFiltroSubTmp.VALOR; ColorValue("#1f8fcf"); ColorValue(hexLinea2))
                        BorderThickness: =1
                        RadiusTopLeft: =16
                        RadiusTopRight: =16
                        RadiusBottomLeft: =16
                        RadiusBottomRight: =16
                        OnSelect: |
                          =If(
                              ThisItem.Value in colFiltroSubTmp.VALOR;
                              RemoveIf(colFiltroSubTmp; VALOR = ThisItem.Value);
                              Collect(colFiltroSubTmp; {VALOR: ThisItem.Value})
                          )

            # ---- rango de fechas ----
            - lblFFecTit:
                Control: Label@2.5.1
                Properties:
                  Text: ="RANGO DE FECHAS"
                  X: =16
                  Y: =galFiltroSub.Y + galFiltroSub.Height + 10
                  Width: =300
                  Height: =16
                  Size: =8.5
                  FontWeight: =FontWeight.Bold
                  Color: =ColorValue(hexMudo)
            - galFiltroCampo:
                Control: Gallery@2.15.0
                Variant: Horizontal
                Properties:
                  Items: =lstCamposFecha
                  X: =16
                  Y: =lblFFecTit.Y + 20
                  Width: =Parent.Width - 32
                  Height: =34
                  TemplateSize: =(Self.Width - 12) / 3
                  TemplatePadding: =4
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
                        Height: =32
                        Fill: =If(varPrevCampo = ThisItem.Value; ColorValue(hexNavy); RGBA(255; 255; 255; 1))
                        HoverFill: =If(varPrevCampo = ThisItem.Value; ColorValue(hexNavy); ColorValue(hexSup2))
                        Color: =If(varPrevCampo = ThisItem.Value; RGBA(255; 255; 255; 1); ColorValue(hexMudo))
                        Size: =9
                        FontWeight: =FontWeight.Semibold
                        BorderColor: =ColorValue(hexLinea2)
                        BorderThickness: =1
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        OnSelect: =Set(varPrevCampo; ThisItem.Value)
            - dpFiltroD1:
                Control: Classic/DatePicker@2.6.0
                Properties:
                  X: =16
                  Y: =galFiltroCampo.Y + 40
                  Width: =(Parent.Width - 40) / 2
                  Height: =32
                  DefaultDate: =varPrevD1
                  Format: ="dd/mm/yyyy"
                  BorderColor: =ColorValue(hexLinea2)
                  OnChange: =Set(varPrevD1; Self.SelectedDate)
            - dpFiltroD2:
                Control: Classic/DatePicker@2.6.0
                Properties:
                  X: =24 + (Parent.Width - 40) / 2
                  Y: =galFiltroCampo.Y + 40
                  Width: =(Parent.Width - 40) / 2
                  Height: =32
                  DefaultDate: =varPrevD2
                  Format: ="dd/mm/yyyy"
                  BorderColor: =ColorValue(hexLinea2)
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
                  X: =16
                  Y: =dpFiltroD1.Y + 40
                  Width: =Parent.Width - 32
                  Height: =32
                  TemplateSize: =(Self.Width - 16) / 4
                  TemplatePadding: =4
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
                        Height: =30
                        Fill: =RGBA(255; 255; 255; 1)
                        HoverFill: =ColorValue(hexSup2)
                        Color: =ColorValue(hexMudo)
                        Size: =8.5
                        BorderColor: =ColorValue(hexLinea2)
                        BorderThickness: =1
                        RadiusTopLeft: =15
                        RadiusTopRight: =15
                        RadiusBottomLeft: =15
                        RadiusBottomRight: =15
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
                  X: =16
                  Y: =Parent.Height - 46
                  Width: =134
                  Height: =34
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
                  X: =Parent.Width - 294
                  Y: =Parent.Height - 46
                  Width: =124
                  Height: =34
                  Fill: =RGBA(255; 255; 255; 1)
                  HoverFill: =ColorValue(hexSup2)
                  Color: =ColorValue(hexMudo)
                  Size: =9.5
                  BorderColor: =ColorValue(hexLinea2)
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
                            (
                                IsBlank(varPrevD1) ||
                                Switch(varPrevCampo; "INSTALACION"; INSTALACION; "ULTIMO SERVICIO"; ULTIMO; PROXIMO) >= varPrevD1
                            );
                            (
                                IsBlank(varPrevD2) ||
                                Switch(varPrevCampo; "INSTALACION"; INSTALACION; "ULTIMO SERVICIO"; ULTIMO; PROXIMO) <= varPrevD2
                            )
                        )
                    ) & ")"
                  X: =Parent.Width - 160
                  Y: =Parent.Height - 46
                  Width: =144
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
                  OnSelect: |
                    =ClearCollect(colFiltroCat; colFiltroCatTmp);;
                    ClearCollect(colFiltroSub; colFiltroSubTmp);;
                    Set(varFiltroPrevAbierto; false)
```

---

## 11. YAML · `conQRPrev`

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
            PressedFill: =RGBA(0; 0; 0; 0)
            BorderColor: =RGBA(0; 0; 0; 0)
            OnSelect: |
              =Set(varIDActivo; 0);;
              Set(varQRPrevAbierto; false)
      - cntQRCard:
          Control: GroupContainer@1.3.0
          Variant: ManualLayout
          Properties:
            X: =(Parent.Width - Self.Width) / 2
            Y: =(Parent.Height - Self.Height) / 2
            Width: =Min(520; Parent.Width - 24)
            Height: =If(varIDActivo > 0; 430; 330)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recQRHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =44
                  Fill: =ColorValue(hexNavy)
            - lblQRTit:
                Control: Label@2.5.1
                Properties:
                  Text: =If(varIDActivo > 0; "🔳 Código del item"; "🔳 Escanear o escribir el código")
                  X: =16
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =44
                  Size: =11.5
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoQRCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 38
                  Y: =12
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: |
                    =Set(varIDActivo; 0);;
                    Set(varQRPrevAbierto; false)

            # ---- modo escanear ----
            - bcQRLector:
                Control: BarcodeScanner@0.0.5
                Properties:
                  X: =16
                  Y: =58
                  Width: =Parent.Width - 32
                  Height: =50
                  Text: ="📷 Escanear código"
                  BarcodeType: ='BarcodeType'.Any
                  Visible: =varIDActivo = 0
                  OnScan: |
                    =With(
                        {a: LookUp(DB; Upper(CODIGO) = Upper(Trim(Self.Value)))};
                        If(
                            IsBlank(a);
                            Notify("No existe ningún item con el código " & Self.Value; NotificationType.Error);
                            Set(varIDActivo; a.ID);;
                            Set(varQRPrevAbierto; false);;
                            Select(btnAbrirActivo)
                        )
                    )
            - lblQRManual:
                Control: Label@2.5.1
                Properties:
                  Text: ="O escribe el código manualmente:"
                  X: =16
                  Y: =116
                  Width: =Parent.Width - 32
                  Height: =18
                  Size: =9
                  Color: =ColorValue(hexMudo)
                  Visible: =varIDActivo = 0
            - txtQRCodigo:
                Control: Classic/TextInput@2.3.2
                Properties:
                  X: =16
                  Y: =136
                  Width: =Parent.Width - 32
                  Height: =36
                  Default: =""
                  HintText: ="MTO-0001"
                  Size: =11
                  BorderColor: =ColorValue(hexLinea2)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Visible: =varIDActivo = 0
            - lblQRNota:
                Control: Label@2.5.1
                Properties:
                  Text: ="El sistema sigue usando el ID interno para todos los cambios. El código solo sirve para encontrar el item en campo."
                  X: =16
                  Y: =180
                  Width: =Parent.Width - 32
                  Height: =36
                  Size: =8
                  Color: =ColorValue(hexTenue)
                  Visible: =varIDActivo = 0
            - btnQRBuscar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Buscar"
                  X: =Parent.Width - 160
                  Y: =Parent.Height - 48
                  Width: =144
                  Height: =36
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
                  DisplayMode: =If(IsBlank(Trim(txtQRCodigo.Text)); DisplayMode.Disabled; DisplayMode.Edit)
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

            # ---- modo ver código ----
            - lblQRCodItem:
                Control: Label@2.5.1
                Properties:
                  Text: =Coalesce(LookUp(DB; ID = varIDActivo).CODIGO; "SIN CODIGO")
                  X: =16
                  Y: =56
                  Width: =Parent.Width - 32
                  Height: =26
                  Size: =14
                  FontWeight: =FontWeight.Bold
                  Align: =Align.Center
                  Color: =ColorValue(hexNavy)
                  Visible: =varIDActivo > 0
            - lblQRDescItem:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =With(
                        {a: LookUp(DB; ID = varIDActivo)};
                        Coalesce(a.AREA; "") & " · " & Coalesce(a.DESCRIPCION; "")
                    )
                  X: =16
                  Y: =82
                  Width: =Parent.Width - 32
                  Height: =32
                  Size: =9
                  Align: =Align.Center
                  Color: =ColorValue(hexMudo)
                  Visible: =varIDActivo > 0
            - imgQR:
                Control: Image@2.2.3
                Properties:
                  Image: |
                    ="https://api.qrserver.com/v1/create-qr-code/?size=240x240&data=" &
                    EncodeUrl(Coalesce(LookUp(DB; ID = varIDActivo).CODIGO; ""))
                  X: =(Parent.Width - 200) / 2
                  Y: =122
                  Width: =200
                  Height: =200
                  Visible: =varIDActivo > 0
            - btnQRCerrarVer:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Cerrar"
                  X: =Parent.Width - 160
                  Y: =Parent.Height - 48
                  Width: =144
                  Height: =36
                  Fill: =ColorValue("#64748b")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  Visible: =varIDActivo > 0
                  OnSelect: |
                    =Set(varIDActivo; 0);;
                    Set(varQRPrevAbierto; false)
```

> `imgQR` usa un servicio externo para dibujar el QR. Si tu entorno bloquea dominios externos, borra ese control: el lector `bcQRLector` sigue funcionando.
> Si no te aparece `BarcodeScanner`, actívalo en **Configuración → Características próximas**, o borra ese control y deja solo el campo de texto.

---

## 12. YAML · `conFotosPrev`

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
            Width: =Min(940; Parent.Width - 24)
            Height: =Min(600; Parent.Height - 24)
            Fill: =RGBA(255; 255; 255; 1)
          Children:
            - recFotosHead:
                Control: Rectangle@2.3.0
                Properties:
                  X: =0
                  Y: =0
                  Width: =Parent.Width
                  Height: =44
                  Fill: =ColorValue(hexNavy)
            - lblFotosTit:
                Control: Label@2.5.1
                Properties:
                  Text: |
                    =With(
                        {a: LookUp(DB; ID = varIDActivo)};
                        "🖼 Fotos · " & Coalesce(a.CODIGO; "") & " · " & Coalesce(a.AREA; "")
                    )
                  X: =16
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =44
                  Size: =11.5
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoFotosCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 38
                  Y: =12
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
                  X: =16
                  Y: =54
                  Width: =Parent.Width - 32
                  Height: =Parent.Height - 112
                  OnSuccess: |
                    =Refresh(DB);;
                    Select(btnBuildPrev);;
                    Set(varFotosPrevAbierto; false);;
                    Notify("Imágenes guardadas."; NotificationType.Success)
                  OnFailure: =Notify("No se pudieron guardar las imágenes: " & frmFotos.Error; NotificationType.Error)
            - btnFotosCerrar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Cancelar"
                  X: =Parent.Width - 316
                  Y: =Parent.Height - 48
                  Width: =124
                  Height: =36
                  Fill: =ColorValue("#64748b")
                  Color: =RGBA(255; 255; 255; 1)
                  Size: =9.5
                  BorderColor: =RGBA(0; 0; 0; 0)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
                  OnSelect: |
                    =ResetForm(frmFotos);;
                    Set(varFotosPrevAbierto; false)
            - btnFotosGuardar:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="💾 Guardar imágenes"
                  X: =Parent.Width - 182
                  Y: =Parent.Height - 48
                  Width: =166
                  Height: =36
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
```

**Después de pegar:** en `frmFotos` → *Editar campos* deja **solo** `Datos adjuntos`. Ese control ya trae el botón de adjuntar y el de cámara en el teléfono, y guarda contra el `ID` del item.

---

## 13. YAML · `conEditPrev`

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
                  Height: =44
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
                  X: =16
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =44
                  Size: =11.5
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoEditCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 38
                  Y: =12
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
                  Y: =50
                  Width: =Parent.Width
                  Height: =Parent.Height - 106
                  TemplateSize: =410
                  TemplatePadding: =0
                  ShowScrollbar: =true
                  ShowNavigation: =false
                Children:
                  # ---- fila 1 ----
                  - lblEFCodigo:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CÓDIGO (QR)"
                        X: =16
                        Y: =6
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFCodigo:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =16
                        Y: =23
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: |
                          =If(
                              varModoPrev = "NUEVO";
                              "MTO-" & Text(Max(DB; ID) + 1; "[$-en-US]0000");
                              Coalesce(ThisItem.CODIGO; "")
                          )
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                  - lblEFArea:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="ÁREA *"
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =6
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFArea:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =23
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.AREA; "")
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                  - lblEFModulo:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="MÓDULO"
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =6
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFModulo:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =23
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.MODULO; "")
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7

                  # ---- fila 2 ----
                  - lblEFDesc:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="DESCRIPCIÓN *"
                        X: =16
                        Y: =63
                        Width: =300
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFDesc:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =16
                        Y: =80
                        Width: =Parent.TemplateWidth - 32
                        Height: =32
                        Default: =Coalesce(ThisItem.DESCRIPCION; "")
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7

                  # ---- fila 3 ----
                  - lblEFCat:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CATEGORÍA *"
                        X: =16
                        Y: =120
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - btnEFCat:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =If(IsBlank(varEditCat); "Seleccionar…"; varEditCat)
                        X: =16
                        Y: =137
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Fill: =RGBA(255; 255; 255; 1)
                        HoverFill: =ColorValue(hexSup2)
                        Color: =If(IsBlank(varEditCat); ColorValue(hexTenue); ColorValue("#16273a"))
                        Size: =10
                        Align: =Align.Left
                        PaddingLeft: =10
                        BorderColor: =ColorValue(hexLinea2)
                        BorderThickness: =1
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        OnSelect: |
                          =Set(varSelCampo; "CATEGORIA");;
                          Reset(txtSelNuevo);;
                          Set(varSelAbierto; true)
                  - lblEFSub:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="SUB-CATEGORÍA"
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =120
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - btnEFSub:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: =If(IsBlank(varEditSub); "Seleccionar…"; varEditSub)
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =137
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Fill: =RGBA(255; 255; 255; 1)
                        HoverFill: =ColorValue(hexSup2)
                        Color: =If(IsBlank(varEditSub); ColorValue(hexTenue); ColorValue("#16273a"))
                        Size: =10
                        Align: =Align.Left
                        PaddingLeft: =10
                        BorderColor: =ColorValue(hexLinea2)
                        BorderThickness: =1
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        OnSelect: |
                          =Set(varSelCampo; "SUB_CATEGORIA");;
                          Reset(txtSelNuevo);;
                          Set(varSelAbierto; true)
                  - lblEFUso:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="USO"
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =120
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFUso:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =137
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.USO; "")
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7

                  # ---- fila 4 ----
                  - lblEFCasa:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CASA COMERCIAL"
                        X: =16
                        Y: =177
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFCasa:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =16
                        Y: =194
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.'CASA COMERCIAL'; "")
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                  - lblEFUnidad:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="UNIDAD DE MEDIDA"
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =177
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFUnidad:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =194
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Coalesce(ThisItem.'UNIDAD MEDIDA'; "")
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                  - lblEFCant:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="CANTIDAD"
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =177
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFCant:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =194
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Text(Coalesce(ThisItem.CANTIDAD; 0))
                        Format: =TextFormat.Number
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7

                  # ---- programación ----
                  - lblEFProg:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="PROGRAMACIÓN DEL SERVICIO"
                        X: =16
                        Y: =238
                        Width: =420
                        Height: =16
                        Size: =8.5
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexNavy)
                  - lblEFInst:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="FECHA DE INSTALACIÓN"
                        X: =16
                        Y: =260
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - dpEFInst:
                      Control: Classic/DatePicker@2.6.0
                      Properties:
                        X: =16
                        Y: =277
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        DefaultDate: =Coalesce(ThisItem.INSTALACION; Today())
                        Format: ="dd/mm/yyyy"
                        BorderColor: =ColorValue(hexLinea2)
                  - lblEFUlt:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="ÚLTIMO SERVICIO *"
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =260
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - dpEFUlt:
                      Control: Classic/DatePicker@2.6.0
                      Properties:
                        X: =32 + (Parent.TemplateWidth - 48) / 3
                        Y: =277
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        DefaultDate: =Coalesce(ThisItem.'ULTIMO SERVICIO'; ThisItem.INSTALACION; Today())
                        Format: ="dd/mm/yyyy"
                        BorderColor: =ColorValue(hexLinea2)
                  - lblEFFrec:
                      Control: Label@2.5.1
                      Properties:
                        Text: |
                          ="FRECUENCIA (" &
                          If(Upper(Coalesce(varEditCat; "")) in lstCatHoras; "HORAS"; "DÍAS") & ") *"
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =260
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                  - txtEFFrec:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =48 + 2 * (Parent.TemplateWidth - 48) / 3
                        Y: =277
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Text(Coalesce(ThisItem.FRECUENCIA; 0))
                        Format: =TextFormat.Number
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7

                  # ---- horas acumuladas (solo categorías por horas) ----
                  - lblEFHoras:
                      Control: Label@2.5.1
                      Properties:
                        Text: ="HORAS ACUMULADAS"
                        X: =16
                        Y: =317
                        Width: =220
                        Height: =15
                        Size: =8
                        FontWeight: =FontWeight.Bold
                        Color: =ColorValue(hexMudo)
                        Visible: =Upper(Coalesce(varEditCat; "")) in lstCatHoras
                  - txtEFHoras:
                      Control: Classic/TextInput@2.3.2
                      Properties:
                        X: =16
                        Y: =334
                        Width: =(Parent.TemplateWidth - 48) / 3
                        Height: =32
                        Default: =Text(Coalesce(ThisItem.HORAS_ACUM; 0))
                        Format: =TextFormat.Number
                        Size: =10
                        BorderColor: =ColorValue(hexLinea2)
                        RadiusTopLeft: =7
                        RadiusTopRight: =7
                        RadiusBottomLeft: =7
                        RadiusBottomRight: =7
                        Visible: =Upper(Coalesce(varEditCat; "")) in lstCatHoras

                  # ---- vista previa del cálculo ----
                  - btnEFPreview:
                      Control: Classic/Button@2.2.0
                      Properties:
                        Text: |
                          =With(
                              {
                                  frec: Value(txtEFFrec.Text);
                                  ult: dpEFUlt.SelectedDate;
                                  cat: Upper(Coalesce(varEditCat; ""));
                                  hAcum: Value(Coalesce(txtEFHoras.Text; "0"))
                              };
                              If(
                                  IsBlank(ult) || frec <= 0;
                                  "Indica el último servicio y la frecuencia para calcular el próximo servicio.";
                                  With(
                                      {
                                          fp: DateAdd(ult; frec; TimeUnit.Days);
                                          porHoras: cat in lstCatHoras;
                                          restH: frec - hAcum;
                                          um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                                      };
                                      With(
                                          {valor: If(porHoras; restH; DateDiff(Today(); fp; TimeUnit.Days))};
                                          "Próximo servicio: " & Text(fp; "dd/mm/yyyy") &
                                          "      Restan: " &
                                          If(porHoras; restH & " h (" & RoundDown(restH / 24; 0) & " días)"; valor & " días") &
                                          "      " &
                                          If(valor < 0; "VENCIDO"; valor <= um; "POR VENCER"; "VIGENTE") &
                                          "      (aviso a " & um & " días)"
                                      )
                                  )
                              )
                          )
                        X: =16
                        Y: =If(Upper(Coalesce(varEditCat; "")) in lstCatHoras; 376; 324)
                        Width: =Parent.TemplateWidth - 32
                        Height: =38
                        Fill: |
                          =With(
                              {
                                  frec: Value(txtEFFrec.Text);
                                  ult: dpEFUlt.SelectedDate;
                                  cat: Upper(Coalesce(varEditCat; ""));
                                  hAcum: Value(Coalesce(txtEFHoras.Text; "0"))
                              };
                              If(
                                  IsBlank(ult) || frec <= 0;
                                  ColorValue("#64748b");
                                  With(
                                      {
                                          valor: If(
                                              cat in lstCatHoras;
                                              frec - hAcum;
                                              DateDiff(Today(); DateAdd(ult; frec; TimeUnit.Days); TimeUnit.Days)
                                          );
                                          um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                                      };
                                      If(
                                          valor < 0; ColorValue("#c62828");
                                          valor <= um; ColorValue("#e8a020");
                                          ColorValue("#16a34a")
                                      )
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

            # ---- pie ----
            - btnEditFotos:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="🖼 Fotos del item"
                  X: =16
                  Y: =Parent.Height - 48
                  Width: =154
                  Height: =36
                  Fill: =RGBA(255; 255; 255; 1)
                  HoverFill: =ColorValue(hexSup2)
                  Color: =ColorValue(hexMudo)
                  Size: =9.5
                  BorderColor: =ColorValue(hexLinea2)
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
                  X: =Parent.Width - 294
                  Y: =Parent.Height - 48
                  Width: =124
                  Height: =36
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
                  Y: =Parent.Height - 48
                  Width: =144
                  Height: =36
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
                                cat: Upper(varEditCat);
                                hAcum: Value(Coalesce(txtEFHoras.Text; "0"))
                            };
                            With(
                                {
                                    fp: DateAdd(ult; frec; TimeUnit.Days);
                                    porHoras: cat in lstCatHoras;
                                    um: If(cat in lstUmbral30; 30; cat in lstUmbral20; 20; 50)
                                };
                                With(
                                    {
                                        valor: If(porHoras; frec - hAcum; DateDiff(Today(); fp; TimeUnit.Days))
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
                                            HORAS_ACUM: If(porHoras; hAcum; 0);
                                            'DIAS RESTANTES': If(
                                                porHoras;
                                                RoundDown((frec - hAcum) / 24; 0);
                                                valor
                                            );
                                            ESTADOS: {
                                                Value: If(valor < 0; "VENCIDO"; valor <= um; "POR VENCER"; "VIGENTE")
                                            };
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

---

## 14. YAML · `conSelectorPrev`

Un solo popup para categoría y sub-categoría, según `varSelCampo`.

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
                  Height: =44
                  Fill: =ColorValue(hexNavy)
            - lblSelTit:
                Control: Label@2.5.1
                Properties:
                  Text: =If(varSelCampo = "CATEGORIA"; "Seleccionar categoría"; "Seleccionar sub-categoría")
                  X: =16
                  Y: =0
                  Width: =Parent.Width - 60
                  Height: =44
                  Size: =11.5
                  FontWeight: =FontWeight.Semibold
                  Color: =RGBA(255; 255; 255; 1)
                  VerticalAlign: =VerticalAlign.Middle
            - icoSelCerrar:
                Control: Icon@2.5.0
                Properties:
                  Icon: =Icon.Cancel
                  X: =Parent.Width - 38
                  Y: =12
                  Width: =20
                  Height: =20
                  Color: =RGBA(207; 224; 245; 1)
                  OnSelect: =Set(varSelAbierto; false)
            - txtSelNuevo:
                Control: Classic/TextInput@2.3.2
                Properties:
                  X: =16
                  Y: =56
                  Width: =Parent.Width - 152
                  Height: =34
                  Default: =""
                  HintText: ="Escribe un valor nuevo si no está en la lista"
                  Size: =10
                  BorderColor: =ColorValue(hexLinea2)
                  RadiusTopLeft: =7
                  RadiusTopRight: =7
                  RadiusBottomLeft: =7
                  RadiusBottomRight: =7
            - btnSelNuevo:
                Control: Classic/Button@2.2.0
                Properties:
                  Text: ="Usar"
                  X: =Parent.Width - 128
                  Y: =56
                  Width: =112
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
                  X: =16
                  Y: =100
                  Width: =Parent.Width - 32
                  Height: =Parent.Height - 156
                  TemplateSize: =40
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
                        Height: =36
                        Fill: |
                          =If(
                              (varSelCampo = "CATEGORIA" && varEditCat = ThisItem.Value) ||
                              (varSelCampo = "SUB_CATEGORIA" && varEditSub = ThisItem.Value);
                              ColorValue("#e8f3fb");
                              RGBA(255; 255; 255; 1)
                          )
                        HoverFill: =ColorValue(hexSup2)
                        Color: =ColorValue("#16273a")
                        Size: =10
                        Align: =Align.Left
                        PaddingLeft: =12
                        BorderColor: =ColorValue(hexLinea2)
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
                  X: =Parent.Width - 144
                  Y: =Parent.Height - 48
                  Width: =128
                  Height: =36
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

## 15. Orden en el árbol de la pantalla

De adelante hacia atrás:

1. `conarchivos` (evidencia del panel, ya existe)
2. `conSelectorPrev`
3. `conQRPrev`
4. `conFotosPrev`
5. `conEditPrev`
6. `conFiltroPrev`
7. `cntPanel` y los demás popups actuales
8. `cntPreventivo`
9. Las otras secciones
10. `btnBuildPrev`, `btnAvisoAuto`, `btnAbrirActivo` y demás botones ocultos

---

## 16. Prueba rápida

1. Corre la migración una sola vez y borra el botón temporal.
2. Pega el YAML en el orden del punto 15 y ajusta el z-order de la tarjeta (punto 8).
3. Abre la app: debe armarse `colPrev` y, si hay vencidos o por vencer, salir el correo sin que toques nada. Revisa `AVISOSMANT`: tiene que haber una fila con la clave del día.
4. Vuelve a abrir la app el mismo día: **no** debe salir un segundo correo.
5. Un item de categoría `Mesas`: la tarjeta debe decir "horas restantes" y la meta "Cada N horas · Acum. X h".
6. Un item normal: "días restantes" y "Cada N días · Instalado dd/mm/aaaa".
7. Filtros: dos categorías y una sub-categoría. El contador del botón Aplicar debe coincidir con los items que quedan.
8. Atajo "Vencen en 30 días": fija el campo en `PROXIMO SERVICIO` y el rango de hoy a hoy + 30.
9. Toca una tarjeta, asigna y finaliza: en `DB`, `ULTIMO SERVICIO` toma la fecha de fin, `PROXIMO SERVICIO` se recalcula, `HORAS_ACUM` vuelve a 0 y el estado pasa a VIGENTE.
10. Escanea el QR de un item: debe abrir ese panel.
11. Adjunta una foto con el ícono de cámara: el contador azul de la tarjeta debe subir.
