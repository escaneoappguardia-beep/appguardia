```mermaid
flowchart TD
    A[Login Guardia] --> B[Selecciona Ubicación]
    B --> C[Escanea QR]
    C --> D{QR existe en base limpia?}
    D -- No --> E1[Evento: Rechazado (No registrado)] --> F1[Acceso fallido] --> G1[Resumen diario] --> H1[Visita fallida]
    D -- Sí --> I{Fecha válida?}
    I -- Antes de fecha_inicio --> E2[Evento: Rechazado (Antes de vigencia)] --> F2[Acceso fuera de término] --> G2[Resumen diario] --> H2[Visita fallida]
    I -- Después de fecha_fin --> E3[Evento: Rechazado (Vencido)] --> F3[Acceso fuera de término] --> G3[Resumen diario] --> H3[Visita fallida]
    I -- Dentro de vigencia --> J{QR ya usado hoy?}
    J -- Sí --> E4[Evento: QR duplicado] --> F4[Acceso duplicado] --> G4[Resumen diario] --> H4[Visita duplicada]
    J -- No --> K[Evento: Validado] --> L[Acceso exitoso] --> M[Resumen diario] --> N[Visita exitosa] --> O{PDF visualizado?}
    O -- Sí --> P[Evento: PDF visualizado]
    O -- No --> Q[Evento: PDF no visualizado]
    P & Q --> R[Finalizar Ingreso]
```