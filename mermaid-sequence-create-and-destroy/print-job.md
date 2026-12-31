# Print a page

```mermaid
sequenceDiagram
    App->>Server: open page
    create participant Printer
    Server->>Printer: print page
    destroy Printer
    Printer-->>Server: done
    Server->>App: page printed
```
