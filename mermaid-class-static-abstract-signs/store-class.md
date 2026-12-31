# Store

```mermaid
classDiagram
    class Store {
        +count()$ int
        +find(id)* Item
        +save(item) bool
    }
```
