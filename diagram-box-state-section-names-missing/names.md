# Names

```plantuml
@startuml
box "Back office"
participant Sales
participant Stock
end box
participant Courier
Sales -> Stock : reserve
Stock -> Courier : hand over
@enduml
```

```mermaid
stateDiagram-v2
  state "Waiting for approval" as W
  [*] --> W
  state W {
    Asked --> Reminded
  }
  W --> [*]
```

```plantuml
@startuml
class Order {
  .. Getters ..
  total()
  == Setters ==
  setDate()
}
@enduml
```
