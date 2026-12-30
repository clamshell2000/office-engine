# Shop

```plantuml
@startuml
left to right direction
actor Customer
usecase "Place order" as A
usecase "Pay" as B
usecase "Use voucher" as C
Customer --> A
A ..> B : <<include>>
C ..> A : <<extend>>
@enduml
```
