# Shorter code

<table>
<tr>
<td>

**Before**

```js
let total = 0
for (const n of list) total += n
```

</td>
<td>

**After**

- one call of `reduce`
- no `let` left

</td>
</tr>
</table>

Both give the same total.
