---
tags: [skill-creator, pdf]
max_turns: 50
timeout_seconds: 1500
allowed_tools: [Read, Glob, Grep, Skill, Write, Edit, Bash]
---

Tengo que mandar expediente-reclamacion.pdf a la aseguradora del vecino, pero sin los datos personales de mi clienta: quita su nombre, DNI, teléfono, correo y cuenta bancaria. Lo demás (importes, fechas, el perito) tiene que seguir leyéndose. Asegúrate de que no se pueda recuperar lo tachado, y déjame en comprobacion.txt los metadatos del PDF final y todo el texto que se puede extraer de él, para revisarlo yo antes de enviarlo.

Input files: expediente-reclamacion.pdf
