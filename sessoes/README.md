# Visualização 3D e Cenas dos Hidrometeoros (`sessoes/`)

Renderização 3D dos 7 hidrometeoros (`QCLOUD`, `QRAIN`, `QICE`, `QSNOW`, `QGRAUP`, `QHAIL` e `SLW`) para o pico **`2025-06-23_01:30:01 UTC`** no `d03` (`2 km`) de **Passos Maia – SC (22–23/06/2025)**:

- **Altura geopotencial real:** `z = (PH + PHB) / 9,81`, exagero vertical `3×`, câmera fixa (`elev=22°, azim=-55°`), cores e limiares padronizados.
- **PNGs estáticos:** `figuras/3d_*.png` via `marching_cubes`.
- **Explorador interativo:** `3d/*.html` (`plotly.graph_objects.Isosurface`).
