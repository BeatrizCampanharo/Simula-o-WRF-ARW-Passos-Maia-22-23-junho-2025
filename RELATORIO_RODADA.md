# Rodada `r1_passosmaia_23jun2025`

- **Caso:** Passos Maia – SC (`22–23/06/2025`) — Tornado na madrugada de 23/06/2025 (~00:48–00:54 BRT / 03:45 UTC no radar de Chapecó, danos em área rural e assentamentos).
- **Ambiente:** Cluster **VLab (UFSC)**; `WRF-ARW V4.6.0`; **`16` núcleos MPI**.
- **Dados de entrada:** **ERA5** (`NSF NCAR ERA5 Open Data` via `era5_to_int`), a cada `3` h, janela `2025-06-22_12:00:00` a `2025-06-23_12:00:00` UTC (`24 h`).
- **Domínios:** `18 / 6 / 2 km` (`58×58`, `79×79`, `97×97`), `45` níveis até `50 hPa`, centrado em `(-26.78, -52.059)`.
- **Física:** `mp_physics = 9` (Milbrandt-Yau 2 momentos), `cu_physics = 3, 0, 0` (Grell-Freitas só no `d01`), `bl_pbl_physics = 1` (YSU), `sf_sfclay_physics = 1` (MM5), `sf_surface_physics = 2` (Noah LSM), `ra_lw/sw = 4/4` (RRTMG), `do_radar_ref = 1`, `hailcast_opt = 0, 0, 1`, passo adaptativo (`target_cfl = 1.2`).
- **Terminou com SUCCESS?** **Sim** (`SUCCESS COMPLETE WRF`, `97` saídas no `d03`).
- **Alvo (`2025-06-23_03:45:00 UTC`) e Pico (`2025-06-23_01:30:01 UTC`):** alvo = `68,76 dBZ` (`19,7 km`); pico = `82,08 dBZ` (`84,0 km`), `W` máx = `20,92 m/s`, chuva máx = `124,42 mm` (cidade: `67,41 mm`), HAILCAST máx = `21,87 mm` (cidade: `0,00 mm`).

| Hidrometeoro | Máx (`g/kg`) | `z` (`km`) | `T` (`°C`) | `P` (`hPa`) | Limiar 3D |
| :--- | :---: | :---: | :---: | :---: | :---: |
| Nuvem (QCLOUD) | `2,228` | `6,00` | `-10,7` | `480,6` | `0,10` |
| Chuva (QRAIN) | `5,459` | `4,09` | `1,0` | `610,8` | `0,50` |
| Gelo (QICE) | `0,934` | `9,58` | `-37,9` | `293,2` | `0,05` |
| Neve (QSNOW) | `3,668` | `8,42` | `-28,1` | `345,7` | `0,10` |
| Graupel (QGRAUP) | `7,492` | `8,39` | `-25,4` | `347,7` | `0,50` |
| Granizo (QHAIL) | `4,498` | `2,68` | `7,7` | `726,5` | `0,10` |
| Água super-resfriada (SLW) | `5,675` | `4,67` | `-2,3` | `567,6` | `0,20` |

- **Resultado em uma frase:** Excelente acerto espacial às 03:45 UTC (68,76 dBZ a apenas 19,7 km de Passos Maia), com pico de intensidade 2h15min antes (01:30 UTC, 82,08 dBZ a 84,0 km a oeste).
