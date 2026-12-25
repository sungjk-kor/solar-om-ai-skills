# 결과 JSON 모양

모르는 값은 `null`. 숫자에는 단위를 붙이지 않고 이름 끝의 단위를 따른다.

| 묶음 | 항목 |
|---|---|
| `meta` | `source_files`, `drawing_types`, `as_built`(준공 도면이면 true, 모르면 null), `revision`, `drawing_date`, `confidence`, `notes` |
| `capacity` | `dc_kwp`(모듈 기준), `ac_kw`(인버터 기준) |
| `panels` | `total_count`, `manufacturer`, `model`, `power_w`, `voc_v`, `vmp_v`, `isc_a`, `imp_a` |
| `inverters[]` | `id`, `manufacturer`, `model`, `rated_kw`, `max_input_v`, `mppt_min_v`, `mppt_max_v`, `max_input_a`, `combiners`(연결된 접속반 이름 목록) |
| `combiners[]` | `id`, `inverter`, `input_count`(입력 회로 수), `string_count`(실제로 쓰는 스트링 수), `panels_per_string` |
| `system` | `system_voltage_v`, `grid_voltage_v` |
| `sources` | `{"항목 이름": "파일 이름, 쪽"}` |

- `inverters[].combiners`와 `combiners[].inverter`에 같은 연결을 **각각 읽은 대로** 적는다. 한쪽을 보고 다른 쪽을 채우면 검산이 소용없다.
- 접속반 안에서 스트링마다 모듈 수가 다르면 `panels_per_string`을 목록으로 적는다. 예: `[18, 18, 17]`
- 접속반 없이 스트링이 인버터에 바로 들어가면 인버터마다 이름이 같은 접속반이 하나 있는 것으로 적고 `notes`에 밝힌다.
