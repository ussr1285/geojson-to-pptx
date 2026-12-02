# geojson2pptx

GeoJSON 지도 데이터를 **PowerPoint 도형(자유형)**으로 바꿔 줍니다. 나라·행정구역이 하나씩 따로 된 도형이 되므로 PowerPoint에서 클릭해 색을 바꾸고, 옮기고, 지울 수 있습니다.

Convert GeoJSON polygons into **editable PowerPoint freeform shapes** — one shape per feature, so you can recolor regions right inside PowerPoint.

## 설치 / Install

```bash
pip install python-pptx
git clone <this repo> && cd geojson-to-pptx
pip install -e .
```

## 사용 / Usage

```bash
# 데이터 전체 범위로 그리기
geojson2pptx countries.geojson -o world.pptx

# 유럽만 잘라서, 프랑스·독일만 색칠하고 이름 붙이기
geojson2pptx countries.geojson -o europe.pptx --bbox=-11,45,35,62 \
    --key ADM0_A3 --color FRA=6FA3DF --color DEU=6FA3DF \
    --label FRA=France --label DEU=Germany

# 특정 나라의 행정구역만 골라 모든 구역에 이름 붙이기
geojson2pptx admin1.geojson -o korea.pptx --filter adm0_a3=KOR --label-field name
```

| 옵션 | 뜻 |
|---|---|
| `--bbox=lon_min,lon_max,lat_min,lat_max` | 그릴 경위도 범위. 범위 밖은 잘라 냄 (음수로 시작하면 `=`로 붙여 쓰기) |
| `--filter PROP=A,B` | 속성 값이 목록에 있는 feature만 |
| `--key PROP` | `--color`, `--label`이 가리킬 속성 (예: `ADM0_A3`, `name`) |
| `--color KEY=HEX` | 그 feature만 색칠 (여러 번 가능) |
| `--label KEY=TEXT` / `--label-field PROP` | 라벨 (하나씩 / 전부) |
| `--width`, `--height` | 슬라이드 크기(cm) |
| `--step N`, `--min-area A` | 점 줄이기, 작은 섬 빼기 (파일 크기 줄이기) |
| `--no-group` | 그룹으로 묶지 않음 |

파이썬에서 직접 / From Python:

```python
from pptx import Presentation
from pptx.util import Cm
from geojson2pptx import MapCanvas, Style, load_features

prs = Presentation()
slide = prs.slides.add_slide(prs.slide_layouts[6])
feats = load_features("countries.geojson")
m = MapCanvas(slide, 1, 1, 20, 12, bbox=(-11, 45, 35, 62))
for f in feats:
    m.draw_feature(f, Style(), name=f["properties"].get("NAME"))
m.group("europe")
prs.save("europe.pptx")
```

## 동작 방식 / How it works

- 투영: 등장방형(equirectangular) + 가운데 위도의 cos로 가로 보정. 정확한 지도 투영이 필요하면 [mapshaper](https://mapshaper.org) 등으로 먼저 투영하세요.
- 자르기: Sutherland–Hodgman으로 사각형 범위에 맞춰 자름.
- 구멍(내부 링)은 같은 도형 안에 넣어 구멍으로 그려짐.

## 지도 데이터 / Data

데이터는 포함하지 않습니다. 예: [Natural Earth](https://www.naturalearthdata.com) (퍼블릭 도메인), GeoJSON판은 [nvkelso/natural-earth-vector](https://github.com/nvkelso/natural-earth-vector/tree/master/geojson). 국경·지명 표기는 데이터 출처의 기준을 따르므로, 용도에 맞는지 확인하세요.

## License

MIT
