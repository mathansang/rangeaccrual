# Range Accrual Toolkit

이 저장소는 Hull-White 1-factor 기반의 Single Range Accrual 계산을 위한 Excel/VBA 도구와 관련 스크립트들을 담고 있습니다.

## 개요

- Excel 매크로 기반의 range accrual 시뮬레이션/프라이싱 로직 포함
- VBA 모듈: Hull-White 1F, Single Range Accrual, 유틸리티 함수
- Python 보조 스크립트 및 로그 디렉터리 포함

## 폴더 구조

- `components/`: VBA 모듈 파일
- `singleRangeAccrual_toolkit_v13.xlsm`: 메인 Excel 파일

## 주요 파일

- [components/SingleRangeAccrual.bas](components/SingleRangeAccrual.bas)
- [components/HullWhite1F.bas](components/HullWhite1F.bas)
- [components/Utils.bas](components/Utils.bas)

## 사용 방법

1. Excel 파일 [singleRangeAccrual_toolkit_v13.xlsm](singleRangeAccrual_toolkit_v13.xlsm) 를 열어 VBA 매크로를 실행합니다.
2. 필요 시 [components](components) 의 모듈을 확인하고 수정합니다.
3. Python 스크립트가 필요한 경우 [pyscripts](pyscripts) 디렉터리를 참고합니다.

---

## 평가 로직 상세

본 도구는 **Hull-White 1-Factor Monte Carlo**로 단기금리 경로를 생성하고, 그 위에서 **Single Range Accrual** 쿠폰·할인·발행자 콜(LSM)을 계산합니다.  
진입점 UDF는 `RangeAccrualPricing`, `RangeAccrualCashFlow`이며, 시트 버튼 실행은 `WriteRangeAccrualAll`입니다.

### 1. 상품 구조

- 액면 \(N\), 쿠폰율 \(c\) (`InCoupon`), 만기 \(T\)년
- 관측 금리(spot index)가 구간 \([L, U]\) 안에 있을 때만 이자가 적립(accrue)
- 쿠폰 주기 \(\Delta T_c\) (`CouponFreqYears`, 예: 1=연1회, 0.5=반기)
- 발행자 콜: `CallStartYears` 이후 만기 직전 쿠폰일에 행사 가능 (LSM)
- 평가일(`ValueDate`) 이전·당일 지급분은 잔여가치에서 제외

쿠폰 개수:

\[
N_c = \mathrm{round}\!\left(\frac{T}{\Delta T_c}\right)
\]

### 2. 멀티커브 체계

시뮬레이션은 **무위험(RF) 커브만 HW에 피팅**하고, Index·Discount는 **초기 커브에서 계산한 Basis를 경로에 가산**합니다.

| 커브 | 용도 |
|------|------|
| RiskFreeCurve | HW 캘리브레이션 / short-rate 생성 |
| IndexCurve | 관측 금리(spot)용 forward |
| DiscountCurve | 현금흐름 할인 |

제로레이트 보간(선형):

\[
z(t) = z_i + \frac{t-t_i}{t_{i+1}-t_i}(z_{i+1}-z_i),\quad t\in[t_i,t_{i+1}]
\]

할인계수(연속복리):

\[
P(0,t) = e^{-z(t)\,t},\quad t>0;\quad P(0,0)=1
\]

테너 \(\tau\)의 단순 연속 forward:

\[
F(t;\tau)=\frac{1}{\tau}\ln\frac{P(0,t)}{P(0,t+\tau)}
\]

#### Index Basis (초기 고정)

\[
b^{\mathrm{idx}}(t)=F_{\mathrm{index}}(t;\tau)-F_{\mathrm{rf}}(t;\tau)
\]

경로 보정:

\[
R^{\mathrm{spot}}_{\mathrm{adj}}(t)=R^{\mathrm{spot}}_{\mathrm{HW}}(t)+b^{\mathrm{idx}}(t)
\]

#### Discount Basis (초기 고정)

\[
b^{\mathrm{df}}(t)=\frac{P_{\mathrm{disc}}(0,t)}{P_{\mathrm{rf}}(0,t)}
\]

경로 보정:

\[
D^{\mathrm{cum}}_{\mathrm{adj}}(t)=D^{\mathrm{cum}}_{\mathrm{HW}}(t)\cdot b^{\mathrm{df}}(t)
\]

시간축은 평가일·발행일 year fraction을 반영합니다:

\[
t_{\mathrm{abs}}=t_{\mathrm{issue}}+t_{\mathrm{sim}},\quad
t_{\mathrm{issue}}=\mathrm{YF}(\mathrm{ValueDate},\mathrm{IssueDate})
\]

### 3. Hull-White 1F 단기금리

동역학:

\[
dr(t)=\bigl(\theta(t)-a\,r(t)\bigr)\,dt+\sigma\,dW(t)
\]

여기서 \(a=\)`Alpha`(회귀속도), \(\sigma=\)`Sigma`(변동성).

시장 순간 forward \(f(0,t)\)와 \(\theta(t)\):

\[
f(0,t)=-\frac{\partial}{\partial t}\ln P(0,t)
\]

\[
\theta(t)=f_t(0,t)+a\,f(0,t)+\frac{\sigma^2}{2a}\bigl(1-e^{-2at}\bigr)
\]

(\(a\to 0\)이면 vol 항은 \(\sigma^2 t\))

이산 스텝 \(dt=1/n_{\mathrm{steps}}\)에서의 OU 진화:

\[
\mathbb{E}[r_{t+dt}\mid r_t]=
\begin{cases}
r_t+\theta(t)\,dt & (a\approx 0)\\[4pt]
r_t\,e^{-a\,dt}+\dfrac{\theta(t)}{a}(1-e^{-a\,dt}) & (a\neq 0)
\end{cases}
\]

\[
\mathrm{Var}(\Delta r)=
\begin{cases}
\sigma^2\,dt & (a\approx 0)\\[4pt]
\dfrac{\sigma^2}{2a}\bigl(1-e^{-2a\,dt}\bigr) & (a\neq 0)
\end{cases}
\]

\[
r_{t+dt}=\mathbb{E}[r_{t+dt}\mid r_t]+\sqrt{\mathrm{Var}}\,Z,\quad Z\sim N(0,1)
\]

초기값: \(r(0)=f(0,0)\).  
난수는 Box–Muller + LCG, `Seed`로 재현합니다.

### 4. 모델 Spot Rate · 누적 할인

시점 \(t\)에서 테너 \(\tau\)(=`FloatIndexTenorYears`)의 모델 spot:

\[
P(t,t+\tau)=A(t,t+\tau)\,e^{-B(a,\tau)\,r(t)}
\]

\[
B(a,\tau)=\frac{1-e^{-a\tau}}{a}\quad(a\neq 0),\quad B(0,\tau)=\tau
\]

\[
\ln A(t,T)=\ln\frac{P(0,T)}{P(0,t)}+B\,f(0,t)
-\frac{\sigma^2}{4a}\bigl(1-e^{-2at}\bigr)B^2
\]

\[
R^{\mathrm{spot}}(t)=-\frac{1}{\tau}\ln P(t,t+\tau)
\]

경로별 누적 할인(RF 기준, 이후 Discount Basis 곱함):

\[
D^{\mathrm{cum}}(t_{k+1})=D^{\mathrm{cum}}(t_k)\,e^{-r(t_k)\,dt},\quad D^{\mathrm{cum}}(0)=1
\]

### 5. Range Accrual 쿠폰

쿠폰 구간 \(c=0,\ldots,N_c-1\)에 대해 스텝 구간 \([s_0,s_1)\)에서 매일(매 스텝) 관측합니다.

관측 지표함수:

\[
\mathbf{1}_s=\mathbf{1}_{\{L\le R^{\mathrm{spot}}_{\mathrm{adj}}(t_s)\le U\}}
\]

적립 비율:

\[
\rho_c=\frac{\sum_{s=s_0}^{s_1-1}\mathbf{1}_s}{s_1-s_0}
\]

구간 year fraction \(\delta_c=\mathrm{YF}(d_c^{\mathrm{start}},d_c^{\mathrm{end}})\):

\[
\mathrm{CF}^{\mathrm{cpn}}_{p,c}=N\cdot c\cdot \delta_c\cdot \rho_c
\]

일자계산(`dayCounter`):

| 방식 | 수식 |
|------|------|
| 30/360 (NASD) | \(\bigl(360\Delta Y+30\Delta M+\Delta D\bigr)/360\) (D1=31→30, D2=31 & D1=30→30) |
| Act/365 | \(\mathrm{days}/365\) |
| Act/Act ISDA | 연도별 \(\mathrm{days}/\mathrm{daysInYear}\) 합산 |

### 6. 조기상환(Call) — Longstaff–Schwartz (LSM)

콜 가능일: \(\mathrm{CallStartYears}\le\) 지급시점 \(<T\) 이고 지급일 \(>\) 평가일인 쿠폰일.

만기에서 잔여가치 초기화:

\[
V_T=N
\]

콜일 \(t_{\mathrm{ex}}\)에서 continuation(할인 롤백 + 구간 쿠폰):

\[
C(t_{\mathrm{ex}})=V_{\mathrm{ref}}\cdot\frac{D(t_{\mathrm{ref}})}{D(t_{\mathrm{ex}})}
+\sum_{c\in\mathcal{I}}
\mathrm{CF}^{\mathrm{cpn}}_c\cdot\frac{D(t_c)}{D(t_{\mathrm{ex}})}
\]

- `containCpn=True`: 콜일 쿠폰은 공통 → 합산 구간 \((t_{\mathrm{ex}},t_{\mathrm{ref}}]\)
- `containCpn=False`: 비콜 시에만 콜일 쿠폰 → 합산 구간 \([t_{\mathrm{ex}},t_{\mathrm{ref}}]\)

ITM(\(C>N\)) 경로만으로 선형 회귀:

\[
\hat{C}(x)=\beta_0+\beta_1\,x,\quad x=R^{\mathrm{spot}}(t_{\mathrm{ex}})
\]

발행자 콜 행사 조건:

\[
\text{exercise if }\; C>N \;\text{ and }\; \hat{C}>N
\quad\Rightarrow\quad V\leftarrow N
\]

아니면 \(V\leftarrow C\). 역시간으로 이전 콜일로 반복합니다.

콜 행사일의 현금흐름:

- 액면 \(N\) 상환
- 쿠폰은 `containCpn`에 따라 포함/제외 (`ReceiveCoupon`)

### 7. 가격·현금흐름 집계

경로 \(p=1,\ldots,M\) (`SampleNum`), 지급 스텝 \(t_k\):

무옵션 PV (경로 평균):

\[
\mathrm{PV}_k=\frac{1}{M}\sum_p A_{p,k}\,D^{\mathrm{cum}}_{\mathrm{adj}}(t_k)
\]

- 만기: \(A_{p,k}=\mathrm{CF}^{\mathrm{cpn}}_{p,k}+N\)
- 그 외: \(A_{p,k}=\mathrm{CF}^{\mathrm{cpn}}_{p,k}\)

콜 반영 PV는 경로별 실제 수취 현금흐름 \(A^{\mathrm{call}}_{p,k}\)에 동일 할인 적용.

최종 출력:

\[
\begin{aligned}
\mathrm{NoOptionNPV}&=\sum_k \mathrm{PV}_k\\
\mathrm{NPV}&=\sum_k \mathrm{CallablePV}_k\\
\mathrm{Option}&=\mathrm{NoOptionNPV}-\mathrm{NPV}
\end{aligned}
\]

(발행자 콜이므로 Option ≥ 0이 일반적입니다.)

현금흐름 표 컬럼:

| 컬럼 | 의미 |
|------|------|
| Amount | 경로평균 명목 현금흐름 |
| Discount | 커브 DF \(P_{\mathrm{disc}}(0,t_{\mathrm{pay}})\) |
| EDiscount | MC 유효할인 \(\overline{\mathrm{PV}}/\overline{\mathrm{Amount}}\) |
| PV | 무옵션 할인가치 |
| CallableProb | 해당일 콜 행사(만기면 만기도달) 비율 |
| CallablePV | 콜 반영 할인가치 |

### 8. 계산 파이프라인 요약

```text
입력 파싱 (RaParams)
    → RF 커브로 HW1F 경로 생성 (r, spot, cumDf)
    → Index/Discount Basis 적용
    → 구간별 Range Accrual 쿠폰 계산
    → LSM으로 콜 행사 시점 결정
    → 경로평균 PV / CallablePV 집계
    → Pricing 표 · CashFlow 표 출력
```

기본 시뮬레이션 상수: `SampleNum=1000`, `StepsPerYear=365`.

### 9. 주요 입력 키 (영문 / 한글)

| 키 | 설명 |
|----|------|
| notional / 액면금액 | 액면 \(N\) |
| maturity / 만기 | 만기(년) |
| issuedate / 발행일 | 발행일 |
| valuedate / 평가일 | 할인·잔여CF 기준일 |
| incoupon / 쿠폰 | 쿠폰율 \(c\) |
| lowertrigger / range하단 | \(L\) |
| uppertrigger / range상단 | \(U\) |
| couponfrequency / 이자주기 | \(\Delta T_c\) |
| floatindextenor / 금리만기 | spot 테너 \(\tau\) |
| calloptiondata / 콜옵션정보 | 첫 콜 가능 시점(년) |
| daycounter / 일자계산 | 30/360, act/365, act/act |
| riskfreecurvedata / 무위험커브 | RF 제로커브 |
| indexcurvedata / 금리추정커브 | Index 제로커브 |
| curvedata / 할인커브 | Discount 제로커브 |
| alpha / 회귀속도 | HW \(a\) |
| sigma / 변동성 | HW \(\sigma\) |
| samplenum / 시나리오수 | MC 경로 수 \(M\) |
| containcpn / 콜쿠폰포함 | 콜일 쿠폰 포함 여부 |

## 참고사항

- 본 저장소는 Excel/VBA 기반의 계산 로직과 관련 설명서를 중심으로 구성되어 있습니다.
- 구현의 단일 소스는 `components/*.bas`이며, 위 수식은 해당 코드와 대응합니다.
