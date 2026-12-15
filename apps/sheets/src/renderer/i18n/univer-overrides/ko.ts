// Korean for the keys Univer's ko-KR packs ship in English or zh (genoffice#3221).
// Argument names stay as they are, as in Excel's Korean function tooltips.

const fn = (text: string | null, params: Record<string, string> = {}) => ({
  ...(text === null ? {} : { description: text, abstract: text }),
  functionParameter: Object.fromEntries(
    Object.entries(params).map(([name, detail]) => [name, { detail }]),
  ),
})

const FIRST = '첫 번째 인수입니다.'
const SECOND = '두 번째 인수입니다.'
const firstSecond = { number1: FIRST, number2: SECOND }
const X_VALUE = '함수를 계산할 값입니다.'
const BESSEL_ORDER = 'Bessel 함수의 차수입니다. n이 정수가 아니면 소수점 이하를 버립니다.'
const bessel = { x: X_VALUE, n: BESSEL_ORDER }
const PLACES = '사용할 자릿수입니다.'
const BIN = '변환할 2진수입니다.'
const DEC = '변환할 10진수입니다.'
const HEX = '변환할 16진수입니다.'
const OCT = '변환할 8진수입니다.'
const BIT_OPERAND = '10진수 형식이어야 하며 0보다 크거나 같아야 합니다.'
const bitOperands = { number1: BIT_OPERAND, number2: BIT_OPERAND }
const shiftOperands = {
  number: 'number는 0보다 크거나 같은 정수여야 합니다.',
  shiftAmount: 'shift_amount는 정수여야 합니다.',
}
const complex = (what: string) => ({ inumber: `${what} 구할 복소수입니다.` })

const functionList = {
  CUBEMEMBERPROPERTY: fn(null, firstSecond),
  BESSELI: fn('수정된 Bessel 함수 In(x)을 반환합니다', bessel),
  BESSELJ: fn('Bessel 함수 Jn(x)을 반환합니다', bessel),
  BESSELK: fn('수정된 Bessel 함수 Kn(x)을 반환합니다', bessel),
  BESSELY: fn('Bessel 함수 Yn(x)을 반환합니다', bessel),
  BIN2DEC: fn('2진수를 10진수로 변환합니다', { number: BIN }),
  BIN2HEX: fn('2진수를 16진수로 변환합니다', { number: BIN, places: PLACES }),
  BIN2OCT: fn('2진수를 8진수로 변환합니다', { number: BIN, places: PLACES }),
  BITAND: fn("두 숫자의 '비트 단위 And'를 반환합니다", bitOperands),
  BITLSHIFT: fn('shift_amount 비트만큼 왼쪽으로 이동한 숫자를 반환합니다', shiftOperands),
  BITOR: fn('두 숫자의 비트 단위 OR을 반환합니다', bitOperands),
  BITRSHIFT: fn('shift_amount 비트만큼 오른쪽으로 이동한 숫자를 반환합니다', shiftOperands),
  BITXOR: fn("두 숫자의 비트 단위 '배타적 Or'를 반환합니다", bitOperands),
  COMPLEX: fn('실수부 계수와 허수부 계수를 복소수로 변환합니다', {
    realNum: '복소수의 실수부 계수입니다.',
    iNum: '복소수의 허수부 계수입니다.',
    suffix: '복소수의 허수부에 사용할 접미사입니다. 생략하면 "i"로 간주합니다.',
  }),
  CONVERT: fn('숫자를 한 단위 체계에서 다른 단위 체계로 변환합니다', {
    number: '변환할 from_unit 단위의 값입니다.',
    fromUnit: 'number의 단위입니다.',
    toUnit: '결과의 단위입니다.',
  }),
  DEC2BIN: fn('10진수를 2진수로 변환합니다', { number: DEC, places: PLACES }),
  DEC2HEX: fn('10진수를 16진수로 변환합니다', { number: DEC, places: PLACES }),
  DEC2OCT: fn('10진수를 8진수로 변환합니다', { number: DEC, places: PLACES }),
  DELTA: fn('두 값이 같은지 검사합니다', {
    number1: '첫 번째 숫자입니다.',
    number2: '두 번째 숫자입니다. 생략하면 0으로 간주합니다.',
  }),
  ERF: fn('오차 함수를 반환합니다', {
    lowerLimit: 'ERF 적분의 하한값입니다.',
    upperLimit: 'ERF 적분의 상한값입니다. 생략하면 0과 lower_limit 사이를 적분합니다.',
  }),
  ERF_PRECISE: fn('오차 함수를 반환합니다', { x: 'ERF.PRECISE 적분의 하한값입니다.' }),
  ERFC: fn('ERF 함수의 여값을 반환합니다', { x: 'ERFC 적분의 하한값입니다.' }),
  ERFC_PRECISE: fn('x에서 무한대까지 적분한 ERF 함수의 여값을 반환합니다', {
    x: 'ERFC.PRECISE 적분의 하한값입니다.',
  }),
  GESTEP: fn('숫자가 임계값보다 큰지 검사합니다', {
    number: 'step과 비교할 값입니다.',
    step: '임계값입니다. 생략하면 0을 사용합니다.',
  }),
  HEX2BIN: fn('16진수를 2진수로 변환합니다', { number: HEX, places: PLACES }),
  HEX2DEC: fn('16진수를 10진수로 변환합니다', { number: HEX }),
  HEX2OCT: fn('16진수를 8진수로 변환합니다', { number: HEX, places: PLACES }),
  IMABS: fn('복소수의 절대값(모듈러스)을 반환합니다', complex('절대값을')),
  IMAGINARY: fn('복소수의 허수부 계수를 반환합니다', complex('허수부 계수를')),
  IMARGUMENT: fn('라디안으로 표시되는 각도인 인수 세타를 반환합니다', complex('인수 세타를')),
  IMCONJUGATE: fn('복소수의 켤레 복소수를 반환합니다', complex('켤레 복소수를')),
  IMCOS: fn('복소수의 코사인을 반환합니다', complex('코사인을')),
  IMCOSH: fn('복소수의 하이퍼볼릭 코사인을 반환합니다', complex('하이퍼볼릭 코사인을')),
  IMCOT: fn('복소수의 코탄젠트를 반환합니다', complex('코탄젠트를')),
  IMCOTH: fn('복소수의 하이퍼볼릭 코탄젠트를 반환합니다', complex('하이퍼볼릭 코탄젠트를')),
  IMCSC: fn('복소수의 코시컨트를 반환합니다', complex('코시컨트를')),
  IMCSCH: fn('복소수의 하이퍼볼릭 코시컨트를 반환합니다', complex('하이퍼볼릭 코시컨트를')),
  IMDIV: fn('두 복소수의 나눗셈 몫을 반환합니다', {
    inumber1: '분자 또는 피제수인 복소수입니다.',
    inumber2: '분모 또는 제수인 복소수입니다.',
  }),
  IMEXP: fn('복소수의 지수를 반환합니다', complex('지수를')),
  IMLN: fn('복소수의 자연 로그를 반환합니다', complex('자연 로그를')),
  IMLOG: fn('지정한 밑에 대한 복소수의 로그를 반환합니다', {
    inumber: '지정한 밑에 대한 로그를 구할 복소수입니다.',
    base: '로그를 계산할 때 사용할 밑입니다.',
  }),
  IMLOG10: fn('복소수의 밑이 10인 로그를 반환합니다', complex('상용 로그를')),
  IMLOG2: fn('복소수의 밑이 2인 로그를 반환합니다', complex('밑이 2인 로그를')),
  IMPOWER: fn('복소수의 정수 거듭제곱을 반환합니다', {
    inumber: '거듭제곱할 복소수입니다.',
    number: '복소수를 거듭제곱할 지수입니다.',
  }),
  IMPRODUCT: fn('1개에서 255개까지의 복소수의 곱을 반환합니다', {
    inumber1: '곱할 복소수로 1개에서 255개까지 지정할 수 있습니다.',
    inumber2: '곱할 복소수로 1개에서 255개까지 지정할 수 있습니다.',
  }),
  IMREAL: fn('복소수의 실수부 계수를 반환합니다', complex('실수부 계수를')),
  IMSEC: fn('복소수의 시컨트를 반환합니다', complex('시컨트를')),
  IMSECH: fn('복소수의 하이퍼볼릭 시컨트를 반환합니다', complex('하이퍼볼릭 시컨트를')),
  IMSIN: fn('복소수의 사인을 반환합니다', complex('사인을')),
  IMSINH: fn('복소수의 하이퍼볼릭 사인을 반환합니다', complex('하이퍼볼릭 사인을')),
  IMSQRT: fn('복소수의 제곱근을 반환합니다', complex('제곱근을')),
  IMSUB: fn('두 복소수의 차를 반환합니다', {
    inumber1: '빼어지는 복소수입니다.',
    inumber2: '빼는 복소수입니다.',
  }),
  IMSUM: fn('복소수의 합을 반환합니다', {
    inumber1: '더할 복소수로 1개에서 255개까지 지정할 수 있습니다.',
    inumber2: '더할 복소수로 1개에서 255개까지 지정할 수 있습니다.',
  }),
  IMTAN: fn('복소수의 탄젠트를 반환합니다', complex('탄젠트를')),
  IMTANH: fn('복소수의 하이퍼볼릭 탄젠트를 반환합니다', complex('하이퍼볼릭 탄젠트를')),
  OCT2BIN: fn('8진수를 2진수로 변환합니다', { number: OCT, places: PLACES }),
  OCT2DEC: fn('8진수를 10진수로 변환합니다', { number: OCT }),
  OCT2HEX: fn('8진수를 16진수로 변환합니다', { number: OCT, places: PLACES }),
  LET: fn(
    '계산 결과에 이름을 할당하여 중간 계산이나 값을 저장하거나 수식 안에서 이름을 정의할 수 있게 합니다',
    firstSecond,
  ),
  MAKEARRAY: fn(null, {
    number1: '배열의 행 수입니다. 0보다 커야 합니다.',
    number2: '배열의 열 수입니다. 0보다 커야 합니다.',
    value3:
      '배열을 만들기 위해 호출되는 LAMBDA입니다. LAMBDA는 row(배열의 행 인덱스)와 col(배열의 열 인덱스) 두 매개 변수를 사용합니다.',
  }),
  MAP: fn(null, { array2: '매핑할 두 번째 배열입니다.' }),
  ISO_CEILING: fn(null, firstSecond),
  MULTINOMIAL: fn(null, {
    number1: '계산에 사용할 첫 번째 값 또는 범위입니다.',
    number2: '계산에 사용할 추가 값 또는 범위입니다.',
  }),
  ROUNDBANK: fn('숫자를 은행원 반올림(오사오입) 방식으로 반올림합니다', {
    number: '은행원 반올림 방식으로 반올림할 숫자입니다.',
    numDigits: '은행원 반올림 방식으로 반올림할 자릿수입니다.',
  }),
  AVERAGE_WEIGHTED: fn('값과 해당 가중치가 주어졌을 때 값 집합의 가중 평균을 구합니다.', {
    values: '평균을 구할 값입니다.',
    weights: '적용할 해당 가중치 목록입니다.',
    additionalValues: '평균을 구할 추가 값입니다.',
    additionalWeights: '적용할 추가 가중치입니다.',
  }),
  FORECAST_ETS: fn(
    '지수 평활(ETS) 알고리즘의 AAA 버전을 사용하여 기존(과거) 값을 기반으로 미래 값을 반환합니다',
    firstSecond,
  ),
  FORECAST_ETS_CONFINT: fn('지정한 대상 날짜의 예측값에 대한 신뢰 구간을 반환합니다', firstSecond),
  FORECAST_ETS_SEASONALITY: fn(
    '지정한 시계열에서 감지되는 반복 패턴의 길이를 반환합니다',
    firstSecond,
  ),
  FORECAST_ETS_STAT: fn('시계열 예측의 결과로 통계 값을 반환합니다', firstSecond),
  MARGINOFERROR: fn('값 범위와 신뢰 수준으로 오차 범위를 계산합니다.', {
    range: '오차 범위를 계산하는 데 사용할 값 범위입니다.',
    confidence: '원하는 신뢰 수준으로 0과 1 사이의 값입니다.',
  }),
  RSQ: fn(null, {
    array1: '종속 데이터 배열 또는 범위입니다.',
    array2: '독립 데이터 배열 또는 범위입니다.',
  }),
  T_TEST: fn(null, {
    tails: '분포의 꼬리 수를 지정합니다. tails가 1이면 단측 분포를, 2이면 양측 분포를 사용합니다.',
    type: '수행할 t-검정의 종류입니다.',
  }),
  NUMBERSTRING: fn('숫자를 한자 숫자 문자열로 변환합니다', {
    number: '한자 숫자 문자열로 변환할 값입니다.',
    type: '반환할 결과의 유형입니다. \n1. 한자 소문자 \n2. 한자 대문자 \n3. 한자 읽기 및 쓰기',
  }),
  PHONETIC: fn(null, firstSecond),
  CALL: fn('동적 연결 라이브러리 또는 코드 리소스의 프로시저를 호출합니다', firstSecond),
  EUROCONVERT: fn(
    '숫자를 유로화로, 유로화를 유로 회원국 통화로, 또는 유로화를 매개로 한 유로 회원국 통화를 다른 유로 회원국 통화로 변환합니다(삼각 환산)',
    firstSecond,
  ),
  REGISTER_ID: fn(
    '이전에 등록한 지정된 동적 연결 라이브러리(DLL) 또는 코드 리소스의 등록 ID를 반환합니다',
    firstSecond,
  ),
  ENCODEURL: fn('URL로 인코딩된 문자열을 반환합니다', { text: 'URL로 인코딩할 문자열입니다.' }),
  FILTERXML: fn('지정한 XPath를 사용하여 XML 콘텐츠에서 특정 데이터를 반환합니다', firstSecond),
  WEBSERVICE: fn('웹 서비스에서 데이터를 반환합니다', firstSecond),
}

export default {
  'sheets-formula': { functionList },
  'sheets-ui': {
    rightClick: { editProtectRange: '보호 범위 설정' },
    info: { noName: '제목 없는 스프레드시트', wait: '업데이트 대기 중' },
    statusbar: {
      sum: '합계',
      average: '평균',
      min: '최소값',
      max: '최대값',
      count: '숫자 데이터 개수',
      countA: '개수',
    },
  },
  'sheets-table-ui': {
    renamePlaceholder: '표 이름 입력',
    columnMenu: {
      'insert-left': '왼쪽에 표 열 1개 삽입',
      'insert-right': '오른쪽에 표 열 1개 삽입',
      delete: '표 열 삭제',
    },
  },
}

/** What the pack calls a function's help link where it is translated. */
export const functionLinkTitle = '사용법'
