const weightedAverageSummary = '값과 각 값에 대응하는 가중치로 가중평균을 구합니다.'

export const weightedAverageHelpKo = {
  description: weightedAverageSummary,
  abstract: weightedAverageSummary,
  links: [{ title: '사용법', url: 'https://support.google.com/docs/answer/9084098?hl=ko' }],
  functionParameter: {
    values: { name: 'values', detail: '가중평균을 구할 값입니다.' },
    weights: { name: 'weights', detail: '각 값에 적용할 가중치입니다.' },
    additionalValues: { name: 'additional_values', detail: '계산에 포함할 추가 값입니다.' },
    additionalWeights: { name: 'additional_weights', detail: '추가 값에 적용할 가중치입니다.' },
  },
}
