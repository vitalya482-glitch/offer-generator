#ifndef SAM_OFFER_GENERATOR_CALCULATION_RESULT_H
#define SAM_OFFER_GENERATOR_CALCULATION_RESULT_H

#include "Position.h"

#include <string>
#include <vector>

// Результат расчёта одной позиции для последующего заполнения шаблона.
struct PositionCalculation {
    // Исходные данные позиции.
    Position position;

    // Рассчитанная сумма позиции до дополнительных расходов и наценки.
    double total = 0.0;
};

// Итог работы расчётного ядра.
struct CalculationResult {
    // Валюта результата.
    std::string currency;

    // Рассчитанные значения выбранных позиций в исходном порядке.
    std::vector<PositionCalculation> positions;

    // Себестоимость товарных позиций.
    double positionsTotal = 0.0;

    // Общая сумма дополнительных расходов.
    double expensesTotal = 0.0;

    // Цена без наценки.
    double priceWithoutMargin = 0.0;

    // Сумма наценки.
    double marginAmount = 0.0;

    // Цена с наценкой до НДС.
    double priceWithMargin = 0.0;

    // Сумма НДС.
    double vatAmount = 0.0;

    // Финальная стоимость расчёта.
    double grandTotal = 0.0;

    // Предупреждения, которые не остановили расчёт.
    std::vector<std::string> warnings;
};

#endif // SAM_OFFER_GENERATOR_CALCULATION_RESULT_H
