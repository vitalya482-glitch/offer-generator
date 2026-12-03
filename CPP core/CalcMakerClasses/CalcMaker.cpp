#include "CalcMaker.h"

#include <cmath>
#include <stdexcept>

// Создаёт объект расчётного ядра.
CalcMaker::CalcMaker() = default;

// Освобождает ресурсы объекта расчётного ядра.
CalcMaker::~CalcMaker() = default;

// Выполняет расчёт по входному запросу.
CalculationResult CalcMaker::calculate(const CalculationRequest& request) const {
    validate(request);

    CalculationResult result;
    result.currency = request.currency;
    result.positions.reserve(request.positions.size());

    for (const Position& position : request.positions) {
        Position normalizedPosition = position;
        const bool needsConversion = !position.currency.empty()
            && position.currency != request.currency;
        const double conversionRate = needsConversion ? request.exchangeRate : 1.0;
        normalizedPosition.unitPrice *= conversionRate;
        if (normalizedPosition.totalPrice > 0.0) {
            normalizedPosition.totalPrice *= conversionRate;
        }
        normalizedPosition.currency = request.currency;

        const double positionTotal = normalizedPosition.totalPrice > 0.0
            ? normalizedPosition.totalPrice
            : normalizedPosition.quantity * normalizedPosition.unitPrice;

        if (!std::isfinite(normalizedPosition.unitPrice) || !std::isfinite(positionTotal)) {
            throw std::overflow_error("Сумма позиции вышла за допустимый диапазон: " + position.name);
        }

        result.positions.push_back(PositionCalculation{normalizedPosition, positionTotal});
        result.positionsTotal += positionTotal;
    }

    if (!std::isfinite(result.positionsTotal)) {
        throw std::overflow_error("Итоговая стоимость позиций вышла за допустимый диапазон");
    }

    for (const CalculationExpense& expense : request.expenses) {
        const double expenseAmount = expense.isPercent
            ? result.positionsTotal * expense.value / 100.0
            : expense.value;

        if (!std::isfinite(expenseAmount)) {
            throw std::overflow_error("Сумма расхода вышла за допустимый диапазон: " + expense.name);
        }

        result.expensesTotal += expenseAmount;
    }

    if (!std::isfinite(result.expensesTotal)) {
        throw std::overflow_error("Итог дополнительных расходов вышел за допустимый диапазон");
    }

    result.priceWithoutMargin = result.positionsTotal + result.expensesTotal;
    result.marginAmount = result.priceWithoutMargin * request.marginPercent / 100.0;
    result.priceWithMargin = result.priceWithoutMargin + result.marginAmount;
    result.vatAmount = result.priceWithMargin * request.vatPercent / 100.0;
    result.grandTotal = result.priceWithMargin + result.vatAmount;

    if (!std::isfinite(result.grandTotal)) {
        throw std::overflow_error("Итоговая сумма расчёта вышла за допустимый диапазон");
    }

    return result;
}

// Проверяет входные данные расчёта.
void CalcMaker::validate(const CalculationRequest& request) const {
    if (request.positions.empty()) {
        throw std::invalid_argument("В расчёте должна быть хотя бы одна позиция");
    }

    if (request.currency.empty()) {
        throw std::invalid_argument("Не указана валюта расчёта");
    }

    if (!std::isfinite(request.exchangeRate) || request.exchangeRate <= 0.0) {
        throw std::invalid_argument("Курс должен быть положительным числом");
    }

    if (!std::isfinite(request.marginPercent) || request.marginPercent < 0.0) {
        throw std::invalid_argument("Наценка не может быть отрицательной");
    }

    if (!std::isfinite(request.vatPercent) || request.vatPercent < 0.0) {
        throw std::invalid_argument("НДС не может быть отрицательным");
    }

    std::string foreignCurrency;
    for (const Position& position : request.positions) {
        if (position.name.empty()) {
            throw std::invalid_argument("У позиции не указано наименование");
        }
        if (!std::isfinite(position.quantity) || position.quantity <= 0.0) {
            throw std::invalid_argument("Количество позиции должно быть положительным");
        }
        if (!std::isfinite(position.unitPrice) || position.unitPrice < 0.0) {
            throw std::invalid_argument("Цена позиции не может быть отрицательной");
        }
        if (!std::isfinite(position.totalPrice) || position.totalPrice < 0.0) {
            throw std::invalid_argument("Итоговая цена позиции не может быть отрицательной");
        }
        if (!position.currency.empty() && position.currency != request.currency) {
            if (foreignCurrency.empty()) {
                foreignCurrency = position.currency;
            } else if (foreignCurrency != position.currency) {
                throw std::invalid_argument(
                    "Одним курсом нельзя пересчитать несколько разных исходных валют"
                );
            }
        }
    }

    for (const CalculationExpense& expense : request.expenses) {
        if (expense.name.empty()) {
            throw std::invalid_argument("У дополнительного расхода не указано наименование");
        }
        if (!std::isfinite(expense.value) || expense.value < 0.0) {
            throw std::invalid_argument("Значение дополнительного расхода должно быть неотрицательным числом");
        }
    }
}

// Сбрасывает внутреннее состояние расчётного ядра.
void CalcMaker::reset() {
    // На текущем этапе CalcMaker не хранит изменяемого состояния.
}
