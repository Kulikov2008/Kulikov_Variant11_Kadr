import pytest
from export import calculate_staffing_totals


@pytest.mark.parametrize(
    "rows, expected_units, expected_bonus, expected_fot",
    [
        # Тест 1 (Базовый класс): стандартные целые оклады
        (
            [{"salary": 120000.00, "units": 1}, {"salary": 85000.00, "units": 2}],
            3,
            20500.00,
            319000.00,
        ),
        # Тест 2 (Дробные значения): округление копеек при 10% надбавке
        (
            [{"salary": 33333.33, "units": 1}],
            1,
            3333.33,
            36666.66,
        ),
        # Тест 3 (Нулевые значения): оклад 0 и 0 штатных единиц
        (
            [{"salary": 0.00, "units": 0}],
            0,
            0.00,
            0.00,
        ),
        # Тест 4 (Граничный случай): пустой список должностей
        (
            [],
            0,
            0.00,
            0.00,
        ),
    ],
)
def test_calculate_staffing_totals_valid(rows, expected_units, expected_bonus, expected_fot):
    """Параметризованный тест расчётной функции (базовые, дробные, нулевые и граничные данные)"""
    result = calculate_staffing_totals(rows)
    assert result["total_units"] == expected_units
    assert result["total_bonus"] == expected_bonus
    assert result["total_fot"] == expected_fot


def test_calculate_staffing_totals_invalid_type():
    """Тест 5 (Негативный класс): передача строки вместо оклада вызывает ValueError"""
    rows = [{"salary": "ошибка", "units": 1}]
    with pytest.raises(ValueError):
        calculate_staffing_totals(rows)
