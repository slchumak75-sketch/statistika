from statistika.product_filters import ProductFilters, product_filter_choices
from statistika.statement import Product


def test_choices_are_unique_and_country_spelling_is_preserved():
    products = [
        Product("Вода", None, None, None, None, origin_country="Беларусь"),
        Product("Вода", None, None, None, None, origin_country="беларусь"),
        Product("Пиво", None, None, None, None, origin_country="Россия"),
        Product("Краска", None, None, None, None),
    ]
    assert tuple(product_filter_choices(products, "name")) == ("Вода", "Краска", "Пиво")
    assert list(product_filter_choices(products, "country").items()) == [
        ("беларусь", "Беларусь"), ("россия", "Россия"), ("", "Не указана (пустая ячейка)"),
    ]
    filters = ProductFilters(name="Пиво", country="беларусь")
    assert not any(map(filters.matches, products))
    assert [p.name for p in products if filters.matches(p, skip="name")] == ["Вода", "Вода"]
    assert [p.name for p in products if filters.matches(p, skip="country")] == ["Пиво"]
    assert [p.name for p in products if ProductFilters(country="").matches(p)] == ["Краска"]
    assert all(map(ProductFilters().matches, products))
