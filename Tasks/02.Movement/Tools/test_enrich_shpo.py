"""Проверки сверки РУХ с ШПО перед экспортом."""

import unittest

from openpyxl import Workbook

from enrich_shpo import duty_term, enrich


class ReviewTests(unittest.TestCase):
    def setUp(self):
        self.book = Workbook()
        self.staff = self.book.create_sheet("ОС")
        self.staff.append(["ІПН", "Прізвище, ім’я, по батькові", "Військове звання фактично", "Код посади", "ІПН ТВО", "Прізвище, ім’я, по батькові ТВО"])
        self.name = "ТЕСТЕНКО Іван Юрійович"
        self.staff.append(["123", self.name, "майор", "В00К1111"])
        alf = self.book.create_sheet("АЛФ")
        alf.append(["ІПН", "ПІБ"])
        alf.append(["123", self.name, "", "ТЕСТЕНКА Івана Юрійовича"])
        titles = self.book.create_sheet("Посади")
        titles.append(["Код", "Назва", "Родовий"])
        titles.append(["В00К2222", "Начальник групи", "Начальника групи"])

    def test_missing_position_and_verified_history(self):
        row = {"Лист": "Відсутні", "ПІБ": self.name, "ІПН": "123", "Посада": ""}
        historical = dict(row, Посада="В00К3333")
        enrich([row, historical], [], self.book)
        self.assertEqual(row["Посада"], "В00К1111")
        self.assertEqual(historical["Посада"], "В00К3333")

    def test_name_and_substitution(self):
        row = {"ПІБ": "ТЕСТЕНКА Івана Юрійовича", "Текст наказу": "Тимчасове виконання обов’язків начальника групи покласти на майора"}
        enrich([], [row], self.book)
        self.assertEqual((row["ПІБ"], row["ІПН"], row["Звання"]), (self.name, "123", "майор"))
        self.assertEqual((row["Посада.Своя"], row["Посада.Заміщує"]), ("В00К1111", "В00К2222"))

    def test_temporary_staff(self):
        self.staff.append(["456", "ТЕСТЕНКО Олег Юрійович", "солдат", "A1C1234"])
        row = {"ІПН": "456", "ПІБ": "ТЕСТЕНКО Олег Юрійович", "Текст наказу": "Допустити за вакантною посадою начальника групи."}
        arrival = dict(row, Лист="Прибули")
        enrich([arrival], [row], self.book)
        self.assertEqual(arrival["Посада"], "ТП")
        self.assertEqual((row["Посада.Своя"], row["Посада.Заміщує"]), ("ТПОС", "В00К2222"))
        self.assertEqual(row["Термін"], "Інше")

    def test_terms(self):
        cases = [
            ("Допустити за вакантною посадою начальника групи.", "6М"),
            ("Допустити за невакантною посадою начальника групи.", "4М"),
            ("Вважати таким, що за не вакантною посадою справи та посаду прийняв.", "4М"),
            ("Тимчасове виконання обов'язків покласти на майора.", "Інше"),
            ("Допустити до тимчасового виконання обов’язків.", "Інше"),
            ("Допустити за невакантною посадою на час відсутності капітана.", "Інше"),
            ("Допустити за вакантною посадою замість майора.", "Інше"),
        ]
        for text, result in cases:
            with self.subTest(text=text):
                self.assertEqual(duty_term({"Текст наказу": text}), result)
        self.assertEqual(duty_term({"Здавання.Наказ": 369, "Термін": "6М"}), "6М")

    def test_ambiguous_and_conflicting(self):
        self.staff.append(["456", self.name, "солдат", "В00К9999"])
        rows = [{"ПІБ": self.name}, {"ПІБ": self.name, "ІПН": "789"}]
        enrich(rows, [], self.book)
        self.assertFalse(any(row.get("Посада") or row.get("Посада.Своя") for row in rows))