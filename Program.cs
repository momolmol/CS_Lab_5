using System;
using System.Globalization;
using System.IO;

internal class Program
{
    private static readonly CultureInfo RuCulture = CultureInfo.GetCultureInfo("ru-RU");

    private static void Main()
    {
        Console.OutputEncoding = System.Text.Encoding.UTF8;

        string filePath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "LR5-var8.xls"
        );

        PizzaDatabase db = new PizzaDatabase();

        try
        {
            db.LoadFromExcel(filePath);

            Console.WriteLine("База данных «Пиццерия» успешно загружена.");
            Console.WriteLine($"Клиенты: {db.Clients.Count}");
            Console.WriteLine($"Заказы: {db.Orders.Count}");
            Console.WriteLine($"Позиции заказов: {db.OrderItems.Count}");
            Console.WriteLine($"Блюда меню: {db.Menu.Count}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Ошибка загрузки базы данных: " + ex.Message);
            Console.WriteLine("Проверьте наличие файла LR5-var8.xls рядом с программой.");

            Pause();
            return;
        }

        bool exit = false;

        while (!exit)
        {
            Console.WriteLine("\nБАЗА ДАННЫХ «ПИЦЦЕРИЯ»");
            Console.WriteLine("\n1. Просмотреть таблицы");
            Console.WriteLine("2. Добавить запись");
            Console.WriteLine("3. Удалить запись");
            Console.WriteLine("4. Выполнить LINQ-запросы");
            Console.WriteLine("5. Сохранить изменения в Excel");
            Console.WriteLine("0. Сохранить и выйти");

            int choice = ReadInt("\nВаш выбор: ");

            try
            {
                switch (choice)
                {
                    case 1:
                        ShowTables(db);
                        break;

                    case 2:
                        AddRecord(db);
                        break;

                    case 3:
                        DeleteRecord(db);
                        break;

                    case 4:
                        RunQueries(db);
                        break;

                    case 5:
                        db.SaveToExcel(filePath);
                        Console.WriteLine("Изменения успешно сохранены!");
                        break;

                    case 0:
                        db.SaveToExcel(filePath);
                        Console.WriteLine("Изменения сохранены. Работа завершена.");
                        exit = true;
                        break;

                    default:
                        Console.WriteLine("Такого пункта меню нет.");
                        break;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("Операция не выполнена: " + ex.Message);
            }
        }
    }

    private static void ShowTables(PizzaDatabase db)
    {
        Console.WriteLine("\n1. Клиенты");
        Console.WriteLine("2. Заказы");
        Console.WriteLine("3. Состав заказов");
        Console.WriteLine("4. Меню");
        Console.WriteLine("0. Назад");

        int choice = ReadInt("Выберите таблицу: ");

        switch (choice)
        {
            case 1:
                db.ShowClients();
                break;

            case 2:
                db.ShowOrders();
                break;

            case 3:
                db.ShowOrderItems();
                break;

            case 4:
                db.ShowMenu();
                break;

            case 0:
                break;

            default:
                Console.WriteLine("Неверный номер таблицы.");
                break;
        }
    }

    private static void AddRecord(PizzaDatabase db)
    {
        Console.WriteLine("\n1. Добавить клиента");
        Console.WriteLine("2. Добавить заказ");
        Console.WriteLine("3. Добавить позицию заказа");
        Console.WriteLine("4. Добавить блюдо");
        Console.WriteLine("0. Назад");

        int choice = ReadInt("Выберите таблицу: ");

        switch (choice)
        {
            case 1:
            {
                Client client = new Client(
                    ReadInt("Код клиента: "),
                    ReadText("Фамилия: "),
                    ReadText("Имя: "),
                    ReadText("Отчество: ", true),
                    ReadText("Город: ")
                );

                Console.WriteLine(
                    db.AddClient(client)
                    ? "Клиент успешно добавлен."
                    : "Клиент с таким кодом уже существует."
                );

                break;
            }

            case 2:
            {
                Order order = new Order(
                    ReadInt("Код заказа: "),
                    ReadDate("Дата заказа (дд.мм.гггг): "),
                    ReadInt("Код клиента: "),
                    ReadDecimal("Стоимость доставки: "),
                    ReadText("Статус доставки: ", true)
                );

                Console.WriteLine(
                    db.AddOrder(order)
                    ? "Заказ успешно добавлен."
                    : "Не удалось добавить заказ. Проверьте код заказа и клиента."
                );

                break;
            }

            case 3:
            {
                OrderItem item = new OrderItem(
                    ReadInt("Код позиции: "),
                    ReadInt("Код заказа: "),
                    ReadInt("Код блюда: "),
                    ReadInt("Количество: ")
                );

                Console.WriteLine(
                    db.AddOrderItem(item)
                    ? "Позиция успешно добавлена."
                    : "Не удалось добавить позицию. Проверьте связанные записи."
                );

                break;
            }

            case 4:
            {
                MenuItem item = new MenuItem(
                    ReadInt("Код блюда: "),
                    ReadText("Название блюда: "),
                    ReadDecimal("Цена: ")
                );

                Console.WriteLine(
                    db.AddMenuItem(item)
                    ? "Блюдо успешно добавлено."
                    : "Блюдо с таким кодом уже существует."
                );

                break;
            }

            case 0:
                break;

            default:
                Console.WriteLine("Неверный номер таблицы.");
                break;
        }
    }

    private static void DeleteRecord(PizzaDatabase db)
    {
        Console.WriteLine("\n1. Удалить клиента");
        Console.WriteLine("2. Удалить заказ");
        Console.WriteLine("3. Удалить позицию заказа");
        Console.WriteLine("4. Удалить блюдо");
        Console.WriteLine("0. Назад");

        int choice = ReadInt("Выберите таблицу: ");

        if (choice == 0)
            return;

        int id = ReadInt("Введите ID записи для удаления: ");

        bool deleted;

        switch (choice)
        {
            case 1:
                deleted = db.DeleteClient(id);
                break;

            case 2:
                deleted = db.DeleteOrder(id);
                break;

            case 3:
                deleted = db.DeleteOrderItem(id);
                break;

            case 4:
                deleted = db.DeleteMenuItem(id);
                break;

            default:
                Console.WriteLine("Неверный номер таблицы.");
                return;
        }

        Console.WriteLine(
            deleted
            ? "Запись успешно удалена."
            : "Запись не найдена или связана с другими записями."
        );
    }

    private static void RunQueries(PizzaDatabase db)
    {
        Console.WriteLine("\nLINQ-ЗАПРОСЫ");
        Console.WriteLine("1. Список блюд по возрастанию цены");
        Console.WriteLine("2. Количество заказов клиентов из города");
        Console.WriteLine("3. Состав выполненных заказов за период");
        Console.WriteLine("4. Общая стоимость выполненных заказов");
        Console.WriteLine("0. Назад");

        int choice = ReadInt("Выберите запрос: ");

        switch (choice)
        {
            case 1:
            {
                Console.WriteLine("\nБлюда меню по возрастанию цены:");

                var result = db.Query1_MenuByPrice();

                foreach (MenuItem item in result)
                    Console.WriteLine(item);

                Console.WriteLine($"Всего блюд: {result.Count}");

                break;
            }

            case 2:
            {
                string city = ReadText("Введите город: ");

                int count = db.Query2_OrderCountByCity(city);

                Console.WriteLine($"Количество заказов клиентов из города «{city}»: {count}");

                break;
            }

            case 3:
            {
                DateTime from = ReadDate("Начальная дата: ");
                DateTime to = ReadDate("Конечная дата: ");

                if (to < from)
                {
                    Console.WriteLine("Конечная дата не может быть раньше начальной.");
                    break;
                }

                var result = db.Query3_DeliveredOrderDetails(from, to);

                Console.WriteLine("\nСостав выполненных заказов:");

                foreach (string item in result)
                    Console.WriteLine(item);

                Console.WriteLine($"Найдено позиций: {result.Count}");

                break;
            }

            case 4:
            {
                DateTime from = ReadDate("Начальная дата: ");
                DateTime to = ReadDate("Конечная дата: ");

                if (to < from)
                {
                    Console.WriteLine("Конечная дата не может быть раньше начальной.");
                    break;
                }

                decimal total = db.Query4_TotalDeliveredOrders(from, to);

                Console.WriteLine($"Общая стоимость выполненных заказов: {total:N2} руб.");

                break;
            }

            case 0:
                break;

            default:
                Console.WriteLine("Неверный номер запроса.");
                break;
        }
    }


    private static int ReadInt(string prompt)
    {
        while (true)
        {
            Console.Write(prompt);

            if (int.TryParse(Console.ReadLine(), out int value))
                return value;

            Console.WriteLine("Введите целое число.");
        }
    }

    private static decimal ReadDecimal(string prompt)
    {
        while (true)
        {
            Console.Write(prompt);

            string input = (Console.ReadLine() ?? "")
                .Trim()
                .Replace(',', '.');

            if (decimal.TryParse(
                input,
                NumberStyles.Number,
                CultureInfo.InvariantCulture,
                out decimal value)
                && value >= 0)
            {
                return value;
            }

            Console.WriteLine("Введите неотрицательное число.");
        }
    }

    private static string ReadText(string prompt, bool allowEmpty = false)
    {
        while (true)
        {
            Console.Write(prompt);

            string value = (Console.ReadLine() ?? "").Trim();

            if (allowEmpty || !string.IsNullOrWhiteSpace(value))
                return value;

            Console.WriteLine("Поле не должно быть пустым.");
        }
    }

    private static DateTime ReadDate(string prompt)
    {
        while (true)
        {
            Console.Write(prompt);

            if (DateTime.TryParseExact(
                Console.ReadLine(),
                "dd.MM.yyyy",
                RuCulture,
                DateTimeStyles.None,
                out DateTime date))
            {
                return date;
            }

            Console.WriteLine("Введите дату в формате дд.мм.гггг.");
        }
    }

    private static void Pause()
    {
        Console.WriteLine("\nНажмите Enter для завершения.");
        Console.ReadLine();
    }
}
