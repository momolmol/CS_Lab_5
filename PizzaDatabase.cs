using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;

public class PizzaDatabase
{
    public List<Client> Clients { get; private set; } = new List<Client>();
    public List<Order> Orders { get; private set; } = new List<Order>();
    public List<OrderItem> OrderItems { get; private set; } = new List<OrderItem>();
    public List<MenuItem> Menu { get; private set; } = new List<MenuItem>();

    private static readonly CultureInfo RuCulture = CultureInfo.GetCultureInfo("ru-RU");

    public void LoadFromExcel(string filePath)
    {
        if (!File.Exists(filePath))
            throw new FileNotFoundException("Excel-файл не найден.", filePath);

        using (var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var workbook = new HSSFWorkbook(stream))
        {
            var clients = new List<Client>();
            var orders = new List<Order>();
            var items = new List<OrderItem>();
            var menu = new List<MenuItem>();

            ISheet clientsSheet = GetRequiredSheet(workbook, "Клиенты");

            for (int i = 1; i <= clientsSheet.LastRowNum; i++)
            {
                IRow row = clientsSheet.GetRow(i);

                if (row == null || IsBlank(row.GetCell(0)))
                    continue;

                clients.Add(new Client(
                    ReadInt(row.GetCell(0)),
                    ReadText(row.GetCell(1)),
                    ReadText(row.GetCell(2)),
                    ReadText(row.GetCell(3)),
                    ReadText(row.GetCell(4))
                ));
            }

            ISheet ordersSheet = GetRequiredSheet(workbook, "Заказы");

            for (int i = 1; i <= ordersSheet.LastRowNum; i++)
            {
                IRow row = ordersSheet.GetRow(i);

                if (row == null || IsBlank(row.GetCell(0)))
                    continue;

                orders.Add(new Order(
                    ReadInt(row.GetCell(0)),
                    ReadDate(row.GetCell(1)),
                    ReadInt(row.GetCell(2)),
                    ReadDecimal(row.GetCell(3)),
                    ReadText(row.GetCell(4))
                ));
            }

            ISheet itemsSheet = GetRequiredSheet(workbook, "Состав заказов");

            for (int i = 1; i <= itemsSheet.LastRowNum; i++)
            {
                IRow row = itemsSheet.GetRow(i);

                if (row == null || IsBlank(row.GetCell(0)))
                    continue;

                items.Add(new OrderItem(
                    ReadInt(row.GetCell(0)),
                    ReadInt(row.GetCell(1)),
                    ReadInt(row.GetCell(2)),
                    ReadInt(row.GetCell(3))
                ));
            }

            ISheet menuSheet = GetRequiredSheet(workbook, "Меню");

            for (int i = 1; i <= menuSheet.LastRowNum; i++)
            {
                IRow row = menuSheet.GetRow(i);

                if (row == null || IsBlank(row.GetCell(0)))
                    continue;

                menu.Add(new MenuItem(
                    ReadInt(row.GetCell(0)),
                    ReadText(row.GetCell(1)),
                    ReadDecimal(row.GetCell(2))
                ));
            }

            Clients = clients;
            Orders = orders;
            OrderItems = items;
            Menu = menu;
        }

        ValidateRelations();
    }

    public void SaveToExcel(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
            throw new ArgumentException("Не задан путь к файлу.");

        if (!File.Exists(filePath))
            throw new FileNotFoundException("Исходный Excel-файл не найден.");

        ValidateRelations();

        string tempPath = filePath + ".tmp";

        try
        {
            using (var input = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var workbook = new HSSFWorkbook(input))
            {
                WriteClients(GetRequiredSheet(workbook, "Клиенты"));
                WriteOrders(GetRequiredSheet(workbook, "Заказы"));
                WriteOrderItems(GetRequiredSheet(workbook, "Состав заказов"));
                WriteMenu(GetRequiredSheet(workbook, "Меню"));

                using (var output = new FileStream(
                    tempPath, FileMode.Create, FileAccess.Write))
                {
                    workbook.Write(output);
                }
            }

            File.Copy(tempPath, filePath, true);
        }
        finally
        {
            if (File.Exists(tempPath))
                File.Delete(tempPath);
        }
    }

    private static ISheet GetRequiredSheet(IWorkbook workbook, string name)
    {
        return workbook.GetSheet(name)
            ?? throw new InvalidDataException($"В Excel отсутствует лист «{name}».");
    }

    private static bool IsBlank(ICell cell)
    {
        return cell == null ||
               cell.CellType == CellType.Blank ||
               string.IsNullOrWhiteSpace(cell.ToString());
    }

    private static string ReadText(ICell cell)
    {
        return cell == null ? "" : cell.ToString().Trim();
    }

    private static int ReadInt(ICell cell)
    {
        if (cell == null)
            throw new InvalidDataException("Пустая числовая ячейка.");

        if (cell.CellType == CellType.Numeric)
            return Convert.ToInt32(cell.NumericCellValue);

        if (int.TryParse(cell.ToString(),
            NumberStyles.Integer,
            CultureInfo.InvariantCulture,
            out int value))
            return value;

        throw new InvalidDataException($"Невозможно прочитать целое число: {cell}");
    }

    private static decimal ReadDecimal(ICell cell)
    {
        if (cell == null)
            return 0m;

        if (cell.CellType == CellType.Numeric)
            return Convert.ToDecimal(cell.NumericCellValue);

        if (decimal.TryParse(cell.ToString(),
            NumberStyles.Any, RuCulture, out decimal value))
            return value;

        if (decimal.TryParse(cell.ToString(),
            NumberStyles.Any, CultureInfo.InvariantCulture, out value))
            return value;

        throw new InvalidDataException($"Невозможно прочитать число: {cell}");
    }

    private static DateTime ReadDate(ICell cell)
    {
        if (cell == null)
            throw new InvalidDataException("Не указана дата заказа.");

        if (cell.CellType == CellType.Numeric)
            return DateUtil.GetJavaDate(cell.NumericCellValue);

        if (DateTime.TryParse(cell.ToString(),
            RuCulture, DateTimeStyles.None, out DateTime date))
            return date;

        throw new InvalidDataException($"Невозможно прочитать дату: {cell}");
    }

    private static void ClearDataRows(ISheet sheet)
    {
        for (int i = sheet.LastRowNum; i >= 1; i--)
        {
            IRow row = sheet.GetRow(i);

            if (row != null)
                sheet.RemoveRow(row);
        }
    }

    private static ICell NewCell(IRow row, int index)
    {
        return row.CreateCell(index);
    }

    private void WriteClients(ISheet sheet)
    {
        ClearDataRows(sheet);

        for (int i = 0; i < Clients.Count; i++)
        {
            IRow row = sheet.CreateRow(i + 1);

            NewCell(row, 0).SetCellValue(Clients[i].Id);
            NewCell(row, 1).SetCellValue(Clients[i].LastName);
            NewCell(row, 2).SetCellValue(Clients[i].FirstName);
            NewCell(row, 3).SetCellValue(Clients[i].Patronymic);
            NewCell(row, 4).SetCellValue(Clients[i].City);
        }
    }

    private void WriteOrders(ISheet sheet)
    {
        ClearDataRows(sheet);

        for (int i = 0; i < Orders.Count; i++)
        {
            Order order = Orders[i];
            IRow row = sheet.CreateRow(i + 1);

            NewCell(row, 0).SetCellValue(order.Id);
            NewCell(row, 1).SetCellValue(order.Date);
            NewCell(row, 2).SetCellValue(order.ClientId);
            NewCell(row, 3).SetCellValue(Convert.ToDouble(order.DeliveryPrice));
            NewCell(row, 4).SetCellValue(order.DeliveryStatus);
        }
    }

    private void WriteOrderItems(ISheet sheet)
    {
        ClearDataRows(sheet);

        for (int i = 0; i < OrderItems.Count; i++)
        {
            OrderItem item = OrderItems[i];
            IRow row = sheet.CreateRow(i + 1);

            NewCell(row, 0).SetCellValue(item.Id);
            NewCell(row, 1).SetCellValue(item.OrderId);
            NewCell(row, 2).SetCellValue(item.MenuItemId);
            NewCell(row, 3).SetCellValue(item.Quantity);
        }
    }

    private void WriteMenu(ISheet sheet)
    {
        ClearDataRows(sheet);

        for (int i = 0; i < Menu.Count; i++)
        {
            MenuItem item = Menu[i];
            IRow row = sheet.CreateRow(i + 1);

            NewCell(row, 0).SetCellValue(item.Id);
            NewCell(row, 1).SetCellValue(item.Name);
            NewCell(row, 2).SetCellValue(Convert.ToDouble(item.Price));
        }
    }

    private void ValidateRelations()
    {
        var clientIds = Clients.Select(c => c.Id).ToHashSet();
        var orderIds = Orders.Select(o => o.Id).ToHashSet();
        var menuIds = Menu.Select(m => m.Id).ToHashSet();

        if (Clients.Select(c => c.Id).Distinct().Count() != Clients.Count ||
            Orders.Select(o => o.Id).Distinct().Count() != Orders.Count ||
            Menu.Select(m => m.Id).Distinct().Count() != Menu.Count ||
            OrderItems.Select(x => x.Id).Distinct().Count() != OrderItems.Count)
        {
            throw new InvalidDataException("В таблицах обнаружены повторяющиеся ключи.");
        }

        if (Orders.Any(o => !clientIds.Contains(o.ClientId)))
            throw new InvalidDataException("Заказ ссылается на отсутствующего клиента.");

        if (OrderItems.Any(x =>
            !orderIds.Contains(x.OrderId) ||
            !menuIds.Contains(x.MenuItemId)))
        {
            throw new InvalidDataException("Состав заказа ссылается на отсутствующий заказ или блюдо.");
        }
    }


    public void ShowClients()
    {
        PrintCollection(Clients, "КЛИЕНТЫ");
    }

    public void ShowOrders()
    {
        PrintCollection(Orders, "ЗАКАЗЫ");
    }

    public void ShowOrderItems()
    {
        PrintCollection(OrderItems, "СОСТАВ ЗАКАЗОВ");
    }

    public void ShowMenu()
    {
        PrintCollection(Menu, "МЕНЮ");
    }

    private static void PrintCollection<T>(IEnumerable<T> data, string title)
    {
        Console.WriteLine($"\n{title}");

        int count = 0;

        foreach (T item in data)
        {
            Console.WriteLine(item);
            count++;
        }

        Console.WriteLine($"Всего записей: {count}");
    }

    public bool AddClient(Client client)
    {
        if (client == null ||
            Clients.Any(c => c.Id == client.Id))
            return false;

        Clients.Add(client);
        return true;
    }

    public bool AddOrder(Order order)
    {
        if (order == null ||
            Orders.Any(o => o.Id == order.Id) ||
            !Clients.Any(c => c.Id == order.ClientId))
            return false;

        Orders.Add(order);
        return true;
    }

    public bool AddOrderItem(OrderItem item)
    {
        if (item == null ||
            OrderItems.Any(x => x.Id == item.Id) ||
            !Orders.Any(o => o.Id == item.OrderId) ||
            !Menu.Any(m => m.Id == item.MenuItemId))
            return false;

        OrderItems.Add(item);
        return true;
    }

    public bool AddMenuItem(MenuItem item)
    {
        if (item == null ||
            Menu.Any(m => m.Id == item.Id))
            return false;

        Menu.Add(item);
        return true;
    }


    public bool DeleteClient(int id)
    {
        Client client = Clients.FirstOrDefault(c => c.Id == id);

        if (client == null ||
            Orders.Any(o => o.ClientId == id))
            return false;

        return Clients.Remove(client);
    }

    public bool DeleteOrder(int id)
    {
        Order order = Orders.FirstOrDefault(o => o.Id == id);

        if (order == null ||
            OrderItems.Any(i => i.OrderId == id))
            return false;

        return Orders.Remove(order);
    }

    public bool DeleteOrderItem(int id)
    {
        OrderItem item = OrderItems.FirstOrDefault(i => i.Id == id);

        return item != null && OrderItems.Remove(item);
    }

    public bool DeleteMenuItem(int id)
    {
        MenuItem item = Menu.FirstOrDefault(m => m.Id == id);

        if (item == null ||
            OrderItems.Any(i => i.MenuItemId == id))
            return false;

        return Menu.Remove(item);
    }


    public List<MenuItem> Query1_MenuByPrice()
    {
        return Menu
            .OrderBy(m => m.Price)
            .ThenBy(m => m.Name)
            .ToList();
    }

    public int Query2_OrderCountByCity(string city)
    {
        return (
            from order in Orders
            join client in Clients
                on order.ClientId equals client.Id
            where string.Equals(
                client.City,
                city,
                StringComparison.OrdinalIgnoreCase)
            select order.Id
        )
        .Distinct()
        .Count();
    }

    
    public List<string> Query3_DeliveredOrderDetails(DateTime from, DateTime to)
    {
        var result = Orders
            .Join(
                OrderItems,
                order => order.Id,
                item => item.OrderId,
                (order, item) => new { order, item }
            )
            .Join(
                Menu,
                x => x.item.MenuItemId,
                dish => dish.Id,
                (x, dish) => new
                {
                    x.order,
                    x.item,
                    dish
                }
            )
            .Where(x =>
                x.order.DeliveryStatus == "Выполнено" &&
                x.order.Date.Date >= from.Date &&
                x.order.Date.Date <= to.Date
            )
            .OrderBy(x => x.order.Date)
            .ThenBy(x => x.order.Id)
            .Select(x =>
                "Заказ №" + x.order.Id +
                " от " + x.order.Date.ToString("dd.MM.yyyy") +
                ": " + x.dish.Name +
                ", " + x.item.Quantity + " шт. × " +
                x.dish.Price.ToString("N2") +
                " = " +
                (x.item.Quantity * x.dish.Price).ToString("N2") +
                " руб."
            )
            .ToList();

        return result;
    }




    public decimal Query4_TotalDeliveredOrders(DateTime from, DateTime to)
    {
        var result = Orders
            .Join(
                OrderItems,
                order => order.Id,
                item => item.OrderId,
                (order, item) => new { order, item }
            )
            .Join(
                Menu,
                x => x.item.MenuItemId,
                dish => dish.Id,
                (x, dish) => new
                {
                    x.order,
                    x.item,
                    dish
                }
            )
            .Where(x =>
                x.order.DeliveryStatus == "Выполнено" &&
                x.order.Date.Date >= from.Date &&
                x.order.Date.Date <= to.Date
            )
            .GroupBy(x => new
            {
                x.order.Id,
                x.order.DeliveryPrice
            })
            .Select(group =>
                group.Sum(x =>
                    x.item.Quantity * x.dish.Price
                ) + group.Key.DeliveryPrice
            )
            .Sum();

        return result;
    }
}
