using System;

public class OrderItem
{
    public int Id { get; set; }
    public int OrderId { get; set; }
    public int MenuItemId { get; set; }
    public int Quantity { get; set; }

    public OrderItem(int id, int orderId, int menuItemId, int quantity)
    {
        if (id <= 0)
            throw new ArgumentOutOfRangeException(nameof(id));

        if (orderId <= 0)
            throw new ArgumentOutOfRangeException(nameof(orderId));

        if (menuItemId <= 0)
            throw new ArgumentOutOfRangeException(nameof(menuItemId));

        if (quantity <= 0)
            throw new ArgumentOutOfRangeException(nameof(quantity));

        Id = id;
        OrderId = orderId;
        MenuItemId = menuItemId;
        Quantity = quantity;
    }

    public override string ToString()
    {
        return $"{Id}: заказ {OrderId}, блюдо {MenuItemId}, " +
               $"количество: {Quantity}";
    }
}
