using System;

public class Order
{
    public int Id { get; set; }
    public DateTime Date { get; set; }
    public int ClientId { get; set; }
    public decimal DeliveryPrice { get; set; }
    public string DeliveryStatus { get; set; }

    public Order(int id, DateTime date, int clientId,
                 decimal deliveryPrice, string deliveryStatus)
    {
        if (id <= 0)
            throw new ArgumentOutOfRangeException(nameof(id));

        if (clientId <= 0)
            throw new ArgumentOutOfRangeException(nameof(clientId));

        if (deliveryPrice < 0)
            throw new ArgumentOutOfRangeException(nameof(deliveryPrice));

        Id = id;
        Date = date;
        ClientId = clientId;
        DeliveryPrice = deliveryPrice;
        DeliveryStatus = deliveryStatus ?? "";
    }

    public override string ToString()
    {
        return $"{Id}: {Date:dd.MM.yyyy}, клиент {ClientId}, " +
               $"доставка {DeliveryPrice:N2} руб., статус: {DeliveryStatus}";
    }
}
