using System;
public class Client
{
    public int Id { get; set; }
    public string LastName { get; set; }
    public string FirstName { get; set; }
    public string Patronymic { get; set; }
    public string City { get; set; }

    public Client(int id, string lastName, string firstName, string patronymic, string city)
    {
        if (id <= 0)
            throw new ArgumentOutOfRangeException(nameof(id));

        Id = id;
        LastName = lastName ?? throw new ArgumentNullException(nameof(lastName));
        FirstName = firstName ?? throw new ArgumentNullException(nameof(firstName));
        Patronymic = patronymic ?? "";
        City = city ?? "";
    }

    public override string ToString()
    {
        return $"{Id}: {LastName} {FirstName} {Patronymic}, {City}";
    }
}
