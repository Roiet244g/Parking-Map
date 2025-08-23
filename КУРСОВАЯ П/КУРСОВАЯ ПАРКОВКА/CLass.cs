using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;

namespace КУРСОВАЯ_ПАРКОВКА
{
    public class HashWork
    {

        private string Salt = "e208b7d23f31042087810991ab";

        public string SHA1Hash(string text)
        {
            using (SHA1 sha1 = SHA1.Create())
            {
                string textWithSalt = text + Salt;
                byte[] textBytes = Encoding.UTF8.GetBytes(text);
                byte[] hashText = sha1.ComputeHash(textBytes);
                return BitConverter.ToString(hashText).Replace("-", "").ToLowerInvariant();
            }
        }
        public string MD5Hash(string text)
        {
            using (MD5 md5 = MD5.Create())
            {
                byte[] textBytes = Encoding.UTF8.GetBytes(text);
                byte[] hashText = md5.ComputeHash(textBytes);
                return BitConverter.ToString(hashText).Replace("-", "").ToLowerInvariant();
            }
        }
    }
    public class CarOwner
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public string PhoneNumber { get; set; }
        public string Address { get; set; }
        public List<Car> Cars { get; set; }

        public CarOwner()
        {
            Cars = new List<Car>();
        }

        public CarOwner(string name, string phoneNumber, string address, List<Car> cars)
        {
            Name = name;
            PhoneNumber = phoneNumber;
            Address = address;
            Cars = cars;
        }

        public void AddCar(Car car)
        {
            Cars.Add(car);
        }

        public void RemoveCar(Car car)
        {
            Cars.Remove(car);
        }

        public static CarOwner CreateNewOwner(string name, string phoneNumber, string address, List<Car> cars)
        {
            return new CarOwner(name, phoneNumber, address, cars);
        }
    }



    public class Car
    {
        public string Id { get; set; }
        public string OwnerId { get; set; }
        public string CarInfo { get; set; } // Объединенное значение "Car"
        public string CarNumber { get; set; }

        public Car(string carInfo, string carNumber)
        {
            CarInfo = carInfo;
            CarNumber = carNumber;
        }
    }

    public class CarsList
    {
        List<Car> cars = new List<Car>();
        public List<Car> GetCars()
        {
            return cars;
        }

        public void AddCar(Car car)
        {
            cars.Add(car);
        }

        public void RemoveCar(Car car)
        {
            cars.Remove(car);
        }


    }






    public class Keeper
    {
        public string Name { get; set; }
        public string Experience { get; set; }
        public string Hash { get; set; }

        public Keeper(string name, string experience, string hash)
        {
            Name = name;
            Experience = experience;
            Hash = hash;
        }
    }

    public class ParkingLot
    {
        public string Name { get; set; }
        public string Address { get; set; }
        public string ContactInfo { get; set; }
    }

    public class Receipt
    {
        public string Series { get; set; }
        public int Number { get; set; }
        public DateTime DateTimeReceived { get; set; }
        public ParkingLot ParkingLots { get; set; }
        public decimal Amount { get; set; }

        public Receipt()
        {
            DateTimeReceived = DateTime.Now;
        }
    }
}
