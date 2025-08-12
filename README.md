curl -X POST -F "files=@COBROS.COBROS.csv"   -F "filenameexcel=COBROS.xlsx" https://37f0-95-127-94-123.ngrok-free.app/convert-csv-to-excel  -o cobros4.xlsx && open -a "Microsoft Excel" cobros4.xlsx

cp -r -i ~/.ssh/amz-jviejo2024 ../excel/* ubuntu@44.202.125.192:/home/ubuntu/tributosytas
as/excel/


cd excelmerge
git pull
dotnet publish
sudo systemctl restart excelmerge
sudo journalctl -u excelmerge -f

dotnet run --environment Production --urls=http://localhost:5000/

ssh -i ~/.ssh/amz-jviejo2024 ubuntu@44.202.125.192 
scp -r -i ~/.ssh/amz-jviejo2024 ../excel/* ubuntu@44.202.125.192:/home/ubuntu/tributosytasas/excel/
COBROS.COBROS.def            