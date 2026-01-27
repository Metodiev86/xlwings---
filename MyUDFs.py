import xlwings as xw


def main():
    wb = xw.Book.caller()
    sheet = wb.sheets[0]
    if sheet["A1"].value == "Hello xlwings!":
        sheet["A1"].value = "Bye xlwings!"
    else:
        sheet["A1"].value = "Hello xlwings!"


@xw.func
def hello(name):
    return f"Hello {name}!"

@xw.func
def euro_to_lev(x: float) -> float:
		"""Convert Euro to Bulgarian Lev.

		Args:
				x (float): Amount in Euro.

		Returns:
				float: Equivalent amount in Bulgarian Lev.
		"""
		return x * 1.95583

if __name__ == "__main__":
    xw.Book("MyUDFs.xlsm").set_mock_caller()
    main()
