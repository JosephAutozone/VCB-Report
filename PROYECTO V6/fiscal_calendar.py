from datetime import date, datetime, timedelta

def last_saturday_of_august(year): 
    """Return the last Saturday of August.""" 
    day = date(year, 8, 31) 
    days_back = (day.weekday() - 5) % 7 
    return day - timedelta(days=days_back)

def fiscal_year_start(fiscal_year): 
    """Return the first Sunday of the fiscal year.""" 
    return last_saturday_of_august(fiscal_year - 1) + timedelta(days=1)

def get_autozone_fiscal(input_date=None): 
    """Calculate AutoZone fiscal information."""

    if input_date is None:
        input_date = date.today()

    if isinstance(input_date, datetime):
        input_date = input_date.date()

    if not isinstance(input_date, date):
        raise TypeError("Expected a date or datetime object")

    fiscal_year = input_date.year + 1

    if input_date < fiscal_year_start(fiscal_year):
        fiscal_year -= 1

    fy_start = fiscal_year_start(fiscal_year)
    next_fy_start = fiscal_year_start(fiscal_year + 1)

    fy_end = next_fy_start - timedelta(days=1)

    total_weeks = (next_fy_start - fy_start).days // 7

    fiscal_week = (input_date - fy_start).days // 7 + 1

    fiscal_period = min((fiscal_week - 1) // 4 + 1, 13)

    period_start_week = (fiscal_period - 1) * 4 + 1

    week_in_period = fiscal_week - period_start_week + 1

    period_start = fy_start + timedelta(
        weeks=period_start_week - 1
    )

    period_weeks = 5 if fiscal_period == 13 and total_weeks == 53 else 4

    period_end = period_start + timedelta(
        weeks=period_weeks
    ) - timedelta(days=1)

    return {
        "fiscal_year": fiscal_year,
        "fiscal_period": fiscal_period,
        "fiscal_week": fiscal_week,
        "week_in_period": week_in_period,
        "total_weeks": total_weeks,
        "fiscal_year_start": fy_start,
        "fiscal_year_end": fy_end,
        "period_start": period_start,
        "period_end": period_end
    }


def FY_P(input_date): 
    """Return fiscal year and period for MM/DD/YYYY."""

    parsed_date = datetime.strptime(
        input_date, "%m/%d/%Y"
    )

    result = get_autozone_fiscal(parsed_date)

    return {
        "FY": result["fiscal_year"],
        "P": result["fiscal_period"]
    }


if __name__ == '__main__':

    test_dates = [
        "08/26/2001",
        "08/31/2002",
        "09/01/2002",
        "08/29/2027",
        "12/11/2027",
        "10/15/2028",
        "08/31/2030"
    ]

    for test_date in test_dates:
        print(test_date)
        print(FY_P(test_date))
        print()