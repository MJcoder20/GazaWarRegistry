try:
    import pandas as pd
    import os
    _calc_df_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'data', 'Book1.xlsx')
    _calc_df = pd.read_excel(_calc_df_path)
    _calc_df["Date"] = pd.to_datetime(_calc_df["Date"], dayfirst=True)
except (FileNotFoundError, ImportError, KeyError, ValueError):
    _calc_df = pd.DataFrame(columns=['Date', 'Region', 'Martyr Count', 'Injured Count', 'Damaged Homes Count', 'Attack Type'])


def total_martyr_count():
    """Calculates the total count of martyrs."""
    if not _calc_df.empty and 'Martyr Count' in _calc_df.columns:
        return _calc_df['Martyr Count'].sum()
    return 0


def total_injured_count():
    """Calculates the total count of injured."""
    if not _calc_df.empty and 'Injured Count' in _calc_df.columns:
        return _calc_df['Injured Count'].sum()
    return 0


def total_martyr_injured_count():
    """Calculates the total count of martyrs and injured."""
    return total_martyr_count() + total_injured_count()


def most_damaged_region():
    """Finds the region with the most damaged homes."""
    if not _calc_df.empty and 'Region' in _calc_df.columns and 'Damaged Homes Count' in _calc_df.columns:
        region_damage = _calc_df.groupby("Region")["Damaged Homes Count"].sum()
        if not region_damage.empty:
            return region_damage.idxmax()
    return "N/A"


def least_damaged_region():
    """Finds the region with the least damaged homes."""
    if not _calc_df.empty and 'Region' in _calc_df.columns and 'Damaged Homes Count' in _calc_df.columns:
        region_damage = _calc_df.groupby("Region")["Damaged Homes Count"].sum()
        if not region_damage.empty:
            return region_damage.idxmin()
    return "N/A"


def highest_victims_date():
    """Finds the date with the highest total victims (martyrs + injured)."""
    if not _calc_df.empty and 'Date' in _calc_df.columns and 'Martyr Count' in _calc_df.columns and 'Injured Count' in _calc_df.columns:
        _calc_df['Total Victims'] = _calc_df['Martyr Count'] + _calc_df['Injured Count']
        if not _calc_df.empty:
            return _calc_df.loc[_calc_df['Total Victims'].idxmax()]['Date'].strftime('%Y-%m-%d')
    return "N/A"


def lowest_victims_date():
    """Finds the date with the lowest total victims (martyrs + injured)."""
    if not _calc_df.empty and 'Date' in _calc_df.columns and 'Martyr Count' in _calc_df.columns and 'Injured Count' in _calc_df.columns:
        _calc_df['Total Victims'] = _calc_df['Martyr Count'] + _calc_df['Injured Count']
        if not _calc_df.empty:
            return _calc_df.loc[_calc_df['Total Victims'].idxmin()]['Date'].strftime('%Y-%m-%d')
    return "N/A"


def attack_type_count():
    """Counts occurrences of each attack type."""
    if not _calc_df.empty and 'Attack Type' in _calc_df.columns:
        return _calc_df['Attack Type'].value_counts().to_dict()
    return {}


def martyr_percentage_by_region(region_name):
    """Calculates the percentage of martyrs for a specific region."""
    if not _calc_df.empty and 'Region' in _calc_df.columns and 'Martyr Count' in _calc_df.columns:
        region_martyrs = _calc_df[_calc_df['Region'] == region_name]['Martyr Count'].sum()
        total_martyrs = _calc_df['Martyr Count'].sum()
        if total_martyrs > 0:
            return (region_martyrs / total_martyrs) * 100
    return 0.0

