from pathlib import Path
from typing import Union, Optional, Dict, Mapping
from openpyxl import load_workbook
import datetime
import logging

class InsertValues:
    def __init__(self):
        """Initializer kung sakaling may future configs/settings."""
        pass

    # def __apply_values(self, sheet, val_dict: Dict[str, int]):
    #     """Private method: apply values sa sheet."""
    #     for cell, value in val_dict.items():
    #         sheet[cell] = value

    def __prepare_save_path(self, source_path: Path, dest_path: Optional[Union[str, Path]]):
        """Private method: gumawa ng tamang save path at filename."""
        # kung walang dest_path, default folder "updated values"
        if dest_path is None:
            dest_path = source_path.parent / "updated values"
        else:
            dest_path = Path(dest_path)

        dest_path.mkdir(parents=True, exist_ok=True)

        # rename file with today's date (MMDDYYYY)
        today_str = datetime.datetime.today().strftime("%m%d%Y")
        new_filename = f"{source_path.stem}_{today_str}{source_path.suffix}"
        return dest_path / new_filename






    def insert_values(
        self,
        source_path: Union[str, Path],
        tab_name: str,
        dest_path: Optional[Union[str, Path]] = None,
        *dicts: Mapping[str, int]
    ):
        """Public method para maglagay ng values sa Excel sheet."""
        source_path = Path(source_path)
        wb = load_workbook(source_path)
        sheet = wb[tab_name]

        # loop through all dicts if more than one
        for val_dict in dicts:
            # then llop lang ulet through each dict
            for cell, value in val_dict.items():
                sheet[cell] = value

        # handle destination path + filename
        save_path = self.__prepare_save_path(source_path, dest_path)
        wb.save(save_path)
        wb.close()