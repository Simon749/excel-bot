
*** Settings ***
Documentation    Automated Excel Online data entry test
Library          Browser
Library          Dialogs

*** Test Cases ***
Enter Product Table Into Excel
    New Persistent Context
    ...    ${CURDIR}${/}..${/}chrome-profile
    ...    browser=chromium
    ...    headless=False
    ...    channel=chrome
    ...    url=https://excel.cloud.microsoft/

    Sleep    10 seconds

    Log To Console    Excel Online opened successfully.

    Pause Execution    Open an EMPTY existing workbook, click cell A1, then press OK.

    # HEADER ROW - A1:D1
    Keyboard Input    insert_text    Product
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    Category
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    Quantity
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    Unit Price
    Keyboard Key      press           Enter

    Sleep    1 second

    # ROW 2 - LAPTOP
    Keyboard Input    insert_text    Laptop
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    Electronics
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    5
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    75000
    Keyboard Key      press           Enter

    Sleep    1 second

    # ROW 3 - KEYBOARD
    Keyboard Input    insert_text    Keyboard
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    Accessories
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    12
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    2500
    Keyboard Key      press           Enter

    Sleep    1 second

    # ROW 4 - MOUSE
    Keyboard Input    insert_text    Mouse
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    Accessories
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    20
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    1200
    Keyboard Key      press           Enter

    Sleep    1 second

    # ROW 5 - MONITOR
    Keyboard Input    insert_text    Monitor
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    Electronics
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    8
    Keyboard Key      press           Tab
    Keyboard Input    insert_text    18000

    # Allow Excel to finish processing and saving
    Sleep    8 seconds

    Take Screenshot

    Log To Console    Product table entry completed.

    Pause Execution    Inspect the completed table. Press OK when finished.
