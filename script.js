/* =========================================================
   AI DATA ANALYST
   DYNAMIC EXCEL / CSV ANALYTICS DASHBOARD
   ========================================================= */

let rawData = [];
let filteredData = [];
let charts = {};

let columns = {
    sales: null,
    cost: null,
    profit: null,
    quantity: null,
    order: null,
    city: null,
    product: null,
    category: null,
    region: null,
    date: null
};


/* =========================================================
   DOM
   ========================================================= */

const fileInput = document.getElementById("fileInput");
const fileName = document.getElementById("fileName");
const analyzeBtn = document.getElementById("analyzeBtn");
const statusBox = document.getElementById("status");
const filtersBox = document.getElementById("filters");
const resetFilters = document.getElementById("resetFilters");


/* =========================================================
   FILE SELECT
   ========================================================= */

fileInput.addEventListener("change", function () {

    const file = this.files[0];

    if (!file) {
        fileName.textContent = "No file selected";
        return;
    }

    fileName.textContent = "Selected: " + file.name;

    statusBox.textContent =
        "Dataset selected. Click Analyze Data.";

});


/* =========================================================
   ANALYZE DATASET
   ========================================================= */

analyzeBtn.addEventListener("click", function () {

    const file = fileInput.files[0];

    if (!file) {
        alert("Please choose an Excel or CSV file first.");
        return;
    }

    statusBox.textContent = "⏳ Reading dataset...";

    const reader = new FileReader();

    reader.onload = function (event) {

        try {

            const bytes =
                new Uint8Array(event.target.result);

            const workbook =
                XLSX.read(bytes, {
                    type: "array",
                    cellDates: true
                });

            if (!workbook.SheetNames.length) {
                throw new Error("No worksheet found.");
            }

            const sheet =
                workbook.Sheets[
                    workbook.SheetNames[0]
                ];

            rawData =
                XLSX.utils.sheet_to_json(
                    sheet,
                    {
                        defval: "",
                        raw: true
                    }
                );

            if (!rawData.length) {
                throw new Error("Dataset is empty.");
            }

            detectColumns();

            filteredData = [...rawData];

            createFilters();

            updateDashboard();

            renderTable();

            statusBox.textContent =
                `✓ ${rawData.length.toLocaleString()} rows loaded successfully`;

            console.log("Detected columns:", columns);

        }

        catch (error) {

            console.error(error);

            alert(
                "Error reading file.\n\n" +
                "Please check your Excel/CSV file and make sure " +
                "the first row contains column names."
            );

            statusBox.textContent =
                "❌ Error reading dataset.";

        }

    };


    reader.onerror = function () {

        alert("Could not read the selected file.");

    };


    reader.readAsArrayBuffer(file);

});


/* =========================================================
   COLUMN DETECTION
   ========================================================= */

function detectColumns() {

    const headers =
        Object.keys(rawData[0]);


    /* SALES */

    columns.sales =
        findColumn(headers, [

            "sales",
            "sale",
            "revenue",
            "amount",
            "total sales",
            "total amount",
            "sales amount",
            "selling price",
            "price"

        ]);


    /* COST */

    columns.cost =
        findColumn(headers, [

            "cost",
            "total cost",
            "cost amount",
            "cost price",
            "purchase cost"

        ]);


    /* PROFIT */

    columns.profit =
        findColumn(headers, [

            "profit",
            "net profit",
            "profit amount",
            "profit_amount",
            "gross profit"

        ]);


    /* QUANTITY */

    columns.quantity =
        findColumn(headers, [

            "quantity",
            "qty",
            "units",
            "units sold",
            "unit sold",
            "boxes",
            "box"

        ]);


    /* ORDER */

    columns.order =
        findColumn(headers, [

            "order id",
            "order_id",
            "orderid",
            "order number",
            "invoice",
            "invoice id",
            "transaction id",
            "transaction_id",
            "show id"

        ]);


    /* CITY / GEOGRAPHY */

    columns.city =
        findColumn(headers, [

            "city",
            "geography",
            "location",
            "town"

        ]);


    /* PRODUCT */

    columns.product =
        findColumn(headers, [

            "product",
            "product name",
            "product_name",
            "item",
            "item name",
            "title"

        ]);


    /* CATEGORY */

    columns.category =
        findColumn(headers, [

            "category",
            "product category",
            "product_category",
            "type",
            "segment",
            "genre"

        ]);


    /* REGION */

    columns.region =
        findColumn(headers, [

            "region",
            "area",
            "zone",
            "territory",
            "state",
            "country"

        ]);


    /* DATE */

    columns.date =
        findColumn(headers, [

            "date",
            "order date",
            "order_date",
            "sales date",
            "sale date",
            "transaction date",
            "purchase date",
            "created date",
            "release date"

        ]);

}


/* =========================================================
   FIND COLUMN
   ========================================================= */

function findColumn(headers, possibleNames) {

    function normalize(value) {

        return String(value)
            .toLowerCase()
            .trim()
            .replace(/[_\-]/g, " ")
            .replace(/\s+/g, " ");

    }

    const normalizedHeaders =
        headers.map(normalize);


    /* Exact match */

    for (const name of possibleNames) {

        const target =
            normalize(name);

        const index =
            normalizedHeaders.indexOf(target);

        if (index !== -1) {
            return headers[index];
        }

    }


    /* Partial match */

    for (let i = 0; i < normalizedHeaders.length; i++) {

        for (const name of possibleNames) {

            const target =
                normalize(name);

            if (
                normalizedHeaders[i].includes(target) ||
                target.includes(normalizedHeaders[i])
            ) {

                return headers[i];

            }

        }

    }


    return null;

}


/* =========================================================
   NUMBER
   ========================================================= */

function numberValue(value) {

    if (
        value === null ||
        value === undefined ||
        value === ""
    ) {
        return 0;
    }


    if (typeof value === "number") {
        return value;
    }


    const cleaned =
        String(value)
            .replace(/₹/g, "")
            .replace(/\$/g, "")
            .replace(/€/g, "")
            .replace(/£/g, "")
            .replace(/,/g, "")
            .replace(/%/g, "")
            .trim();


    const number =
        parseFloat(cleaned);


    return isNaN(number)
        ? 0
        : number;

}


/* =========================================================
   PROFIT
   ========================================================= */

function getProfit(row) {

    /* Existing Profit column */

    if (columns.profit) {

        return numberValue(
            row[columns.profit]
        );

    }


    /* Amount - Cost */

    if (
        columns.sales &&
        columns.cost
    ) {

        return (
            numberValue(
                row[columns.sales]
            )
            -
            numberValue(
                row[columns.cost]
            )
        );

    }


    return 0;

}


/* =========================================================
   DATE
   ========================================================= */

function getDate(value) {

    if (!value) {
        return null;
    }


    if (
        value instanceof Date &&
        !isNaN(value)
    ) {

        return value;

    }


    /* Excel serial date */

    if (typeof value === "number") {

        try {

            const parsed =
                XLSX.SSF.parse_date_code(value);

            if (parsed) {

                return new Date(
                    parsed.y,
                    parsed.m - 1,
                    parsed.d
                );

            }

        }

        catch (error) {}

    }


    const date =
        new Date(value);


    if (!isNaN(date)) {
        return date;
    }


    /* DD/MM/YYYY or DD-MM-YYYY */

    const match =
        String(value).match(
            /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/
        );


    if (match) {

        return new Date(
            Number(match[3]),
            Number(match[2]) - 1,
            Number(match[1])
        );

    }


    return null;

}


/* =========================================================
   CURRENCY
   ========================================================= */

function formatCurrency(value) {

    return new Intl.NumberFormat(
        "en-IN",
        {
            style: "currency",
            currency: "INR",
            maximumFractionDigits: 2
        }
    ).format(value || 0);

}


/* =========================================================
   SHORT CURRENCY
   ========================================================= */

function shortCurrency(value) {

    value = Number(value) || 0;


    if (Math.abs(value) >= 10000000) {

        return "₹" +
            (value / 10000000).toFixed(1) +
            "Cr";

    }


    if (Math.abs(value) >= 100000) {

        return "₹" +
            (value / 100000).toFixed(1) +
            "L";

    }


    if (Math.abs(value) >= 1000) {

        return "₹" +
            (value / 1000).toFixed(1) +
            "K";

    }


    return "₹" +
        value.toFixed(0);

}


/* =========================================================
   PRETTY NAME
   ========================================================= */

function prettyName(value) {

    return String(value)
        .replace(/[_\-]/g, " ")
        .replace(/\b\w/g, letter =>
            letter.toUpperCase()
        );

}


/* =========================================================
   ESCAPE HTML
   ========================================================= */

function escapeHTML(value) {

    return String(value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#039;");

}


/* =========================================================
   KPI
   ========================================================= */

function updateKPIs() {

    let totalSales = 0;

    let totalProfit = 0;


    filteredData.forEach(row => {

        if (columns.sales) {

            totalSales +=
                numberValue(
                    row[columns.sales]
                );

        }


        totalProfit +=
            getProfit(row);

    });


    let totalOrders = 0;


    if (columns.order) {

        const orderSet =
            new Set();


        filteredData.forEach(row => {

            const id =
                String(
                    row[columns.order] ?? ""
                ).trim();


            if (id) {

                orderSet.add(id);

            }

        });


        totalOrders =
            orderSet.size;

    }

    else {

        totalOrders =
            filteredData.length;

    }


    const averageOrder =
        totalOrders > 0
            ? totalSales / totalOrders
            : 0;


    document.getElementById(
        "totalSales"
    ).textContent =
        columns.sales
            ? formatCurrency(totalSales)
            : "N/A";


    document.getElementById(
        "totalOrders"
    ).textContent =
        totalOrders.toLocaleString();


    document.getElementById(
        "totalProfit"
    ).textContent =
        (
            columns.profit ||
            (
                columns.sales &&
                columns.cost
            )
        )
            ? formatCurrency(totalProfit)
            : "N/A";


    document.getElementById(
        "averageOrder"
    ).textContent =
        columns.sales
            ? formatCurrency(averageOrder)
            : "N/A";

}


/* =========================================================
   5 SLICERS
   ========================================================= */

function createFilters() {

    filtersBox.innerHTML = "";


    const headers =
        Object.keys(rawData[0]);


    let slicerColumns = [];


    /*
       1. CITY
    */

    if (columns.city) {

        slicerColumns.push(
            columns.city
        );

    }


    /*
       2. PRODUCT
    */

    if (columns.product) {

        slicerColumns.push(
            columns.product
        );

    }


    /*
       3. CATEGORY
    */

    if (columns.category) {

        slicerColumns.push(
            columns.category
        );

    }


    /*
       4. REGION
    */

    if (
        columns.region &&
        !slicerColumns.includes(
            columns.region
        )
    ) {

        slicerColumns.push(
            columns.region
        );

    }


    /*
       5. DATE
    */

    if (
        columns.date &&
        !slicerColumns.includes(
            columns.date
        )
    ) {

        slicerColumns.push(
            columns.date
        );

    }


    /*
       Fill missing slicers automatically
    */

    headers.forEach(column => {

        if (slicerColumns.length >= 5) {
            return;
        }


        if (
            slicerColumns.includes(
                column
            )
        ) {
            return;
        }


        const values =
            [
                ...new Set(
                    rawData.map(row =>
                        String(
                            row[column] ?? ""
                        ).trim()
                    )
                )
            ]
            .filter(Boolean);


        if (
            values.length > 1 &&
            values.length <= 50
        ) {

            slicerColumns.push(
                column
            );

        }

    });


    /*
       Create exactly up to 5 slicers
    */

    slicerColumns
        .slice(0, 5)
        .forEach(column => {

            const wrapper =
                document.createElement(
                    "div"
                );

            wrapper.className =
                "filter-item";


            const label =
                document.createElement(
                    "label"
                );

            label.textContent =
                prettyName(column);


            const select =
                document.createElement(
                    "select"
                );

            select.dataset.column =
                column;


            const allOption =
                document.createElement(
                    "option"
                );

            allOption.value =
                "__ALL__";

            allOption.textContent =
                "All " +
                prettyName(column);


            select.appendChild(
                allOption
            );


            let values =
                [
                    ...new Set(
                        rawData.map(row =>
                            String(
                                row[column] ?? ""
                            ).trim()
                        )
                    )
                ]
                .filter(Boolean);


            /*
               For Date column,
               show Year instead of hundreds
               of individual dates.
            */

            if (column === columns.date) {

                values =
                    [
                        ...new Set(
                            rawData.map(row => {

                                const date =
                                    getDate(
                                        row[column]
                                    );

                                return date
                                    ? String(
                                        date.getFullYear()
                                    )
                                    : "";

                            })
                        )
                    ]
                    .filter(Boolean)
                    .sort();

                values.forEach(year => {

                    const option =
                        document.createElement(
                            "option"
                        );

                    option.value =
                        year;

                    option.textContent =
                        year;

                    select.appendChild(
                        option
                    );

                });

            }

            else {

                values
                    .sort(
                        (a, b) =>
                            a.localeCompare(
                                b,
                                undefined,
                                {
                                    numeric: true
                                }
                            )
                    )
                    .forEach(value => {

                        const option =
                            document.createElement(
                                "option"
                            );

                        option.value =
                            value;

                        option.textContent =
                            value;

                        select.appendChild(
                            option
                        );

                    });

            }


            select.addEventListener(
                "change",
                applyFilters
            );


            wrapper.appendChild(
                label
            );

            wrapper.appendChild(
                select
            );


            filtersBox.appendChild(
                wrapper
            );

        });


    console.log(
        "Slicers:",
        slicerColumns
    );

}


/* =========================================================
   APPLY FILTERS
   ========================================================= */

function applyFilters() {

    const selects =
        filtersBox.querySelectorAll(
            "select"
        );


    filteredData =
        rawData.filter(row => {

            return [...selects].every(
                select => {

                    const selected =
                        select.value;

                    if (
                        selected ===
                        "__ALL__"
                    ) {

                        return true;

                    }


                    const column =
                        select.dataset.column;


                    /*
                       Date / Year filter
                    */

                    if (
                        column ===
                        columns.date
                    ) {

                        const date =
                            getDate(
                                row[column]
                            );


                        if (!date) {
                            return false;
                        }


                        return String(
                            date.getFullYear()
                        ) === selected;

                    }


                    return String(
                        row[column] ?? ""
                    ).trim()
                    ===
                    selected;

                }
            );

        });


    updateDashboard();

    renderTable();

}


/* =========================================================
   RESET FILTERS
   ========================================================= */

resetFilters.addEventListener(
    "click",
    function () {

        filtersBox
            .querySelectorAll(
                "select"
            )
            .forEach(
                select => {

                    select.value =
                        "__ALL__";

                }
            );


        filteredData =
            [...rawData];


        updateDashboard();

        renderTable();

    }
);


/* =========================================================
   GROUP SUM
   ========================================================= */

function groupSum(
    groupColumn,
    valueFunction
) {

    const result = {};


    if (!groupColumn) {
        return result;
    }


    filteredData.forEach(row => {

        let key =
            String(
                row[groupColumn] ?? ""
            ).trim();


        if (!key) {
            key = "Unknown";
        }


        const value =
            valueFunction(row);


        if (!result[key]) {
            result[key] = 0;
        }


        result[key] += value;

    });


    return result;

}


/* =========================================================
   SORT ENTRIES
   ========================================================= */

function sortedEntries(data) {

    return Object.entries(data)
        .sort(
            (a, b) =>
                b[1] - a[1]
        );

}


/* =========================================================
   COMMON OPTIONS
   ========================================================= */

function commonOptions() {

    return {

        responsive: true,

        maintainAspectRatio: false,

        animation: {
            duration: 700
        },

        plugins: {

            legend: {

                labels: {

                    color: "#CBD5E1",

                    padding: 12,

                    font: {
                        size: 11
                    }

                }

            },

            tooltip: {

                backgroundColor:
                    "#0F172A",

                titleColor:
                    "#FFFFFF",

                bodyColor:
                    "#CBD5E1",

                borderColor:
                    "#475569",

                borderWidth: 1,

                padding: 12

            }

        },

        scales: {

            x: {

                ticks: {

                    color:
                        "#CBD5E1",

                    maxRotation:
                        45,

                    minRotation:
                        0

                },

                grid: {

                    color:
                        "rgba(148,163,184,.10)"

                }

            },

            y: {

                beginAtZero:
                    true,

                ticks: {

                    color:
                        "#CBD5E1"

                },

                grid: {

                    color:
                        "rgba(148,163,184,.10)"

                }

            }

        }

    };

}


/* =========================================================
   1. SALES BY CITY
   ========================================================= */

function createCityChart() {

    if (
        !columns.city ||
        !columns.sales
    ) {
        return;
    }


    const data =
        groupSum(
            columns.city,
            row =>
                numberValue(
                    row[columns.sales]
                )
        );


    const sorted =
        sortedEntries(data)
            .slice(0, 10);


    charts.city =
        new Chart(
            document.getElementById(
                "cityChart"
            ),
            {

                type: "bar",

                data: {

                    labels:
                        sorted.map(
                            x => x[0]
                        ),

                    datasets: [{

                        label:
                            "Sales",

                        data:
                            sorted.map(
                                x => x[1]
                            ),

                        backgroundColor:
                            "#38BDF8",

                        borderRadius:
                            8,

                        borderSkipped:
                            false

                    }]

                },

                options:
                    commonOptions()

            }
        );

}


/* =========================================================
   2. SALES BY PRODUCT
   ========================================================= */

function createProductChart() {

    if (
        !columns.product ||
        !columns.sales
    ) {
        return;
    }


    const data =
        groupSum(
            columns.product,
            row =>
                numberValue(
                    row[columns.sales]
                )
        );


    const sorted =
        sortedEntries(data)
            .slice(0, 10);


    charts.product =
        new Chart(
            document.getElementById(
                "productChart"
            ),
            {

                type: "bar",

                data: {

                    labels:
                        sorted.map(
                            x => x[0]
                        ),

                    datasets: [{

                        label:
                            "Sales",

                        data:
                            sorted.map(
                                x => x[1]
                            ),

                        backgroundColor:
                            "#8B5CF6",

                        borderRadius:
                            8

                    }]

                },

                options: {

                    ...commonOptions(),

                    indexAxis:
                        "y"

                }

            }
        );

}


/* =========================================================
   3. TOP 5 PRODUCTS
   NORMAL PIE CHART
   ========================================================= */

function createTopProductChart() {

    if (
        !columns.product ||
        !columns.sales
    ) {
        return;
    }


    const data =
        groupSum(
            columns.product,
            row =>
                numberValue(
                    row[columns.sales]
                )
        );


    const top =
        sortedEntries(data)
            .slice(0, 5);


    charts.topProduct =
        new Chart(
            document.getElementById(
                "topProductChart"
            ),
            {

                type:
                    "pie",

                data: {

                    labels:
                        top.map(
                            x => x[0]
                        ),

                    datasets: [{

                        data:
                            top.map(
                                x => x[1]
                            ),

                        backgroundColor: [

                            "#38BDF8",
                            "#8B5CF6",
                            "#22C55E",
                            "#F59E0B",
                            "#EF4444"

                        ],

                        borderColor:
                            "#0F172A",

                        borderWidth:
                            3,

                        hoverOffset:
                            8

                    }]

                },

                options: {

                    responsive:
                        true,

                    maintainAspectRatio:
                        false,

                    plugins: {

                        legend: {

                            position:
                                "right",

                            labels: {

                                color:
                                    "#E2E8F0",

                                padding:
                                    12,

                                font: {

                                    size:
                                        11

                                }

                            }

                        },

                        tooltip: {

                            callbacks: {

                                label:
                                    function(context) {

                                        return (
                                            context.label +
                                            ": " +
                                            formatCurrency(
                                                context.raw
                                            )
                                        );

                                    }

                            }

                        }

                    }

                }

            }
        );

}


/* =========================================================
   4. MONTHLY SALES
   ========================================================= */

function createMonthlyChart() {

    if (
        !columns.date ||
        !columns.sales
    ) {
        return;
    }


    const monthly = {};


    filteredData.forEach(row => {

        const date =
            getDate(
                row[columns.date]
            );


        if (!date) {
            return;
        }


        const key =
            date.getFullYear() +
            "-" +
            String(
                date.getMonth() + 1
            ).padStart(2, "0");


        if (!monthly[key]) {
            monthly[key] = 0;
        }


        monthly[key] +=
            numberValue(
                row[columns.sales]
            );

    });


    const sorted =
        Object.entries(monthly)
            .sort(
                (a, b) =>
                    a[0].localeCompare(
                        b[0]
                    )
            );


    charts.monthly =
        new Chart(
            document.getElementById(
                "monthlyChart"
            ),
            {

                type:
                    "line",

                data: {

                    labels:
                        sorted.map(
                            x => x[0]
                        ),

                    datasets: [{

                        label:
                            "Monthly Sales",

                        data:
                            sorted.map(
                                x => x[1]
                            ),

                        borderColor:
                            "#34D399",

                        backgroundColor:
                            "rgba(52,211,153,.14)",

                        fill:
                            true,

                        tension:
                            .35,

                        pointRadius:
                            4,

                        pointHoverRadius:
                            7

                    }]

                },

                options:
                    commonOptions()

            }
        );

}


/* =========================================================
   5. QUANTITY BY CATEGORY
   NORMAL PIE CHART
   ========================================================= */

function createCategoryChart() {

    if (
        !columns.category ||
        !columns.quantity
    ) {
        return;
    }


    const data =
        groupSum(
            columns.category,
            row =>
                numberValue(
                    row[columns.quantity]
                )
        );


    const sorted =
        sortedEntries(data)
            .slice(0, 8);


    charts.category =
        new Chart(
            document.getElementById(
                "categoryChart"
            ),
            {

                type:
                    "pie",

                data: {

                    labels:
                        sorted.map(
                            x => x[0]
                        ),

                    datasets: [{

                        label:
                            "Quantity",

                        data:
                            sorted.map(
                                x => x[1]
                            ),

                        backgroundColor: [

                            "#06B6D4",
                            "#8B5CF6",
                            "#22C55E",
                            "#F59E0B",
                            "#EF4444",
                            "#EC4899",
                            "#14B8A6",
                            "#6366F1"

                        ],

                        borderColor:
                            "#0F172A",

                        borderWidth:
                            3,

                        hoverOffset:
                            8

                    }]

                },

                options: {

                    responsive:
                        true,

                    maintainAspectRatio:
                        false,

                    plugins: {

                        legend: {

                            position:
                                "right",

                            labels: {

                                color:
                                    "#E2E8F0",

                                padding:
                                    11,

                                font: {

                                    size:
                                        11

                                }

                            }

                        },

                        tooltip: {

                            callbacks: {

                                label:
                                    function(context) {

                                        return (
                                            context.label +
                                            ": " +
                                            Number(
                                                context.raw
                                            ).toLocaleString()
                                        );

                                    }

                            }

                        }

                    }

                }

            }
        );

}


/* =========================================================
   6. PROFIT ANALYSIS
   ========================================================= */

function createProfitChart() {

    const hasProfit =
        columns.profit ||
        (
            columns.sales &&
            columns.cost
        );


    if (!hasProfit) {
        return;
    }


    const groupColumn =
        columns.category ||
        columns.product ||
        columns.city;


    if (!groupColumn) {
        return;
    }


    const data =
        groupSum(
            groupColumn,
            row =>
                getProfit(row)
        );


    const sorted =
        sortedEntries(data)
            .slice(0, 10);


    charts.profit =
        new Chart(
            document.getElementById(
                "profitChart"
            ),
            {

                type:
                    "bar",

                data: {

                    labels:
                        sorted.map(
                            x => x[0]
                        ),

                    datasets: [{

                        label:
                            "Profit",

                        data:
                            sorted.map(
                                x => x[1]
                            ),

                        backgroundColor:
                            sorted.map(
                                x =>
                                    x[1] >= 0
                                        ? "#22C55E"
                                        : "#EF4444"
                            ),

                        borderRadius:
                            8,

                        borderSkipped:
                            false

                    }]

                },

                options:
                    commonOptions()

            }
        );

}


/* =========================================================
   CREATE ALL CHARTS
   ========================================================= */

function createCharts() {

    createCityChart();

    createProductChart();

    createTopProductChart();

    createMonthlyChart();

    createCategoryChart();

    createProfitChart();

}


/* =========================================================
   DESTROY CHARTS
   ========================================================= */

function destroyCharts() {

    Object.keys(charts)
        .forEach(key => {

            if (charts[key]) {

                charts[key].destroy();

            }

        });


    charts = {};

}


/* =========================================================
   UPDATE DASHBOARD
   ========================================================= */

function updateDashboard() {

    updateKPIs();

    destroyCharts();

    createCharts();

    generateInsights();

}


/* =========================================================
   AI INSIGHTS
   ========================================================= */

function generateInsights() {

    const box =
        document.getElementById(
            "aiInsights"
        );


    if (!filteredData.length) {

        box.innerHTML = `
            <div class="empty-state">
                <div>📊</div>
                <h3>No data found</h3>
                <p>
                    Try changing your filters.
                </p>
            </div>
        `;

        return;

    }


    let html = "";


    /* TOP CITY */

    if (
        columns.city &&
        columns.sales
    ) {

        const cityData =
            groupSum(
                columns.city,
                row =>
                    numberValue(
                        row[columns.sales]
                    )
            );


        const topCity =
            sortedEntries(cityData)[0];


        if (topCity) {

            html += `
                <div class="insight-item">
                    📍 <strong>Top City:</strong>
                    ${escapeHTML(topCity[0])}
                    generated
                    ${formatCurrency(topCity[1])}
                    in sales.
                </div>
            `;

        }

    }


    /* TOP PRODUCT */

    if (
        columns.product &&
        columns.sales
    ) {

        const productData =
            groupSum(
                columns.product,
                row =>
                    numberValue(
                        row[columns.sales]
                    )
            );


        const topProduct =
            sortedEntries(productData)[0];


        if (topProduct) {

            html += `
                <div class="insight-item">
                    🏆 <strong>Top Product:</strong>
                    ${escapeHTML(topProduct[0])}
                    with
                    ${formatCurrency(topProduct[1])}
                    sales.
                </div>
            `;

        }

    }


    /* PROFIT MARGIN */

    if (columns.sales) {

        const totalSales =
            filteredData.reduce(
                (sum, row) =>
                    sum +
                    numberValue(
                        row[columns.sales]
                    ),
                0
            );


        const totalProfit =
            filteredData.reduce(
                (sum, row) =>
                    sum +
                    getProfit(row),
                0
            );


        if (
            totalSales > 0 &&
            (
                columns.profit ||
                columns.cost
            )
        ) {

            const margin =
                (
                    totalProfit /
                    totalSales
                ) * 100;


            html += `
                <div class="insight-item">
                    📈 <strong>Profit Margin:</strong>
                    ${margin.toFixed(2)}%
                </div>
            `;

        }

    }


    /* FILTERED ROWS */

    html += `
        <div class="insight-item">
            📊 <strong>Records Analyzed:</strong>
            ${filteredData.length.toLocaleString()}
        </div>
    `;


    box.innerHTML =
        html;

}


/* =========================================================
   ASK AI
   ========================================================= */

document
    .getElementById("askBtn")
    .addEventListener(
        "click",
        answerQuestion
    );


document
    .getElementById("questionInput")
    .addEventListener(
        "keydown",
        function(event) {

            if (event.key === "Enter") {

                answerQuestion();

            }

        }
    );


function setQuestion(question) {

    document.getElementById(
        "questionInput"
    ).value =
        question;

}


/* =========================================================
   ANSWER AI QUESTION
   ========================================================= */

function answerQuestion() {

    const input =
        document.getElementById(
            "questionInput"
        );


    const answer =
        document.getElementById(
            "aiAnswer"
        );


    const question =
        input.value
            .toLowerCase()
            .trim();


    if (!question) {

        answer.textContent =
            "Please ask a question about your data.";

        return;

    }


    if (!filteredData.length) {

        answer.textContent =
            "Please upload and analyze a dataset first.";

        return;

    }


    /* TOTAL SALES */

    if (
        question.includes("total sales") ||
        question.includes("sales total") ||
        question.includes("revenue")
    ) {

        if (!columns.sales) {

            answer.textContent =
                "Sales / Amount column was not found.";

            return;

        }


        const total =
            filteredData.reduce(
                (sum, row) =>
                    sum +
                    numberValue(
                        row[columns.sales]
                    ),
                0
            );


        answer.textContent =
            `💰 Total Sales: ${formatCurrency(total)}`;

        return;

    }


    /* TOTAL PROFIT */

    if (
        question.includes("total profit") ||
        question.includes("profit total")
    ) {

        const hasProfit =
            columns.profit ||
            (
                columns.sales &&
                columns.cost
            );


        if (!hasProfit) {

            answer.textContent =
                "Profit data was not found.";

            return;

        }


        const total =
            filteredData.reduce(
                (sum, row) =>
                    sum +
                    getProfit(row),
                0
            );


        answer.textContent =
            `📈 Total Profit: ${formatCurrency(total)}`;

        return;

    }


    /* BEST CITY */

    if (
        question.includes("best city") ||
        question.includes("highest sales city") ||
        question.includes("top city") ||
        question.includes("which city")
    ) {

        if (
            !columns.city ||
            !columns.sales
        ) {

            answer.textContent =
                "City / Geography or Sales / Amount column was not found.";

            return;

        }


        const data =
            groupSum(
                columns.city,
                row =>
                    numberValue(
                        row[columns.sales]
                    )
            );


        const best =
            sortedEntries(data)[0];


        answer.textContent =
            `📍 Best City: ${best[0]} — ${formatCurrency(best[1])} sales`;

        return;

    }


    /* TOP 5 */

    if (
        question.includes("top 5") ||
        question.includes("top five") ||
        question.includes("best products")
    ) {

        if (
            !columns.product ||
            !columns.sales
        ) {

            answer.textContent =
                "Product or Sales column was not found.";

            return;

        }


        const data =
            groupSum(
                columns.product,
                row =>
                    numberValue(
                        row[columns.sales]
                    )
            );


        const top =
            sortedEntries(data)
                .slice(0, 5);


        answer.innerHTML =
            `
            <strong>🏆 Top 5 Products</strong>
            <br><br>
            ` +
            top
                .map(
                    (item, index) =>
                        `${index + 1}. ${escapeHTML(item[0])} — ${formatCurrency(item[1])}`
                )
                .join("<br>");

        return;

    }


    /* BEST MONTH */

    if (
        question.includes("best month") ||
        question.includes("highest month") ||
        question.includes("best month sales")
    ) {

        if (
            !columns.date ||
            !columns.sales
        ) {

            answer.textContent =
                "Date or Sales column was not found.";

            return;

        }


        const monthly = {};


        filteredData.forEach(row => {

            const date =
                getDate(
                    row[columns.date]
                );


            if (!date) return;


            const key =
                date.getFullYear() +
                "-" +
                String(
                    date.getMonth() + 1
                ).padStart(2, "0");


            monthly[key] =
                (
                    monthly[key] ||
                    0
                )
                +
                numberValue(
                    row[columns.sales]
                );

        });


        const best =
            sortedEntries(monthly)[0];


        if (best) {

            answer.textContent =
                `📅 Best Month: ${best[0]} — ${formatCurrency(best[1])} sales`;

        }

        return;

    }


    /* QUANTITY */

    if (
        question.includes("quantity") ||
        question.includes("how many")
    ) {

        if (!columns.quantity) {

            answer.textContent =
                "Quantity / Boxes column was not found.";

            return;

        }


        const total =
            filteredData.reduce(
                (sum, row) =>
                    sum +
                    numberValue(
                        row[columns.quantity]
                    ),
                0
            );


        answer.textContent =
            `📦 Total Quantity: ${total.toLocaleString()}`;

        return;

    }


    /* SUMMARY */

    if (
        question.includes("summary") ||
        question.includes("dataset summary") ||
        question.includes("about my data")
    ) {

        answer.innerHTML = `

            <strong>📊 Dataset Summary</strong>
            <br><br>

            Rows:
            ${filteredData.length.toLocaleString()}

            <br>

            Columns:
            ${Object.keys(rawData[0]).length}

            <br>

            ${columns.sales
                ? `Sales: ${prettyName(columns.sales)}<br>`
                : ""}

            ${columns.cost
                ? `Cost: ${prettyName(columns.cost)}<br>`
                : ""}

            ${columns.quantity
                ? `Quantity: ${prettyName(columns.quantity)}<br>`
                : ""}

            ${columns.city
                ? `City: ${prettyName(columns.city)}<br>`
                : ""}

            ${columns.product
                ? `Product: ${prettyName(columns.product)}<br>`
                : ""}

            ${columns.category
                ? `Category: ${prettyName(columns.category)}<br>`
                : ""}

            ${columns.date
                ? `Date: ${prettyName(columns.date)}`
                : ""}

        `;

        return;

    }


    /* UNKNOWN QUESTION */

    answer.textContent =
        "🤖 Try asking: Total Sales, Total Profit, Best City, Top 5 Products, Best Month, Total Quantity, or Dataset Summary.";

}


/* =========================================================
   DATA TABLE
   ========================================================= */

function renderTable() {

    const table =
        document.getElementById(
            "dataTable"
        );


    if (
        !table ||
        !rawData.length
    ) {
        return;
    }


    const thead =
        table.querySelector(
            "thead"
        );


    const tbody =
        table.querySelector(
            "tbody"
        );


    thead.innerHTML = "";

    tbody.innerHTML = "";


    const headers =
        Object.keys(
            rawData[0]
        );


    const headerRow =
        document.createElement(
            "tr"
        );


    headers.forEach(header => {

        const th =
            document.createElement(
                "th"
            );


        th.textContent =
            prettyName(header);


        headerRow.appendChild(
            th
        );

    });


    thead.appendChild(
        headerRow
    );


    filteredData
        .slice(0, 100)
        .forEach(row => {

            const tr =
                document.createElement(
                    "tr"
                );


            headers.forEach(header => {

                const td =
                    document.createElement(
                        "td"
                    );


                let value =
                    row[header];


                if (
                    value instanceof Date
                ) {

                    value =
                        value.toLocaleDateString();

                }


                td.textContent =
                    value ?? "";


                tr.appendChild(
                    td
                );

            });


            tbody.appendChild(
                tr
            );

        });

}


/* =========================================================
   INITIAL STATE
   ========================================================= */

statusBox.textContent =
    "Waiting for dataset...";