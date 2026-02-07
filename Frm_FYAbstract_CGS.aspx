<%@ Page Title="" Language="C#" MasterPageFile="~/GTDMaster.master" AutoEventWireup="true" CodeFile="Frm_FYAbstract_CGS.aspx.cs" Inherits="Frm_FYAbstract_CGS" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="Server">
    <script>
        $(document).ready(function () {
            populateFinancialYears();
            loadGenerationTypes();
            Get_Gen_Name();
            loadEscoms();

            $("#Excelbtn").on("click", function () {
                debugger;
                exportToExcel();
            });

            $("#ddl_ProjNm").on("change", function () {
                var ddlGenId = $("#ddl_ProjNm").val();
                if (ddlGenId) {
                    Get_Plant_Name(ddlGenId);
                } else {
                    $("#ddl_Units").html('<option value="">Select Plant</option>');
                }
                $("#dataTableContainer").hide();
            });

            $("#viewbtn").on("click", function () {
                BindData();
            });
        });


        function loadEscoms() {
            $.ajax({
                type: "POST",
                url: "Frm_FYAbstract_CGS.aspx/GetEscoms",
                contentType: "application/json; charset=utf-8",
                dataType: "json",
                success: function (response) {
                    var data = response.d;
                    var ddl = $("#ddlEscoms");
                    ddl.empty();
                    if (data.length > 1) {
                        ddl.append($('<option>', { value: 'ALL', text: '-- Select ESCOM --' }));
                    }


                    $.each(data, function (i, item) {
                        ddl.append($('<option>', { value: item.CMID, text: item.CMNAME }));
                    });
                },
                error: function (xhr, status, error) { console.error("Error loading ESCOMs:", error); }
            });
        }

        function loadGenerationTypes() {
            $.ajax({
                type: "POST",
                url: "Frm_FYAbstract_CGS.aspx/GetGenerationTypes",
                contentType: "application/json; charset=utf-8",
                dataType: "json",
                success: function (response) {
                    let viewDdl = $("#ddl_ViewGenType");
                    viewDdl.empty().append('<option value="0">Select Generation Type</option>');
                    $.each(response.d, function (i, item) {
                        viewDdl.append(`<option value="${item.GID}">${item.GNAME}</option>`);
                    });
                    if (viewDdl.hasClass("select2-hidden-accessible")) {
                        viewDdl.trigger('change.select2');
                    }
                    let addDdl = $("#ddl_AddGenType");
                    addDdl.empty().append('<option value="0">Select Generation Type</option>');
                    $.each(response.d, function (i, item) {
                        addDdl.append(`<option value="${item.GID}">${item.GNAME}</option>`);
                    });
                    if (addDdl.hasClass("select2-hidden-accessible")) {
                        addDdl.trigger('change.select2');
                    }
                },
                error: function (xhr) {
                    console.error("Error loading generation types:", xhr.responseText);
                }
            });
        }

        function populateFinancialYears() {
            const currentYear = new Date().getFullYear();
            const currentMonth = new Date().getMonth() + 1;
            let startYear;

            if (currentMonth >= 4) {
                startYear = currentYear;
            } else {
                startYear = currentYear - 1;
            }

            const yearSelect = $('#yearselection');
            yearSelect.empty();
            yearSelect.append('<option value="">Select Financial Year</option>');

            for (let i = -5; i <= 2; i++) {
                const fyStartYear = startYear + i;
                const fyEndYear = fyStartYear + 1;
                const fyValue = `${fyStartYear}-${fyEndYear}`;
                const fyText = `${fyStartYear}-${fyEndYear}`;
                const isSelected = i === 0 ? 'selected' : '';
                yearSelect.append(`<option value="${fyValue}" ${isSelected}>${fyText}</option>`);
            }
        }

        function Get_Gen_Name() {
            $.ajax({
                url: "Frm_FYAbstract_CGS.aspx/Get_GenName",
                type: "POST",
                contentType: "application/json; charset=utf-8",
                dataType: "json",
                data: JSON.stringify({}),
                success: function (res) {
                    var data = res.d;
                    var ddl = $("#ddl_ProjNm");
                    ddl.empty();
                    ddl.append('<option value="">Select Generator Name</option>');
                    if (data && data.length > 0) {
                        $.each(data, function (i, row) {
                            ddl.append('<option value="' + row.ID + '">' + row.Name + '</option>');
                        });
                    }
                },
                error: function (err) {
                    console.log("Error fetching generator names:", err);
                    alert("Error fetching Generator Names");
                }
            });
        }

        function Get_Plant_Name(ddlGenId) {
            $.ajax({
                url: "Frm_FYAbstract_CGS.aspx/get_PlantName",
                type: "POST",
                contentType: "application/json; charset=utf-8",
                dataType: "json",
                data: JSON.stringify({ ddlGenId: ddlGenId }),
                success: function (res) {
                    var data = res.d;
                    var ddl = $("#ddl_Units");
                    ddl.empty();
                    ddl.append('<option value="">Select Plant Name</option>');
                    if (data && data.length > 0) {
                        $.each(data, function (i, row) {
                            ddl.append(`<option value="${row.ID}">${row.Name}</option>`);
                        });
                    }
                },
                error: function (err) {
                    console.log("Error fetching plant names:", err);
                    alert("Error fetching Plant Names");
                }
            });
        }

        function BindData() {
            debugger;
            var fy = $('#yearselection').val();
            var genId = $('#ddl_ProjNm').val();
            var schId = $('#ddl_Units').val();
            var Status = $("#ddl_AddStatus").val();
            var GenType = $("#ddl_ViewGenType").val();

            var GenName = $("#ddl_ProjNm option:selected").text();
            var Escoms = $("#ddlEscoms option:selected").text();
            var Escom_Id = $("#ddlEscoms").val();


            if (!fy) {
                alert("Please select Financial Year");
                return;
            }
            if (!genId) {
                alert("Please select Generator Name");
                return;
            }
            if (!schId) {
                alert("Please select Plant Name");
                return;
            }

            $('.custom-loader').removeClass('d-none');
            $('#dataTableContainer').hide();

            $.ajax({
                type: "POST",
                url: "Frm_FYAbstract_CGS.aspx/GetMescomBill",
                data: JSON.stringify({
                    FinancialYear: fy,
                    SCH_ID: schId,
                    GenId: genId,
                    GenType: GenType,
                    Status: Status,
                    GenName: GenName,
                    Escoms: Escoms,
                    Escom_Id: Escom_Id

                }),
                contentType: "application/json; charset=utf-8",
                dataType: "json",
                success: function (response) {
                    $('.custom-loader').addClass('d-none');

                    if (!response.d) {
                        alert("No response from server");
                        return;
                    }
                    else if (response.d == "login") {
                        window.location.href = "login.aspx";
                    }
                    var result = JSON.parse(response.d);

                    if (result.status === 'NO_DATA') {
                        alert("No data available for the selected criteria");
                        $('#dataTableContainer').hide();
                        return;
                    }

                    if (result.status === 'ERROR') {
                        alert("Error: " + result.message);
                        $('#dataTableContainer').hide();
                        return;
                    }

                    displayReport(result);
                },
                error: function (xhr, status, error) {
                    $('.custom-loader').addClass('d-none');
                    console.log("Error:", xhr.responseText);
                    alert("Error while loading data: " + error);
                }
            });
        }


        let hotReport = null;

        function displayReport(data) {

            const container = document.getElementById('dataTableContainer');
            container.innerHTML = '';

            if (hotReport) {
                hotReport.destroy();
            }


            let columns = [
                { data: 'SlNo', readOnly: true },
                { data: 'Description', readOnly: true }
            ];

            let colHeaders = ['Sl No', 'Description'];

            data.Months.forEach(m => {
                columns.push({
                    data: m,
                    readOnly: true,
                    type: 'numeric',
                    numericFormat: { pattern: '0,0.00' }
                });
                colHeaders.push(m);
            });


            let tableData = [];

            data.TableData.forEach(row => {

                if (row.Description === "Formula") {
                    tableData.push({
                        SlNo: row.SlNo,
                        Description: row.FY_Total,
                        __formulaRow: true
                    });
                } else {
                    tableData.push(row);
                }
            });


            hotReport = new Handsontable(container, {
                data: tableData,
                columns: columns,
                colHeaders: colHeaders,
                stretchH: 'all',
                height: 500,
                rowHeaders: false,
                manualColumnResize: true,
                licenseKey: 'non-commercial-and-evaluation',

                filters: true,
                dropdownMenu: [
                    'filter_by_condition',
                    'filter_by_value',
                    'filter_action_bar'
                ],

                search: {
                    queryMethod: function (query, value) {
                        if (value == null) return false;
                        return value.toString().toLowerCase().includes(query);
                    }
                },

                cells: function (row, col) {
                    const cellProperties = {};
                    const rowData = this.instance.getSourceDataAtRow(row);

                    if (col === 0) {
                        cellProperties.className = 'htCenter htMiddle';
                    }

                    if (col === 1) {
                        cellProperties.className = 'htLeft htMiddle';
                    }

                    if (col >= 2) {
                        cellProperties.className = 'htRight htMiddle';
                    }

                    if (rowData && rowData.__formulaRow) {
                        if (col === 0) {
                            cellProperties.readOnly = true;
                            cellProperties.renderer = function (instance, td, r, c, prop, value) {
                                Handsontable.renderers.TextRenderer.apply(this, arguments);
                                td.style.fontWeight = 'bold';
                                td.style.textAlign = 'center';
                            };
                        }


                        if (col === 1) {
                            cellProperties.readOnly = true;
                            cellProperties.renderer = function (instance, td, r, c, prop, value) {
                                Handsontable.renderers.TextRenderer.apply(this, arguments);
                                td.style.fontWeight = 'bold';
                                td.style.textAlign = 'left';
                            };
                            cellProperties.colSpan = data.Months.length + 1;
                        }
                    }

                    return cellProperties;
                },

                mergeCells: tableData
                    .map((r, idx) => r.__formulaRow
                        ? { row: idx, col: 1, rowspan: 1, colspan: data.Months.length + 1 }
                        : null
                    )
                    .filter(Boolean)
            });

            $('#dataTableContainer').show();
        }


        function exportToExcel() {

            $.ajax({
                type: "POST",
                url: "Frm_FYAbstract_CGS.aspx/ExportMescomBillToExcel",
                data: JSON.stringify({
                    FinancialYear: $('#yearselection').val(),
                    SCH_ID: $('#ddl_Units').val(),
                    GenId: $('#ddl_ProjNm').val(),
                    GenType: $("#ddl_ViewGenType").val(),
                    Status: $("#ddl_AddStatus").val(),
                    GenName: $("#ddl_ProjNm option:selected").text(),
                    Escoms: $("#ddlEscoms option:selected").text(),
                    Escom_Id: $("#ddlEscoms").val()
                }),
                contentType: "application/json; charset=utf-8",
                dataType: "json",

                success: function (response) {

                    if (!response || !response.d) {
                        alert("No data returned");
                        return;
                    }

                    var base64 = response.d;

                    // Convert Base64 → Blob
                    var binary = atob(base64);
                    var len = binary.length;
                    var bytes = new Uint8Array(len);

                    for (var i = 0; i < len; i++) {
                        bytes[i] = binary.charCodeAt(i);
                    }

                    var blob = new Blob(
                        [bytes],
                        { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }
                    );

                    var link = document.createElement("a");
                    link.href = URL.createObjectURL(blob);
                    link.download = "MESCOM_Bill.xlsx";

                    document.body.appendChild(link);
                    link.click();
                    document.body.removeChild(link);

                    URL.revokeObjectURL(link.href);
                },

                error: function () {
                    alert("Excel export failed");
                }
            });
        }



        /*function displayReport(data) {
            var theadHtml = "<tr>";
            theadHtml += "<th class='border border-dark text-center'>Sl No</th>";
            theadHtml += "<th class='border border-dark'>1000  MW (COD-16-09-2011)</th>";
            data.Months.forEach(function (month) {
                theadHtml += "<th class='border border-dark text-center'>" + month + "</th>";
            });
            // theadHtml += "<th class='border border-dark text-center'>FY Total</th>";
            theadHtml += "</tr>";
            $('#dataTableHeader').html(theadHtml);

            var tbodyHtml = "";
            if (data.TableData && data.TableData.length > 0) {
                data.TableData.forEach(function (row) {
                    var isFormulaRow = row.Description === "Formula";

                    if (isFormulaRow) {
                        tbodyHtml += "<tr>";
                        tbodyHtml += "<td class='border border-dark text-center'>" + row.SlNo + "</td>";

                        var colspan = data.Months.length + 2;
                        var formulaText = row.FY_Total || "";
                        tbodyHtml += "<td class='border border-dark text-start fw-bold' colspan='" + colspan + "'>" + formulaText + "</td>";
                        tbodyHtml += "</tr>";
                    } else {
                        tbodyHtml += "<tr>";
                        tbodyHtml += "<td class='border border-dark text-center'>" + row.SlNo + "</td>";
                        tbodyHtml += "<td class='border border-dark'>" + row.Description + "</td>";

                        data.Months.forEach(function (month) {
                            var value = row[month] || 0;
                            tbodyHtml += "<td class='border border-dark text-end'>" + formatNumber(value) + "</td>";
                        });

                        //  tbodyHtml += "<td class='border border-dark text-end fw-bold'>" + formatNumber(row.FY_Total) + "</td>";
                        tbodyHtml += "</tr>";
                    }
                });
            }
            else {
                var colspan = data.Months.length + 3;
                tbodyHtml = "<tr><td colspan='" + colspan + "' class='border border-dark text-center'>No data available</td></tr>";
            }

            $('#tableBody').html(tbodyHtml);
            $('#dataTableContainer').show();
            initializeTableFilter();
        }*/


        function formatNumber(num) {
            if (num == null || num == undefined || num === '') return '0.00';
            return parseFloat(num).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ",");
        }

        function initializeTableFilter() {
            $('#searchInput').off('keyup input').on('keyup input', function () {
                var value = $(this).val().toLowerCase();
                $("#mescomTable tbody tr").filter(function () {
                    $(this).toggle($(this).text().toLowerCase().indexOf(value) > -1);
                });
            });
        }
    </script>
</asp:Content>

<asp:Content ID="Content2" ContentPlaceHolderID="ContentPlaceHolder1" runat="Server">
    <div class="container-fluid">
        <div class="card-overlay custom-loader d-none"><span class="spinner-border spinner"></span></div>
        <div class="card mt-2">
            <div class="card-header">
                <h6 class="mb-0">Financial Year-Wise CGS Abstract Report</h6>
            </div>

            <div class="card-body">
                <div class="row">
                    <div class="col-md-3 mb-3">
                        <label class="form-label">Financial Year<span class="text-danger">*</span> : </label>
                        <div class="input-group">
                            <select class="form-control" id="yearselection">
                                <option value="">Select Financial Year</option>
                            </select>
                        </div>
                    </div>

                    <div class="col-md-3 mb-3">
                        <label class="form-label">Escoms : </label>
                        <span class="text-danger">*</span>
                        <select id="ddlEscoms" class="form-select" style="height: 40px;">
                            <option value="ALL">-- Select Escom --</option>
                        </select>
                    </div>

                    <div class="col-md-3 mb-3">
                        <label class="form-label">Generation Type<span class="text-danger">*</span> :</label>
                        <select id="ddl_ViewGenType" class="form-select select">
                            <option value="0">Select Generation Type</option>
                        </select>
                    </div>

                    <div class="col-md-3 mb-3">
                        <label class="form-label">Generation Name<span class="text-danger">*</span> : </label>
                        <select id="ddl_ProjNm" class="form-select">
                            <option value="">Select Generator</option>
                        </select>
                    </div>

                    <div class="col-md-3 mb-3">
                        <label class="form-label">Plant Name<span class="text-danger">*</span> : </label>
                        <select id="ddl_Units" class="form-select">
                            <option value="">Select Plant</option>
                        </select>
                    </div>

                    <div class="col-md-3 mb-3">
                        <label class="form-label">Status<span class="text-danger">*</span> :</label>
                        <select id="ddl_AddStatus" class="form-select select">
                            <option value="">Select Status</option>
                            <option value="Provisional">Provisional</option>
                            <option value="Final">Final</option>
                        </select>
                    </div>
                </div>

                <div class="row ms-auto mb-3">
                    <div class="col-md-12 text-end d-flex justify-content-end gap-2">
                        <button type="button" class="btn btn-primary" id="viewbtn">View</button>

                        <div class="btn-group">
                            <button class="btn btn-secondary dropdown-toggle" type="button"
                                id="ddlDownload" data-bs-toggle="dropdown" aria-expanded="false">
                                Download Report
                            </button>

                            <ul class="dropdown-menu dropdown-menu-end" aria-labelledby="ddlDownload">

                                <li>
                                    <a class="dropdown-item text-danger" href="#" id="pdfbtn">
                                        <i class="ph ph-file-pdf me-1 fs-lg"></i>PDF
                                    </a>
                                </li>

                                <li>
                                    <a class="dropdown-item text-secondary" href="#" id="Excelbtn">
                                        <i class="ph ph-file-xls me-1 fs-lg"></i>EXCEL
                                    </a>
                                </li>

                            </ul>
                        </div>
                    </div>


                </div>

                <div id="dataTableContainer" style="display: none;">
                    <div class="dataTables_wrapper dt-bootstrap5 no-footer mt-3">
                        <div class="d-flex mb-3">
                            <div id="energyTable_filter" class="dataTables_filter TableClassFilter">
                                <label>
                                    <span class="flex-shrink-0">Filter:</span>
                                    <div class="form-control-feedback form-control-feedback-end flex-fill">
                                        <input type="search" id="searchInput" class="form-control" placeholder="Type to filter..." aria-controls="mescomTable">
                                        <div class="form-control-feedback-icon">
                                            <i class="ph-magnifying-glass opacity-50"></i>
                                        </div>
                                    </div>
                                </label>
                            </div>
                        </div>

                        <%--<div class="table-responsive">
                            <table id="mescomTable" class="table table-bordered table-striped" style="width: 100%">
                                <thead id="dataTableHeader" class="card-header"></thead>
                                <tbody id="tableBody"></tbody>
                            </table>
                        </div>--%>

                        <div class="mb-3" id="txt_Handson_Table">
                            <div id="ecrTableContainer"></div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </div>
</asp:Content>
