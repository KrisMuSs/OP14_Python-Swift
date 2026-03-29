import SwiftUI
import AppKit
import Foundation

struct ContentView: View {
    var body: some View {
        OP14FormView()
    }
}

struct OP14PythonRow: Codable {
    var operation: String
    var saleAmount: String
    var docDate: String
    var docNumber: String
    var accountingCost: String
    var productsCost: String
    var spicesCost: String
    var tareCost: String
    var glassTareCost: String
    var accountingNote: String
}

struct OP14PythonPayload: Codable {
    var organization: String
    var department: String
    var activityCode: String
    var operationType: String

    var okudCode: String
    var okpoCode: String

    var documentNumber: String
    var documentDate: String

    var responsiblePosition: String
    var responsibleName: String
    var personnelNumber: String

    var openingBalance: OP14PythonRow
    var incomingRows: [OP14PythonRow]
    var expenseRows: [OP14PythonRow]

    var incomingTotal: OP14PythonRow
    var balanceAfterIncoming: OP14PythonRow
    var carriedForward: OP14PythonRow
    var expenseTotal: OP14PythonRow
    var closingBalance: OP14PythonRow

    var actualBalance: OP14PythonRow
    var surplus: OP14PythonRow
    var shortage: OP14PythonRow

    var attachmentsCountText: String
    var materiallyResponsibleSignatureName: String

    var worker1Name: String
    var worker2Name: String
    var worker3Name: String

    var checkedByPosition: String
    var checkedByName: String

    var managerDecision: String
    var managerPosition: String
    var managerName: String
}

enum OP14ExportError: LocalizedError {
    case templateMustBeXLSX
    case scriptNotFound
    case pythonNotFound
    case pythonFailed(String)

    var errorDescription: String? {
        switch self {
        case .templateMustBeXLSX:
            return "Нужен шаблон в формате .xlsx"
        case .scriptNotFound:
            return "Файл fill_op14.py не найден в bundle"
        case .pythonNotFound:
            return "python3 не найден"
        case .pythonFailed(let message):
            return "Ошибка Python:\n\(message)"
        }
    }
}

enum OP14PythonExporter {
    static func selectTemplateFile() -> URL? {
        let panel = NSOpenPanel()
        panel.title = "Выберите шаблон ОП-14"
        panel.message = "Выберите Excel-шаблон в формате .xlsx"
        panel.canChooseFiles = true
        panel.canChooseDirectories = false
        panel.allowsMultipleSelection = false
        panel.allowedFileTypes = ["xlsx"]
        return panel.runModal() == .OK ? panel.url : nil
    }

    static func export(payload: OP14PythonPayload, templateURL: URL) throws {
        guard templateURL.pathExtension.lowercased() == "xlsx" else {
            throw OP14ExportError.templateMustBeXLSX
        }

        guard let scriptURL = Bundle.main.url(forResource: "fill_op14", withExtension: "py") else {
            throw OP14ExportError.scriptNotFound
        }

        let pythonCandidates = [
            "/opt/homebrew/bin/python3",
            "/usr/local/bin/python3",
            "/usr/bin/python3"
        ]

        guard let pythonPath = pythonCandidates.first(where: { FileManager.default.fileExists(atPath: $0) }) else {
            throw OP14ExportError.pythonNotFound
        }

        let fm = FileManager.default
        let tempDir = fm.temporaryDirectory.appendingPathComponent(UUID().uuidString, isDirectory: true)
        try fm.createDirectory(at: tempDir, withIntermediateDirectories: true)

        let jsonURL = tempDir.appendingPathComponent("op14_data.json")
        let outputURL = tempDir.appendingPathComponent("filled_template.xlsx")

        let encoder = JSONEncoder()
        encoder.outputFormatting = [.prettyPrinted, .sortedKeys]
        let data = try encoder.encode(payload)
        try data.write(to: jsonURL)

        let process = Process()
        process.executableURL = URL(fileURLWithPath: pythonPath)
        process.arguments = [
            scriptURL.path,
            templateURL.path,
            jsonURL.path,
            outputURL.path
        ]

        let stdoutPipe = Pipe()
        let stderrPipe = Pipe()
        process.standardOutput = stdoutPipe
        process.standardError = stderrPipe

        try process.run()
        process.waitUntilExit()

        let stdout = String(data: stdoutPipe.fileHandleForReading.readDataToEndOfFile(), encoding: .utf8) ?? ""
        let stderr = String(data: stderrPipe.fileHandleForReading.readDataToEndOfFile(), encoding: .utf8) ?? ""

        guard process.terminationStatus == 0 else {
            throw OP14ExportError.pythonFailed("""
stdout:
\(stdout)

stderr:
\(stderr)
""")
        }

        if fm.fileExists(atPath: templateURL.path) {
            try fm.removeItem(at: templateURL)
        }

        try fm.copyItem(at: outputURL, to: templateURL)
        NSWorkspace.shared.activateFileViewerSelecting([templateURL])
    }
}


struct OP14FormView: View {
    @Environment(\.dismiss) private var dismiss

    private let pageBackground = Color(red: 0.99, green: 0.97, blue: 0.88)
    private let sectionBackground = Color.white
    private let chromeBackground = Color(red: 0.96, green: 0.87, blue: 0.55)
    private let headerBackground = Color(red: 0.98, green: 0.93, blue: 0.72)
    private let gridLine = Color(red: 0.74, green: 0.66, blue: 0.42)
    private let accentBorder = Color(red: 0.71, green: 0.57, blue: 0.16)
    private let fieldBackground = Color.white
    private let accentGreen = Color(red: 0.15, green: 0.64, blue: 0.35)
    private let accentRed = Color(red: 0.82, green: 0.28, blue: 0.24)

    private let organizations: [Organization] = SampleData.organizations
    private let activityTypes: [ActivityType] = SampleData.activityTypes

    @State private var selectedOrganizationID: UUID
    @State private var selectedDepartmentID: UUID
    @State private var selectedPersonID: UUID
    @State private var selectedActivityTypeID: UUID
    @State private var selectedOperationID: UUID

    @State private var documentNumber = "1337"
    @State private var reportDate = Date()

    @State private var openingAccountingPrice = "22500,00"
    @State private var openingProducts = "22500,00"
    @State private var openingSpices = "530,00"
    @State private var openingContainers = "3100,00"
    @State private var openingGlass = "780,00"

    @State private var items: [MovementRow] = [
        .init(
            section: .incoming,
            docDate: Date(),
            docNumber: "ДОК-1",
            saleAmount: "0,00",
            accountingPrice: "3320,00",
            products: "3200,00",
            spices: "120,00",
            containers: "0,00",
            glass: "0,00",
            accountingMark: "Приход"
        ),
        .init(
            section: .outgoing,
            docDate: Date(),
            docNumber: "ДОК-2",
            saleAmount: "5400,00",
            accountingPrice: "4180,00",
            products: "4100,00",
            spices: "80,00",
            containers: "0,00",
            glass: "0,00",
            accountingMark: "Проверено"
        )
    ]

    @State private var rowSearchText = ""

    @State private var incomingTotalAccountingPrice = "3320,00"
    @State private var incomingTotalProducts = "3200,00"
    @State private var incomingTotalSpices = "120,00"
    @State private var incomingTotalContainers = "0,00"
    @State private var incomingTotalGlass = "0,00"

    @State private var balanceAfterIncomingAccountingPrice = "25820,00"
    @State private var balanceAfterIncomingProducts = "25700,00"
    @State private var balanceAfterIncomingSpices = "650,00"
    @State private var balanceAfterIncomingContainers = "3100,00"
    @State private var balanceAfterIncomingGlass = "780,00"

    @State private var carriedForwardAccountingPrice = "25820,00"
    @State private var carriedForwardProducts = "25700,00"
    @State private var carriedForwardSpices = "650,00"
    @State private var carriedForwardContainers = "3100,00"
    @State private var carriedForwardGlass = "780,00"

    @State private var outgoingTotalSaleAmount = "5400,00"
    @State private var outgoingTotalAccountingPrice = "4180,00"
    @State private var outgoingTotalProducts = "4100,00"
    @State private var outgoingTotalSpices = "80,00"
    @State private var outgoingTotalContainers = "0,00"
    @State private var outgoingTotalGlass = "0,00"

    @State private var closingAccountingPrice = "21640,00"
    @State private var closingProducts = "21600,00"
    @State private var closingSpices = "570,00"
    @State private var closingContainers = "3100,00"
    @State private var closingGlass = "780,00"

    @State private var actualAccountingPrice = "21640,00"
    @State private var actualProducts = "21600,00"
    @State private var actualSpices = "570,00"
    @State private var actualContainers = "3100,00"
    @State private var actualGlass = "780,00"

    @State private var surplusAccountingPrice = "0,00"
    @State private var surplusProducts = "0,00"
    @State private var surplusSpices = "0,00"
    @State private var surplusContainers = "0,00"
    @State private var surplusGlass = "0,00"

    @State private var shortageAccountingPrice = "0,00"
    @State private var shortageProducts = "0,00"
    @State private var shortageSpices = "0,00"
    @State private var shortageContainers = "0,00"
    @State private var shortageGlass = "0,00"

    @State private var worker1ID: UUID?
    @State private var worker2ID: UUID?
    @State private var worker3ID: UUID?

    @State private var showSignatureSheet = false
    @State private var signatureInfo = SignatureInfo()

    init() {
        let firstOrganization = SampleData.organizations[0]
        let firstDepartment = firstOrganization.departments[0]
        let firstPerson = firstDepartment.responsiblePeople[0]
        let firstActivity = SampleData.activityTypes[0]
        let firstOperation = firstActivity.operations[0]

        _selectedOrganizationID = State(initialValue: firstOrganization.id)
        _selectedDepartmentID = State(initialValue: firstDepartment.id)
        _selectedPersonID = State(initialValue: firstPerson.id)
        _selectedActivityTypeID = State(initialValue: firstActivity.id)
        _selectedOperationID = State(initialValue: firstOperation.id)

        _worker1ID = State(initialValue: firstDepartment.responsiblePeople.first?.id)
        _worker2ID = State(initialValue: nil)
        _worker3ID = State(initialValue: nil)
    }

    private var selectedOrganization: Organization {
        organizations.first(where: { $0.id == selectedOrganizationID }) ?? organizations[0]
    }

    private var availableDepartments: [Department] {
        selectedOrganization.departments
    }

    private var selectedDepartment: Department {
        availableDepartments.first(where: { $0.id == selectedDepartmentID }) ?? availableDepartments[0]
    }

    private var availableResponsiblePeople: [ResponsiblePerson] {
        selectedDepartment.responsiblePeople
    }

    private var selectedResponsiblePerson: ResponsiblePerson {
        availableResponsiblePeople.first(where: { $0.id == selectedPersonID }) ?? availableResponsiblePeople[0]
    }

    private var selectedActivityType: ActivityType {
        activityTypes.first(where: { $0.id == selectedActivityTypeID }) ?? activityTypes[0]
    }

    private var availableOperations: [OperationType] {
        selectedActivityType.operations
    }

    private var selectedOperation: OperationType {
        availableOperations.first(where: { $0.id == selectedOperationID }) ?? availableOperations[0]
    }

    private var selectedWorker1Name: String {
        guard let worker1ID else { return "" }
        return availableResponsiblePeople.first(where: { $0.id == worker1ID })?.fullName ?? ""
    }

    private var selectedWorker2Name: String {
        guard let worker2ID else { return "" }
        return availableResponsiblePeople.first(where: { $0.id == worker2ID })?.fullName ?? ""
    }

    private var selectedWorker3Name: String {
        guard let worker3ID else { return "" }
        return availableResponsiblePeople.first(where: { $0.id == worker3ID })?.fullName ?? ""
    }

    private var filteredRowIndexes: [Int] {
        if rowSearchText.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty {
            return Array(items.indices)
        }

        let q = rowSearchText.lowercased()
        return items.indices.filter { index in
            let item = items[index]
            return item.section.rawValue.lowercased().contains(q)
                || item.docNumber.lowercased().contains(q)
                || item.accountingMark.lowercased().contains(q)
                || item.saleAmount.lowercased().contains(q)
                || item.accountingPrice.lowercased().contains(q)
                || item.products.lowercased().contains(q)
                || item.spices.lowercased().contains(q)
                || item.containers.lowercased().contains(q)
                || item.glass.lowercased().contains(q)
        }
    }

    private var signatureEmployeesForSignature: [SignatureEmployee] {
        let people = availableResponsiblePeople.map {
            SignatureEmployee(
                id: $0.id,
                fullName: $0.fullName,
                positions: [
                    SignaturePosition(id: UUID(), name: "Материально ответственное лицо"),
                    SignaturePosition(id: UUID(), name: "Заведующий подразделением")
                ]
            )
        }
        return people.isEmpty ? SampleData.signatureEmployees : people
    }

    var body: some View {
        VStack(spacing: 0) {
            topToolbar

            Divider()
                .overlay(gridLine)

            ScrollView([.vertical, .horizontal]) {
                VStack(alignment: .leading, spacing: 12) {
                    titleBlock
                    headerSection
                    openingBalanceSection
                    movementSection
                    closingBalanceSection
                    actualBalanceSection
                    differenceSection
                    signatureStatusSection

                    Color.clear.frame(height: 140)
                }
                .padding(16)
                .frame(minWidth: 1240, minHeight: 1100, alignment: .topLeading)
            }
            .background(pageBackground)
        }
        .background(pageBackground)
        .sheet(isPresented: $showSignatureSheet) {
            SignatureSheetView(
                signatureInfo: $signatureInfo,
                employees: signatureEmployeesForSignature,
                worker1ID: $worker1ID,
                worker2ID: $worker2ID,
                worker3ID: $worker3ID,
                accentBorder: accentBorder,
                headerBackground: headerBackground,
                bodyBackground: sectionBackground,
                fieldBackground: fieldBackground
            )
            .frame(width: 820, height: 460)
        }
        .onChange(of: selectedOrganizationID) { _ in
            resetDepartmentAndPerson()
        }
        .onChange(of: selectedDepartmentID) { _ in
            resetPersonAndWorkers()
        }
        .onChange(of: selectedActivityTypeID) { _ in
            resetOperation()
        }
    }

    private var topToolbar: some View {
        HStack(spacing: 8) {
            ToolbarActionButton(title: "Создать", systemImage: "doc.badge.plus", tint: chromeBackground, border: accentBorder) {
                createNewDocument()
            }

            ToolbarActionButton(title: "Открыть", systemImage: "folder", tint: chromeBackground, border: accentBorder) {}

            ToolbarActionButton(title: "Сохранить", systemImage: "square.and.arrow.down", tint: chromeBackground, border: accentBorder) {
                exportToXLSX()
            }

            Rectangle()
                .fill(accentBorder.opacity(0.55))
                .frame(width: 1, height: 22)

            ToolbarButton(title: "Печать", systemImage: "printer", tint: chromeBackground, border: accentBorder)

            ToolbarActionButton(title: "Выгрузить XLSX", systemImage: "tablecells", tint: chromeBackground, border: accentBorder) {
                exportToXLSX()
            }

            ToolbarActionButton(title: "Подписать", systemImage: "signature", tint: chromeBackground, border: accentBorder) {
                showSignatureSheet = true
            }

            Spacer()

            Text("Форма ОП 14")
                .font(.system(size: 12, weight: .semibold))
                .foregroundStyle(.black.opacity(0.75))
                .padding(.horizontal, 10)
                .padding(.vertical, 6)
                .background(
                    RoundedRectangle(cornerRadius: 4)
                        .fill(Color.white.opacity(0.75))
                        .overlay(
                            RoundedRectangle(cornerRadius: 4)
                                .stroke(accentBorder, lineWidth: 1)
                        )
                )

            Button {
                dismiss()
            } label: {
                Image(systemName: "xmark")
                    .font(.system(size: 11, weight: .bold))
                    .frame(width: 28, height: 28)
            }
            .buttonStyle(OneCButtonStyle(background: chromeBackground, border: accentBorder))
        }
        .padding(.horizontal, 12)
        .padding(.vertical, 8)
        .background(chromeBackground)
    }

    private var titleBlock: some View {
        VStack(spacing: 4) {
            Text("Унифицированная форма ОП 14")
                .font(.system(size: 14, weight: .semibold))
                .foregroundStyle(.black.opacity(0.9))

            Text("Ведомость учета движения продуктов и тары на кухне")
                .font(.system(size: 13))
                .foregroundStyle(.black.opacity(0.8))
        }
        .frame(maxWidth: .infinity)
        .padding(.vertical, 6)
    }

    private var headerSection: some View {
        SectionPanel(
            title: "Реквизиты документа",
            headerBackground: headerBackground,
            bodyBackground: sectionBackground,
            border: accentBorder
        ) {
            Grid(horizontalSpacing: 12, verticalSpacing: 10) {
                GridRow {
                    SearchLookupField(
                        title: "Организация",
                        selection: $selectedOrganizationID,
                        options: organizations.map { SearchOption(id: $0.id, title: $0.name, subtitle: "") },
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )
                    .gridCellColumns(4)

                    SearchLookupField(
                        title: "Структурное подразделение",
                        selection: $selectedDepartmentID,
                        options: availableDepartments.map {
                            SearchOption(id: $0.id, title: $0.name, subtitle: selectedOrganization.name)
                        },
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )
                    .gridCellColumns(4)

                    SearchLookupField(
                        title: "Вид деятельности по ОКДП",
                        selection: $selectedActivityTypeID,
                        options: activityTypes.map { SearchOption(id: $0.id, title: $0.code, subtitle: $0.name) },
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )
                    .gridCellColumns(4)
                }

                GridRow {
                    SearchLookupField(
                        title: "Вид операции",
                        selection: $selectedOperationID,
                        options: availableOperations.map {
                            SearchOption(id: $0.id, title: $0.code, subtitle: $0.name)
                        },
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )
                    .gridCellColumns(4)

                    HeaderGridField(
                        title: "Номер документа",
                        text: $documentNumber,
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )
                    .gridCellColumns(2)

                    HeaderGridDateField(
                        title: "Дата составления",
                        date: $reportDate,
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )
                    .gridCellColumns(2)

                    SearchLookupField(
                        title: "Мат. ответственное лицо",
                        selection: $selectedPersonID,
                        options: availableResponsiblePeople.map {
                            SearchOption(id: $0.id, title: $0.fullName, subtitle: "")
                        },
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )
                    .gridCellColumns(3)

                    CompactReadOnlyField(
                        title: "Таб. №",
                        text: selectedResponsiblePerson.employeeNumber,
                        fieldBackground: fieldBackground,
                        border: accentBorder,
                        width: 80
                    )
                    .gridCellColumns(1)
                }
            }
        }
    }

    private var openingBalanceSection: some View {
        SectionPanel(
            title: "1. Остаток на начало дня",
            headerBackground: headerBackground,
            bodyBackground: sectionBackground,
            border: accentBorder
        ) {
            HStack(spacing: 12) {
                MoneyField(title: "По учетным ценам, руб. коп.", text: $openingAccountingPrice, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Продукты, руб. коп.", text: $openingProducts, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Специи и соль, руб. коп.", text: $openingSpices, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Тара, руб. коп.", text: $openingContainers, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Стеклотара, руб. коп.", text: $openingGlass, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                Spacer()
            }
        }
    }

    private var movementSection: some View {
        SectionPanel(
            title: "2. Приход / Расход",
            headerBackground: headerBackground,
            bodyBackground: sectionBackground,
            border: accentBorder
        ) {
            VStack(alignment: .leading, spacing: 8) {
                SearchRowField(
                    title: "Поиск по таблице",
                    text: $rowSearchText,
                    fieldBackground: fieldBackground,
                    border: accentBorder
                )

                movementHeader

                ForEach(filteredRowIndexes, id: \.self) { index in
                    MovementRowView(
                        item: $items[index],
                        fieldBackground: fieldBackground,
                        gridLine: gridLine,
                        rowTint: headerBackground.opacity(0.22)
                    )
                }

                HStack {
                    Button {
                        items.append(
                            .init(
                                section: .incoming,
                                docDate: reportDate,
                                docNumber: nextRowDocumentNumber(),
                                saleAmount: "0,00",
                                accountingPrice: "0,00",
                                products: "0,00",
                                spices: "0,00",
                                containers: "0,00",
                                glass: "0,00",
                                accountingMark: ""
                            )
                        )
                    } label: {
                        Label("Добавить строку", systemImage: "plus")
                            .padding(.horizontal, 8)
                            .frame(height: 28)
                    }
                    .buttonStyle(OneCButtonStyle(background: chromeBackground, border: accentBorder))

                    Button {
                        if let last = filteredRowIndexes.last {
                            items.remove(at: last)
                        } else if !items.isEmpty {
                            items.removeLast()
                        }
                    } label: {
                        Label("Удалить последнюю", systemImage: "minus")
                            .padding(.horizontal, 8)
                            .frame(height: 28)
                    }
                    .buttonStyle(OneCButtonStyle(background: chromeBackground, border: accentBorder))
                    .disabled(items.isEmpty)

                    Spacer()
                }
                .padding(.top, 4)
            }
        }
    }

    private var movementHeader: some View {
        HStack(spacing: 0) {
            HeaderCell(title: "Раздел", width: 100, background: headerBackground, border: gridLine)
            HeaderCell(title: "Дата", width: 110, background: headerBackground, border: gridLine)
            HeaderCell(title: "№ документа", width: 120, background: headerBackground, border: gridLine)
            HeaderCell(title: "Сумма факт.\nреализации,\nруб. коп.", width: 140, background: headerBackground, border: gridLine)
            HeaderCell(title: "По учетным\nценам,\nруб. коп.", width: 140, background: headerBackground, border: gridLine)
            HeaderCell(title: "Продукты,\nруб. коп.", width: 120, background: headerBackground, border: gridLine)
            HeaderCell(title: "Специи и соль,\nруб. коп.", width: 130, background: headerBackground, border: gridLine)
            HeaderCell(title: "Тара,\nруб. коп.", width: 120, background: headerBackground, border: gridLine)
            HeaderCell(title: "Стеклотара,\nруб. коп.", width: 120, background: headerBackground, border: gridLine)
            HeaderCell(title: "Отметка\nбухгалтерии", width: 170, background: headerBackground, border: gridLine)
        }
        .overlay(Rectangle().stroke(gridLine, lineWidth: 1))
    }

    private var closingBalanceSection: some View {
        SectionPanel(
            title: "3. Остаток на конец дня",
            headerBackground: headerBackground,
            bodyBackground: sectionBackground,
            border: accentBorder
        ) {
            HStack(spacing: 12) {
                MoneyField(title: "По учетным ценам, руб. коп.", text: $closingAccountingPrice, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Продукты, руб. коп.", text: $closingProducts, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Специи и соль, руб. коп.", text: $closingSpices, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Тара, руб. коп.", text: $closingContainers, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Стеклотара, руб. коп.", text: $closingGlass, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                Spacer()
            }
        }
    }

    private var actualBalanceSection: some View {
        SectionPanel(
            title: "4. Фактический остаток",
            headerBackground: headerBackground,
            bodyBackground: sectionBackground,
            border: accentBorder
        ) {
            HStack(spacing: 12) {
                MoneyField(title: "По учетным ценам, руб. коп.", text: $actualAccountingPrice, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Продукты, руб. коп.", text: $actualProducts, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Специи и соль, руб. коп.", text: $actualSpices, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Тара, руб. коп.", text: $actualContainers, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                MoneyField(title: "Стеклотара, руб. коп.", text: $actualGlass, fieldBackground: fieldBackground, border: accentBorder, accent: accentBorder)
                Spacer()
            }
        }
    }

    private var differenceSection: some View {
        SectionPanel(
            title: "Излишки и недостача",
            headerBackground: headerBackground,
            bodyBackground: sectionBackground,
            border: accentBorder
        ) {
            VStack(alignment: .leading, spacing: 12) {
                HStack(spacing: 12) {
                    MoneyField(title: "Излишки по учетным ценам", text: $surplusAccountingPrice, fieldBackground: fieldBackground, border: accentBorder, accent: accentGreen)
                    MoneyField(title: "Излишки продукты", text: $surplusProducts, fieldBackground: fieldBackground, border: accentBorder, accent: accentGreen)
                    MoneyField(title: "Излишки специи", text: $surplusSpices, fieldBackground: fieldBackground, border: accentBorder, accent: accentGreen)
                    MoneyField(title: "Излишки тара", text: $surplusContainers, fieldBackground: fieldBackground, border: accentBorder, accent: accentGreen)
                    MoneyField(title: "Излишки стеклотара", text: $surplusGlass, fieldBackground: fieldBackground, border: accentBorder, accent: accentGreen)
                }

                HStack(spacing: 12) {
                    MoneyField(title: "Недостача по учетным ценам", text: $shortageAccountingPrice, fieldBackground: fieldBackground, border: accentBorder, accent: accentRed)
                    MoneyField(title: "Недостача продукты", text: $shortageProducts, fieldBackground: fieldBackground, border: accentBorder, accent: accentRed)
                    MoneyField(title: "Недостача специи", text: $shortageSpices, fieldBackground: fieldBackground, border: accentBorder, accent: accentRed)
                    MoneyField(title: "Недостача тара", text: $shortageContainers, fieldBackground: fieldBackground, border: accentBorder, accent: accentRed)
                    MoneyField(title: "Недостача стеклотара", text: $shortageGlass, fieldBackground: fieldBackground, border: accentBorder, accent: accentRed)
                }
            }
        }
    }

    private var signatureStatusSection: some View {
        SectionPanel(
            title: "Подпись документа",
            headerBackground: headerBackground,
            bodyBackground: sectionBackground,
            border: accentBorder
        ) {
            if signatureInfo.isSigned {
                HStack(alignment: .top, spacing: 16) {
                    SignatureStatusBadge(title: "Статус", value: "Подписан", fill: accentGreen.opacity(0.15), stroke: accentGreen)

                    VStack(alignment: .leading, spacing: 6) {
                        Text("Подписал: \(signatureInfo.signerName)")
                            .font(.system(size: 12))
                            .foregroundStyle(.black.opacity(0.82))

                        Text("Должность: \(signatureInfo.signerPosition)")
                            .font(.system(size: 12))
                            .foregroundStyle(.black.opacity(0.82))

                        Text("Дата подписи: \(signatureInfo.formattedDate)")
                            .font(.system(size: 12))
                            .foregroundStyle(.black.opacity(0.82))
                    }

                    Spacer()

                    VStack(spacing: 8) {
                        Button("Изменить подпись") {
                            showSignatureSheet = true
                        }
                        .buttonStyle(OneCButtonStyle(background: chromeBackground, border: accentBorder))

                        Button("Снять подпись") {
                            signatureInfo = SignatureInfo()
                        }
                        .buttonStyle(OneCButtonStyle(background: chromeBackground, border: accentBorder))
                    }
                }
            } else {
                HStack(alignment: .top, spacing: 16) {
                    VStack(alignment: .leading, spacing: 6) {
                        Text("Статус")
                            .font(.system(size: 11))
                            .foregroundStyle(.black.opacity(0.65))

                        Text("Не подписан")
                            .font(.system(size: 12, weight: .semibold))
                            .foregroundStyle(.black.opacity(0.85))
                            .frame(height: 38)
                            .padding(.horizontal, 16)
                            .background(
                                RoundedRectangle(cornerRadius: 12, style: .continuous)
                                    .fill(accentRed.opacity(0.12))
                                    .overlay(
                                        RoundedRectangle(cornerRadius: 12, style: .continuous)
                                            .stroke(accentRed, lineWidth: 1)
                                    )
                            )
                    }

                    VStack(alignment: .leading, spacing: 6) {
                        Text("Статус")
                            .font(.system(size: 11))
                            .opacity(0)

                        Button {
                            showSignatureSheet = true
                        } label: {
                            Text("Открыть форму подписи")
                                .font(.system(size: 13, weight: .medium))
                                .frame(height: 18)
                                .padding(.horizontal, 16)
                                .frame(minWidth: 220)
                        }
                        .buttonStyle(WideOneCButtonStyle(background: chromeBackground, border: accentBorder))
                    }

                    Spacer()
                }
            }
        }
    }

    private func createNewDocument() {
        documentNumber = nextDocumentNumber()
        reportDate = Date()
        items.removeAll()
        rowSearchText = ""
        signatureInfo = SignatureInfo()

        worker1ID = availableResponsiblePeople.first?.id
        worker2ID = nil
        worker3ID = nil
    }

    private func nextDocumentNumber() -> String {
        let digits = documentNumber.filter(\.isNumber)
        let current = Int(digits) ?? 0
        return String(current + 1)
    }

    private func nextRowDocumentNumber() -> String {
        "ДОК-\(items.count + 1)"
    }

    private func resetDepartmentAndPerson() {
        guard let firstDepartment = availableDepartments.first else { return }
        selectedDepartmentID = firstDepartment.id
        selectedPersonID = firstDepartment.responsiblePeople.first?.id ?? selectedPersonID
        resetWorkers()
    }

    private func resetPersonAndWorkers() {
        guard let firstPerson = availableResponsiblePeople.first else { return }
        selectedPersonID = firstPerson.id
        resetWorkers()
    }

    private func resetWorkers() {
        worker1ID = availableResponsiblePeople.first?.id
        worker2ID = nil
        worker3ID = nil
    }

    private func resetOperation() {
        guard let firstOperation = availableOperations.first else { return }
        selectedOperationID = firstOperation.id
    }

    private func formatDate(_ date: Date) -> String {
        let formatter = DateFormatter()
        formatter.locale = Locale(identifier: "ru_RU")
        formatter.dateFormat = "dd.MM.yyyy"
        return formatter.string(from: date)
    }

    private func makePythonRow(
        operation: String,
        saleAmount: String = "",
        docDate: String = "",
        docNumber: String = "",
        accountingCost: String,
        productsCost: String,
        spicesCost: String,
        tareCost: String,
        glassTareCost: String,
        accountingNote: String = ""
    ) -> OP14PythonRow {
        OP14PythonRow(
            operation: operation,
            saleAmount: saleAmount,
            docDate: docDate,
            docNumber: docNumber,
            accountingCost: accountingCost,
            productsCost: productsCost,
            spicesCost: spicesCost,
            tareCost: tareCost,
            glassTareCost: glassTareCost,
            accountingNote: accountingNote
        )
    }

    private func makePythonPayload() -> OP14PythonPayload {
        let incoming = items
            .filter { $0.section == .incoming }
            .prefix(19)
            .map {
                OP14PythonRow(
                    operation: "",
                    saleAmount: "",
                    docDate: formatDate($0.docDate),
                    docNumber: $0.docNumber,
                    accountingCost: $0.accountingPrice,
                    productsCost: $0.products,
                    spicesCost: $0.spices,
                    tareCost: $0.containers,
                    glassTareCost: $0.glass,
                    accountingNote: $0.accountingMark
                )
            }

        let outgoing = items
            .filter { $0.section == .outgoing }
            .prefix(14)
            .map {
                OP14PythonRow(
                    operation: "",
                    saleAmount: $0.saleAmount,
                    docDate: formatDate($0.docDate),
                    docNumber: $0.docNumber,
                    accountingCost: $0.accountingPrice,
                    productsCost: $0.products,
                    spicesCost: $0.spices,
                    tareCost: $0.containers,
                    glassTareCost: $0.glass,
                    accountingNote: $0.accountingMark
                )
            }

        let opening = makePythonRow(
            operation: "Остаток на начало дня",
            accountingCost: openingAccountingPrice,
            productsCost: openingProducts,
            spicesCost: openingSpices,
            tareCost: openingContainers,
            glassTareCost: openingGlass
        )

        let incomingTotal = makePythonRow(
            operation: "",
            accountingCost: incomingTotalAccountingPrice,
            productsCost: incomingTotalProducts,
            spicesCost: incomingTotalSpices,
            tareCost: incomingTotalContainers,
            glassTareCost: incomingTotalGlass
        )

        let balanceAfterIncoming = makePythonRow(
            operation: "",
            accountingCost: balanceAfterIncomingAccountingPrice,
            productsCost: balanceAfterIncomingProducts,
            spicesCost: balanceAfterIncomingSpices,
            tareCost: balanceAfterIncomingContainers,
            glassTareCost: balanceAfterIncomingGlass
        )

        let carriedForward = makePythonRow(
            operation: "",
            accountingCost: carriedForwardAccountingPrice,
            productsCost: carriedForwardProducts,
            spicesCost: carriedForwardSpices,
            tareCost: carriedForwardContainers,
            glassTareCost: carriedForwardGlass
        )

        let expenseTotal = makePythonRow(
            operation: "",
            saleAmount: outgoingTotalSaleAmount,
            accountingCost: outgoingTotalAccountingPrice,
            productsCost: outgoingTotalProducts,
            spicesCost: outgoingTotalSpices,
            tareCost: outgoingTotalContainers,
            glassTareCost: outgoingTotalGlass
        )

        let closing = makePythonRow(
            operation: "",
            accountingCost: closingAccountingPrice,
            productsCost: closingProducts,
            spicesCost: closingSpices,
            tareCost: closingContainers,
            glassTareCost: closingGlass
        )

        let actual = makePythonRow(
            operation: "Фактический остаток",
            accountingCost: actualAccountingPrice,
            productsCost: actualProducts,
            spicesCost: actualSpices,
            tareCost: actualContainers,
            glassTareCost: actualGlass
        )

        let surplusRow = makePythonRow(
            operation: "Излишки",
            accountingCost: surplusAccountingPrice,
            productsCost: surplusProducts,
            spicesCost: surplusSpices,
            tareCost: surplusContainers,
            glassTareCost: surplusGlass
        )

        let shortageRow = makePythonRow(
            operation: "Недостача",
            accountingCost: shortageAccountingPrice,
            productsCost: shortageProducts,
            spicesCost: shortageSpices,
            tareCost: shortageContainers,
            glassTareCost: shortageGlass
        )

        return OP14PythonPayload(
            organization: selectedOrganization.name,
            department: selectedDepartment.name,
            activityCode: selectedActivityType.code,
            operationType: selectedOperation.code,

            okudCode: "0330514",
            okpoCode: "",

            documentNumber: documentNumber,
            documentDate: formatDate(reportDate),

            responsiblePosition: signatureInfo.signerPosition.isEmpty ? "Материально ответственное лицо" : signatureInfo.signerPosition,
            responsibleName: selectedResponsiblePerson.fullName,
            personnelNumber: selectedResponsiblePerson.employeeNumber,

            openingBalance: opening,
            incomingRows: Array(incoming),
            expenseRows: Array(outgoing),

            incomingTotal: incomingTotal,
            balanceAfterIncoming: balanceAfterIncoming,
            carriedForward: carriedForward,
            expenseTotal: expenseTotal,
            closingBalance: closing,

            actualBalance: actual,
            surplus: surplusRow,
            shortage: shortageRow,

            attachmentsCountText: "",
            materiallyResponsibleSignatureName: signatureInfo.signerName.isEmpty ? selectedResponsiblePerson.fullName : signatureInfo.signerName,

            worker1Name: selectedWorker1Name,
            worker2Name: selectedWorker2Name,
            worker3Name: selectedWorker3Name,

            checkedByPosition: signatureInfo.signerPosition,
            checkedByName: signatureInfo.signerName,

            managerDecision: "",
            managerPosition: "",
            managerName: ""
        )
    }

    private func exportToXLSX() {
        do {
            guard let templateURL = OP14PythonExporter.selectTemplateFile() else {
                return
            }

            let payload = makePythonPayload()
            try OP14PythonExporter.export(payload: payload, templateURL: templateURL)
        } catch {
            print(error.localizedDescription)
        }
    }
}

struct MovementRow: Identifiable {
    enum Section: String, CaseIterable, Identifiable {
        case incoming = "Приход"
        case outgoing = "Расход"
        var id: String { rawValue }
    }

    let id = UUID()
    var section: Section
    var docDate: Date
    var docNumber: String
    var saleAmount: String
    var accountingPrice: String
    var products: String
    var spices: String
    var containers: String
    var glass: String
    var accountingMark: String
}

struct SignatureInfo {
    var signerName: String = ""
    var signerPosition: String = ""
    var signedDate: Date = Date()
    var isSigned: Bool = false

    var formattedDate: String {
        let formatter = DateFormatter()
        formatter.dateStyle = .medium
        formatter.timeStyle = .short
        formatter.locale = Locale(identifier: "ru_RU")
        return formatter.string(from: signedDate)
    }
}

struct Organization: Identifiable, Hashable {
    let id: UUID
    let name: String
    let departments: [Department]
}

struct Department: Identifiable, Hashable {
    let id: UUID
    let name: String
    let responsiblePeople: [ResponsiblePerson]
}

struct ResponsiblePerson: Identifiable, Hashable {
    let id: UUID
    let fullName: String
    let employeeNumber: String
}

struct ActivityType: Identifiable, Hashable {
    let id: UUID
    let code: String
    let name: String
    let operations: [OperationType]
}

struct OperationType: Identifiable, Hashable {
    let id: UUID
    let code: String
    let name: String
}

struct SignatureEmployee: Identifiable, Hashable {
    let id: UUID
    let fullName: String
    let positions: [SignaturePosition]
}

struct SignaturePosition: Identifiable, Hashable {
    let id: UUID
    let name: String
}

struct SearchOption: Identifiable, Hashable {
    let id: UUID
    let title: String
    let subtitle: String
}

enum SampleData {
    static let organizations: [Organization] = [
        Organization(
            id: UUID(),
            name: "ООО \"АЛТГТУ\"",
            departments: [
                Department(
                    id: UUID(),
                    name: "Кухня",
                    responsiblePeople: [
                        ResponsiblePerson(id: UUID(), fullName: "Иванов И.И.", employeeNumber: "0015"),
                        ResponsiblePerson(id: UUID(), fullName: "Петров П.П.", employeeNumber: "0021")
                    ]
                ),
                Department(
                    id: UUID(),
                    name: "Склад",
                    responsiblePeople: [
                        ResponsiblePerson(id: UUID(), fullName: "Сидоров С.С.", employeeNumber: "0034"),
                        ResponsiblePerson(id: UUID(), fullName: "Морозова Е.А.", employeeNumber: "0040")
                    ]
                )
            ]
        ),
        Organization(
            id: UUID(),
            name: "ООО \"Грильница\"",
            departments: [
                Department(
                    id: UUID(),
                    name: "Горячий цех",
                    responsiblePeople: [
                        ResponsiblePerson(id: UUID(), fullName: "Козлов А.А.", employeeNumber: "0102"),
                        ResponsiblePerson(id: UUID(), fullName: "Орлова Т.В.", employeeNumber: "0108")
                    ]
                ),
                Department(
                    id: UUID(),
                    name: "Холодный цех",
                    responsiblePeople: [
                        ResponsiblePerson(id: UUID(), fullName: "Федорова И.Н.", employeeNumber: "0112"),
                        ResponsiblePerson(id: UUID(), fullName: "Смирнов Д.В.", employeeNumber: "0119")
                    ]
                )
            ]
        )
    ]

    static let activityTypes: [ActivityType] = [
        ActivityType(
            id: UUID(),
            code: "56.10",
            name: "Деятельность ресторанов и услуги по доставке продуктов питания",
            operations: [
                OperationType(id: UUID(), code: "01", name: "Поступление со склада"),
                OperationType(id: UUID(), code: "02", name: "Передача в производство"),
                OperationType(id: UUID(), code: "03", name: "Реализация продукции"),
                OperationType(id: UUID(), code: "04", name: "Списание")
            ]
        ),
        ActivityType(
            id: UUID(),
            code: "56.29",
            name: "Деятельность предприятий общественного питания по прочим видам организации питания",
            operations: [
                OperationType(id: UUID(), code: "11", name: "Поступление от поставщика"),
                OperationType(id: UUID(), code: "12", name: "Внутреннее перемещение"),
                OperationType(id: UUID(), code: "13", name: "Возврат"),
                OperationType(id: UUID(), code: "14", name: "Инвентаризационная корректировка")
            ]
        )
    ]

    static let signatureEmployees: [SignatureEmployee] = [
        SignatureEmployee(
            id: UUID(),
            fullName: "Иванов И.И.",
            positions: [
                SignaturePosition(id: UUID(), name: "Заведующий производством"),
                SignaturePosition(id: UUID(), name: "Материально ответственное лицо")
            ]
        ),
        SignatureEmployee(
            id: UUID(),
            fullName: "Петров П.П.",
            positions: [
                SignaturePosition(id: UUID(), name: "Кладовщик"),
                SignaturePosition(id: UUID(), name: "Старший кладовщик")
            ]
        )
    ]
}

struct SignatureSheetView: View {
    @Environment(\.dismiss) private var dismiss
    @Binding var signatureInfo: SignatureInfo

    let employees: [SignatureEmployee]
    @Binding var worker1ID: UUID?
    @Binding var worker2ID: UUID?
    @Binding var worker3ID: UUID?
    let accentBorder: Color
    let headerBackground: Color
    let bodyBackground: Color
    let fieldBackground: Color

    @State private var selectedEmployeeID: UUID
    @State private var selectedPositionID: UUID
    @State private var signedDate = Date()

    private let emptyOptionID = UUID(uuidString: "00000000-0000-0000-0000-000000000001")!

    init(
        signatureInfo: Binding<SignatureInfo>,
        employees: [SignatureEmployee],
        worker1ID: Binding<UUID?>,
        worker2ID: Binding<UUID?>,
        worker3ID: Binding<UUID?>,
        accentBorder: Color,
        headerBackground: Color,
        bodyBackground: Color,
        fieldBackground: Color
    ) {
        self._signatureInfo = signatureInfo
        self.employees = employees
        self._worker1ID = worker1ID
        self._worker2ID = worker2ID
        self._worker3ID = worker3ID
        self.accentBorder = accentBorder
        self.headerBackground = headerBackground
        self.bodyBackground = bodyBackground
        self.fieldBackground = fieldBackground

        let firstEmployee = employees[0]
        let firstPosition = firstEmployee.positions[0]
        _selectedEmployeeID = State(initialValue: firstEmployee.id)
        _selectedPositionID = State(initialValue: firstPosition.id)
    }

    private var selectedEmployee: SignatureEmployee {
        employees.first(where: { $0.id == selectedEmployeeID }) ?? employees[0]
    }

    private var availablePositions: [SignaturePosition] {
        selectedEmployee.positions
    }

    private var employeeOptions: [SearchOption] {
        [SearchOption(id: emptyOptionID, title: "Пусто", subtitle: "")]
            + employees.map { SearchOption(id: $0.id, title: $0.fullName, subtitle: "") }
    }

    private func bindingForOptionalID(_ value: Binding<UUID?>) -> Binding<UUID> {
        Binding<UUID>(
            get: { value.wrappedValue ?? emptyOptionID },
            set: { value.wrappedValue = ($0 == emptyOptionID) ? nil : $0 }
        )
    }

    var body: some View {
        VStack(spacing: 0) {
            HStack {
                Text("Форма подписи")
                    .font(.system(size: 14, weight: .semibold))
                    .foregroundStyle(.black.opacity(0.85))
                Spacer()
            }
            .padding(.horizontal, 16)
            .padding(.vertical, 12)
            .background(headerBackground)

            ScrollView {
                VStack(alignment: .leading, spacing: 14) {
                    SearchLookupField(
                        title: "Ведомость с документами принял и проверил",
                        selection: $selectedEmployeeID,
                        options: employeeOptions.filter { $0.id != emptyOptionID },
                        fieldBackground: fieldBackground,
                        border: accentBorder,
                        controlHeight: 36,
                        titleFont: .system(size: 12)
                    )

                    SearchLookupField(
                        title: "Должность",
                        selection: $selectedPositionID,
                        options: availablePositions.map { SearchOption(id: $0.id, title: $0.name, subtitle: "") },
                        fieldBackground: fieldBackground,
                        border: accentBorder,
                        controlHeight: 36,
                        titleFont: .system(size: 12)
                    )

                    SignatureDateField(
                        title: "Дата подписи",
                        date: $signedDate,
                        fieldBackground: fieldBackground,
                        border: accentBorder
                    )

                    Divider()
                        .overlay(accentBorder.opacity(0.45))
                        .padding(.top, 2)

                    SearchLookupField(
                        title: "Работник 1",
                        selection: bindingForOptionalID($worker1ID),
                        options: employeeOptions,
                        fieldBackground: fieldBackground,
                        border: accentBorder,
                        controlHeight: 36,
                        titleFont: .system(size: 12)
                    )

                    SearchLookupField(
                        title: "Работник 2",
                        selection: bindingForOptionalID($worker2ID),
                        options: employeeOptions,
                        fieldBackground: fieldBackground,
                        border: accentBorder,
                        controlHeight: 36,
                        titleFont: .system(size: 12)
                    )

                    SearchLookupField(
                        title: "Работник 3",
                        selection: bindingForOptionalID($worker3ID),
                        options: employeeOptions,
                        fieldBackground: fieldBackground,
                        border: accentBorder,
                        controlHeight: 36,
                        titleFont: .system(size: 12)
                    )
                }
                .padding(18)
            }
            .background(bodyBackground)

            Divider()
                .overlay(accentBorder.opacity(0.5))

            HStack(spacing: 12) {
                Spacer()

                Button("Отмена") {
                    dismiss()
                }
                .buttonStyle(WideOneCButtonStyle(background: headerBackground, border: accentBorder))

                Button("Подписать") {
                    signatureInfo.signerName = selectedEmployee.fullName
                    signatureInfo.signerPosition = availablePositions.first(where: { $0.id == selectedPositionID })?.name ?? ""
                    signatureInfo.signedDate = signedDate
                    signatureInfo.isSigned = true
                    dismiss()
                }
                .buttonStyle(WideOneCButtonStyle(background: headerBackground, border: accentBorder))
            }
            .padding(.horizontal, 18)
            .padding(.vertical, 16)
            .background(bodyBackground)
        }
        .background(bodyBackground)
        .onAppear {
            signedDate = signatureInfo.signedDate

            if let employee = employees.first(where: { $0.fullName == signatureInfo.signerName }) {
                selectedEmployeeID = employee.id
                if let position = employee.positions.first(where: { $0.name == signatureInfo.signerPosition }) {
                    selectedPositionID = position.id
                }
            }
        }
        .onChange(of: selectedEmployeeID) { _ in
            if let first = availablePositions.first {
                selectedPositionID = first.id
            }
        }
    }
}

struct MovementRowView: View {
    @Binding var item: MovementRow
    let fieldBackground: Color
    let gridLine: Color
    let rowTint: Color

    var body: some View {
        HStack(spacing: 0) {
            IncrementalSectionPicker(section: $item.section, background: fieldBackground, border: gridLine)
                .frame(width: 100, height: 30)

            ZStack {
                Rectangle().fill(fieldBackground)
                DatePicker("", selection: $item.docDate, displayedComponents: .date)
                    .labelsHidden()
                    .datePickerStyle(.field)
                    .colorScheme(.light)
                    .environment(\.colorScheme, .light)
                    .frame(width: 100)
            }
            .frame(width: 110, height: 30)
            .overlay(Rectangle().stroke(gridLine, lineWidth: 0.5))

            SearchTextField(text: $item.docNumber, width: 120, background: fieldBackground, border: gridLine)
            SearchTextField(text: $item.saleAmount, width: 140, background: fieldBackground, border: gridLine)
            SearchTextField(text: $item.accountingPrice, width: 140, background: fieldBackground, border: gridLine)
            SearchTextField(text: $item.products, width: 120, background: fieldBackground, border: gridLine)
            SearchTextField(text: $item.spices, width: 130, background: fieldBackground, border: gridLine)
            SearchTextField(text: $item.containers, width: 120, background: fieldBackground, border: gridLine)
            SearchTextField(text: $item.glass, width: 120, background: fieldBackground, border: gridLine)
            SearchTextField(text: $item.accountingMark, width: 170, background: fieldBackground, border: gridLine)
        }
        .frame(height: 30)
        .background(rowTint)
        .overlay(Rectangle().stroke(gridLine, lineWidth: 1))
    }
}

struct IncrementalSectionPicker: View {
    @Binding var section: MovementRow.Section
    let background: Color
    let border: Color

    var body: some View {
        Menu {
            ForEach(MovementRow.Section.allCases) { item in
                Button(item.rawValue) {
                    section = item
                }
            }
        } label: {
            HStack {
                Text(section.rawValue)
                    .foregroundStyle(.black)
                    .lineLimit(1)
                Spacer()
                Image(systemName: "chevron.down")
                    .font(.system(size: 10, weight: .semibold))
                    .foregroundStyle(.black.opacity(0.65))
            }
            .padding(.horizontal, 6)
            .frame(maxWidth: .infinity, maxHeight: .infinity)
            .background(background)
        }
        .menuStyle(.borderlessButton)
        .overlay(Rectangle().stroke(border, lineWidth: 0.5))
    }
}

struct SearchLookupField: View {
    let title: String
    @Binding var selection: UUID
    let options: [SearchOption]
    let fieldBackground: Color
    let border: Color
    var controlHeight: CGFloat = 28
    var titleFont: Font = .system(size: 11)

    @State private var isPresented = false

    private var selectedTitle: String {
        options.first(where: { $0.id == selection }).map {
            $0.subtitle.isEmpty ? $0.title : "\($0.title) \($0.subtitle)"
        } ?? "Выбрать"
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title)
                .font(titleFont)
                .foregroundStyle(.black.opacity(0.72))

            Button {
                isPresented = true
            } label: {
                HStack(spacing: 8) {
                    Text(selectedTitle)
                        .foregroundStyle(.black)
                        .lineLimit(1)
                        .truncationMode(.tail)
                        .frame(maxWidth: .infinity, alignment: .leading)

                    Image(systemName: "magnifyingglass")
                        .foregroundStyle(.black.opacity(0.65))
                }
                .padding(.horizontal, 8)
                .frame(maxWidth: .infinity, minHeight: controlHeight, maxHeight: controlHeight, alignment: .leading)
                .background(fieldBackground)
                .overlay(
                    RoundedRectangle(cornerRadius: 3)
                        .stroke(border, lineWidth: 1)
                )
            }
            .buttonStyle(.plain)
            .popover(isPresented: $isPresented, arrowEdge: .bottom) {
                SearchLookupPopover(selection: $selection, options: options, title: title)
                    .frame(width: 420, height: 300)
            }
        }
        .frame(maxWidth: .infinity, alignment: .leading)
    }
}

struct SearchLookupPopover: View {
    @Binding var selection: UUID
    let options: [SearchOption]
    let title: String

    @State private var query = ""
    @Environment(\.dismiss) private var dismiss

    private var filteredOptions: [SearchOption] {
        if query.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty {
            return options
        }
        let q = query.lowercased()
        return options.filter {
            $0.title.lowercased().contains(q) || $0.subtitle.lowercased().contains(q)
        }
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 10) {
            Text(title)
                .font(.system(size: 13, weight: .semibold))

            TextField("Начните ввод для поиска", text: $query)
                .textFieldStyle(.roundedBorder)

            List(filteredOptions) { option in
                Button {
                    selection = option.id
                    dismiss()
                } label: {
                    VStack(alignment: .leading, spacing: 2) {
                        Text(option.title)
                            .foregroundStyle(.primary)
                        if !option.subtitle.isEmpty {
                            Text(option.subtitle)
                                .font(.system(size: 11))
                                .foregroundStyle(.secondary)
                        }
                    }
                    .frame(maxWidth: .infinity, alignment: .leading)
                }
                .buttonStyle(.plain)
            }
        }
        .padding(12)
    }
}

struct SearchRowField: View {
    let title: String
    @Binding var text: String
    let fieldBackground: Color
    let border: Color

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title)
                .font(.system(size: 11))
                .foregroundStyle(.black.opacity(0.72))

            HStack {
                Image(systemName: "magnifyingglass")
                    .foregroundStyle(.black.opacity(0.6))

                TextField("Введите номер документа, раздел, сумму или отметку", text: $text)
                    .textFieldStyle(.plain)
                    .foregroundColor(.black)
            }
            .padding(.horizontal, 8)
            .frame(height: 30)
            .background(fieldBackground)
            .overlay(
                RoundedRectangle(cornerRadius: 3)
                    .stroke(border, lineWidth: 1)
            )
        }
    }
}

struct SearchTextField: View {
    @Binding var text: String
    let width: CGFloat
    let background: Color
    let border: Color

    var body: some View {
        TextField("", text: $text)
            .textFieldStyle(.plain)
            .foregroundColor(.black)
            .padding(.horizontal, 6)
            .frame(width: width, height: 30)
            .background(background)
            .overlay(Rectangle().stroke(border, lineWidth: 0.5))
    }
}

struct SignatureStatusBadge: View {
    let title: String
    let value: String
    let fill: Color
    let stroke: Color

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title)
                .font(.system(size: 11))
                .foregroundStyle(.black.opacity(0.65))

            Text(value)
                .font(.system(size: 12, weight: .semibold))
                .foregroundStyle(.black.opacity(0.85))
                .padding(.horizontal, 12)
                .padding(.vertical, 8)
                .background(
                    RoundedRectangle(cornerRadius: 6)
                        .fill(fill)
                        .overlay(
                            RoundedRectangle(cornerRadius: 6)
                                .stroke(stroke, lineWidth: 1)
                        )
                )
        }
    }
}

struct SectionPanel<Content: View>: View {
    let title: String
    let headerBackground: Color
    let bodyBackground: Color
    let border: Color
    @ViewBuilder let content: Content

    var body: some View {
        VStack(spacing: 0) {
            HStack {
                Text(title)
                    .font(.system(size: 12, weight: .semibold))
                    .foregroundStyle(.black.opacity(0.85))
                Spacer()
            }
            .padding(.horizontal, 10)
            .padding(.vertical, 7)
            .background(headerBackground)

            VStack(alignment: .leading, spacing: 10) {
                content
            }
            .padding(10)
            .frame(maxWidth: .infinity, alignment: .leading)
            .background(bodyBackground)
        }
        .overlay(
            RoundedRectangle(cornerRadius: 4)
                .stroke(border, lineWidth: 1)
        )
        .clipShape(RoundedRectangle(cornerRadius: 4))
    }
}

struct ToolbarButton: View {
    let title: String
    let systemImage: String
    let tint: Color
    let border: Color

    var body: some View {
        Button {} label: {
            HStack(spacing: 6) {
                Image(systemName: systemImage)
                Text(title)
            }
            .font(.system(size: 12))
            .padding(.horizontal, 10)
            .frame(height: 28)
        }
        .buttonStyle(OneCButtonStyle(background: tint, border: border))
    }
}

struct ToolbarActionButton: View {
    let title: String
    let systemImage: String
    let tint: Color
    let border: Color
    let action: () -> Void

    var body: some View {
        Button(action: action) {
            HStack(spacing: 6) {
                Image(systemName: systemImage)
                Text(title)
            }
            .font(.system(size: 12))
            .padding(.horizontal, 10)
            .frame(height: 28)
        }
        .buttonStyle(OneCButtonStyle(background: tint, border: border))
    }
}

struct OneCButtonStyle: ButtonStyle {
    let background: Color
    let border: Color

    func makeBody(configuration: Configuration) -> some View {
        configuration.label
            .padding(.horizontal, 10)
            .padding(.vertical, 8)
            .background(
                RoundedRectangle(cornerRadius: 4)
                    .fill(configuration.isPressed ? background.opacity(0.78) : background)
                    .overlay(
                        RoundedRectangle(cornerRadius: 4)
                            .stroke(border, lineWidth: 1)
                    )
            )
            .foregroundStyle(.black.opacity(0.85))
    }
}

struct WideOneCButtonStyle: ButtonStyle {
    let background: Color
    let border: Color

    func makeBody(configuration: Configuration) -> some View {
        configuration.label
            .font(.system(size: 13, weight: .medium))
            .padding(.horizontal, 15)
            .padding(.vertical, 9)
            .background(
                RoundedRectangle(cornerRadius: 5)
                    .fill(configuration.isPressed ? background.opacity(0.78) : background)
                    .overlay(
                        RoundedRectangle(cornerRadius: 5)
                            .stroke(border, lineWidth: 1)
                    )
            )
            .foregroundStyle(.black.opacity(0.85))
    }
}

struct HeaderGridField: View {
    let title: String
    @Binding var text: String
    let fieldBackground: Color
    let border: Color

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title)
                .font(.system(size: 11))
                .foregroundStyle(.black.opacity(0.72))

            TextField("", text: $text)
                .textFieldStyle(.plain)
                .foregroundColor(.black)
                .padding(.horizontal, 8)
                .frame(maxWidth: .infinity, minHeight: 28, maxHeight: 28, alignment: .leading)
                .background(fieldBackground)
                .overlay(
                    RoundedRectangle(cornerRadius: 3)
                        .stroke(border, lineWidth: 1)
                )
        }
    }
}

struct CompactReadOnlyField: View {
    let title: String
    let text: String
    let fieldBackground: Color
    let border: Color
    let width: CGFloat

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title)
                .font(.system(size: 11))
                .foregroundStyle(.black.opacity(0.72))

            Text(text)
                .foregroundStyle(.black.opacity(0.85))
                .padding(.horizontal, 8)
                .frame(width: width, height: 28, alignment: .leading)
                .background(fieldBackground.opacity(0.7))
                .overlay(
                    RoundedRectangle(cornerRadius: 3)
                        .stroke(border, lineWidth: 1)
                )
        }
    }
}

struct HeaderGridDateField: View {
    let title: String
    @Binding var date: Date
    let fieldBackground: Color
    let border: Color

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title)
                .font(.system(size: 11))
                .foregroundStyle(.black.opacity(0.72))

            DatePicker("", selection: $date, displayedComponents: .date)
                .labelsHidden()
                .datePickerStyle(.field)
                .colorScheme(.light)
                .environment(\.colorScheme, .light)
                .accentColor(.black)
                .frame(maxWidth: .infinity, minHeight: 28, maxHeight: 28, alignment: .leading)
                .padding(.horizontal, 6)
                .background(fieldBackground)
                .overlay(
                    RoundedRectangle(cornerRadius: 3)
                        .stroke(border, lineWidth: 1)
                )
        }
        .frame(maxWidth: .infinity, alignment: .leading)
    }
}

struct SignatureDateField: View {
    let title: String
    @Binding var date: Date
    let fieldBackground: Color
    let border: Color

    var body: some View {
        VStack(alignment: .leading, spacing: 6) {
            Text(title)
                .font(.system(size: 12))
                .foregroundStyle(.black.opacity(0.72))

            DatePicker("", selection: $date, displayedComponents: [.date, .hourAndMinute])
                .labelsHidden()
                .datePickerStyle(.field)
                .colorScheme(.light)
                .environment(\.colorScheme, .light)
                .accentColor(.black)
                .padding(.horizontal, 8)
                .frame(height: 36)
                .background(fieldBackground)
                .overlay(
                    RoundedRectangle(cornerRadius: 3)
                        .stroke(border, lineWidth: 1)
                )
        }
    }
}

struct MoneyField: View {
    let title: String
    @Binding var text: String
    let fieldBackground: Color
    let border: Color
    let accent: Color

    var body: some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title)
                .font(.system(size: 11))
                .foregroundStyle(.black.opacity(0.72))
                .lineLimit(2)

            TextField("0,00", text: $text)
                .textFieldStyle(.plain)
                .foregroundColor(.black)
                .padding(.horizontal, 8)
                .frame(width: 170, height: 28)
                .background(fieldBackground)
                .overlay(
                    RoundedRectangle(cornerRadius: 3)
                        .stroke(accent.opacity(0.85), lineWidth: 1)
                )
        }
    }
}

struct HeaderCell: View {
    let title: String
    let width: CGFloat
    let background: Color
    let border: Color

    var body: some View {
        Text(title)
            .font(.system(size: 10, weight: .semibold))
            .foregroundStyle(.black.opacity(0.82))
            .multilineTextAlignment(.center)
            .frame(width: width, height: 54)
            .background(background)
            .overlay(Rectangle().stroke(border, lineWidth: 0.5))
    }
}

#Preview {
    ContentView()
        .frame(width: 1440, height: 1100)
}
