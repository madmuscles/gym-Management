import ExcelJS from "exceljs";
import { auth, currentUser } from "@clerk/nextjs/server";

import Attendance from "@/models/attendance";
import Member from "@/models/member";
import Payment from "@/models/payments";
import { connectDB } from "@/lib/mongodb";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

const monthNames = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];

function validMonthYear(month: number, year: number) {
  return (
    Number.isInteger(month) && month >= 1 && month <= 12 &&
    Number.isInteger(year) && year >= 1900 && year <= 9999
  );
}

function styleSheet(sheet: ExcelJS.Worksheet) {
  sheet.views = [{ state: "frozen", ySplit: 1 }];
  sheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  sheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF9A3412" },
  };
  sheet.columns.forEach((column) => {
    let maxLength = 12;
    column.eachCell?.({ includeEmpty: true }, (cell) => {
      maxLength = Math.max(maxLength, String(cell.value ?? "").length);
    });
    column.width = Math.min(maxLength + 2, 36);
  });
  sheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: Math.max(sheet.rowCount, 1), column: sheet.columnCount },
  };
}

function addDateFormat(sheet: ExcelJS.Worksheet, column: number) {
  sheet.getColumn(column).numFmt = "dd mmm yyyy hh:mm";
}

export async function GET(request: Request) {
  const { isAuthenticated } = await auth();
  if (!isAuthenticated) {
    return new Response("Unauthorized", { status: 401 });
  }

  const user = await currentUser();
  const email = user?.emailAddresses.find(
    (item) => item.id === user.primaryEmailAddressId
  )?.emailAddress;
  if (!process.env.ADMIN_EMAIL || email?.toLowerCase() !== process.env.ADMIN_EMAIL.trim().toLowerCase()) {
    return new Response("Forbidden", { status: 403 });
  }

  const url = new URL(request.url);
  const requestedType = url.searchParams.get("type");
  const month = Number(url.searchParams.get("month"));
  const year = Number(url.searchParams.get("year"));
  if (
    !validMonthYear(month, year) ||
    (requestedType !== "members" &&
      requestedType !== "payments" &&
      requestedType !== "attendance")
  ) {
    return new Response("Invalid report request", { status: 400 });
  }
  const type = requestedType;

  try {
    await connectDB();
    const workbook = new ExcelJS.Workbook();
    workbook.creator = "Mad Muscles Gym";
    workbook.created = new Date();
    const sheet = workbook.addWorksheet(type[0].toUpperCase() + type.slice(1));
    const start = new Date(year, month - 1, 1);
    const end = new Date(year, month, 1);

    if (type === "members") {
      sheet.columns = [
        { header: "Name", key: "name" },
        { header: "Mobile Number", key: "mobileNumber" },
        { header: "Category", key: "category" },
        { header: "Date of Joining", key: "joinDate" },
        { header: "Active", key: "isActive" },
        { header: "Monthly Fee", key: "monthlyFee" },
        { header: "Admission Fee", key: "admissionFee" },
        { header: "Admission Fee Paid", key: "admissionFeePaid" },
        { header: "Pending Months", key: "pendingMonths" },
        { header: "Notes", key: "notes" },
      ];
      const [members, monthlyPayments] = await Promise.all([
        Member.find({}).sort({ name: 1 }).lean(),
        Payment.find({
          paymentType: "Monthly",
          $or: [
            { paymentForYear: { $lte: year } },
            { paymentYear: { $lte: year } },
          ],
        }).lean(),
      ]);
      const paidMonthsByMember = new Map<string, Set<string>>();
      for (const payment of monthlyPayments) {
        const paidMonth = payment.paymentForMonth ?? payment.paymentMonth;
        const paidYear = payment.paymentForYear ?? payment.paymentYear;
        if (!paidMonth || !paidYear) continue;
        const memberId = String(payment.memberId);
        const paidMonths = paidMonthsByMember.get(memberId) ?? new Set<string>();
        paidMonths.add(`${paidYear}-${paidMonth}`);
        paidMonthsByMember.set(memberId, paidMonths);
      }
      for (const member of members) {
        const joinedAt = new Date(member.joinDate);
        const firstMonthIndex = joinedAt.getFullYear() * 12 + joinedAt.getMonth();
        const selectedMonthIndex = year * 12 + month - 1;
        let pendingMonths = 0;
        const paidMonths = paidMonthsByMember.get(String(member._id)) ?? new Set<string>();
        for (let index = firstMonthIndex; index <= selectedMonthIndex; index += 1) {
          const paidYear = Math.floor(index / 12);
          const paidMonth = (index % 12) + 1;
          if (!paidMonths.has(`${paidYear}-${paidMonth}`)) pendingMonths += 1;
        }
        sheet.addRow({
          name: member.name,
          mobileNumber: member.mobileNumber,
          category: member.category,
          joinDate: member.joinDate,
          isActive: member.isActive ? "Yes" : "No",
          monthlyFee: member.monthlyFee,
          admissionFee: member.admissionFee,
          admissionFeePaid: member.admissionFeePaid ? "Yes" : "No",
          pendingMonths,
          notes: member.notes,
        });
      }
      addDateFormat(sheet, 4);
    } else if (type === "payments") {
      sheet.columns = [
        { header: "Member", key: "memberName" },
        { header: "Mobile Number", key: "mobileNumber" },
        { header: "Received Date", key: "paymentDate" },
        { header: "Amount", key: "amount" },
        { header: "Payment Type", key: "paymentType" },
        { header: "Payment Mode", key: "paymentMode" },
        { header: "Fee Month Covered", key: "feeMonthCovered" },
        { header: "Remarks", key: "remarks" },
      ];
      const payments = await Payment.find({ paymentDate: { $gte: start, $lt: end } })
        .populate("memberId", "name mobileNumber")
        .sort({ paymentDate: 1 })
        .lean();
      for (const payment of payments) {
        const member = payment.memberId as unknown as { name?: string; mobileNumber?: string } | null;
        const feeMonth = payment.paymentForMonth && payment.paymentForYear
          ? `${monthNames[payment.paymentForMonth - 1]} ${payment.paymentForYear}`
          : "";
        sheet.addRow({
          memberName: member?.name ?? "Member unavailable",
          mobileNumber: member?.mobileNumber ?? "",
          paymentDate: payment.paymentDate,
          amount: payment.amount,
          paymentType: payment.paymentType,
          paymentMode: payment.paymentMode,
          feeMonthCovered: feeMonth,
          remarks: payment.remarks ?? "",
        });
      }
      addDateFormat(sheet, 3);
    } else {
      sheet.columns = [
        { header: "Member", key: "memberName" },
        { header: "Mobile Number", key: "mobileNumber" },
        { header: "Attendance Date", key: "date" },
        { header: "Check-in Time", key: "timeIn" },
      ];
      const attendance = await Attendance.find({ date: { $gte: start, $lt: end } })
        .populate("memberId", "name mobileNumber")
        .sort({ date: 1, timeIn: 1 })
        .lean();
      for (const record of attendance) {
        const member = record.memberId as unknown as { name?: string; mobileNumber?: string } | null;
        sheet.addRow({
          memberName: member?.name ?? "Member unavailable",
          mobileNumber: member?.mobileNumber ?? "",
          date: record.date,
          timeIn: record.timeIn,
        });
      }
      addDateFormat(sheet, 3);
      addDateFormat(sheet, 4);
    }

    styleSheet(sheet);
    const bytes = await workbook.xlsx.writeBuffer();
    const filename = `${type}-${year}-${String(month).padStart(2, "0")}.xlsx`;
    return new Response(new Uint8Array(bytes), {
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "Content-Disposition": `attachment; filename="${filename}"`,
        "Cache-Control": "private, no-store",
      },
    });
  } catch (error) {
    console.error("Failed to generate monthly report", error);
    return new Response("Failed to generate report", { status: 500 });
  }
}
