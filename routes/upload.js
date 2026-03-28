var express = require("express");
var router = express.Router();
let { uploadImage, uploadExcel } = require('../utils/uploadHandler')
let exceljs = require('exceljs')
let path = require('path')
let categoriesModel = require('../schemas/categories')
let productModel = require('../schemas/products')
let inventoryModel = require('../schemas/inventories')
let roleModel = require('../schemas/roles')
let userModel = require('../schemas/users')
let userController = require('../controllers/users')
let mongoose = require('mongoose');
let slugify = require('slugify')
let { sendUserPasswordMail } = require('../utils/mailHandler')
let crypto = require('crypto')
//client ->upload->save

function normalizeCellValue(value) {
    if (value === null || value === undefined) {
        return "";
    }
    if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
        return String(value).trim();
    }
    if (typeof value === "object") {
        if (value.text) {
            return String(value.text).trim();
        }
        if (value.result !== undefined && value.result !== null) {
            return String(value.result).trim();
        }
        if (Array.isArray(value.richText)) {
            return value.richText.map(function (item) {
                return item.text || "";
            }).join("").trim();
        }
    }
    return "";
}

function isValidEmail(email) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function generateRandomPassword(length = 16) {
    let upper = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
    let lower = "abcdefghijklmnopqrstuvwxyz";
    let number = "0123456789";
    let symbol = "!@#$%^&*()-_=+";
    let all = upper + lower + number + symbol;

    let output = [
        upper[crypto.randomInt(upper.length)],
        lower[crypto.randomInt(lower.length)],
        number[crypto.randomInt(number.length)],
        symbol[crypto.randomInt(symbol.length)]
    ];
    while (output.length < length) {
        output.push(all[crypto.randomInt(all.length)]);
    }
    for (let i = output.length - 1; i > 0; i--) {
        let j = crypto.randomInt(i + 1);
        let temp = output[i];
        output[i] = output[j];
        output[j] = temp;
    }
    return output.join("");
}

function getHeaderColumnIndexes(worksheet) {
    let usernameCol = 1;
    let emailCol = 2;
    let hasHeader = false;
    let headerRow = worksheet.getRow(1);
    for (let col = 1; col <= worksheet.columnCount; col++) {
        let value = normalizeCellValue(headerRow.getCell(col).value).toLowerCase();
        if (value === "username") {
            usernameCol = col;
            hasHeader = true;
        }
        if (value === "email") {
            emailCol = col;
            hasHeader = true;
        }
    }
    return {
        usernameCol: usernameCol,
        emailCol: emailCol,
        hasHeader: hasHeader
    };
}

router.post('/one_file', uploadImage.single('file'), function (req, res, next) {
    if (!req.file) {
        res.status(404).send({
            message: "file khong duoc de trong"
        })
    } else {
        res.send({
            filename: req.file.filename,
            path: req.file.path,
            size: req.file.size
        })
    }
})
router.get('/:filename', function (req, res, next) {
    let pathFile = path.join(__dirname, '../uploads', req.params.filename)
    res.sendFile(pathFile)
})

router.post('/multiple_files', uploadImage.array('files'), function (req, res, next) {
    if (!req.files) {
        res.status(404).send({
            message: "file khong duoc de trong"
        })
    } else {
        res.send(req.files.map(f => {
            return {
                filename: f.filename,
                path: f.path,
                size: f.size
            }
        }))
    }
})


router.post('/excel', uploadExcel.single('file'), async function (req, res, next) {
    if (!req.file) {
        res.status(404).send({
            message: "file khong duoc de trong"
        })
    } else {
        //workbook->worksheet->row/column->cell
        let workbook = new exceljs.Workbook();
        let pathFile = path.join(__dirname, '../uploads', req.file.filename)
        await workbook.xlsx.readFile(pathFile)
        let worksheet = workbook.worksheets[0];
        let categories = await categoriesModel.find({});
        let categoriesMap = new Map();
        for (const category of categories) {
            categoriesMap.set(category.name, category._id)
        }
        let products = await productModel.find({});
        let getTitle = products.map(p => p.title)
        let getSku = products.map(p => p.sku)
        //Map key->value
        let result = []
        for (let rowIndex = 2; rowIndex <= worksheet.rowCount; rowIndex++) {
            let errorsInRow = [];
            const row = worksheet.getRow(rowIndex);
            let sku = row.getCell(1).value
            let title = row.getCell(2).value
            let category = row.getCell(3).value
            let price = Number.parseInt(row.getCell(4).value)
            let stock = Number.parseInt(row.getCell(5).value)
            if (price < 0 || isNaN(price)) {
                errorsInRow.push("price la so duong")
            }
            if (stock < 0 || isNaN(stock)) {
                errorsInRow.push("stock la so duong")
            }
            if (!categoriesMap.has(category)) {
                errorsInRow.push("category khong hop le")
            }
            if (getTitle.includes(title)) {
                errorsInRow.push("title khong duoc trung")
            }
            if (getSku.includes(sku)) {
                errorsInRow.push("sku khong duoc trung")
            }
            if (errorsInRow.length > 0) {
                result.push(errorsInRow);
                continue
            }
            let session = await mongoose.startSession()
            session.startTransaction()
            try {
                let newProduct = new productModel({
                    sku: sku,
                    title: title,
                    slug: slugify(title, {
                        replacement: '-',
                        remove: undefined,
                        lower: true
                    }),
                    price: price,
                    description: title,
                    category: categoriesMap.get(category)
                })
                await newProduct.save({ session })
                let newInventory = new inventoryModel({
                    product: newProduct._id,
                    stock: stock
                })
                await newInventory.save({ session });
                await newInventory.populate('product')
                await session.commitTransaction();
                await session.endSession()
                getTitle.push(title);
                getSku.push(sku)
                result.push(newInventory)
            } catch (error) {
                await session.abortTransaction();
                await session.endSession()
                result.push(error.message)
            }
        }
        res.send(result)
    }
})

router.post('/excel/users', uploadExcel.single('file'), async function (req, res, next) {
    if (!req.file) {
        res.status(404).send({
            message: "file khong duoc de trong"
        })
        return;
    }
    try {
        let workbook = new exceljs.Workbook();
        let pathFile = path.join(__dirname, '../uploads', req.file.filename)
        await workbook.xlsx.readFile(pathFile)
        let worksheet = workbook.worksheets[0];
        if (!worksheet) {
            res.status(400).send({
                message: "file excel khong hop le"
            })
            return;
        }

        let roleUser = await roleModel.findOne({
            isDeleted: false,
            name: { $regex: /^user$/i }
        })
        if (!roleUser) {
            res.status(404).send({
                message: "khong tim thay role user"
            })
            return;
        }

        let existedUsers = await userModel.find({
            isDeleted: false
        }).select('username email')
        let usernames = new Set(
            existedUsers.map(function (u) {
                return String(u.username).toLowerCase();
            })
        )
        let emails = new Set(
            existedUsers.map(function (u) {
                return String(u.email).toLowerCase();
            })
        )

        let headerInfo = getHeaderColumnIndexes(worksheet);
        let startRow = headerInfo.hasHeader ? 2 : 1;
        let totalRows = worksheet.rowCount >= startRow
            ? worksheet.rowCount - startRow + 1
            : 0;

        let result = [];
        let createdCount = 0;
        let failedCount = 0;
        for (let rowIndex = startRow; rowIndex <= worksheet.rowCount; rowIndex++) {
            let row = worksheet.getRow(rowIndex);
            let username = normalizeCellValue(row.getCell(headerInfo.usernameCol).value);
            let email = normalizeCellValue(row.getCell(headerInfo.emailCol).value).toLowerCase();

            let errorsInRow = [];
            if (!username) {
                errorsInRow.push("username khong duoc de trong");
            } else if (!/^[a-zA-Z0-9]+$/.test(username)) {
                errorsInRow.push("username khong hop le");
            }
            if (!email) {
                errorsInRow.push("email khong duoc de trong");
            } else if (!isValidEmail(email)) {
                errorsInRow.push("email khong hop le");
            }
            if (username && usernames.has(username.toLowerCase())) {
                errorsInRow.push("username da ton tai");
            }
            if (email && emails.has(email)) {
                errorsInRow.push("email da ton tai");
            }

            if (errorsInRow.length > 0) {
                failedCount++;
                result.push({
                    row: rowIndex,
                    status: "failed",
                    errors: errorsInRow
                });
                continue;
            }

            let generatedPassword = generateRandomPassword(16);
            let createdUser = null;
            try {
                createdUser = await userController.CreateAnUser(
                    username,
                    generatedPassword,
                    email,
                    roleUser._id
                )
                await sendUserPasswordMail(email, username, generatedPassword)
                createdCount++;
                usernames.add(username.toLowerCase());
                emails.add(email);
                result.push({
                    row: rowIndex,
                    status: "created",
                    username: username,
                    email: email
                })
            } catch (error) {
                if (createdUser && createdUser._id) {
                    try {
                        await userModel.findByIdAndDelete(createdUser._id);
                    } catch (deleteError) {
                        console.error(deleteError.message);
                    }
                }
                failedCount++;
                result.push({
                    row: rowIndex,
                    status: "failed",
                    errors: [error.message]
                })
            }
        }

        res.send({
            summary: {
                total: totalRows,
                created: createdCount,
                failed: failedCount
            },
            data: result
        })
    } catch (error) {
        res.status(400).send({
            message: error.message
        })
    }
})

module.exports = router;
