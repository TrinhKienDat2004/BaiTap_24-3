var express = require("express");
var router = express.Router();
let { uploadImage, uploadExcel } = require('../utils/uploadHandler')
let exceljs = require('exceljs')
let path = require('path')
let fs = require('fs')
let mongoose = require('mongoose');
let productModel = require('../schemas/products')
let inventoryModel = require('../schemas/inventories')
let categoryModel = require('../schemas/categories')
let userModel = require('../schemas/users')
let roleModel = require('../schemas/roles')
let slugify = require('slugify')
let crypto = require('crypto')
let { sendUserPasswordMail } = require('../utils/mailHandler')

function getCellStringValue(cellValue) {
    if (cellValue === null || cellValue === undefined) {
        return "";
    }
    if (typeof cellValue === "string" || typeof cellValue === "number" || typeof cellValue === "boolean") {
        return String(cellValue).trim();
    }
    if (cellValue.text) {
        return String(cellValue.text).trim();
    }
    if (cellValue.hyperlink) {
        return String(cellValue.hyperlink).trim();
    }
    if (cellValue.result !== undefined && cellValue.result !== null) {
        return String(cellValue.result).trim();
    }
    if (Array.isArray(cellValue.richText)) {
        return cellValue.richText.map(item => item.text || "").join("").trim();
    }
    return String(cellValue).trim();
}

router.post('/an_image', uploadImage.single('file')
    , function (req, res, next) {
        if (!req.file) {
            res.send({
                message: "file khong duoc rong"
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
    let filename = path.join(__dirname, '../uploads', req.params.filename)
    res.sendFile(filename)
})

router.post('/multiple_images', uploadImage.array('files', 5)
    , function (req, res, next) {
        if (!req.files) {
            res.send({
                message: "file khong duoc rong"
            })
        } else {
            // res.send({
            //     filename: req.file.filename,
            //     path: req.file.path,
            //     size: req.file.size
            // })

            res.send(req.files.map(f => {
                return {
                    filename: f.filename,
                    path: f.path,
                    size: f.size
                }
            }))
        }
    })

router.post('/excel', uploadExcel.single('file')
    , async function (req, res, next) {
        if (!req.file) {
            res.send({
                message: "file khong duoc rong"
            })
        } else {
            //wookbook->worksheet->row/column->cell
            let workBook = new exceljs.Workbook()
            let filePath = path.join(__dirname, '../uploads', req.file.filename)
            await workBook.xlsx.readFile(filePath)
            let worksheet = workBook.worksheets[0];
            let result = [];

            let categoryMap = new Map();
            let categories = await categoryModel.find({
            })
            for (const category of categories) {
                categoryMap.set(category.name, category._id)
            }

            let products = await productModel.find({})
            let getTitle = products.map(
                p => p.title
            )
            let getSku = products.map(
                p => p.sku
            )

            for (let index = 2; index <= worksheet.rowCount; index++) {
                let errorsRow = [];
                const element = worksheet.getRow(index);
                let sku = element.getCell(1).value;
                let title = element.getCell(2).value;
                let category = element.getCell(3).value;
                let price = Number.parseInt(element.getCell(4).value);
                let stock = Number.parseInt(element.getCell(5).value);

                if (price < 0 || isNaN(price)) {
                    errorsRow.push("price khong duoc nho hon 0 va la so")
                }
                if (stock < 0 || isNaN(stock)) {
                    errorsRow.push("stock khong duoc nho hon 0 va la so")
                }
                if (!categoryMap.has(category)) {
                    errorsRow.push("category khong hop le")
                }
                if (getSku.includes(sku)) {
                    errorsRow.push("sku da ton tai")
                }
                if (getTitle.includes(title)) {
                    errorsRow.push("title da ton tai")
                }

                if (errorsRow.length > 0) {
                    result.push({
                        success: false,
                        data: errorsRow
                    })
                    continue;
                }
                let session = await mongoose.startSession()
                session.startTransaction()
                try {
                    let newProducts = new productModel({
                        sku: sku,
                        title: title,
                        slug: slugify(title, {
                            replacement: '-',
                            lower: false,
                            remove: undefined,
                        }),
                        description: title,
                        category: categoryMap.get(category),
                        price: price
                    })
                    await newProducts.save({ session })
                    let newInventory = new inventoryModel({
                        product: newProducts._id,
                        stock: stock
                    })
                    await newInventory.save({ session });
                    await newInventory.populate('product')
                    await session.commitTransaction();
                    await session.endSession()
                    getTitle.push(title);
                    getSku.push(sku)
                    result.push({
                        success: true,
                        data: newInventory
                    })
                } catch (error) {
                    await session.abortTransaction();
                    await session.endSession()
                    result.push({
                        success: false,
                        data: error.message
                    })
                }
            }
            fs.unlinkSync(filePath)
            result = result.map((r, index) => {
                if (r.success) {
                    return {
                        [index + 1]: r.data
                    }
                } else {
                    return {
                        [index + 1]: r.data.join(',')
                    }
                }
            })
            res.send(result)
        }

    })

router.post('/users', uploadExcel.single('file')
    , async function (req, res, next) {
        if (!req.file) {
            return res.status(400).send({
                message: "file khong duoc rong"
            })
        }

        let workBook = new exceljs.Workbook()
        let filePath = path.join(__dirname, '../uploads', req.file.filename)

        try {
            await workBook.xlsx.readFile(filePath)
            let worksheet = workBook.worksheets[0];
            if (!worksheet) {
                return res.status(400).send({ message: "file excel khong hop le" })
            }

            let userRole = await roleModel.findOne({
                isDeleted: false,
                name: { $regex: /^user$/i }
            })
            if (!userRole) {
                return res.status(400).send({
                    message: "chua ton tai role user, vui long tao role user truoc"
                })
            }

            let allRows = [];
            for (let index = 2; index <= worksheet.rowCount; index++) {
                let row = worksheet.getRow(index);
                let username = getCellStringValue(row.getCell(1).value);
                let email = getCellStringValue(row.getCell(2).value).toLowerCase();
                if (!username && !email) {
                    continue;
                }
                allRows.push({ rowIndex: index, username, email })
            }

            let sampleSize = Number.parseInt(req.query.take || 100);
            if (Number.isNaN(sampleSize) || sampleSize <= 0) {
                sampleSize = 100;
            }
            sampleSize = Math.min(sampleSize, 100);

            if (allRows.length > sampleSize) {
                // Chon ngau nhien de test "100 user bat ky".
                for (let i = allRows.length - 1; i > 0; i--) {
                    const j = Math.floor(Math.random() * (i + 1));
                    [allRows[i], allRows[j]] = [allRows[j], allRows[i]];
                }
                allRows = allRows.slice(0, sampleSize);
            }

            let usernames = allRows.map(r => r.username).filter(Boolean)
            let emails = allRows.map(r => r.email).filter(Boolean)
            let existedUsers = await userModel.find({
                isDeleted: false,
                $or: [
                    { username: { $in: usernames } },
                    { email: { $in: emails } }
                ]
            }).select('username email')
            let existedUsernameSet = new Set(existedUsers.map(u => u.username))
            let existedEmailSet = new Set(existedUsers.map(u => u.email))

            let result = [];
            for (const row of allRows) {
                let errorsRow = [];

                if (!row.username) {
                    errorsRow.push("username khong duoc rong")
                }
                if (!row.email) {
                    errorsRow.push("email khong duoc rong")
                } else if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(row.email)) {
                    errorsRow.push("email sai dinh dang")
                }
                if (existedUsernameSet.has(row.username)) {
                    errorsRow.push("username da ton tai")
                }
                if (existedEmailSet.has(row.email)) {
                    errorsRow.push("email da ton tai")
                }

                if (errorsRow.length > 0) {
                    result.push({
                        row: row.rowIndex,
                        success: false,
                        data: errorsRow
                    })
                    continue;
                }

                let rawPassword = crypto.randomBytes(16).toString('hex').slice(0, 16);

                try {
                    let newUser = new userModel({
                        username: row.username,
                        email: row.email,
                        password: rawPassword,
                        role: userRole._id
                    })
                    await newUser.save();
                    await sendUserPasswordMail(row.email, row.username, rawPassword)
                    existedUsernameSet.add(row.username)
                    existedEmailSet.add(row.email)

                    result.push({
                        row: row.rowIndex,
                        success: true,
                        data: {
                            id: newUser._id,
                            username: newUser.username,
                            email: newUser.email
                        }
                    })
                } catch (error) {
                    result.push({
                        row: row.rowIndex,
                        success: false,
                        data: [error.message]
                    })
                }
            }

            return res.send({
                total_rows_read: allRows.length,
                imported_success: result.filter(r => r.success).length,
                imported_failed: result.filter(r => !r.success).length,
                result
            })
        } catch (error) {
            return res.status(400).send({ message: error.message })
        } finally {
            if (fs.existsSync(filePath)) {
                fs.unlinkSync(filePath)
            }
        }
    })
module.exports = router;