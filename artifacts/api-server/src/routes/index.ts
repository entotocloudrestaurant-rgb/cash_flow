import { Router, type IRouter } from "express";
import healthRouter from "./health";
import cashLogRouter from "./cash-log";
import settingsRouter from "./settings";
import usersRouter from "./users";

const router: IRouter = Router();

router.use(healthRouter);
router.use(cashLogRouter);
router.use(settingsRouter);
router.use(usersRouter);

export default router;
