package main

import (
	"crypto/sha256"
	"fmt"
)

type Currency int

const (
	USD Currency = iota
	EUR
	GBP
	RMB
)

func main() {
	var a = [3]int{1, 2, 3}
	var b = [3]int{1, 2}
	q := [3]int{1, 2, 3}
	symbol := [...]string{USD: "$", EUR: "€", GBP: "£", RMB: "§"}
	r := [...]int{99: -1}
	c1 := sha256.Sum256([]byte("x"))
	c2 := sha256.Sum256([]byte("x"))

	fmt.Printf("%x\n%x\n%t\n%T\n", c1, c2, c1 == c2, c1)

	fmt.Println(a)
	fmt.Println(b)
	fmt.Printf("%T\n", q)
	fmt.Printf("%T\n", r)
	fmt.Println(r)
	fmt.Println(EUR, symbol[EUR])
}

func countDiffBitsInSHA256Array(firstArray *[32]byte, secondArray *[32]byte) int8 {
	var diff int8
	for i := 0; i < len(*firstArray); i++ {
		if (*firstArray)[i] != (*secondArray)[i] {
			diff++
		}
	}

	return diff
}

func zeroes(ptr *[32]byte) {
	for i := range ptr {
		ptr[i] = 0
	}
}
